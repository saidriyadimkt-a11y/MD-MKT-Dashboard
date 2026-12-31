import React, { createContext, useCallback, useContext, useEffect, useMemo, useRef, useState, useTransition } from 'react';
import {
  AppSettings,
  AppUserAccount,
  Branch,
  CalendarComparisonMode,
  DailySalesPerfRecord,
  DailyStockSnapshot,
  DateRangePreset,
  DisplayUnit,
  GlobalFilterState,
  HijriCalendarEntry,
  HistoricalStoreBaseline,
  ImportKind,
  ItemTarget,
  MenuKey,
  Product,
  ResolvedHierarchy,
  RoleTemplate,
  SalesTarget,
  ToastMessage,
  Transaction,
  UploadLogEntry,
  UserPermissions,
  UserRole,
} from '../types/retail';
import {
  INITIAL_APP_USERS,
  INITIAL_BRANCHES,
  INITIAL_HIST_BASELINES,
  INITIAL_ITEM_TARGETS,
  INITIAL_PRODUCTS,
  INITIAL_ROLE_TEMPLATES,
  INITIAL_SETTINGS,
  INITIAL_TARGETS,
  REFERENCE_TODAY_ISO,
  generateInitialDailyStockSnapshots,
  generateInitialTransactions,
} from '../data/seedData';
import {
  hashUserPassword,
  normalizeUsername,
  verifyUserPassword,
} from '../utils/passwordHash';
import { getDefaultMtdH1Range } from '../utils/currentDate';
import {
  clampSelectedBranchFilter,
  encodeSelectedBranchIds,
  filterBranchesBySelection,
  isAllBranchesSelected,
  isUsahaUtamaBersaudaraAlias,
  matchesBranchFilter,
  parseSelectedBranchIds,
} from '../utils/branchFilter';
import {
  BackupDatasetKey,
  RetailBackupDatasets,
  hydrateBackupMetaFromApi,
  mergeBranches,
  mergeDailyPerfRecords,
  mergeDailyStockSnapshots,
  mergeHijriCalendar,
  mergeHistBaselines,
  mergeItemTargets,
  mergeProducts,
  mergeTargets,
  mergeTransactions,
  mergeUploadLogs,
} from '../utils/backupRestore';
import { createSubcategoryHierarchyIndex } from '../utils/excelImport';
import {
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
  normalizeProductNameKey,
  resolveProductDailyCost,
} from '../utils/gmMetrics';
import { idbDelete, idbGet, idbSet, loadDatasetFromIDBOrMigrate } from '../utils/indexedDb';
import {
  isViewOnlyPermissions,
  resolveUserAccessMode,
  withActiveMenuPermissions,
} from '../utils/permissionUtils';
import { syncTxAggregatedDailyPerf } from '../utils/preAggregate';

function getClosedMonthGpCutoffISO(): string {
  const now = new Date();
  return new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth() - 1, 1))
    .toISOString()
    .slice(0, 10);
}
import {
  buildCanonicalDailyPerfRecords,
  buildDailyPerfDedupKey,
  buildTransactionDedupKey,
  deduplicateDailyPerfRecords,
  deduplicateTransactions,
  matchesYearMonthPeriod,
  resolvePerfNetSales,
  resolveTransactionNetSalesDpp,
} from '../utils/salesDedup';
import {
  addDaysUTCISO,
  buildHijriCalendarMap,
  calcAnnualShiftDays,
  computeLyDailyContributionRatio,
  detectSeasonalEvent,
  formatHijriString,
  generateHijriCalendarRange,
  masehiToHijri,
  resolveMappedLyDate,
} from '../utils/hijriCalendar';
import {
  StoredMasterDataset,
  hydrateMasterSubmenuDatasetsFromApi,
  hydrateMasterSubmenuDatasetsFromIdb,
  readStoredMasterDataset,
  writeStoredMasterDataset,
} from '../utils/masterSubmenuStorage';
import {
  AutoBackupConfig,
  AutoBackupExecutionResult,
  AutoBackupTrigger,
  executeAutoBackup,
  fetchServerAutoBackupConfig,
  getLocalDateISO,
  getLocalTimeHHMM,
  loadLocalAutoBackupConfig,
  persistAutoBackupConfig,
} from '../utils/autoBackup';
import {
  dispatchCrossModuleSync,
  hydratePromoPeriodIndexesFromApi,
} from '../utils/promoMerchEngine';
import { hydrateMemberReportFromApi } from '../utils/memberAnalytics';
import {
  MASTER_TARGET_UPDATED_EVENT,
  MONTH_CODES,
  type MonthCode,
  hydrateMasterTargetFromApi,
  readMasterTargetStore,
} from '../utils/masterTargetStorage';
import { hydrateMarketplaceSalesDatasetFromApi } from '../utils/marketplaceSalesEngine';
import { hydrateBudgetFinanceFromApi } from '../utils/budgetFinanceStorage';
import {
  GroupGmBudgetMap,
  TagProductRule,
  buildMasterTagItemIndex,
  hydrateTagProductRulesFromApi,
  normalizeTagCode,
  readGroupGmBudgets,
  readTagProductRules,
  resolveRoleCategoryGroup,
  writeGroupGmBudgets,
  writeTagProductRules,
} from '../utils/tagProductRules';
import { apiFetch } from '../lib/apiClient';
import { useAuth } from './AuthContext';
import {
  MainModuleId,
  MasterScope,
  deriveAllowedMenusFromNavIds,
  deriveAllowedNavIdsFromMenus,
  findFirstLeafForModule,
  findNavByTargetMenu,
  findNavNodeById,
  getEffectiveAllowedNavSet,
  isNavNodeAllowed,
} from '../data/erpNavigation';

const STORAGE_KEYS = {
  branches: 'retailpulse_v2_branches',
  products: 'retailpulse_v2_products',
  targets: 'retailpulse_v2_targets',
  itemTargets: 'retailpulse_v2_item_targets',
  transactions: 'retailpulse_v2_transactions',
  stockSnapshots: 'retailpulse_v2_stock_snapshots',
  dailyPerfRecords: 'retailpulse_v2_daily_perf',
  histBaselines: 'retailpulse_v2_hist_baselines',
  settings: 'retailpulse_v2_settings',
  appUsers: 'retailpulse_v2_users',
  roleTemplates: 'retailpulse_v2_role_templates',
  activeUserId: 'retailpulse_v2_active_user',
  uploadLogs: 'retailpulse_v2_upload_logs',
  hijriCalendar: 'retailpulse_v2_hijri_calendar',
  calendarMode: 'retailpulse_v2_calendar_mode',
  migMonitoringUpload: 'retailpulse_v2_mig_mon_upload_v1',
  migMasterKalender: 'retailpulse_v2_mig_kalender_v1',
  migReportMember: 'retailpulse_v2_mig_report_member_v1',
  migPromoMerch: 'retailpulse_v2_mig_promo_merch_v1',
  defaultBranchesTemplate: 'mdmkt_default_branches_template_v1',
  defaultSnapshotMeta: 'mdmkt_app_default_snapshot_meta_v1',
};

export interface AppDefaultSnapshotMeta {
  savedAtISO: string;
  savedByName: string;
  branchCount: number;
  productCount: number;
  txCount: number;
  perfCount: number;
  stockCount: number;
  itemTargetCount: number;
}

interface StoredDefaultBranchesTemplate {
  savedAtISO: string;
  branches: Branch[];
}

interface StoredAppDefaultSnapshot {
  meta: AppDefaultSnapshotMeta;
  settings: AppSettings;
  calendarComparisonMode: CalendarComparisonMode;
  branches: Branch[];
  targets: SalesTarget[];
  products: Product[];
  itemTargets: ItemTarget[];
  transactions: Transaction[];
  dailyStockSnapshots: DailyStockSnapshot[];
  dailyPerfRecords: DailySalesPerfRecord[];
  histBaselines: HistoricalStoreBaseline[];
  hijriCalendar: HijriCalendarEntry[];
  uploadLogs: UploadLogEntry[];
  tagRules?: TagProductRule[];
  groupBudgets?: GroupGmBudgetMap;
  masterSubmenuDatasets?: Partial<
    Record<'master-member' | 'master-social-media' | 'master-event-cs', StoredMasterDataset>
  >;
}

function normalizeBranchCategories(list: Branch[]): Branch[] {
  const hasCanonicalUub = list.some(
    (b) =>
      b.name.trim().toUpperCase() === 'UUB' ||
      b.code.trim().toUpperCase() === 'UUB'
  );
  const result: Branch[] = [];
  let keptUubAlias = false;

  for (const b of list) {
    const isExactUub =
      b.name.trim().toUpperCase() === 'UUB' ||
      b.code.trim().toUpperCase() === 'UUB';
    const isAlias = !isExactUub && isUsahaUtamaBersaudaraAlias(b.name);

    if (isAlias) {
      // Remove duplicate "Usaha Utama Bersaudara" whenever canonical UUB already exists
      if (hasCanonicalUub || keptUubAlias) continue;
      keptUubAlias = true;
      result.push({
        ...b,
        name: 'UUB',
        code: b.code && b.code.trim() ? b.code : 'UUB',
        category: b.category === 'Warehouse' ? 'Warehouse' : 'Toko',
      });
      continue;
    }

    result.push({
      ...b,
      category: b.category === 'Warehouse' ? 'Warehouse' : 'Toko',
    });
  }

  return result;
}

function readStorage<T>(key: string, fallback: () => T): T {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return fallback();
    return JSON.parse(raw) as T;
  } catch {
    return fallback();
  }
}

function shiftDaysISO(baseISO: string, deltaDays: number): string {
  const [y, m, d] = baseISO.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d + deltaDays));
  return dt.toISOString().slice(0, 10);
}

function shiftYearISO(baseISO: string, deltaYears: number): string {
  const [y, m, d] = baseISO.split('-').map(Number);
  const dt = new Date(Date.UTC(y + deltaYears, m - 1, d));
  return dt.toISOString().slice(0, 10);
}

function shiftMonthISO(baseISO: string, deltaMonths: number): string {
  const [y, m, d] = baseISO.split('-').map(Number);
  const targetMonthStart = new Date(Date.UTC(y, m - 1 + deltaMonths, 1));
  const lastDayOfMonth = new Date(
    Date.UTC(targetMonthStart.getUTCFullYear(), targetMonthStart.getUTCMonth() + 1, 0)
  ).getUTCDate();
  const clampedDay = Math.min(d, lastDayOfMonth);
  const dt = new Date(
    Date.UTC(targetMonthStart.getUTCFullYear(), targetMonthStart.getUTCMonth(), clampedDay)
  );
  return dt.toISOString().slice(0, 10);
}

function daysBetweenInclusive(startISO: string, endISO: string): number {
  const s = new Date(`${startISO}T00:00:00Z`).getTime();
  const e = new Date(`${endISO}T00:00:00Z`).getTime();
  if (Number.isNaN(s) || Number.isNaN(e) || e < s) return 1;
  return Math.max(1, Math.round((e - s) / 86400000) + 1);
}

export interface BranchPerformanceSummary {
  branch: Branch;
  netSales: number;
  txCount: number;
  spd: number;
  std: number;
  apc: number;
  targetSpd: number;
  targetStd: number;
  targetApc: number;
  achievementPct: number;
  lmSpd?: number;
  lySpd?: number;
  lmStd?: number;
  lyStd?: number;
  lmApc?: number;
  lyApc?: number;
  spdGrowthLmPct?: number | null;
  spdGrowthLyPct?: number | null;
}

export interface MasterShortcutTarget {
  tab: 'produk' | 'cabang' | 'target' | 'import';
  scope?: MasterScope;
  importKind?: ImportKind;
  nonce: number;
}

export interface NavPendingTarget {
  moduleId?: MainModuleId | null;
  nodeId?: string | null;
  menuKey?: MenuKey;
}

interface RetailStoreContextValue {
  activeMenu: MenuKey;
  activeModule: MainModuleId | null;
  activeNavId: string | null;
  isNavigating: boolean;
  pendingNavTarget: NavPendingTarget | null;
  setActiveMenu: (menu: MenuKey) => void;
  openModule: (moduleId: MainModuleId, initialNavId?: string) => void;
  selectNavNode: (moduleId: MainModuleId, nodeId: string) => void;
  returnToLauncher: () => void;
  masterShortcut: MasterShortcutTarget | null;
  navigateToMasterImport: (kind?: ImportKind) => void;
  branches: Branch[];
  products: Product[];
  targets: SalesTarget[];
  itemTargets: ItemTarget[];
  transactions: Transaction[];
  dailyStockSnapshots: DailyStockSnapshot[];
  dailyPerfRecords: DailySalesPerfRecord[];
  histBaselines: HistoricalStoreBaseline[];
  hijriCalendar: HijriCalendarEntry[];
  hijriCalendarMap: Map<string, HijriCalendarEntry>;
  calendarComparisonMode: CalendarComparisonMode;
  setCalendarComparisonMode: (mode: CalendarComparisonMode) => void;
  uploadLogs: UploadLogEntry[];
  settings: AppSettings;
  filters: GlobalFilterState;
  setSelectedBranchId: (id: string) => void;
  setDateRangePreset: (preset: DateRangePreset) => void;
  setCustomDateRange: (start: string, end: string) => void;
  setSearchQuery: (q: string) => void;
  resetFilters: () => void;
  setDisplayUnit: (unit: DisplayUnit) => void;

  // Master Product Lookup
  productByItemCode: Map<string, Product>;
  resolveItemHierarchy: (
    itemCode: string,
    fallbackName?: string,
    fallbackPrice?: number,
    itemHint?: {
      sku?: string;
      tag?: string;
      roleGroup?: string;
      subcategory?: string;
      dept?: string;
      subdept?: string;
      category?: string;
    },
    dateISO?: string
  ) => ResolvedHierarchy;

  // Derived filtered slices
  isDataHydrated: boolean;
  isTransactionsPartial: boolean;
  loadedTxFromDateISO: string;
  ensureTransactionRangesLoaded: (ranges: Array<{ start: string; end: string }>) => Promise<void>;
  dateBounds: { startISO: string; endISO: string; dayCount: number };
  filteredTransactions: Transaction[];
  previousTransactions: Transaction[];
  filteredPerfRecords: DailySalesPerfRecord[];
  usingImportedDailyPerf: boolean;
  hasExplicitImportedPerf: boolean;
  kpiSummary: {
    storeCount: number;
    workingDays: number;
    netSales: number;
    prevNetSales: number;
    salesDeltaPct: number;
    totalTransactions: number;
    prevTransactions: number;
    txDeltaPct: number;
    spd: number;
    std: number;
    apc: number;
    prevApc: number;
    apcDeltaPct: number;
    returCount: number;
    targetNetSales: number;
    targetSpd: number;
    targetStd: number;
    targetApc: number;
    lyNetSales: number;
    lyTotalTransactions: number;
    lySpd: number;
    lyStd: number;
    lyApc: number;
    lmNetSales: number;
    lmTotalTransactions: number;
    lmSpd: number;
    lmStd: number;
    lmApc: number;
    nsGrowthLmPct: number | null;
    stdGrowthLmPct: number | null;
    apcGrowthLmPct: number | null;
    spdGrowthLmPct: number | null;
    nsGrowthLyPct: number | null;
    stdGrowthLyPct: number | null;
    apcGrowthLyPct: number | null;
    spdGrowthLyPct: number | null;
    nsAchPct: number;
    stdAchPct: number;
    apcAchPct: number;
    spdAchPct: number;
  };
  branchPerformance: BranchPerformanceSummary[];

  // CRUD & Import Actions
  addProduct: (product: Omit<Product, 'id'>) => void;
  updateProduct: (product: Product) => void;
  applyKkpPriceRevisions: (
    revisions: Array<{ itemCode: string; hpp?: number; price?: number }>
  ) => number;
  deleteProduct: (productId: string) => void;
  adjustStock: (productId: string, branchId: string, deltaOrAbsolute: number, mode: 'add' | 'set') => void;

  addBranch: (branch: Omit<Branch, 'id'>) => void;
  updateBranch: (branch: Branch) => void;
  deleteBranch: (branchId: string) => void;

  upsertTarget: (target: SalesTarget) => void;
  upsertItemTarget: (target: ItemTarget) => void;
  updateSettings: (partial: Partial<AppSettings>) => void;
  resetAllData: () => void;
  defaultSnapshotMeta: AppDefaultSnapshotMeta | null;
  defaultBranchesSavedAtISO: string | null;
  saveBranchesAsDefaultTemplate: () => Promise<void>;
  saveCurrentDataAsDefault: () => Promise<void>;
  clearProducts: () => void;
  clearTransactions: () => void;
  clearHistBaselines: () => void;
  clearDailyStock: () => void;
  clearDailySalesPerformance: () => void;
  clearAllDataEmpty: () => void;
  deleteMasterDataByPeriod: (
    target: 'mst-sales' | 'mst-harga' | 'mst-stok' | 'mst-product',
    year: string,
    month: string
  ) => { deletedCount: number; summary: string };
  refreshVersion: number;
  isRefreshingWorkspace: boolean;
  lastRefreshedAtISO: string;
  refreshWorkspaceData: (options?: { silent?: boolean; label?: string }) => Promise<void>;

  importMasterProducts: (rows: Product[], mode?: 'merge' | 'replace') => void;
  importMasterPrices: (
    rows: Array<{
      itemCode: string;
      productName?: string;
      costPrice: number;
      sellPrice: number;
      dailyValuesByDate?: Record<string, number>;
      dailyCostByDate?: Record<string, number>;
      dailySellPriceByDate?: Record<string, number>;
    }>,
    options?: { mode?: 'merge' | 'replace'; targetMetric?: 'hpp' | 'price' | 'both' }
  ) => number;
  importTransactions: (
    rows: Transaction[],
    mode?: 'merge' | 'replace',
    autoCreatedProducts?: Product[]
  ) => void;
  importTargets: (itemTargets: ItemTarget[], branchTargets: SalesTarget[], mode?: 'merge' | 'replace') => void;
  importDailyStock: (
    snapshots: DailyStockSnapshot[],
    mode?: 'merge' | 'replace',
    options?: { isOosReport?: boolean }
  ) => void;
  importDailySalesPerformance: (
    records: DailySalesPerfRecord[],
    discoveredBranches: Branch[],
    mode?: 'merge' | 'replace'
  ) => void;
  recordUploadLog: (
    input: Omit<
      UploadLogEntry,
      'id' | 'uploadedAtISO' | 'uploadedByUsername' | 'uploadedByName'
    >
  ) => void;
  ensureFullProductDailyPrices: () => Promise<void>;
  deleteUploadLog: (logId: string) => void;
  clearUploadLogs: () => void;
  restoreBackupData: (
    backupData: Partial<RetailBackupDatasets>,
    selectedKeys: BackupDatasetKey[],
    mode: 'merge' | 'replace',
    meta?: { fileName?: string }
  ) => { restoredDatasets: number; totalRowsRestored: number; restoredCounts: Partial<Record<BackupDatasetKey, number>> };
  generateHijriCalendar: (
    startYear: number,
    endYear: number,
    offsetDays?: number,
    preserveManual?: boolean
  ) => void;
  updateHijriCalendarEntry: (entry: HijriCalendarEntry) => void;
  adjustHijriCalendarOffset: (masehiISO: string, deltaDays: number) => void;
  importHijriCalendarEntries: (
    entries: HijriCalendarEntry[],
    mode?: 'merge' | 'replace'
  ) => void;
  resetHijriCalendarDefault: () => void;

  // App User Authentication & RBAC
  appUsers: AppUserAccount[];
  roleTemplates: RoleTemplate[];
  getRoleLabel: (roleId: string) => string;
  currentUser: AppUserAccount | null;
  accessibleBranches: Branch[];
  loginWithUsername: (
    username: string,
    password: string,
    rememberMe?: boolean
  ) => Promise<{ ok: boolean; error?: string }>;
  logoutAppUser: () => Promise<void>;
  addAppUser: (input: {
    username: string;
    email?: string;
    fullName: string;
    role: UserRole;
    jobTitle?: string;
    password: string;
    isActive: boolean;
    permissions: UserPermissions;
  }) => Promise<{ ok: boolean; error?: string }>;
  updateAppUser: (
    userId: string,
    patch: {
      username?: string;
      email?: string;
      fullName?: string;
      role?: UserRole;
      jobTitle?: string;
      newPassword?: string;
      isActive?: boolean;
      permissions?: UserPermissions;
    }
  ) => Promise<{ ok: boolean; error?: string }>;
  deleteAppUser: (userId: string) => Promise<{ ok: boolean; error?: string }>;
  addRoleTemplate: (input: {
    name: string;
    description?: string;
    permissions: UserPermissions;
  }) => Promise<{ ok: boolean; error?: string; role?: RoleTemplate }>;
  updateRoleTemplate: (
    roleId: string,
    patch: {
      name?: string;
      description?: string;
      permissions?: UserPermissions;
      syncAssignedUsers?: boolean;
    }
  ) => Promise<{ ok: boolean; error?: string }>;
  deleteRoleTemplate: (roleId: string) => Promise<{ ok: boolean; error?: string }>;
  changeOwnPassword: (
    currentPassword: string,
    newPassword: string
  ) => Promise<{ ok: boolean; error?: string }>;

  // Auto-Backup & Sync Status
  autoBackupConfig: AutoBackupConfig;
  autoBackupServerPath: string;
  isAutoBackingUp: boolean;
  isSyncingToServer: boolean;
  updateAutoBackupConfig: (
    patch: Partial<AutoBackupConfig>
  ) => Promise<{ ok: boolean; config: AutoBackupConfig; resolvedFolderPath?: string; error?: string }>;
  triggerAutoBackup: (
    trigger: AutoBackupTrigger,
    note?: string
  ) => Promise<AutoBackupExecutionResult>;

  // Toast feedback
  toasts: ToastMessage[];
  pushToast: (title: string, type?: ToastMessage['type']) => void;
  dismissToast: (id: string) => void;
}

const RetailStoreContext = createContext<RetailStoreContextValue | null>(null);

export const RetailStoreProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [activeMenu, setActiveMenuRaw] = useState<MenuKey>('menu-utama');
  const [activeModule, setActiveModule] = useState<MainModuleId | null>(null);
  const [activeNavId, setActiveNavId] = useState<string | null>(null);
  const [isPendingNav, startNavTransition] = useTransition();
  const [pendingNavTarget, setPendingNavTarget] = useState<NavPendingTarget | null>(null);

  useEffect(() => {
    if (!isPendingNav) {
      setPendingNavTarget(null);
    }
  }, [isPendingNav]);

  const { user: authUser, dbConnected, loginLocal, logoutLocal, refreshSession } = useAuth();
  const pgWorkspaceHydratedRef = useRef(false);
  const pgHydratedForUserRef = useRef<string | null>(null);
  interface PgDatasetDeleteScope {
    dates?: string[];
    branchIds?: string[];
    oosOnly?: boolean;
  }
  interface PgSyncJob {
    stateRef: unknown;
    payload: unknown;
    mode: 'replace' | 'delta';
    deleteScope?: PgDatasetDeleteScope;
    explicitReplace?: boolean;
  }

  const lastPgSyncedValueRef = useRef<Record<string, unknown>>({});
  const pgSyncTimersRef = useRef<Record<string, number>>({});
  const pgSyncInFlightRef = useRef<Set<string>>(new Set());
  const pgSyncJobQueueRef = useRef<Record<string, PgSyncJob[]>>({});
  const transactionsMetaRef = useRef<{
    isPartial: boolean;
    loadedFromDateISO: string;
    minDateISO: string;
    maxDateISO: string;
    totalCount: number;
  }>({
    isPartial: false,
    loadedFromDateISO: '',
    minDateISO: '',
    maxDateISO: '',
    totalCount: 0,
  });
  const [isTransactionsPartial, setIsTransactionsPartial] = useState(false);
  const [loadedTxFromDateISO, setLoadedTxFromDateISO] = useState('');
  const loadedTxRangesRef = useRef<Set<string>>(new Set());
  const inFlightTxRangesRef = useRef<Set<string>>(new Set());
  const productDailyPricesPartialRef = useRef(false);
  const fullProductPricesPromiseRef = useRef<Promise<void> | null>(null);
  const [pendingPgSyncCount, setPendingPgSyncCount] = useState(0);
  const isSyncingToServer = pendingPgSyncCount > 0;

  const [autoBackupConfig, setAutoBackupConfig] = useState<AutoBackupConfig>(() =>
    loadLocalAutoBackupConfig()
  );
  const [autoBackupServerPath, setAutoBackupServerPath] = useState<string>('');
  const [isAutoBackingUp, setIsAutoBackingUp] = useState<boolean>(false);
  const autoBackupConfigRef = useRef<AutoBackupConfig>(autoBackupConfig);
  autoBackupConfigRef.current = autoBackupConfig;
  const autoBackupRunningRef = useRef<boolean>(false);
  const postUploadBackupTimerRef = useRef<number | null>(null);
  const pendingUploadBackupNotesRef = useRef<string[]>([]);

  const [branches, setBranches] = useState<Branch[]>(() =>
    normalizeBranchCategories(readStorage(STORAGE_KEYS.branches, () => INITIAL_BRANCHES))
  );
  const [defaultSnapshotMeta, setDefaultSnapshotMeta] = useState<AppDefaultSnapshotMeta | null>(
    () => readStorage<AppDefaultSnapshotMeta | null>(STORAGE_KEYS.defaultSnapshotMeta, () => null)
  );
  const [defaultBranchesSavedAtISO, setDefaultBranchesSavedAtISO] = useState<string | null>(() => {
    const saved = readStorage<StoredDefaultBranchesTemplate | null>(
      STORAGE_KEYS.defaultBranchesTemplate,
      () => null
    );
    return saved?.savedAtISO ?? null;
  });
  // Large datasets stored in IndexedDB (hydrated asynchronously without blocking initial render)
  const [products, setProducts] = useState<Product[]>([]);
  const [targets, setTargets] = useState<SalesTarget[]>(() =>
    readStorage(STORAGE_KEYS.targets, () => INITIAL_TARGETS)
  );
  const [itemTargets, setItemTargets] = useState<ItemTarget[]>([]);
  const [transactions, setTransactions] = useState<Transaction[]>([]);
  const [dailyStockSnapshots, setDailyStockSnapshots] = useState<DailyStockSnapshot[]>([]);
  const [dailyPerfRecords, setDailyPerfRecords] = useState<DailySalesPerfRecord[]>([]);
  const [isDataHydrated, setIsDataHydrated] = useState(false);
  const [refreshVersion, setRefreshVersion] = useState(0);
  const [isRefreshingWorkspace, setIsRefreshingWorkspace] = useState(false);
  const [lastRefreshedAtISO, setLastRefreshedAtISO] = useState<string>(() => new Date().toISOString());
  const refreshInFlightRef = useRef(false);

  const latestTransactionsRef = useRef<Transaction[]>(transactions);
  latestTransactionsRef.current = transactions;
  const latestDailyPerfRef = useRef<DailySalesPerfRecord[]>(dailyPerfRecords);
  latestDailyPerfRef.current = dailyPerfRecords;
  const latestProductsRef = useRef<Product[]>(products);
  latestProductsRef.current = products;
  const latestBranchesRef = useRef<Branch[]>(branches);
  latestBranchesRef.current = branches;

  type IdbDatasetKey =
    | 'products'
    | 'itemTargets'
    | 'transactions'
    | 'dailyStockSnapshots'
    | 'dailyPerfRecords';
  const PENDING_SERVER_SYNC_STORAGE_KEY = 'mdmkt_pending_server_sync_v1';
  const CROSS_TAB_SAVE_STORAGE_KEY = 'mdmkt_dataset_saved_v1';
  const PROTECTED_IDB_KEYS: readonly IdbDatasetKey[] = [
    'products',
    'itemTargets',
    'transactions',
    'dailyStockSnapshots',
    'dailyPerfRecords',
  ];
  const PROTECTED_IDB_KEY_SET = useMemo(() => new Set<string>(PROTECTED_IDB_KEYS), []);

  const readPendingServerSyncKeys = useCallback((): Set<IdbDatasetKey> => {
    try {
      const raw = localStorage.getItem(PENDING_SERVER_SYNC_STORAGE_KEY);
      if (!raw) return new Set();
      const parsed = JSON.parse(raw);
      if (!Array.isArray(parsed)) return new Set();
      const valid = new Set<IdbDatasetKey>();
      parsed.forEach((item) => {
        if (typeof item === 'string' && PROTECTED_IDB_KEY_SET.has(item)) {
          valid.add(item as IdbDatasetKey);
        }
      });
      return valid;
    } catch {
      return new Set();
    }
  }, [PROTECTED_IDB_KEY_SET]);

  const addPendingServerSyncKeys = useCallback(
    (...keys: string[]) => {
      try {
        const next = readPendingServerSyncKeys();
        let changed = false;
        keys.forEach((k) => {
          if (PROTECTED_IDB_KEY_SET.has(k) && !next.has(k as IdbDatasetKey)) {
            next.add(k as IdbDatasetKey);
            changed = true;
          }
        });
        if (changed) {
          localStorage.setItem(PENDING_SERVER_SYNC_STORAGE_KEY, JSON.stringify(Array.from(next)));
        }
      } catch {}
    },
    [PROTECTED_IDB_KEY_SET, readPendingServerSyncKeys]
  );

  const removePendingServerSyncKey = useCallback(
    (key: string) => {
      if (!PROTECTED_IDB_KEY_SET.has(key)) return;
      try {
        const next = readPendingServerSyncKeys();
        if (next.delete(key as IdbDatasetKey)) {
          if (next.size === 0) {
            localStorage.removeItem(PENDING_SERVER_SYNC_STORAGE_KEY);
          } else {
            localStorage.setItem(PENDING_SERVER_SYNC_STORAGE_KEY, JSON.stringify(Array.from(next)));
          }
        }
      } catch {}
    },
    [PROTECTED_IDB_KEY_SET, readPendingServerSyncKeys]
  );

  const notifyCrossTabDatasetSaved = useCallback(
    (key: string, pgOnly = false) => {
      if (!PROTECTED_IDB_KEY_SET.has(key)) return;
      try {
        localStorage.setItem(
          CROSS_TAB_SAVE_STORAGE_KEY,
          JSON.stringify({ key, ts: Date.now(), ...(pgOnly ? { pgOnly: true } : {}) })
        );
      } catch {}
    },
    [PROTECTED_IDB_KEY_SET]
  );

  const idbHydratedRef = useRef(false);
  const dirtyBeforeHydrateRef = useRef<Set<IdbDatasetKey>>(new Set());
  const lastIdbWrittenRef = useRef<Partial<Record<IdbDatasetKey, unknown>>>({});
  const markIdbDirty = useCallback(
    (...keys: IdbDatasetKey[]) => {
      keys.forEach((k) => dirtyBeforeHydrateRef.current.add(k));
      addPendingServerSyncKeys(...keys);
    },
    [addPendingServerSyncKeys]
  );
  const persistIdbNow = useCallback(
    <T,>(key: IdbDatasetKey, value: T) => {
      dirtyBeforeHydrateRef.current.add(key);
      lastIdbWrittenRef.current[key] = value;
      // Avoid blocking browser main thread / disk with massive IndexedDB writes when PostgreSQL already persists full data.
      // IMPORTANT: Delete any stale pre-upload IndexedDB entry so a reload/wake-up can never resurrect old data over PostgreSQL!
      if (
        (key === 'transactions' &&
          (transactionsMetaRef.current.isPartial || (Array.isArray(value) && value.length > 35_000))) ||
        (dbConnected &&
          Array.isArray(value) &&
          ((key === 'products' && value.length > 3_000) ||
            (key === 'dailyStockSnapshots' && value.length > 10_000)))
      ) {
        if (dbConnected) {
          void idbDelete(key);
        }
        return;
      }
      addPendingServerSyncKeys(key);
      void idbSet(key, value).then(() => {
        notifyCrossTabDatasetSaved(key);
      });
    },
    [dbConnected, addPendingServerSyncKeys, notifyCrossTabDatasetSaved]
  );
  const [histBaselines, setHistBaselines] = useState<HistoricalStoreBaseline[]>(() =>
    readStorage(STORAGE_KEYS.histBaselines, () => INITIAL_HIST_BASELINES)
  );
  const [hijriCalendar, setHijriCalendar] = useState<HijriCalendarEntry[]>(() =>
    readStorage<HijriCalendarEntry[]>(STORAGE_KEYS.hijriCalendar, () =>
      generateHijriCalendarRange(2023, 2028, 0)
    )
  );
  const [calendarComparisonMode, setCalendarComparisonMode] = useState<CalendarComparisonMode>(() =>
    readStorage<CalendarComparisonMode>(STORAGE_KEYS.calendarMode, () => 'masehi')
  );
  const [masterShortcut, setMasterShortcut] = useState<MasterShortcutTarget | null>(null);
  const [uploadLogs, setUploadLogs] = useState<UploadLogEntry[]>(() =>
    readStorage(STORAGE_KEYS.uploadLogs, () => [])
  );
  const latestUploadLogsRef = useRef<UploadLogEntry[]>(uploadLogs);
  latestUploadLogsRef.current = uploadLogs;
  const [settings, setSettings] = useState<AppSettings>(() => {
    const loaded = readStorage(STORAGE_KEYS.settings, () => INITIAL_SETTINGS);
    const trimmedBrand = (loaded.storeBrandName || '').trim();
    if (
      !trimmedBrand ||
      /^(retailp[iu]lse|sales\s*dashboard|lawang\s*agung)$/i.test(trimmedBrand)
    ) {
      return { ...loaded, storeBrandName: 'MD & MKT Dashboard' };
    }
    return loaded;
  });
  const sanitizePermissions = (p?: Partial<UserPermissions> | null): UserPermissions => {
    const safe = (p && typeof p === 'object' ? p : {}) as Partial<UserPermissions>;
    const rawMenus = (Array.isArray(safe.allowedMenus) ? safe.allowedMenus : []) as string[];
    const hadReportSales = rawMenus.includes('report-sales');
    let cleaned = rawMenus.filter((m) => m !== 'report-sales') as MenuKey[];
    if (hadReportSales && !cleaned.includes('sales-perform')) {
      cleaned.unshift('sales-perform');
    }
    const navIds = Array.isArray(safe.allowedNavIds)
      ? Array.from(new Set(safe.allowedNavIds))
      : undefined;
    const effectiveNavIds = Array.from(
      getEffectiveAllowedNavSet({
        allowedMenus: cleaned,
        allowedNavIds: navIds,
      })
    );
    if (navIds && navIds.length > 0) {
      const derived = deriveAllowedMenusFromNavIds(effectiveNavIds);
      cleaned = Array.from(new Set(derived));
    } else {
      const derived = deriveAllowedMenusFromNavIds(effectiveNavIds);
      cleaned = Array.from(new Set([...cleaned, ...derived]));
      if (cleaned.length === 0) {
        cleaned.push('sales-perform');
      }
    }
    const explicitViewOnly = safe.accessMode === 'view_only';
    const canImport = explicitViewOnly ? false : Boolean(safe.canImport);
    const canEditMaster = explicitViewOnly ? false : Boolean(safe.canEditMaster);
    const canClearData = explicitViewOnly ? false : Boolean(safe.canClearData);
    const canManageUsers = explicitViewOnly ? false : Boolean(safe.canManageUsers);
    const canProductViewPriceSim =
      typeof safe.canProductViewPriceSim === 'boolean'
        ? safe.canProductViewPriceSim
        : canManageUsers || canEditMaster;
    const canManageChatbotApi =
      typeof safe.canManageChatbotApi === 'boolean' ? safe.canManageChatbotApi : canManageUsers;
    const canUnlockKpiPeriod =
      typeof safe.canUnlockKpiPeriod === 'boolean' ? safe.canUnlockKpiPeriod : canManageUsers;
    const cleanMenuActions =
      safe.menuActions && typeof safe.menuActions === 'object'
        ? Object.fromEntries(
            Object.entries(safe.menuActions).map(([k, v]) => {
              const view = Boolean(v?.view || v?.edit || v?.delete);
              return [
                k,
                {
                  view,
                  edit: view && Boolean(v?.edit),
                  delete: view && Boolean(v?.delete),
                },
              ];
            })
          )
        : undefined;
    const accessMode = resolveUserAccessMode({
      accessMode: safe.accessMode,
      menuActions: cleanMenuActions,
      canImport,
      canEditMaster,
      canClearData,
      canManageUsers,
    });
    return {
      allowedMenus: Array.from(new Set(cleaned)),
      ...(navIds !== undefined ? { allowedNavIds: effectiveNavIds } : {}),
      ...(cleanMenuActions !== undefined ? { menuActions: cleanMenuActions } : {}),
      allowedBranchIds: Array.isArray(safe.allowedBranchIds) ? safe.allowedBranchIds : [],
      accessMode,
      canExport: Boolean(safe.canExport),
      canImport,
      canEditMaster,
      canClearData,
      canManageUsers,
      canProductViewPriceSim,
      canManageChatbotApi,
      canUnlockKpiPeriod,
      ...(safe.budgetReportScope ? { budgetReportScope: safe.budgetReportScope } : {}),
    };
  };

  const sanitizeUserMenus = (users: AppUserAccount[]): AppUserAccount[] =>
    users.map((u) => ({
      ...u,
      permissions: sanitizePermissions(u.permissions),
    }));

  const [roleTemplates, setRoleTemplates] = useState<RoleTemplate[]>(() => {
    const loaded = readStorage<RoleTemplate[]>(
      STORAGE_KEYS.roleTemplates,
      () => INITIAL_ROLE_TEMPLATES
    );
    if (!Array.isArray(loaded) || loaded.length === 0) {
      return INITIAL_ROLE_TEMPLATES;
    }
    return loaded.map((rt) => ({
      ...rt,
      permissions: sanitizePermissions({
        ...rt.permissions,
        allowedNavIds: Array.isArray(rt.permissions?.allowedNavIds)
          ? rt.permissions.allowedNavIds
          : deriveAllowedNavIdsFromMenus(rt.permissions?.allowedMenus ?? []),
      }),
    }));
  });

  const [appUsers, setAppUsers] = useState<AppUserAccount[]>(() => {
    let working = readStorage(STORAGE_KEYS.appUsers, () => INITIAL_APP_USERS);
    try {
      if (!localStorage.getItem(STORAGE_KEYS.migMonitoringUpload)) {
        localStorage.setItem(STORAGE_KEYS.migMonitoringUpload, '1');
        working = working.map((u) => {
          const shouldGrant =
            u.role === 'super_admin' ||
            u.role === 'area_manager' ||
            u.role === 'store_supervisor' ||
            u.permissions.allowedMenus.includes('master');
          if (shouldGrant && !u.permissions.allowedMenus.includes('monitoring-upload')) {
            return {
              ...u,
              permissions: {
                ...u.permissions,
                allowedMenus: [...u.permissions.allowedMenus, 'monitoring-upload'],
              },
            };
          }
          return u;
        });
      }
      if (!localStorage.getItem(STORAGE_KEYS.migMasterKalender)) {
        localStorage.setItem(STORAGE_KEYS.migMasterKalender, '1');
        working = working.map((u) => {
          const shouldGrant =
            u.role === 'super_admin' ||
            u.role === 'area_manager' ||
            u.role === 'store_supervisor' ||
            u.permissions.allowedMenus.includes('master');
          if (shouldGrant && !u.permissions.allowedMenus.includes('master-kalender')) {
            return {
              ...u,
              permissions: {
                ...u.permissions,
                allowedMenus: [...u.permissions.allowedMenus, 'master-kalender'],
              },
            };
          }
          return u;
        });
      }
      if (!localStorage.getItem(STORAGE_KEYS.migReportMember)) {
        localStorage.setItem(STORAGE_KEYS.migReportMember, '1');
        working = working.map((u) => {
          if (!u.permissions.allowedMenus.includes('report-member')) {
            return {
              ...u,
              permissions: {
                ...u.permissions,
                allowedMenus: [...u.permissions.allowedMenus, 'report-member'],
              },
            };
          }
          return u;
        });
      }
      if (!localStorage.getItem(STORAGE_KEYS.migPromoMerch)) {
        localStorage.setItem(STORAGE_KEYS.migPromoMerch, '1');
        working = working.map((u) => {
          const toAdd: MenuKey[] =
            u.role === 'super_admin' || u.role === 'area_manager'
              ? ['simulasi-promo', 'simulasi-harga', 'simulasi-target']
              : u.role === 'store_supervisor'
                ? ['simulasi-promo']
                : [];
          if (toAdd.length === 0) return u;
          const next = Array.from(new Set([...u.permissions.allowedMenus, ...toAdd]));
          return {
            ...u,
            permissions: {
              ...u.permissions,
              allowedMenus: next,
            },
          };
        });
      }
    } catch {}
    return sanitizeUserMenus(working);
  });
  const currentUser = useMemo<AppUserAccount | null>(() => {
    if (!authUser) return null;
    const matched = appUsers.find((u) => u.id === authUser.id && u.isActive);
    if (matched) return matched;
    return authUser.isActive
      ? {
          ...authUser,
          permissions: sanitizePermissions(authUser.permissions),
        }
      : null;
  }, [appUsers, authUser]);

  const scopedCurrentUser = useMemo<AppUserAccount | null>(() => {
    if (!currentUser) return null;
    if (!activeNavId || !currentUser.permissions.menuActions?.[activeNavId]) {
      return currentUser;
    }
    return {
      ...currentUser,
      permissions: withActiveMenuPermissions(currentUser.permissions, activeNavId),
    };
  }, [currentUser, activeNavId]);

  const pushToastRef = useRef<(title: string, type?: ToastMessage['type']) => void>(() => {});

  const buildSafePayloadChunks = useCallback(
    (items: unknown[], targetBytes = 2_400_000, maxBytes = 4_500_000): unknown[][] => {
      if (items.length === 0) return [];
      const sampleCount = Math.min(items.length, 40);
      const sampleBytes = JSON.stringify(items.slice(0, sampleCount)).length;
      const estimatedPerItem = Math.max(64, Math.ceil(sampleBytes / sampleCount));
      const initialBatchSize = Math.max(
        50,
        Math.min(5000, Math.floor(targetBytes / estimatedPerItem))
      );

      const chunks: unknown[][] = [];
      let offset = 0;
      while (offset < items.length) {
        const size = Math.min(initialBatchSize, items.length - offset);
        const slice = items.slice(offset, offset + size);
        // Only double-check size when items might have variable heavy JSON fields (transactions/products)
        if (estimatedPerItem > 400 && size > 1) {
          let adjustedSize = size;
          let adjustedSlice = slice;
          while (adjustedSize > 1 && JSON.stringify(adjustedSlice).length > maxBytes) {
            adjustedSize = Math.max(1, Math.floor(adjustedSize / 2));
            adjustedSlice = items.slice(offset, offset + adjustedSize);
          }
          chunks.push(adjustedSlice);
          offset += adjustedSize;
        } else {
          chunks.push(slice);
          offset += size;
        }
      }
      return chunks;
    },
    []
  );

  const flushPgDatasetJob = useCallback(
    async (key: string, initialJob: PgSyncJob) => {
      // Hard client-side guard: never allow a partial transactions slice to replace the full PostgreSQL table
      if (
        key === 'transactions' &&
        initialJob.mode === 'replace' &&
        !initialJob.explicitReplace &&
        transactionsMetaRef.current.isPartial
      ) {
        return;
      }
      if (pgSyncInFlightRef.current.has(key)) {
        const existingQueue = pgSyncJobQueueRef.current[key] ?? [];
        if (initialJob.mode === 'replace') {
          // A full replace supersedes any older queued delta/replace jobs
          pgSyncJobQueueRef.current[key] = [initialJob];
        } else {
          existingQueue.push(initialJob);
          pgSyncJobQueueRef.current[key] = existingQueue;
        }
        return;
      }

      pgSyncInFlightRef.current.add(key);
      setPendingPgSyncCount(pgSyncInFlightRef.current.size);

      const putWithRetry = async (endpoint: string, payloadBody: string) => {
        // Background PostgreSQL persistence runs silently so full-screen radar modal never locks the UI
        let res = await apiFetch(endpoint, {
          method: 'PUT',
          body: payloadBody,
          silent: true,
        });
        const retryDelaysMs = [800, 2000, 4500];
        for (const delayMs of retryDelaysMs) {
          if (res.ok || (res.status >= 400 && res.status < 500)) break;
          await new Promise((r) => window.setTimeout(r, delayMs));
          res = await apiFetch(endpoint, {
            method: 'PUT',
            body: payloadBody,
            silent: true,
          });
        }
        return res;
      };

      const uploadArrayChunked = async (
        datasetKey: string,
        arr: unknown[],
        mode: 'replace' | 'delta',
        deleteScope?: PgDatasetDeleteScope,
        explicitReplace?: boolean
      ) => {
        const chunks = buildSafePayloadChunks(arr);
        const chunkEndpoint = `/api/workspace/dataset/${encodeURIComponent(datasetKey)}/chunk`;
        const uploadId = `${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`;
        const totalChunks = chunks.length;

        let lastRes: Awaited<ReturnType<typeof apiFetch>> = {
          ok: true,
          status: 200,
          data: null,
        };
        for (let idx = 0; idx < totalChunks; idx++) {
          const body = JSON.stringify({
            uploadId,
            chunkIndex: idx,
            totalChunks,
            items: chunks[idx],
            mode,
            ...(idx === 0 && explicitReplace ? { explicitReplace: true } : {}),
            ...(idx === 0 && mode === 'delta' && deleteScope ? { deleteScope } : {}),
          });
          lastRes = await putWithRetry(chunkEndpoint, body);
          if (!lastRes.ok) {
            return lastRes;
          }
        }
        return lastRes;
      };

      let currentJob: PgSyncJob | undefined = initialJob;
      try {
        while (currentJob) {
          lastPgSyncedValueRef.current[key] = currentJob.stateRef;
          if (!(key === 'transactions' && transactionsMetaRef.current.isPartial)) {
            addPendingServerSyncKeys(key);
          }

          const endpoint = `/api/workspace/dataset/${encodeURIComponent(key)}`;
          const currentData = currentJob.payload;
          const mode = currentJob.mode;
          const deleteScope = currentJob.deleteScope;
          const explicitReplace = currentJob.explicitReplace;
          let res: Awaited<ReturnType<typeof apiFetch>>;

          if (Array.isArray(currentData) && currentData.length >= 2500) {
            // Large arrays are uploaded in safe chunks
            res = await uploadArrayChunked(key, currentData, mode, deleteScope, explicitReplace);
          } else {
            const payloadBody = JSON.stringify({
              data: currentData,
              mode,
              ...(explicitReplace ? { explicitReplace: true } : {}),
              ...(mode === 'delta' && deleteScope ? { deleteScope } : {}),
            });
            if (Array.isArray(currentData) && currentData.length > 1 && payloadBody.length > 3_500_000) {
              res = await uploadArrayChunked(key, currentData, mode, deleteScope, explicitReplace);
            } else {
              res = await putWithRetry(endpoint, payloadBody);
              // Safety fallback: if proxy still rejects with 413, retry chunked
              if (!res.ok && res.status === 413 && Array.isArray(currentData) && currentData.length > 1) {
                res = await uploadArrayChunked(key, currentData, mode, deleteScope, explicitReplace);
              }
            }
          }

          if (res.ok) {
            const remainingQueue = pgSyncJobQueueRef.current[key];
            if (!remainingQueue || remainingQueue.length === 0) {
              removePendingServerSyncKey(key);
            }
            const stateLen = Array.isArray(currentJob.stateRef) ? currentJob.stateRef.length : 0;
            const isPgOnlyLarge =
              (key === 'dailyStockSnapshots' && stateLen > 10_000) ||
              (key === 'products' && stateLen > 3_000) ||
              (key === 'transactions' && (transactionsMetaRef.current.isPartial || stateLen > 5_000));
            notifyCrossTabDatasetSaved(key, isPgOnlyLarge);
          } else {
            console.error(`[PostgreSQL Sync] Gagal menyimpan dataset "${key}":`, res.error);
            // Clear reference guard so wake-up or subsequent retry can re-attempt
            if (Object.is(lastPgSyncedValueRef.current[key], currentJob.stateRef)) {
              delete lastPgSyncedValueRef.current[key];
            }
            pushToastRef.current(
              `Gagal menyimpan data "${key}" ke database lokal (${res.error || 'cek koneksi server'}). Data tetap aman di browser & akan disinkronkan otomatis.`,
              'warning'
            );
          }

          const queue = pgSyncJobQueueRef.current[key];
          if (queue && queue.length > 0) {
            currentJob = queue.shift();
            if (queue.length === 0) {
              delete pgSyncJobQueueRef.current[key];
            }
          } else {
            currentJob = undefined;
          }
        }
      } finally {
        pgSyncInFlightRef.current.delete(key);
        setPendingPgSyncCount(pgSyncInFlightRef.current.size);
      }
    },
    [
      buildSafePayloadChunks,
      addPendingServerSyncKeys,
      removePendingServerSyncKey,
      notifyCrossTabDatasetSaved,
    ]
  );

  const flushPgDatasetKey = useCallback(
    async (key: string, initialData: unknown, explicitReplace = false) => {
      await flushPgDatasetJob(key, {
        stateRef: initialData,
        payload: initialData,
        mode: 'replace',
        explicitReplace,
      });
    },
    [flushPgDatasetJob]
  );

  const schedulePgDatasetSync = useCallback(
    (key: string, data: unknown, immediate = false, explicitReplace = false) => {
      if (!dbConnected || !authUser) return;
      if (isViewOnlyPermissions(authUser.permissions)) return;
      // Never allow a partial in-memory transactions slice or partial product daily-price slice to accidentally full-replace PostgreSQL
      if (key === 'transactions' && transactionsMetaRef.current.isPartial && !explicitReplace) {
        return;
      }
      if (key === 'products' && productDailyPricesPartialRef.current && !explicitReplace) {
        return;
      }
      const isDirtyUserMutation =
        immediate || dirtyBeforeHydrateRef.current.has(key as IdbDatasetKey);
      if (!pgWorkspaceHydratedRef.current && !isDirtyUserMutation) return;
      // Reference equality guard: skip ONLY if this exact reference already came from/was synced to server
      if (Object.is(lastPgSyncedValueRef.current[key], data)) {
        return;
      }
      const existingTimer = pgSyncTimersRef.current[key];
      if (existingTimer) {
        window.clearTimeout(existingTimer);
        delete pgSyncTimersRef.current[key];
      }
      if (immediate) {
        void flushPgDatasetKey(key, data, explicitReplace);
        return;
      }
      pgSyncTimersRef.current[key] = window.setTimeout(() => {
        delete pgSyncTimersRef.current[key];
        void flushPgDatasetKey(key, data, explicitReplace);
      }, 220);
    },
    [dbConnected, authUser, flushPgDatasetKey]
  );

  const schedulePgDatasetDelta = useCallback(
    (
      key: string,
      fullStateRef: unknown,
      deltaItems: unknown[],
      deleteScope?: PgDatasetDeleteScope
    ) => {
      // Always stamp reference guard immediately so React's useEffect([dataset]) will NOT echo a full-table replace
      lastPgSyncedValueRef.current[key] = fullStateRef;
      if (!dbConnected || !authUser) return;
      if (isViewOnlyPermissions(authUser.permissions)) return;
      if (deltaItems.length === 0 && !deleteScope?.dates?.length) return;
      const existingTimer = pgSyncTimersRef.current[key];
      if (existingTimer) {
        window.clearTimeout(existingTimer);
        delete pgSyncTimersRef.current[key];
      }
      void flushPgDatasetJob(key, {
        stateRef: fullStateRef,
        payload: deltaItems,
        mode: 'delta',
        deleteScope,
      });
    },
    [dbConnected, authUser, flushPgDatasetJob]
  );

  const waitForPgSyncIdle = useCallback(async (timeoutMs = 60_000): Promise<void> => {
    const start = Date.now();
    while (Date.now() - start < timeoutMs) {
      const hasTimers = Object.keys(pgSyncTimersRef.current).length > 0;
      const hasInFlight = pgSyncInFlightRef.current.size > 0;
      const hasQueued = Object.keys(pgSyncJobQueueRef.current).length > 0;
      if (!hasTimers && !hasInFlight && !hasQueued) {
        return;
      }
      await new Promise((r) => window.setTimeout(r, 350));
    }
  }, []);

  // Auto-flush any pending local IndexedDB uploads when laptop wakes from sleep or reconnects
  useEffect(() => {
    if (!dbConnected || !authUser) return;
    let wakeFlushTimer: number | null = null;

    const flushPendingFromIdb = async () => {
      const pendingKeys = readPendingServerSyncKeys();
      if (pendingKeys.size === 0) return;

      for (const key of pendingKeys) {
        if (pgSyncInFlightRef.current.has(key)) continue;
        // Never overwrite PostgreSQL's full transactions table with a partial local IndexedDB slice
        if (key === 'transactions' && transactionsMetaRef.current.isPartial) {
          removePendingServerSyncKey(key);
          continue;
        }
        try {
          const localVal = await idbGet<unknown[]>(key);
          if (Array.isArray(localVal) && localVal.length > 0) {
            void flushPgDatasetKey(key, localVal);
          } else {
            removePendingServerSyncKey(key);
          }
        } catch {
          // Keep key pending if IndexedDB is transiently busy
        }
      }
    };

    const scheduleWakeFlush = () => {
      if (wakeFlushTimer) window.clearTimeout(wakeFlushTimer);
      wakeFlushTimer = window.setTimeout(() => {
        wakeFlushTimer = null;
        void flushPendingFromIdb();
      }, 900);
    };

    const handleVisibilityChange = () => {
      if (document.visibilityState === 'visible') {
        scheduleWakeFlush();
      }
    };
    const handleOnline = () => {
      scheduleWakeFlush();
    };

    document.addEventListener('visibilitychange', handleVisibilityChange);
    window.addEventListener('online', handleOnline);
    return () => {
      if (wakeFlushTimer) window.clearTimeout(wakeFlushTimer);
      document.removeEventListener('visibilitychange', handleVisibilityChange);
      window.removeEventListener('online', handleOnline);
    };
  }, [dbConnected, authUser, readPendingServerSyncKeys, removePendingServerSyncKey, flushPgDatasetKey]);

  // Cross-tab sync: keep background/sleeping tabs updated when another tab saves a dataset
  useEffect(() => {
    const handleStorage = (e: StorageEvent) => {
      if (e.key !== CROSS_TAB_SAVE_STORAGE_KEY || !e.newValue) return;
      let savedKey: string | null = null;
      let isPgOnly = false;
      try {
        const parsed = JSON.parse(e.newValue) as { key?: unknown; pgOnly?: unknown };
        if (typeof parsed?.key === 'string' && PROTECTED_IDB_KEY_SET.has(parsed.key)) {
          savedKey = parsed.key;
          isPgOnly = Boolean(parsed?.pgOnly);
        }
      } catch {
        return;
      }
      if (!savedKey) return;
      const key = savedKey as IdbDatasetKey;

      // Cancel any stale queued push in this tab so we never overwrite the fresher tab
      const existingTimer = pgSyncTimersRef.current[key];
      if (existingTimer) {
        window.clearTimeout(existingTimer);
        delete pgSyncTimersRef.current[key];
      }

      // Large datasets persisted directly to PostgreSQL do not mirror into IndexedDB — never clobber state with stale IDB
      if (isPgOnly) return;

      void idbGet<unknown[]>(key).then((freshVal) => {
        if (!Array.isArray(freshVal)) return;
        lastIdbWrittenRef.current[key] = freshVal;
        lastPgSyncedValueRef.current[key] = freshVal;
        switch (key) {
          case 'products':
            setProducts(freshVal as Product[]);
            break;
          case 'itemTargets':
            setItemTargets(freshVal as ItemTarget[]);
            break;
          case 'transactions':
            setTransactions(freshVal as Transaction[]);
            break;
          case 'dailyStockSnapshots':
            setDailyStockSnapshots(freshVal as DailyStockSnapshot[]);
            break;
          case 'dailyPerfRecords':
            setDailyPerfRecords(freshVal as DailySalesPerfRecord[]);
            break;
        }
      });
    };

    window.addEventListener('storage', handleStorage);
    return () => window.removeEventListener('storage', handleStorage);
  }, [PROTECTED_IDB_KEY_SET]);

  // Warn user if closing/refreshing tab while a PostgreSQL dataset save is still in flight
  useEffect(() => {
    const handleBeforeUnload = (e: BeforeUnloadEvent) => {
      const hasTimers = Object.keys(pgSyncTimersRef.current).length > 0;
      if (pgSyncInFlightRef.current.size > 0 || hasTimers) {
        e.preventDefault();
        e.returnValue = '';
      }
    };
    window.addEventListener('beforeunload', handleBeforeUnload);
    return () => window.removeEventListener('beforeunload', handleBeforeUnload);
  }, []);

  useEffect(() => {
    return () => {
      Object.values(pgSyncTimersRef.current).forEach((t) => window.clearTimeout(t));
      pgSyncTimersRef.current = {};
      if (postUploadBackupTimerRef.current) {
        window.clearTimeout(postUploadBackupTimerRef.current);
        postUploadBackupTimerRef.current = null;
      }
    };
  }, []);

  // Enforce menu access whenever currentUser or activeMenu changes (menu-utama is always open to authenticated users)
  useEffect(() => {
    if (!currentUser || activeMenu === 'menu-utama') return;
    const allowed = currentUser.permissions.allowedMenus;
    const allowedSet = new Set(allowed);
    const allowedNavSet = getEffectiveAllowedNavSet(currentUser.permissions);
    const activeNode =
      activeModule && activeNavId ? findNavNodeById(activeModule, activeNavId) : null;
    const allowedByActiveNode = Boolean(
      activeNode && isNavNodeAllowed(activeNode, allowedSet, allowedNavSet)
    );
    if (allowed.length > 0 && !allowed.includes(activeMenu) && !allowedByActiveNode) {
      setActiveModule(null);
      setActiveNavId(null);
      setActiveMenuRaw('menu-utama');
    }
  }, [currentUser, activeMenu, activeModule, activeNavId]);

  // Hydrate Users, Roles, Auto-Backup Config & Workspace from local Node/PostgreSQL API upon login
  useEffect(() => {
    if (!authUser) {
      pgWorkspaceHydratedRef.current = false;
      pgHydratedForUserRef.current = null;
      lastPgSyncedValueRef.current = {};
      return;
    }

    const hydrationKey = `${authUser.id}:${dbConnected ? 'pg' : 'fb'}`;
    if (pgHydratedForUserRef.current === hydrationKey) return;
    pgHydratedForUserRef.current = hydrationKey;

    let cancelled = false;

    const recordSyncedValues = (map: Record<string, unknown>) => {
      Object.entries(map).forEach(([k, v]) => {
        lastPgSyncedValueRef.current[k] = v;
      });
    };

    (async () => {
      try {
        // Load users, role templates & auto-backup config from backend.
        // Only overwrite localStorage state when PostgreSQL is actually connected (dbConnected !== false),
        // so local fallback edits are never wiped by static server fallback defaults.
        const [usersRes, rolesRes, autoBackupRes] = await Promise.all([
          apiFetch<{ users?: AppUserAccount[]; dbConnected?: boolean }>('/api/users', {
            silent: true,
          }),
          apiFetch<{ roles?: RoleTemplate[]; dbConnected?: boolean }>('/api/roles', {
            silent: true,
          }),
          fetchServerAutoBackupConfig(),
        ]);
        if (cancelled) return;

        if (autoBackupRes) {
          setAutoBackupConfig(autoBackupRes.config);
          if (autoBackupRes.resolvedFolderPath) {
            setAutoBackupServerPath(autoBackupRes.resolvedFolderPath);
          }
        }

        if (
          usersRes.ok &&
          usersRes.data?.dbConnected !== false &&
          Array.isArray(usersRes.data?.users) &&
          usersRes.data.users.length > 0
        ) {
          setAppUsers(sanitizeUserMenus(usersRes.data.users));
        }
        if (
          rolesRes.ok &&
          rolesRes.data?.dbConnected !== false &&
          Array.isArray(rolesRes.data?.roles) &&
          rolesRes.data.roles.length > 0
        ) {
          setRoleTemplates(
            rolesRes.data.roles.map((rt) => ({
              ...rt,
              permissions: sanitizePermissions({
                ...rt.permissions,
                allowedNavIds: Array.isArray(rt.permissions?.allowedNavIds)
                  ? rt.permissions.allowedNavIds
                  : deriveAllowedNavIdsFromMenus(rt.permissions?.allowedMenus ?? []),
              }),
            }))
          );
        }

        if (!dbConnected) {
          pgWorkspaceHydratedRef.current = false;
          await hydrateMasterSubmenuDatasetsFromIdb();
          return;
        }

        interface WorkspaceApiPayload {
          seeded: boolean;
          transactionsMeta?: {
            totalCount: number;
            loadedCount: number;
            minDateISO: string;
            maxDateISO: string;
            loadedFromDateISO: string;
            isPartial: boolean;
          };
          productsMeta?: {
            totalCount: number;
            dailyPricesPartial: boolean;
            dailyPricesFromDateISO: string;
          };
          settings: AppSettings | null;
          calendarComparisonMode: CalendarComparisonMode;
          branches: Branch[];
          products: Product[];
          targets: SalesTarget[];
          itemTargets: ItemTarget[];
          transactions: Transaction[];
          dailyStockSnapshots: DailyStockSnapshot[];
          dailyPerfRecords: DailySalesPerfRecord[];
          histBaselines: HistoricalStoreBaseline[];
          hijriCalendar: HijriCalendarEntry[];
          uploadLogs: UploadLogEntry[];
        }

        let wsRes = await apiFetch<WorkspaceApiPayload>('/api/workspace');
        if (!wsRes.ok && (wsRes.status === 0 || wsRes.status >= 500)) {
          await new Promise((r) => window.setTimeout(r, 800));
          if (cancelled) return;
          wsRes = await apiFetch<WorkspaceApiPayload>('/api/workspace');
        }
        if (cancelled) return;

        if (wsRes.ok && wsRes.data) {
          const ws = wsRes.data;
          if (!ws.seeded) {
            // Preserve existing IndexedDB local uploads if user previously worked offline before enabling PG
            const [idbProducts, idbItemTargets, idbTx, idbSnaps, idbPerf] = await Promise.all([
              idbGet<Product[]>('products'),
              idbGet<ItemTarget[]>('itemTargets'),
              idbGet<Transaction[]>('transactions'),
              idbGet<DailyStockSnapshot[]>('dailyStockSnapshots'),
              idbGet<DailySalesPerfRecord[]>('dailyPerfRecords'),
            ]);
            if (cancelled) return;

            const hasExistingIdbData =
              (Array.isArray(idbProducts) && idbProducts.length > 0) ||
              (Array.isArray(idbSnaps) && idbSnaps.length > 0) ||
              (Array.isArray(idbTx) && idbTx.length > 0);

            const bootProducts = hasExistingIdbData && Array.isArray(idbProducts) ? idbProducts : INITIAL_PRODUCTS;
            const bootItemTargets =
              hasExistingIdbData && Array.isArray(idbItemTargets) ? idbItemTargets : INITIAL_ITEM_TARGETS;
            const bootTx =
              hasExistingIdbData && Array.isArray(idbTx) ? idbTx : generateInitialTransactions();
            const bootSnaps =
              hasExistingIdbData && Array.isArray(idbSnaps)
                ? idbSnaps
                : generateInitialDailyStockSnapshots();
            const bootBranches = hasExistingIdbData ? branches : INITIAL_BRANCHES;
            const bootTargets = hasExistingIdbData ? targets : INITIAL_TARGETS;
            const bootPerf = syncTxAggregatedDailyPerf(
              bootTx,
              hasExistingIdbData && Array.isArray(idbPerf) ? idbPerf : [],
              bootProducts,
              bootBranches,
              { preserveExistingGpBeforeISO: getClosedMonthGpCutoffISO() }
            );
            const bootCalendar = generateHijriCalendarRange(2023, 2028, 0);
            const bootSettings = INITIAL_SETTINGS;
            const bootMode: CalendarComparisonMode = 'masehi';
            const bootHist = INITIAL_HIST_BASELINES;
            const bootLogs: UploadLogEntry[] = hasExistingIdbData ? uploadLogs : [];

            const deferredBootDatasets: Array<{ key: IdbDatasetKey; data: unknown[] }> = [];
            const includeOrDefer = <T,>(key: IdbDatasetKey, arr: T[]): T[] | undefined => {
              if (arr.length >= 1500) {
                deferredBootDatasets.push({ key, data: arr });
                return undefined;
              }
              return arr;
            };

            const bootRes = await apiFetch('/api/workspace/bootstrap', {
              method: 'POST',
              body: JSON.stringify({
                settings: bootSettings,
                calendarComparisonMode: bootMode,
                branches: bootBranches,
                products: includeOrDefer('products', bootProducts),
                targets: bootTargets,
                itemTargets: includeOrDefer('itemTargets', bootItemTargets),
                transactions: includeOrDefer('transactions', bootTx),
                dailyStockSnapshots: includeOrDefer('dailyStockSnapshots', bootSnaps),
                dailyPerfRecords: includeOrDefer('dailyPerfRecords', bootPerf),
                histBaselines: bootHist,
                hijriCalendar: bootCalendar,
                uploadLogs: bootLogs,
              }),
            });

            if (cancelled) return;
            const deferredKeySet = new Set(deferredBootDatasets.map((d) => d.key));
            recordSyncedValues({
              settings: bootSettings,
              calendarComparisonMode: bootMode,
              branches: bootBranches,
              ...(!deferredKeySet.has('products') ? { products: bootProducts } : {}),
              targets: bootTargets,
              ...(!deferredKeySet.has('itemTargets') ? { itemTargets: bootItemTargets } : {}),
              ...(!deferredKeySet.has('transactions') ? { transactions: bootTx } : {}),
              ...(!deferredKeySet.has('dailyStockSnapshots') ? { dailyStockSnapshots: bootSnaps } : {}),
              ...(!deferredKeySet.has('dailyPerfRecords') ? { dailyPerfRecords: bootPerf } : {}),
              histBaselines: bootHist,
              hijriCalendar: bootCalendar,
              uploadLogs: bootLogs,
            });
            persistIdbNow('products', bootProducts);
            persistIdbNow('itemTargets', bootItemTargets);
            persistIdbNow('transactions', bootTx);
            persistIdbNow('dailyStockSnapshots', bootSnaps);
            persistIdbNow('dailyPerfRecords', bootPerf);
            if (bootRes.ok) {
              PROTECTED_IDB_KEYS.forEach((k) => {
                if (!deferredKeySet.has(k)) {
                  removePendingServerSyncKey(k);
                }
              });
            }

            // Mark hydrated BEFORE committing state so subsequent user uploads are NEVER swallowed
            idbHydratedRef.current = true;
            pgWorkspaceHydratedRef.current = true;

            setSettings(bootSettings);
            setCalendarComparisonMode(bootMode);
            setBranches(bootBranches);
            setProducts(bootProducts);
            setTargets(bootTargets);
            setItemTargets(bootItemTargets);
            setTransactions(bootTx);
            setDailyStockSnapshots(bootSnaps);
            setDailyPerfRecords(bootPerf);
            setHistBaselines(bootHist);
            setHijriCalendar(bootCalendar);
            setUploadLogs(bootLogs);

            // Upload any large deferred bootstrap datasets in safe chunks
            for (const item of deferredBootDatasets) {
              void flushPgDatasetKey(item.key, item.data);
            }
          } else {
            // Sleep-proof hydration: never overwrite datasets mutated in this session,
            // never overwrite local IndexedDB data that still has pending server sync,
            // and never let an empty server slice [] wipe populated IndexedDB datasets.
            const pendingKeys = readPendingServerSyncKeys();
            const shouldPushUp = new Set<IdbDatasetKey>();

            const txMeta = ws.transactionsMeta;
            const isPartialTx = Boolean(txMeta?.isPartial);
            transactionsMetaRef.current = {
              isPartial: isPartialTx,
              loadedFromDateISO: txMeta?.loadedFromDateISO || '',
              minDateISO: txMeta?.minDateISO || '',
              maxDateISO: txMeta?.maxDateISO || '',
              totalCount: txMeta?.totalCount ?? (Array.isArray(ws.transactions) ? ws.transactions.length : 0),
            };
            setIsTransactionsPartial(isPartialTx);
            setLoadedTxFromDateISO(txMeta?.loadedFromDateISO || '');
            loadedTxRangesRef.current.clear();
            inFlightTxRangesRef.current.clear();
            productDailyPricesPartialRef.current = Boolean(ws.productsMeta?.dailyPricesPartial);
            fullProductPricesPromiseRef.current = null;

            const serverProducts = Array.isArray(ws.products) ? ws.products : null;
            const serverItemTargets = Array.isArray(ws.itemTargets) ? ws.itemTargets : null;
            const serverTransactions = Array.isArray(ws.transactions) ? ws.transactions : null;
            const serverSnaps = Array.isArray(ws.dailyStockSnapshots)
              ? ws.dailyStockSnapshots
              : null;
            const serverPerf = Array.isArray(ws.dailyPerfRecords) ? ws.dailyPerfRecords : null;

            // Protect large PostgreSQL-backed datasets (which skip IndexedDB writes above threshold)
            // from being overwritten by stale pre-upload IndexedDB entries on reload
            if (isPartialTx && serverTransactions && serverTransactions.length > 0 && pendingKeys.has('transactions')) {
              pendingKeys.delete('transactions');
              removePendingServerSyncKey('transactions');
            }
            if (serverProducts && serverProducts.length > 3_000 && pendingKeys.has('products')) {
              pendingKeys.delete('products');
              removePendingServerSyncKey('products');
            }
            if (serverSnaps && serverSnaps.length > 10_000 && pendingKeys.has('dailyStockSnapshots')) {
              pendingKeys.delete('dailyStockSnapshots');
              removePendingServerSyncKey('dailyStockSnapshots');
            }

            const needsIdb = (k: IdbDatasetKey, arr: unknown[] | null) =>
              !dirtyBeforeHydrateRef.current.has(k) &&
              (pendingKeys.has(k) || !arr || arr.length === 0);

            const [idbProducts, idbItemTargets, idbTx, idbSnaps, idbPerf] = await Promise.all([
              needsIdb('products', serverProducts) ? idbGet<Product[]>('products') : undefined,
              needsIdb('itemTargets', serverItemTargets)
                ? idbGet<ItemTarget[]>('itemTargets')
                : undefined,
              needsIdb('transactions', serverTransactions)
                ? idbGet<Transaction[]>('transactions')
                : undefined,
              needsIdb('dailyStockSnapshots', serverSnaps)
                ? idbGet<DailyStockSnapshot[]>('dailyStockSnapshots')
                : undefined,
              needsIdb('dailyPerfRecords', serverPerf)
                ? idbGet<DailySalesPerfRecord[]>('dailyPerfRecords')
                : undefined,
            ]);
            if (cancelled) return;

            const resolveProtectedDataset = <T,>(
              key: IdbDatasetKey,
              serverArr: T[] | null,
              localArr: T[] | undefined
            ): T[] | null => {
              if (dirtyBeforeHydrateRef.current.has(key)) return null;
              const hasLocal = Array.isArray(localArr) && localArr.length > 0;
              const hasServer = Array.isArray(serverArr) && serverArr.length > 0;

              if (pendingKeys.has(key) && hasLocal) {
                shouldPushUp.add(key);
                return localArr;
              }
              if (!hasServer && hasLocal) {
                shouldPushUp.add(key);
                return localArr;
              }
              if (pendingKeys.has(key) && !hasLocal) {
                removePendingServerSyncKey(key);
              }
              return serverArr;
            };

            const nextSettings: AppSettings | null =
              ws.settings && typeof ws.settings === 'object'
                ? (() => {
                    const nextBrand = (ws.settings.storeBrandName || '').trim();
                    return {
                      ...settings,
                      ...ws.settings,
                      storeBrandName:
                        !nextBrand ||
                        /^(retailp[iu]lse|sales\s*dashboard|lawang\s*agung)$/i.test(nextBrand)
                          ? 'MD & MKT Dashboard'
                          : nextBrand,
                    };
                  })()
                : null;
            const nextBranches =
              Array.isArray(ws.branches) && ws.branches.length > 0
                ? normalizeBranchCategories(ws.branches)
                : null;
            const nextProducts = resolveProtectedDataset('products', serverProducts, idbProducts);
            const nextTargets =
              Array.isArray(ws.targets) && ws.targets.length > 0 ? ws.targets : null;
            const nextItemTargets = resolveProtectedDataset(
              'itemTargets',
              serverItemTargets,
              idbItemTargets
            );
            const rawNextTransactions = resolveProtectedDataset(
              'transactions',
              serverTransactions,
              idbTx
            );
            const nextTransactions = rawNextTransactions
              ? deduplicateTransactions(rawNextTransactions)
              : null;
            const nextSnaps = resolveProtectedDataset(
              'dailyStockSnapshots',
              serverSnaps,
              idbSnaps
            );
            const resolvedRawPerf = resolveProtectedDataset(
              'dailyPerfRecords',
              serverPerf,
              idbPerf
            );
            const nextPerf = resolvedRawPerf
              ? (() => {
                  const cleanPerf = deduplicateDailyPerfRecords(resolvedRawPerf);
                  return syncTxAggregatedDailyPerf(
                    nextTransactions ?? [],
                    cleanPerf,
                    nextProducts ?? [],
                    nextBranches ?? branches,
                    {
                      ...(isPartialTx && txMeta?.loadedFromDateISO
                        ? { preserveTxAggregatedBeforeISO: txMeta.loadedFromDateISO }
                        : {}),
                      preserveExistingGpBeforeISO: getClosedMonthGpCutoffISO(),
                    }
                  );
                })()
              : null;
            if (shouldPushUp.has('transactions') && nextPerf && nextPerf.length > 0) {
              shouldPushUp.add('dailyPerfRecords');
            }
            const nextHist = Array.isArray(ws.histBaselines) ? ws.histBaselines : null;
            const nextHijri =
              Array.isArray(ws.hijriCalendar) && ws.hijriCalendar.length > 0
                ? ws.hijriCalendar
                : null;
            const nextLogs = Array.isArray(ws.uploadLogs) ? ws.uploadLogs : null;

            // Record exact hydrated object references so persistence effects won't echo them back to server,
            // while ANY subsequent upload (new reference) immediately syncs to server!
            recordSyncedValues({
              ...(nextSettings ? { settings: nextSettings } : {}),
              ...(ws.calendarComparisonMode
                ? { calendarComparisonMode: ws.calendarComparisonMode }
                : {}),
              ...(nextBranches ? { branches: nextBranches } : {}),
              ...(nextProducts && !shouldPushUp.has('products') ? { products: nextProducts } : {}),
              ...(nextTargets ? { targets: nextTargets } : {}),
              ...(nextItemTargets && !shouldPushUp.has('itemTargets')
                ? { itemTargets: nextItemTargets }
                : {}),
              ...(nextTransactions && !shouldPushUp.has('transactions')
                ? { transactions: nextTransactions }
                : {}),
              ...(nextSnaps && !shouldPushUp.has('dailyStockSnapshots')
                ? { dailyStockSnapshots: nextSnaps }
                : {}),
              ...(nextPerf && !shouldPushUp.has('dailyPerfRecords')
                ? { dailyPerfRecords: nextPerf }
                : {}),
              ...(nextHist ? { histBaselines: nextHist } : {}),
              ...(nextHijri ? { hijriCalendar: nextHijri } : {}),
              ...(nextLogs ? { uploadLogs: nextLogs } : {}),
            });

            // Mark hydrated references without blocking main thread / disk with redundant 50-100MB IndexedDB writes
            // (PostgreSQL is already authoritative & persistent on localhost; only small datasets mirror to IndexedDB)
            if (nextProducts) {
              lastIdbWrittenRef.current.products = nextProducts;
              if (!shouldPushUp.has('products')) {
                if (nextProducts.length <= 3_000) {
                  void idbSet('products', nextProducts);
                } else {
                  void idbDelete('products');
                }
              }
            }
            if (nextItemTargets) {
              lastIdbWrittenRef.current.itemTargets = nextItemTargets;
              if (!shouldPushUp.has('itemTargets') && nextItemTargets.length <= 5_000) {
                void idbSet('itemTargets', nextItemTargets);
              }
            }
            if (nextTransactions) {
              lastIdbWrittenRef.current.transactions = nextTransactions;
              if (!shouldPushUp.has('transactions') && !isPartialTx && nextTransactions.length <= 5_000) {
                void idbSet('transactions', nextTransactions);
              }
            }
            if (nextSnaps) {
              lastIdbWrittenRef.current.dailyStockSnapshots = nextSnaps;
              if (!shouldPushUp.has('dailyStockSnapshots')) {
                if (nextSnaps.length <= 10_000) {
                  void idbSet('dailyStockSnapshots', nextSnaps);
                } else {
                  void idbDelete('dailyStockSnapshots');
                }
              }
            }
            if (nextPerf) {
              lastIdbWrittenRef.current.dailyPerfRecords = nextPerf;
              if (nextPerf.length <= 5_000) {
                void idbSet('dailyPerfRecords', nextPerf);
              }
            }

            // Mark hydrated BEFORE committing state so no effect can ever get stuck suppressed
            idbHydratedRef.current = true;
            pgWorkspaceHydratedRef.current = true;

            if (nextSettings) setSettings(nextSettings);
            if (ws.calendarComparisonMode) setCalendarComparisonMode(ws.calendarComparisonMode);
            if (nextBranches) setBranches(nextBranches);
            if (nextProducts) setProducts(nextProducts);
            if (nextTargets) setTargets(nextTargets);
            if (nextItemTargets) setItemTargets(nextItemTargets);
            if (nextTransactions) setTransactions(nextTransactions);
            if (nextSnaps) setDailyStockSnapshots(nextSnaps);
            if (nextPerf) setDailyPerfRecords(nextPerf);
            if (nextHist) setHistBaselines(nextHist);
            if (nextHijri) setHijriCalendar(nextHijri);
            if (nextLogs) setUploadLogs(nextLogs);

            // Immediately push any surviving local IndexedDB datasets back up to the server
            if (shouldPushUp.has('products') && nextProducts) {
              void flushPgDatasetKey('products', nextProducts);
            }
            if (shouldPushUp.has('itemTargets') && nextItemTargets) {
              void flushPgDatasetKey('itemTargets', nextItemTargets);
            }
            if (shouldPushUp.has('transactions') && nextTransactions) {
              void flushPgDatasetKey('transactions', nextTransactions);
            }
            if (shouldPushUp.has('dailyStockSnapshots') && nextSnaps) {
              void flushPgDatasetKey('dailyStockSnapshots', nextSnaps);
            }
            if (shouldPushUp.has('dailyPerfRecords') && nextPerf) {
              void flushPgDatasetKey('dailyPerfRecords', nextPerf);
            }
          }

          const [, , , , , , , , defMetaRes, defBranchesRes] = await Promise.all([
            hydrateMasterSubmenuDatasetsFromApi(),
            hydratePromoPeriodIndexesFromApi(),
            hydrateMemberReportFromApi(),
            hydrateBackupMetaFromApi(),
            hydrateTagProductRulesFromApi(),
            hydrateMasterTargetFromApi('store'),
            hydrateMasterTargetFromApi('marketplace'),
            hydrateMarketplaceSalesDatasetFromApi().catch(() => undefined),
            apiFetch<{ data?: AppDefaultSnapshotMeta | null }>(
              '/api/reports/config/app_default_snapshot_meta',
              { silent: true }
            ),
            apiFetch<{ data?: StoredDefaultBranchesTemplate | null }>(
              '/api/reports/config/default_branches_template',
              { silent: true }
            ),
            hydrateBudgetFinanceFromApi().catch(() => undefined),
          ]);

          if (cancelled) return;
          if (defMetaRes.ok && defMetaRes.data?.data) {
            setDefaultSnapshotMeta(defMetaRes.data.data);
            try {
              localStorage.setItem(
                STORAGE_KEYS.defaultSnapshotMeta,
                JSON.stringify(defMetaRes.data.data)
              );
            } catch {}
          }
          if (defBranchesRes.ok && defBranchesRes.data?.data?.savedAtISO) {
            setDefaultBranchesSavedAtISO(defBranchesRes.data.data.savedAtISO);
            try {
              localStorage.setItem(
                STORAGE_KEYS.defaultBranchesTemplate,
                JSON.stringify(defBranchesRes.data.data)
              );
            } catch {}
          }
          setIsDataHydrated(true);

          if (typeof window !== 'undefined') {
            window.dispatchEvent(new CustomEvent('mdmkt:data-hydrated'));
            dispatchCrossModuleSync();
          }
        } else {
          // Transient failure fetching workspace (e.g. waking from sleep): keep local IndexedDB data intact
          console.warn(
            '[PostgreSQL Hydration] Server belum merespons saat memuat workspace; mempertahankan data lokal browser.'
          );
        }
      } catch (err) {
        console.warn('[PostgreSQL Hydration] Gagal memuat data dari server lokal:', err);
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [
    authUser,
    dbConnected,
    persistIdbNow,
    flushPgDatasetKey,
    readPendingServerSyncKeys,
    removePendingServerSyncKey,
  ]);

  const [filters, setFilters] = useState<GlobalFilterState>(() => {
    const mtdH1 = getDefaultMtdH1Range();
    return {
      selectedBranchId: 'all',
      dateRangePreset: 'custom',
      customStartDate: mtdH1.startISO,
      customEndDate: mtdH1.endISO,
      searchQuery: '',
    };
  });

  const [toasts, setToasts] = useState<ToastMessage[]>([]);

  const pushToast = useCallback((title: string, type: ToastMessage['type'] = 'success') => {
    const id = `toast-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
    setToasts((prev) => [...prev, { id, title, type }]);
    window.setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3400);
  }, []);
  pushToastRef.current = pushToast;

  const dismissToast = (id: string) => {
    setToasts((prev) => prev.filter((t) => t.id !== id));
  };

  // Hydrate large datasets from IndexedDB (auto-migrating any legacy localStorage payloads)
  useEffect(() => {
    let cancelled = false;

    (async () => {
      const [loadedProducts, loadedItemTargets, loadedTx, loadedSnapshots, loadedPerf] =
        await Promise.all([
          loadDatasetFromIDBOrMigrate<Product[]>(
            'products',
            STORAGE_KEYS.products,
            () => INITIAL_PRODUCTS
          ),
          loadDatasetFromIDBOrMigrate<ItemTarget[]>(
            'itemTargets',
            STORAGE_KEYS.itemTargets,
            () => INITIAL_ITEM_TARGETS
          ),
          loadDatasetFromIDBOrMigrate<Transaction[]>(
            'transactions',
            STORAGE_KEYS.transactions,
            () => generateInitialTransactions()
          ),
          loadDatasetFromIDBOrMigrate<DailyStockSnapshot[]>(
            'dailyStockSnapshots',
            STORAGE_KEYS.stockSnapshots,
            () => generateInitialDailyStockSnapshots()
          ),
          loadDatasetFromIDBOrMigrate<DailySalesPerfRecord[]>(
            'dailyPerfRecords',
            STORAGE_KEYS.dailyPerfRecords,
            () => []
          ),
          hydrateMasterSubmenuDatasetsFromIdb(),
        ]);

      if (cancelled || pgWorkspaceHydratedRef.current) return;

      const dedupedLoadedTx = deduplicateTransactions(Array.isArray(loadedTx) ? loadedTx : []);
      const cleanPerf = deduplicateDailyPerfRecords(Array.isArray(loadedPerf) ? loadedPerf : []);

      if (!dirtyBeforeHydrateRef.current.has('products')) {
        const nextProd = Array.isArray(loadedProducts) ? loadedProducts : [];
        lastIdbWrittenRef.current.products = nextProd;
        setProducts(nextProd);
      }
      if (!dirtyBeforeHydrateRef.current.has('itemTargets')) {
        const nextIt = Array.isArray(loadedItemTargets) ? loadedItemTargets : [];
        lastIdbWrittenRef.current.itemTargets = nextIt;
        setItemTargets(nextIt);
      }
      if (!dirtyBeforeHydrateRef.current.has('transactions')) {
        lastIdbWrittenRef.current.transactions = dedupedLoadedTx;
        setTransactions(dedupedLoadedTx);
      }
      if (!dirtyBeforeHydrateRef.current.has('dailyStockSnapshots')) {
        const nextSnaps = Array.isArray(loadedSnapshots) ? loadedSnapshots : [];
        lastIdbWrittenRef.current.dailyStockSnapshots = nextSnaps;
        setDailyStockSnapshots(nextSnaps);
      }
      if (
        !dirtyBeforeHydrateRef.current.has('dailyPerfRecords') &&
        !dirtyBeforeHydrateRef.current.has('transactions')
      ) {
        let earliestTxISO = '';
        for (let i = 0; i < dedupedLoadedTx.length; i++) {
          const d = dedupedLoadedTx[i].dateISO;
          if (d && (!earliestTxISO || d < earliestTxISO)) earliestTxISO = d;
        }
        const preAggregated = syncTxAggregatedDailyPerf(
          dedupedLoadedTx,
          cleanPerf,
          Array.isArray(loadedProducts) ? loadedProducts : [],
          branches,
          {
            ...(earliestTxISO ? { preserveTxAggregatedBeforeISO: earliestTxISO } : {}),
            preserveExistingGpBeforeISO: getClosedMonthGpCutoffISO(),
          }
        );
        lastIdbWrittenRef.current.dailyPerfRecords = preAggregated;
        setDailyPerfRecords(preAggregated);
      }

      idbHydratedRef.current = true;
      setIsDataHydrated(true);
    })();

    return () => {
      cancelled = true;
    };
    // Run once on mount for IndexedDB hydration
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Clean global refresh: re-deduplicate sales datasets, re-sync daily perf pre-aggregation, and trigger clean useMemo recomputations
  useEffect(() => {
    const handleGlobalRefresh = () => {
      const currentTx = latestTransactionsRef.current;
      const dedupedTx = deduplicateTransactions(currentTx);
      const currentPerf = latestDailyPerfRef.current;
      const dedupedPerf = deduplicateDailyPerfRecords(currentPerf);
      const resyncedPerf = syncTxAggregatedDailyPerf(
        dedupedTx,
        dedupedPerf,
        latestProductsRef.current,
        latestBranchesRef.current,
        {
          ...(transactionsMetaRef.current.isPartial && transactionsMetaRef.current.loadedFromDateISO
            ? { preserveTxAggregatedBeforeISO: transactionsMetaRef.current.loadedFromDateISO }
            : {}),
          preserveExistingGpBeforeISO: getClosedMonthGpCutoffISO(),
        }
      );

      if (dedupedTx.length !== currentTx.length) {
        latestTransactionsRef.current = dedupedTx;
        persistIdbNow('transactions', dedupedTx);
        setTransactions(dedupedTx);
        schedulePgDatasetSync('transactions', dedupedTx, true);
      }

      latestDailyPerfRef.current = resyncedPerf;
      if (
        resyncedPerf.length !== currentPerf.length &&
        !(transactionsMetaRef.current.isPartial && resyncedPerf.length < currentPerf.length)
      ) {
        persistIdbNow('dailyPerfRecords', resyncedPerf);
        schedulePgDatasetSync('dailyPerfRecords', resyncedPerf, true);
      }
      setDailyPerfRecords(resyncedPerf);
      setRefreshVersion((v) => v + 1);
    };

    window.addEventListener('mdmkt:global-refresh', handleGlobalRefresh);
    return () => {
      window.removeEventListener('mdmkt:global-refresh', handleGlobalRefresh);
    };
  }, [persistIdbNow, schedulePgDatasetSync]);

  // Cross-device lightweight auto-sync when tab is focused/visible or every 45s
  useEffect(() => {
    if (!dbConnected || !authUser) return;
    let lastSyncMs = 0;
    let inFlight = false;
    const syncRemoteConfigs = async () => {
      if (inFlight || document.visibilityState !== 'visible') return;
      const now = Date.now();
      if (now - lastSyncMs < 15000) return;
      inFlight = true;
      lastSyncMs = now;
      try {
        await Promise.all([
          hydrateMarketplaceSalesDatasetFromApi().catch(() => undefined),
          hydrateMasterTargetFromApi('store').catch(() => undefined),
          hydrateMasterTargetFromApi('marketplace').catch(() => undefined),
          hydrateTagProductRulesFromApi().catch(() => undefined),
          hydrateBudgetFinanceFromApi().catch(() => undefined),
        ]);
        window.dispatchEvent(new CustomEvent('mdmkt:remote-sync'));
      } finally {
        inFlight = false;
      }
    };
    const onFocusOrVisible = () => {
      if (document.visibilityState === 'visible') void syncRemoteConfigs();
    };
    window.addEventListener('focus', onFocusOrVisible);
    document.addEventListener('visibilitychange', onFocusOrVisible);
    const poll = window.setInterval(onFocusOrVisible, 45000);
    return () => {
      window.removeEventListener('focus', onFocusOrVisible);
      document.removeEventListener('visibilitychange', onFocusOrVisible);
      window.clearInterval(poll);
    };
  }, [dbConnected, authUser]);

  // Persist small config/session slices to LocalStorage + sync to PostgreSQL
  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.branches, JSON.stringify(branches));
    } catch {}
    schedulePgDatasetSync('branches', branches);
  }, [branches, schedulePgDatasetSync]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.targets, JSON.stringify(targets));
    } catch {}
    schedulePgDatasetSync('targets', targets);
  }, [targets, schedulePgDatasetSync]);

  // Persist large datasets immediately to IndexedDB (never cancelled on quick refresh) + sync to PostgreSQL
  useEffect(() => {
    if (!idbHydratedRef.current && !dirtyBeforeHydrateRef.current.has('products')) return;
    if (!Object.is(lastIdbWrittenRef.current.products, products)) {
      lastIdbWrittenRef.current.products = products;
      if (!Object.is(lastPgSyncedValueRef.current.products, products)) {
        addPendingServerSyncKeys('products');
      }
      if (!dbConnected || products.length <= 3_000) {
        void idbSet('products', products).then(() => notifyCrossTabDatasetSaved('products'));
      } else {
        void idbDelete('products');
      }
    }
    schedulePgDatasetSync('products', products);
  }, [products, dbConnected, schedulePgDatasetSync, addPendingServerSyncKeys, notifyCrossTabDatasetSaved]);

  useEffect(() => {
    if (!idbHydratedRef.current && !dirtyBeforeHydrateRef.current.has('itemTargets')) return;
    if (!Object.is(lastIdbWrittenRef.current.itemTargets, itemTargets)) {
      lastIdbWrittenRef.current.itemTargets = itemTargets;
      if (!Object.is(lastPgSyncedValueRef.current.itemTargets, itemTargets)) {
        addPendingServerSyncKeys('itemTargets');
      }
      void idbSet('itemTargets', itemTargets).then(() => notifyCrossTabDatasetSaved('itemTargets'));
    }
    schedulePgDatasetSync('itemTargets', itemTargets);
  }, [itemTargets, schedulePgDatasetSync, addPendingServerSyncKeys, notifyCrossTabDatasetSaved]);

  useEffect(() => {
    if (!idbHydratedRef.current && !dirtyBeforeHydrateRef.current.has('transactions')) return;
    if (!Object.is(lastIdbWrittenRef.current.transactions, transactions)) {
      lastIdbWrittenRef.current.transactions = transactions;
      if (!Object.is(lastPgSyncedValueRef.current.transactions, transactions)) {
        addPendingServerSyncKeys('transactions');
      }
      if ((!dbConnected && transactions.length <= 35_000) || (dbConnected && !transactionsMetaRef.current.isPartial && transactions.length <= 5_000)) {
        void idbSet('transactions', transactions).then(() => notifyCrossTabDatasetSaved('transactions'));
      }
    }
    schedulePgDatasetSync('transactions', transactions);
  }, [transactions, dbConnected, schedulePgDatasetSync, addPendingServerSyncKeys, notifyCrossTabDatasetSaved]);

  useEffect(() => {
    if (!idbHydratedRef.current && !dirtyBeforeHydrateRef.current.has('dailyStockSnapshots')) return;
    if (!Object.is(lastIdbWrittenRef.current.dailyStockSnapshots, dailyStockSnapshots)) {
      lastIdbWrittenRef.current.dailyStockSnapshots = dailyStockSnapshots;
      if (!Object.is(lastPgSyncedValueRef.current.dailyStockSnapshots, dailyStockSnapshots)) {
        addPendingServerSyncKeys('dailyStockSnapshots');
      }
      if (!dbConnected || dailyStockSnapshots.length <= 10_000) {
        void idbSet('dailyStockSnapshots', dailyStockSnapshots).then(() =>
          notifyCrossTabDatasetSaved('dailyStockSnapshots')
        );
      } else {
        void idbDelete('dailyStockSnapshots');
      }
    }
    schedulePgDatasetSync('dailyStockSnapshots', dailyStockSnapshots);
  }, [
    dailyStockSnapshots,
    dbConnected,
    schedulePgDatasetSync,
    addPendingServerSyncKeys,
    notifyCrossTabDatasetSaved,
  ]);

  useEffect(() => {
    if (!idbHydratedRef.current && !dirtyBeforeHydrateRef.current.has('dailyPerfRecords')) return;
    if (!Object.is(lastIdbWrittenRef.current.dailyPerfRecords, dailyPerfRecords)) {
      lastIdbWrittenRef.current.dailyPerfRecords = dailyPerfRecords;
      if (!Object.is(lastPgSyncedValueRef.current.dailyPerfRecords, dailyPerfRecords)) {
        addPendingServerSyncKeys('dailyPerfRecords');
      }
      void idbSet('dailyPerfRecords', dailyPerfRecords).then(() =>
        notifyCrossTabDatasetSaved('dailyPerfRecords')
      );
    }
    schedulePgDatasetSync('dailyPerfRecords', dailyPerfRecords);
  }, [dailyPerfRecords, schedulePgDatasetSync, addPendingServerSyncKeys, notifyCrossTabDatasetSaved]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.histBaselines, JSON.stringify(histBaselines));
    } catch {}
    schedulePgDatasetSync('histBaselines', histBaselines);
  }, [histBaselines, schedulePgDatasetSync]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.settings, JSON.stringify(settings));
    } catch {}
    if (settings.themeMode === 'dark') {
      document.documentElement.classList.add('dark');
    } else {
      document.documentElement.classList.remove('dark');
    }
    schedulePgDatasetSync('settings', settings);
  }, [settings, schedulePgDatasetSync]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.appUsers, JSON.stringify(appUsers));
    } catch {}
  }, [appUsers]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.roleTemplates, JSON.stringify(roleTemplates));
    } catch {}
  }, [roleTemplates]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.uploadLogs, JSON.stringify(uploadLogs));
    } catch {}
    schedulePgDatasetSync('uploadLogs', uploadLogs);
  }, [uploadLogs, schedulePgDatasetSync]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.hijriCalendar, JSON.stringify(hijriCalendar));
    } catch {}
    schedulePgDatasetSync('hijriCalendar', hijriCalendar);
  }, [hijriCalendar, schedulePgDatasetSync]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.calendarMode, JSON.stringify(calendarComparisonMode));
    } catch {}
    schedulePgDatasetSync('calendarComparisonMode', calendarComparisonMode);
  }, [calendarComparisonMode, schedulePgDatasetSync]);

  const hijriCalendarMap = useMemo(
    () => buildHijriCalendarMap(hijriCalendar),
    [hijriCalendar]
  );

  // Branches accessible by the currently signed-in user
  const accessibleBranches = useMemo(() => {
    const allowedIds = Array.isArray(currentUser?.permissions?.allowedBranchIds)
      ? currentUser.permissions.allowedBranchIds
      : [];
    if (!currentUser || allowedIds.length === 0) {
      return branches;
    }
    const allowedSet = new Set(allowedIds);
    const filtered = branches.filter((b) => allowedSet.has(b.id));
    return filtered.length > 0 ? filtered : branches;
  }, [branches, currentUser]);

  const accessibleBranchIdSet = useMemo(
    () => new Set(accessibleBranches.map((b) => b.id)),
    [accessibleBranches]
  );

  // Clamp selected branch filter to user's allowed branch scope
  useEffect(() => {
    if (!currentUser) return;
    const accessibleIds = accessibleBranches.map((b) => b.id);
    const clamped = clampSelectedBranchFilter(filters.selectedBranchId, accessibleIds);
    if (clamped !== filters.selectedBranchId) {
      setFilters((prev) => ({
        ...prev,
        selectedBranchId: clamped,
      }));
    }
  }, [currentUser, filters.selectedBranchId, accessibleBranches]);

  // Live Master Tag Product rules & per-item Master Tag dataset index
  const [liveTagRules, setLiveTagRules] = useState<TagProductRule[]>(() => readTagProductRules());
  const [masterTagVersion, setMasterTagVersion] = useState(0);

  useEffect(() => {
    let active = true;
    const syncTagState = () => {
      if (!active) return;
      setLiveTagRules(readTagProductRules());
      setMasterTagVersion((v) => v + 1);
    };
    void hydrateTagProductRulesFromApi().then(() => {
      syncTagState();
    });
    window.addEventListener('mdmkt:tag-rules-updated', syncTagState);
    window.addEventListener('mdmkt:master-dataset-updated', syncTagState);
    window.addEventListener('mdmkt:data-hydrated', syncTagState);
    return () => {
      active = false;
      window.removeEventListener('mdmkt:tag-rules-updated', syncTagState);
      window.removeEventListener('mdmkt:master-dataset-updated', syncTagState);
      window.removeEventListener('mdmkt:data-hydrated', syncTagState);
    };
  }, []);

  const masterTagItemIndex = useMemo(
    () => buildMasterTagItemIndex(liveTagRules),
    [liveTagRules, masterTagVersion]
  );

  // Master Product Lookup Maps (exact, leading-zero & SKU-prefix normalized, compact alphanumeric, and punctuation-cleaned name)
  // Always prefers a product carrying a non-empty Master Tag over an untagged duplicate.
  const { productByItemCode, productByLooseCode, productByCompactCode, productByName, productByCleanName } = useMemo(() => {
    const exactMap = new Map<string, Product>();
    const looseMap = new Map<string, Product>();
    const compactMap = new Map<string, Product>();
    const nameMap = new Map<string, Product>();
    const cleanNameMap = new Map<string, Product>();

    const toLooseKey = (raw: string) => {
      let s = normalizeItemCodeExact(raw);
      if (s.startsWith('sku-') || s.startsWith('prd-')) s = s.slice(4);
      return normalizeItemCodeLoose(s);
    };

    const toCompactKey = (raw: string) => {
      const s = toLooseKey(raw).replace(/[^a-z0-9]/g, '');
      return /^0+\d+$/.test(s) ? s.replace(/^0+/, '') : s;
    };

    const toCleanNameKey = (raw: string) =>
      String(raw ?? '')
        .trim()
        .toLowerCase()
        .replace(/[^a-z0-9\s]/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();

    const setPreferred = (map: Map<string, Product>, key: string, candidate: Product) => {
      if (!key) return;
      const existing = map.get(key);
      if (!existing) {
        map.set(key, candidate);
        return;
      }
      const existingHasTag = Boolean(existing.tag && existing.tag.trim());
      const candidateHasTag = Boolean(candidate.tag && candidate.tag.trim());
      if (candidateHasTag || !existingHasTag) {
        map.set(key, candidate);
      }
    };

    products.forEach((p) => {
      if (p.itemCode) {
        const k = normalizeItemCodeExact(p.itemCode);
        setPreferred(exactMap, k, p);
        setPreferred(looseMap, toLooseKey(k), p);
        setPreferred(compactMap, toCompactKey(k), p);
      }
      if (p.sku) {
        const k = normalizeItemCodeExact(p.sku);
        setPreferred(exactMap, k, p);
        setPreferred(looseMap, toLooseKey(k), p);
        setPreferred(compactMap, toCompactKey(k), p);
      }
      if (p.name) {
        setPreferred(nameMap, normalizeProductNameKey(p.name), p);
        setPreferred(cleanNameMap, toCleanNameKey(p.name), p);
      }
    });
    return {
      productByItemCode: exactMap,
      productByLooseCode: looseMap,
      productByCompactCode: compactMap,
      productByName: nameMap,
      productByCleanName: cleanNameMap,
    };
  }, [products]);

  const subcatHierarchyIndex = useMemo(
    () => createSubcategoryHierarchyIndex(products),
    [products]
  );

  const resolveItemHierarchy = useCallback(
    (
      itemCode: string,
      fallbackName = '',
      fallbackPrice = 0,
      itemHint?: {
        sku?: string;
        tag?: string;
        roleGroup?: string;
        subcategory?: string;
        dept?: string;
        subdept?: string;
        category?: string;
      },
      dateISO?: string
    ): ResolvedHierarchy => {
      const toLooseKey = (raw?: string) => {
        let s = normalizeItemCodeExact(raw || '');
        if (s.startsWith('sku-') || s.startsWith('prd-')) s = s.slice(4);
        return normalizeItemCodeLoose(s);
      };
      const toCompactKey = (raw?: string) => {
        const s = toLooseKey(raw).replace(/[^a-z0-9]/g, '');
        return /^0+\d+$/.test(s) ? s.replace(/^0+/, '') : s;
      };
      const toCleanNameKey = (raw?: string) =>
        String(raw ?? '')
          .trim()
          .toLowerCase()
          .replace(/[^a-z0-9\s]/g, ' ')
          .replace(/\s+/g, ' ')
          .trim();

      const key = normalizeItemCodeExact(itemCode);
      const looseKey = toLooseKey(itemCode);
      const compactKey = toCompactKey(itemCode);
      const skuKey = itemHint?.sku ? normalizeItemCodeExact(itemHint.sku) : '';
      const skuLooseKey = itemHint?.sku ? toLooseKey(itemHint.sku) : '';
      const skuCompactKey = itemHint?.sku ? toCompactKey(itemHint.sku) : '';
      const nameKey = normalizeProductNameKey(fallbackName);
      let found =
        (key ? productByItemCode.get(key) : undefined) ??
        (skuKey ? productByItemCode.get(skuKey) : undefined) ??
        (looseKey ? productByLooseCode.get(looseKey) : undefined) ??
        (skuLooseKey ? productByLooseCode.get(skuLooseKey) : undefined) ??
        (compactKey ? productByCompactCode.get(compactKey) : undefined) ??
        (skuCompactKey ? productByCompactCode.get(skuCompactKey) : undefined) ??
        (nameKey ? productByName.get(nameKey) : undefined);

      if (!found && fallbackName) {
        const cleanNameKey = toCleanNameKey(fallbackName);
        found = cleanNameKey ? productByCleanName.get(cleanNameKey) : undefined;
        if (!found) {
          const nameCodeMatch = String(fallbackName).match(
            /^\s*\[?([A-Za-z0-9_-]{4,})\]?(?:\s*[-:|]\s*|\s+)(.+)$/
          );
          if (nameCodeMatch) {
            const extractedNameCode = normalizeItemCodeExact(nameCodeMatch[1]);
            const extractedNameLoose = extractedNameCode ? toLooseKey(extractedNameCode) : '';
            const extractedNameCompact = extractedNameCode ? toCompactKey(extractedNameCode) : '';
            const strippedNameKey = normalizeProductNameKey(nameCodeMatch[2]);
            const strippedCleanNameKey = toCleanNameKey(nameCodeMatch[2]);
            found =
              (extractedNameCode ? productByItemCode.get(extractedNameCode) : undefined) ??
              (extractedNameLoose ? productByLooseCode.get(extractedNameLoose) : undefined) ??
              (extractedNameCompact ? productByCompactCode.get(extractedNameCompact) : undefined) ??
              (strippedNameKey ? productByName.get(strippedNameKey) : undefined) ??
              (strippedCleanNameKey ? productByCleanName.get(strippedCleanNameKey) : undefined);
          }
        }
      }

      // Automatically consult Master Tag Product per-item table + Master Product tag + live Master Tag rules
      const masterTagEntry = masterTagItemIndex.lookup(
        found?.sku || itemCode,
        found?.itemCode || itemHint?.sku,
        found?.name || fallbackName
      );
      const effectiveTag = normalizeTagCode(
        masterTagEntry?.tag || found?.tag || itemHint?.tag || '',
        liveTagRules
      );
      const effectiveRoleGroup =
        resolveRoleCategoryGroup(effectiveTag, liveTagRules) ||
        resolveRoleCategoryGroup(masterTagEntry?.roleGroup || '', liveTagRules) ||
        resolveRoleCategoryGroup(itemHint?.roleGroup || '', liveTagRules) ||
        '';

      if (found) {
        const { costPrice: resolvedCost, hasDailyCost } = resolveProductDailyCost(found, dateISO);
        let resolvedSellPrice = found.sellPrice;
        if (dateISO && found.dailySellPriceByDate) {
          const dailySell = found.dailySellPriceByDate[dateISO.slice(0, 10)];
          if (typeof dailySell === 'number' && Number.isFinite(dailySell) && dailySell > 0) {
            resolvedSellPrice = dailySell;
          }
        }
        return {
          itemCode: found.itemCode,
          sku: found.sku,
          name: found.name,
          dept: found.dept,
          subdept: found.subdept,
          category: found.category,
          subcategory: found.subcategory,
          costPrice: resolvedCost,
          sellPrice: resolvedSellPrice,
          hasDailyCost,
          tag: effectiveTag,
          status: found.status ?? 'Active',
          roleGroup: effectiveRoleGroup,
          mapped: true,
          imageUrl: found.imageUrl,
        };
      }

      // Fallback 1: O(1) indexed lookup via Master Produk subcategory name
      if (itemHint?.subcategory) {
        const subMatch = subcatHierarchyIndex.lookup(itemHint.subcategory);
        if (subMatch) {
          return {
            itemCode: itemCode || '-',
            sku: itemHint?.sku || itemCode || '-',
            name: fallbackName || itemCode || 'Item',
            dept: subMatch.dept,
            subdept: subMatch.subdept,
            category: subMatch.category,
            subcategory: subMatch.subcategory,
            costPrice: 0,
            sellPrice: fallbackPrice,
            tag: effectiveTag,
            status: 'Active',
            roleGroup: effectiveRoleGroup,
            mapped: true,
          };
        }
      }

      // Fallback 2: use pre-resolved hierarchy stored on the imported TransactionItem
      if (itemHint?.dept && itemHint?.subdept && itemHint?.category) {
        return {
          itemCode: itemCode || '-',
          sku: itemHint?.sku || itemCode || '-',
          name: fallbackName || itemCode || 'Item',
          dept: itemHint.dept,
          subdept: itemHint.subdept,
          category: itemHint.category,
          subcategory: itemHint.subcategory || 'BELUM TERPETAKAN',
          costPrice: 0,
          sellPrice: fallbackPrice,
          tag: effectiveTag,
          status: 'Active',
          roleGroup: effectiveRoleGroup,
          mapped: true,
        };
      }

      return {
        itemCode: itemCode || '-',
        sku: itemHint?.sku || itemCode || '-',
        name: fallbackName || itemCode || 'Item Belum Terpetakan',
        dept: 'UNMAPPED',
        subdept: 'BELUM TERPETAKAN',
        category: 'BELUM TERPETAKAN',
        subcategory: itemHint?.subcategory || 'BELUM TERPETAKAN',
        costPrice: 0,
        sellPrice: fallbackPrice,
        tag: effectiveTag,
        status: 'Active',
        roleGroup: effectiveRoleGroup,
        mapped: false,
      };
    },
    [
      productByItemCode,
      productByLooseCode,
      productByCompactCode,
      productByName,
      productByCleanName,
      subcatHierarchyIndex,
      liveTagRules,
      masterTagItemIndex,
    ]
  );

  const setSelectedBranchId = (selectedBranchId: string) =>
    setFilters((prev) => ({ ...prev, selectedBranchId }));

  const setDateRangePreset = (dateRangePreset: DateRangePreset) =>
    setFilters((prev) => ({ ...prev, dateRangePreset }));

  const setCustomDateRange = (customStartDate: string, customEndDate: string) =>
    setFilters((prev) => ({
      ...prev,
      dateRangePreset: 'custom',
      customStartDate,
      customEndDate,
    }));

  const setSearchQuery = (searchQuery: string) =>
    setFilters((prev) => ({ ...prev, searchQuery }));

  const resetFilters = () => {
    const mtdH1 = getDefaultMtdH1Range();
    setFilters({
      selectedBranchId: 'all',
      dateRangePreset: 'custom',
      customStartDate: mtdH1.startISO,
      customEndDate: mtdH1.endISO,
      searchQuery: '',
    });
  };

  const setDisplayUnit = (displayUnit: DisplayUnit) =>
    setSettings((prev) => ({ ...prev, displayUnit }));

  const dateBounds = useMemo(() => {
    const endISO =
      filters.dateRangePreset === 'custom' && filters.customEndDate
        ? filters.customEndDate
        : REFERENCE_TODAY_ISO;

    let startISO: string;
    if (filters.dateRangePreset === '7d') {
      startISO = shiftDaysISO(endISO, -6);
    } else if (filters.dateRangePreset === '30d') {
      startISO = shiftDaysISO(endISO, -29);
    } else if (filters.dateRangePreset === '6m') {
      startISO = shiftDaysISO(endISO, -179);
    } else {
      startISO = filters.customStartDate || shiftDaysISO(endISO, -29);
    }

    if (startISO > endISO) {
      startISO = endISO;
    }

    return {
      startISO,
      endISO,
      dayCount: daysBetweenInclusive(startISO, endISO),
    };
  }, [filters.dateRangePreset, filters.customStartDate, filters.customEndDate]);

  // On-demand historical transaction range loader: seamlessly fetches older ranges from PostgreSQL
  // without blocking initial load and without shifting loadedTxFromDateISO across non-contiguous gaps
  const ensureTransactionRangesLoaded = useCallback(
    async (ranges: Array<{ start: string; end: string }>): Promise<void> => {
      if (!dbConnected || !authUser || !isDataHydrated) return;
      const meta = transactionsMetaRef.current;
      if (!meta.isPartial || !meta.loadedFromDateISO) return;

      const isCoveredByLoaded = (s: string, e: string): boolean => {
        if (s >= meta.loadedFromDateISO) return true;
        for (const existingKey of loadedTxRangesRef.current) {
          const [ls, le] = existingKey.split('..');
          if (ls && le && s >= ls && e <= le) return true;
        }
        return false;
      };

      const pendingFetches: Array<{ start: string; end: string; key: string }> = [];
      for (const r of ranges) {
        if (!r.start || !r.end || r.start.length < 10 || r.end.length < 10) continue;
        const reqStart = r.start.slice(0, 10);
        const reqEnd = r.end.slice(0, 10);
        if (reqStart > reqEnd) continue;
        if (reqStart >= meta.loadedFromDateISO) continue;
        const fetchEnd =
          reqEnd < meta.loadedFromDateISO ? reqEnd : shiftDaysISO(meta.loadedFromDateISO, -1);
        if (reqStart > fetchEnd) continue;
        if (isCoveredByLoaded(reqStart, fetchEnd)) continue;
        const rangeKey = `${reqStart}..${fetchEnd}`;
        if (
          inFlightTxRangesRef.current.has(rangeKey) ||
          pendingFetches.some((p) => p.key === rangeKey)
        ) {
          continue;
        }
        inFlightTxRangesRef.current.add(rangeKey);
        pendingFetches.push({ start: reqStart, end: fetchEnd, key: rangeKey });
      }

      if (pendingFetches.length === 0) return;

      const incomingAll: Transaction[] = [];
      let contiguousNewStart = meta.loadedFromDateISO;

      try {
        await Promise.all(
          pendingFetches.map(async ({ start, end, key }) => {
            try {
              const res = await apiFetch<{ transactions?: Transaction[] }>(
                `/api/workspace/transactions?start=${encodeURIComponent(start)}&end=${encodeURIComponent(end)}`,
                { silent: true }
              );
              if (res.ok && Array.isArray(res.data?.transactions)) {
                loadedTxRangesRef.current.add(key);
                if (res.data.transactions.length > 0) {
                  for (let i = 0; i < res.data.transactions.length; i++) {
                    incomingAll.push(res.data.transactions[i]);
                  }
                }
                // Only extend contiguous tail start if this slice directly touches the current tail
                const tailPrevDay = shiftDaysISO(contiguousNewStart, -1);
                if (end >= tailPrevDay && start < contiguousNewStart) {
                  contiguousNewStart = start;
                }
              }
            } finally {
              inFlightTxRangesRef.current.delete(key);
            }
          })
        );

        if (contiguousNewStart < meta.loadedFromDateISO) {
          meta.loadedFromDateISO = contiguousNewStart;
          setLoadedTxFromDateISO(contiguousNewStart);
        }

        if (incomingAll.length > 0) {
          const mergedMap = new Map<string, Transaction>();
          const current = latestTransactionsRef.current;
          for (let i = 0; i < current.length; i++) {
            const k = buildTransactionDedupKey(current[i]) || current[i].id;
            mergedMap.set(k, current[i]);
          }
          for (let i = 0; i < incomingAll.length; i++) {
            const k = buildTransactionDedupKey(incomingAll[i]) || incomingAll[i].id;
            mergedMap.set(k, incomingAll[i]);
          }
          const merged = Array.from(mergedMap.values()).sort((a, b) => {
            if (a.dateISO !== b.dateISO) return a.dateISO < b.dateISO ? 1 : -1;
            return a.timeStr < b.timeStr ? 1 : a.timeStr > b.timeStr ? -1 : 0;
          });
          latestTransactionsRef.current = merged;
          lastPgSyncedValueRef.current.transactions = merged;
          lastIdbWrittenRef.current.transactions = merged;
          setTransactions(merged);
        }
      } catch {
        // Silent failure: ranges remain unfetched and can be retried on next filter change
      }
    },
    [dbConnected, authUser, isDataHydrated]
  );

  // Automatically fetch active dateBounds + comparison previous window when user widens date filter
  useEffect(() => {
    if (!dbConnected || !authUser || !isDataHydrated || !isTransactionsPartial) return;
    const prevEndISO = shiftDaysISO(dateBounds.startISO, -1);
    const prevStartISO = shiftDaysISO(prevEndISO, -(dateBounds.dayCount - 1));
    const neededStart = prevStartISO < dateBounds.startISO ? prevStartISO : dateBounds.startISO;
    void ensureTransactionRangesLoaded([{ start: neededStart, end: dateBounds.endISO }]);
  }, [
    dbConnected,
    authUser,
    isDataHydrated,
    isTransactionsPartial,
    dateBounds.startISO,
    dateBounds.endISO,
    dateBounds.dayCount,
    ensureTransactionRangesLoaded,
  ]);

  const filteredTransactions = useMemo(() => {
    const q = filters.searchQuery.trim().toLowerCase();
    return transactions.filter((tx) => {
      if (!accessibleBranchIdSet.has(tx.branchId)) return false;
      if (tx.dateISO < dateBounds.startISO || tx.dateISO > dateBounds.endISO) return false;
      if (!matchesBranchFilter(tx.branchId, filters.selectedBranchId)) {
        return false;
      }
      if (q) {
        const matchReceipt = tx.receiptNo.toLowerCase().includes(q);
        const matchCustomer = tx.customerName.toLowerCase().includes(q);
        const matchCashier = tx.cashierName.toLowerCase().includes(q);
        const matchItem = tx.items.some((item) => {
          const h = resolveItemHierarchy(item.itemCode, item.productName, item.unitPrice, item);
          return (
            item.productName.toLowerCase().includes(q) ||
            item.itemCode.toLowerCase().includes(q) ||
            item.sku.toLowerCase().includes(q) ||
            h.dept.toLowerCase().includes(q) ||
            h.subdept.toLowerCase().includes(q) ||
            h.category.toLowerCase().includes(q)
          );
        });
        if (!matchReceipt && !matchCustomer && !matchCashier && !matchItem) return false;
      }
      return true;
    });
  }, [
    transactions,
    accessibleBranchIdSet,
    dateBounds,
    filters.selectedBranchId,
    filters.searchQuery,
    resolveItemHierarchy,
  ]);

  const previousTransactions = useMemo(() => {
    const prevEndISO = shiftDaysISO(dateBounds.startISO, -1);
    const prevStartISO = shiftDaysISO(prevEndISO, -(dateBounds.dayCount - 1));
    return transactions.filter((tx) => {
      if (!accessibleBranchIdSet.has(tx.branchId)) return false;
      if (tx.dateISO < prevStartISO || tx.dateISO > prevEndISO) return false;
      if (!matchesBranchFilter(tx.branchId, filters.selectedBranchId)) {
        return false;
      }
      return true;
    });
  }, [transactions, accessibleBranchIdSet, dateBounds, filters.selectedBranchId]);

  const canonicalPerfRecords = useMemo(
    () =>
      buildCanonicalDailyPerfRecords(dailyPerfRecords, transactions, {
        loadedTxFromDateISO: isTransactionsPartial ? loadedTxFromDateISO : undefined,
      }),
    [dailyPerfRecords, transactions, isTransactionsPartial, loadedTxFromDateISO, refreshVersion]
  );

  const filteredPerfRecords = useMemo(() => {
    const q = filters.searchQuery.trim().toLowerCase();
    return canonicalPerfRecords.filter((rec) => {
      const ns = resolvePerfNetSales(rec);
      if (ns <= 0 && rec.stdActual <= 0 && rec.apcActual <= 0) return false;
      if (!accessibleBranchIdSet.has(rec.branchId)) return false;
      if (rec.dateISO < dateBounds.startISO || rec.dateISO > dateBounds.endISO) return false;
      if (!matchesBranchFilter(rec.branchId, filters.selectedBranchId)) {
        return false;
      }
      if (q) {
        const matchSite = rec.siteName.toLowerCase().includes(q);
        const matchDate = rec.dateISO.includes(q) || rec.dayLabel.toLowerCase().includes(q);
        if (!matchSite && !matchDate) return false;
      }
      return true;
    });
  }, [
    canonicalPerfRecords,
    accessibleBranchIdSet,
    dateBounds,
    filters.selectedBranchId,
    filters.searchQuery,
    refreshVersion,
  ]);

  const usingImportedDailyPerf = filteredPerfRecords.length > 0;
  const hasExplicitImportedPerf = useMemo(
    () => filteredPerfRecords.some((r) => r.source !== 'tx-aggregated'),
    [filteredPerfRecords]
  );

  const targetByBranchId = useMemo(() => {
    const map = new Map<string, SalesTarget>();
    targets.forEach((t) => map.set(t.branchId, t));
    return map;
  }, [targets]);

  const [masterTargetVersion, setMasterTargetVersion] = useState(0);
  useEffect(() => {
    const bump = () => setMasterTargetVersion((v) => v + 1);
    window.addEventListener(MASTER_TARGET_UPDATED_EVENT, bump);
    window.addEventListener('mdmkt:remote-sync', bump);
    return () => {
      window.removeEventListener(MASTER_TARGET_UPDATED_EVENT, bump);
      window.removeEventListener('mdmkt:remote-sync', bump);
    };
  }, []);

  const kpiSummary = useMemo(() => {
    const scopeBranches = isAllBranchesSelected(filters.selectedBranchId)
      ? (() => {
          const active = accessibleBranches.filter((b) => b.status === 'aktif');
          return active.length > 0 ? active : accessibleBranches;
        })()
      : filterBranchesBySelection(accessibleBranches, filters.selectedBranchId);

    const calcGrowth = (curr: number, prev: number): number | null =>
      prev > 0 ? ((curr - prev) / prev) * 100 : null;
    const calcAch = (curr: number, tgt: number): number =>
      tgt > 0 ? (curr / tgt) * 100 : 0;

    const resolvePeriodTargetMetrics = (
      refBranches: Branch[],
      startISO: string,
      endISO: string,
      workingDays: number,
      storeCount: number
    ) => {
      const mtStore = readMasterTargetStore('store');
      const allSelected = isAllBranchesSelected(filters.selectedBranchId);
      let sumDailySpdTarget = 0;
      let sumDailyStdTarget = 0;
      let sumApcTarget = 0;
      refBranches.forEach((b) => {
        const t = targetByBranchId.get(b.id);
        sumDailySpdTarget += t?.dailySpdTarget ?? 0;
        sumDailyStdTarget += t?.dailyStdTarget ?? 0;
        sumApcTarget += t?.apcTarget ?? 0;
      });

      const sYr = Number(startISO.slice(0, 4));
      const sMo = Number(startISO.slice(5, 7));
      const eYr = Number(endISO.slice(0, 4));
      const eMo = Number(endISO.slice(5, 7));
      const validRange =
        Number.isFinite(sYr) &&
        Number.isFinite(sMo) &&
        Number.isFinite(eYr) &&
        Number.isFinite(eMo) &&
        startISO <= endISO;

      let targetNetSales = sumDailySpdTarget * workingDays;
      let targetSpd = sumDailySpdTarget / storeCount;

      const refBranchIdSet = new Set(refBranches.map((b) => b.id));
      const lySalesByDate = new Map<string, number>();
      canonicalPerfRecords.forEach((r) => {
        if (!refBranchIdSet.has(r.branchId)) return;
        const ns = resolvePerfNetSales(r);
        if (ns > 0) lySalesByDate.set(r.dateISO, (lySalesByDate.get(r.dateISO) ?? 0) + ns);
      });
      if (lySalesByDate.size === 0) {
        deduplicateTransactions(transactions).forEach((tx) => {
          if (tx.status === 'Retur' || !refBranchIdSet.has(tx.branchId)) return;
          const ns = resolveTransactionNetSalesDpp(tx);
          if (ns > 0) lySalesByDate.set(tx.dateISO, (lySalesByDate.get(tx.dateISO) ?? 0) + ns);
        });
      }

      if (validRange) {
        let accumNs = 0;
        let accumFullDays = 0;
        let y = sYr;
        let m = sMo;
        let guard = 0;
        while ((y < eYr || (y === eYr && m <= eMo)) && guard < 36) {
          guard++;
          const mc = String(m).padStart(2, '0') as MonthCode;
          const mKey = `${y}-${mc}`;
          const daysInM = new Date(Date.UTC(y, m, 0)).getUTCDate() || 30;
          const mStart = `${mKey}-01`;
          const mEnd = `${mKey}-${String(daysInM).padStart(2, '0')}`;
          const isFullThisMonth = startISO <= mStart && endISO >= mEnd;

          let monthTargetNs = 0;
          let hasExplicitMonthTarget = false;
          const yd = mtStore.years?.[String(y)];

          refBranches.forEach((b) => {
            const mtBranch = MONTH_CODES.includes(mc) ? yd?.branches?.[b.id]?.[mc] : undefined;
            if (mtBranch && mtBranch.ns > 0) {
              monthTargetNs += mtBranch.ns;
              hasExplicitMonthTarget = true;
              return;
            }
            const t = targetByBranchId.get(b.id);
            const legacyMt = t?.monthlyTargets?.[mKey];
            if (legacyMt && legacyMt.targetNs > 0) {
              monthTargetNs += legacyMt.targetNs;
              hasExplicitMonthTarget = true;
              return;
            }
            monthTargetNs += (t?.dailySpdTarget ?? 0) * daysInM;
          });

          if (allSelected && yd && MONTH_CODES.includes(mc)) {
            const extraSame = yd.sameStoreExtra?.[mc]?.ns ?? 0;
            const extraNew = yd.newStoreExtra?.[mc]?.ns ?? 0;
            if (extraSame > 0 || extraNew > 0) {
              monthTargetNs += extraSame + extraNew;
              hasExplicitMonthTarget = true;
            }
          }

          if (isFullThisMonth) {
            accumNs += monthTargetNs;
            accumFullDays += daysInM;
          } else {
            const ratio = computeLyDailyContributionRatio({
              year: y,
              month1Based: m,
              startISO,
              endISO,
              salesByDate: lySalesByDate,
              hijriCalendarMap,
              calendarMode: calendarComparisonMode,
              fallbackRatio: Math.min(1, Math.max(0.01, workingDays / daysInM)),
            });
            accumNs += hasExplicitMonthTarget
              ? Math.round(monthTargetNs * ratio)
              : sumDailySpdTarget * workingDays;
            accumFullDays += workingDays;
          }

          m += 1;
          if (m > 12) {
            m = 1;
            y += 1;
          }
        }

        if (accumNs > 0) {
          targetNetSales = Math.round(accumNs);
          targetSpd = targetNetSales / storeCount / Math.max(1, accumFullDays);
        }
      }

      const targetStd = sumDailyStdTarget / storeCount;
      const targetApc =
        sumDailyStdTarget > 0
          ? sumDailySpdTarget / sumDailyStdTarget
          : sumApcTarget / storeCount;

      return { targetNetSales, targetSpd, targetStd, targetApc };
    };

    // Prioritize pre-aggregated dailyPerfRecords (includes both imported SPD/STD/APC & upload-time aggregated invoices)
    // Fall back to filteredTransactions only when searchQuery narrows to SKU/receipt/customer
    const usePreAggregatedKpi =
      usingImportedDailyPerf && (!filters.searchQuery.trim() || filteredTransactions.length === 0);

    if (usePreAggregatedKpi) {
      const dedupedAllPerf = canonicalPerfRecords;
      const globalLiveYears = new Set<number>();
      const distinctDateSet = new Set<string>();
      const distinctBranchIds = new Set<string>();
      const perfByBranchDate = new Map<string, DailySalesPerfRecord>();
      dedupedAllPerf.forEach((r) => {
        const ns = resolvePerfNetSales(r);
        if (ns <= 0 && r.stdActual <= 0 && r.apcActual <= 0) return;
        const yr = Number(r.dateISO.slice(0, 4));
        if (yr > 2000 && ns > 0) globalLiveYears.add(yr);
        perfByBranchDate.set(`${r.branchId}::${r.dateISO}`, r);
      });

      let netSales = 0;
      let stdActualSum = 0;
      let lmNetSales = 0;
      let lmStdSum = 0;
      let lyNetSales = 0;
      let lyStdSum = 0;
      const lmNsDateSet = new Set<string>();
      const lmNsBranchSet = new Set<string>();
      const lmStdDateSet = new Set<string>();
      const lmStdBranchSet = new Set<string>();

      filteredPerfRecords.forEach((r) => {
        const recNs = resolvePerfNetSales(r);
        distinctDateSet.add(r.dateISO);
        distinctBranchIds.add(r.branchId);
        netSales += recNs;
        stdActualSum += r.stdActual;

        const lmDateISO = shiftMonthISO(r.dateISO, -1);
        const lmRec = perfByBranchDate.get(`${r.branchId}::${lmDateISO}`);
        const lmRecNs = lmRec ? resolvePerfNetSales(lmRec) : 0;
        const recLmNs = lmRecNs > 0 ? lmRecNs : r.spdLm;
        const recLmStd = (lmRec?.stdActual ?? 0) > 0 ? lmRec!.stdActual : r.stdLm;

        if (recLmNs > 0) {
          lmNetSales += recLmNs;
          lmNsDateSet.add(lmRecNs > 0 ? lmDateISO : r.dateISO);
          lmNsBranchSet.add(r.branchId);
        }
        if (recLmStd > 0) {
          lmStdSum += recLmStd;
          lmStdDateSet.add((lmRec?.stdActual ?? 0) > 0 ? lmDateISO : r.dateISO);
          lmStdBranchSet.add(r.branchId);
        }

        if (r.source !== 'tx-aggregated' && r.spdLy > 0) {
          lyNetSales += r.spdLy;
          lyStdSum += r.stdLy;
        }
      });

      const distinctDates = Array.from(distinctDateSet).sort();
      const perfBranches = isAllBranchesSelected(filters.selectedBranchId)
        ? accessibleBranches.filter((b) => distinctBranchIds.has(b.id))
        : scopeBranches;

      const storeCount = Math.max(1, perfBranches.length || scopeBranches.length);
      const workingDays = Math.max(1, distinctDates.length);
      const totalTransactions = Math.round(stdActualSum);

      const spd = netSales / storeCount / workingDays;
      const std = totalTransactions / storeCount / workingDays;
      const apc = totalTransactions > 0 ? netSales / totalTransactions : 0;

      const perfBranchSet = new Set(perfBranches.map((b) => b.id));
      const effStartISO = distinctDates[0] ?? dateBounds.startISO;
      const effEndISO = distinctDates[distinctDates.length - 1] ?? dateBounds.endISO;

      let lmTotalTransactions = Math.round(lmStdSum);
      let lmNsWorkingDays = lmNsDateSet.size > 0 ? lmNsDateSet.size : workingDays;
      let lmNsStoreCount = lmNsBranchSet.size > 0 ? lmNsBranchSet.size : storeCount;
      let lmStdWorkingDays = lmStdDateSet.size > 0 ? lmStdDateSet.size : workingDays;
      let lmStdStoreCount = lmStdBranchSet.size > 0 ? lmStdBranchSet.size : storeCount;

      if (lmNetSales === 0 || lmTotalTransactions === 0) {
        const isSameMonthRange = dateBounds.startISO.slice(0, 7) === dateBounds.endISO.slice(0, 7);
        const effRangeStart = isSameMonthRange ? dateBounds.startISO : effStartISO;
        const effRangeEnd = isSameMonthRange ? dateBounds.endISO : effEndISO;
        const lmStartISO = isSameMonthRange
          ? shiftMonthISO(effRangeStart, -1)
          : shiftDaysISO(dateBounds.startISO, -dateBounds.dayCount);
        const lmEndISO = isSameMonthRange
          ? shiftMonthISO(effRangeEnd, -1)
          : shiftDaysISO(dateBounds.startISO, -1);

        const lmDateSet = new Set<string>();
        const lmBranchSet = new Set<string>();
        let lmAccNs = 0;
        let lmAccStd = 0;
        dedupedAllPerf.forEach((r) => {
          const ns = resolvePerfNetSales(r);
          if (ns <= 0 && r.stdActual <= 0 && r.apcActual <= 0) return;
          if (!perfBranchSet.has(r.branchId)) return;
          if (r.dateISO >= lmStartISO && r.dateISO <= lmEndISO) {
            lmAccNs += ns;
            lmAccStd += r.stdActual;
            lmDateSet.add(r.dateISO);
            lmBranchSet.add(r.branchId);
          }
        });

        // Last-resort fallback from deduplicated raw transactions strictly within matching MTD LM window
        if (lmDateSet.size === 0 && !filters.searchQuery.trim()) {
          deduplicateTransactions(transactions).forEach((tx) => {
            if (tx.status === 'Retur' || !perfBranchSet.has(tx.branchId)) return;
            if (tx.dateISO < lmStartISO || tx.dateISO > lmEndISO) return;
            lmAccNs += resolveTransactionNetSalesDpp(tx);
            lmAccStd += 1;
            lmDateSet.add(tx.dateISO);
            lmBranchSet.add(tx.branchId);
          });
        }

        if (lmNetSales === 0 && lmAccNs > 0) {
          lmNetSales = lmAccNs;
          if (lmDateSet.size > 0) lmNsWorkingDays = lmDateSet.size;
          if (lmBranchSet.size > 0) lmNsStoreCount = lmBranchSet.size;
        }
        if (lmTotalTransactions === 0 && lmAccStd > 0) {
          lmTotalTransactions = Math.round(lmAccStd);
          if (lmDateSet.size > 0) lmStdWorkingDays = lmDateSet.size;
          if (lmBranchSet.size > 0) lmStdStoreCount = lmBranchSet.size;
        }
      }

      const lmSpd = lmNetSales / Math.max(1, lmNsStoreCount) / Math.max(1, lmNsWorkingDays);
      const lmStd = lmTotalTransactions / Math.max(1, lmStdStoreCount) / Math.max(1, lmStdWorkingDays);
      const lmApc =
        lmStd > 0 && lmSpd > 0
          ? lmSpd / lmStd
          : lmTotalTransactions > 0
            ? lmNetSales / lmTotalTransactions
            : 0;

      let lyTotalTransactions = Math.round(lyStdSum);
      let lyWorkingDays = workingDays;

      const lyTargetYear = (Number(effEndISO.slice(0, 4)) || 2026) - 1;
      const hasLiveLyYearAnywhere = globalLiveYears.has(lyTargetYear);

      if (calendarComparisonMode === 'hijriyah') {
        const lyDateSet = new Set<string>();
        distinctDateSet.forEach((d) => {
          lyDateSet.add(resolveMappedLyDate(d, hijriCalendarMap, 'hijriyah'));
        });

        let hijriLyNs = 0;
        let hijriLyStd = 0;
        const hijriLyDates = new Set<string>();
        dedupedAllPerf.forEach((r) => {
          const ns = resolvePerfNetSales(r);
          if (ns <= 0 && r.stdActual <= 0 && r.apcActual <= 0) return;
          if (!perfBranchSet.has(r.branchId) || !lyDateSet.has(r.dateISO)) return;
          hijriLyNs += ns;
          hijriLyStd += r.stdActual;
          hijriLyDates.add(r.dateISO);
        });

        if (hijriLyDates.size > 0) {
          lyNetSales = hijriLyNs;
          lyTotalTransactions = Math.round(hijriLyStd);
          lyWorkingDays = hijriLyDates.size;
        } else if (hasLiveLyYearAnywhere) {
          lyNetSales = 0;
          lyTotalTransactions = 0;
        } else {
          const endYear = Number(effEndISO.slice(0, 4)) || 2026;
          const endMonth = Number(effEndISO.slice(5, 7)) || 11;
          const daysInCurrMonth = new Date(Date.UTC(endYear, endMonth, 0)).getUTCDate() || 30;
          const scopedHist = histBaselines.filter((h) => perfBranchSet.has(h.branchId));
          const lyMonths = new Set(Array.from(lyDateSet).map((d) => d.slice(0, 7)));
          const baseLyNs = scopedHist.reduce((s, h) => s + h.ytd2025Ns, 0);
          const baseLyTx = scopedHist.reduce(
            (s, h) => s + (h.ytd2025TxCount ?? Math.round(h.ytd2025Ns / 262000)),
            0
          );
          if (lyMonths.size <= 2 && workingDays <= daysInCurrMonth) {
            const dayFactor = workingDays / daysInCurrMonth;
            const baseMtdNs = scopedHist.reduce((s, h) => s + h.mtdLy1Ns, 0);
            const baseMtdTx = scopedHist.reduce(
              (s, h) => s + (h.mtdLy1TxCount ?? Math.round(h.mtdLy1Ns / 262000)),
              0
            );
            lyNetSales = Math.round((baseMtdNs > 0 ? baseMtdNs : baseLyNs / 12) * dayFactor);
            lyTotalTransactions = Math.round((baseMtdTx > 0 ? baseMtdTx : baseLyTx / 12) * dayFactor);
          } else {
            const ytdFactor = Math.min(1, lyDateSet.size / 330);
            lyNetSales = Math.round(baseLyNs * ytdFactor);
            lyTotalTransactions = Math.round(baseLyTx * ytdFactor);
          }
        }
      } else {
        // Always prioritize actual History Sales records for LY year over imported spdLy column
        const lyStartISO = shiftYearISO(effStartISO, -1);
        const lyEndISO = shiftYearISO(effEndISO, -1);
        const lyDates = new Set<string>();
        let masehiLyNs = 0;
        let masehiLyStd = 0;
        dedupedAllPerf.forEach((r) => {
          const ns = resolvePerfNetSales(r);
          if (ns <= 0 && r.stdActual <= 0 && r.apcActual <= 0) return;
          if (!perfBranchSet.has(r.branchId)) return;
          if (r.dateISO >= lyStartISO && r.dateISO <= lyEndISO) {
            masehiLyNs += ns;
            masehiLyStd += r.stdActual;
            lyDates.add(r.dateISO);
          }
        });
        if (lyDates.size > 0) {
          lyNetSales = masehiLyNs;
          lyTotalTransactions = Math.round(masehiLyStd);
          lyWorkingDays = lyDates.size;
        } else if (hasLiveLyYearAnywhere) {
          lyNetSales = 0;
          lyTotalTransactions = 0;
        } else if (lyNetSales === 0) {
          const endYear = Number(effEndISO.slice(0, 4)) || 2026;
          const endMonth = Number(effEndISO.slice(5, 7)) || 11;
          const daysInCurrMonth = new Date(Date.UTC(endYear, endMonth, 0)).getUTCDate() || 30;
          const scopedHist = histBaselines.filter((h) => perfBranchSet.has(h.branchId));
          if (workingDays <= daysInCurrMonth && effStartISO.slice(0, 7) === effEndISO.slice(0, 7)) {
            const dayFactor = workingDays / daysInCurrMonth;
            const baseLyNs = scopedHist.reduce((s, h) => s + h.mtdLy1Ns, 0);
            const baseLyTx = scopedHist.reduce(
              (s, h) => s + (h.mtdLy1TxCount ?? Math.round(h.mtdLy1Ns / 262000)),
              0
            );
            lyNetSales = Math.round(baseLyNs * dayFactor);
            lyTotalTransactions = Math.round(baseLyTx * dayFactor);
          } else {
            const ytdFactor = Math.min(1, workingDays / 330);
            const baseLyNs = scopedHist.reduce((s, h) => s + h.ytd2025Ns, 0);
            const baseLyTx = scopedHist.reduce(
              (s, h) => s + (h.ytd2025TxCount ?? Math.round(h.ytd2025Ns / 262000)),
              0
            );
            lyNetSales = Math.round(baseLyNs * ytdFactor);
            lyTotalTransactions = Math.round(baseLyTx * ytdFactor);
          }
        }
      }

      const lySpd = lyNetSales / storeCount / lyWorkingDays;
      const lyStd = lyTotalTransactions / storeCount / lyWorkingDays;
      const lyApc = lyTotalTransactions > 0 ? lyNetSales / lyTotalTransactions : 0;

      const targetRefBranches = perfBranches.length > 0 ? perfBranches : scopeBranches;
      const { targetNetSales, targetSpd, targetStd, targetApc } = resolvePeriodTargetMetrics(
        targetRefBranches,
        dateBounds.startISO,
        dateBounds.endISO,
        workingDays,
        storeCount
      );

      return {
        storeCount,
        workingDays,
        netSales,
        prevNetSales: lmNetSales,
        salesDeltaPct: calcGrowth(netSales, lmNetSales) ?? 0,
        totalTransactions,
        prevTransactions: lmTotalTransactions,
        txDeltaPct: calcGrowth(std, lmStd) ?? 0,
        spd,
        std,
        apc,
        prevApc: lmApc,
        apcDeltaPct: calcGrowth(apc, lmApc) ?? 0,
        returCount: 0,
        targetNetSales,
        targetSpd,
        targetStd,
        targetApc,
        lyNetSales,
        lyTotalTransactions,
        lySpd,
        lyStd,
        lyApc,
        lmNetSales,
        lmTotalTransactions,
        lmSpd,
        lmStd,
        lmApc,
        nsGrowthLmPct: calcGrowth(netSales, lmNetSales),
        stdGrowthLmPct: calcGrowth(std, lmStd),
        apcGrowthLmPct: calcGrowth(apc, lmApc),
        spdGrowthLmPct: calcGrowth(spd, lmSpd),
        nsGrowthLyPct: calcGrowth(netSales, lyNetSales),
        stdGrowthLyPct: calcGrowth(std, lyStd),
        apcGrowthLyPct: calcGrowth(apc, lyApc),
        spdGrowthLyPct: calcGrowth(spd, lySpd),
        nsAchPct: calcAch(netSales, targetNetSales),
        stdAchPct: calcAch(std, targetStd),
        apcAchPct: calcAch(apc, targetApc),
        spdAchPct: calcAch(spd, targetSpd),
      };
    }

    const validTx = filteredTransactions.filter((t) => t.status !== 'Retur');
    const prevValidTx = previousTransactions.filter((t) => t.status !== 'Retur');

    const txBranchIds = new Set(validTx.map((t) => t.branchId));
    const allMasterTxBranchIds = new Set(
      transactions.filter((t) => t.status !== 'Retur').map((t) => t.branchId)
    );
    const activeBranches = isAllBranchesSelected(filters.selectedBranchId)
      ? txBranchIds.size > 0
        ? scopeBranches.filter((b) => txBranchIds.has(b.id))
        : allMasterTxBranchIds.size > 0
          ? scopeBranches.filter((b) => allMasterTxBranchIds.has(b.id))
          : scopeBranches
      : scopeBranches;
    const effectiveBranches = activeBranches.length > 0 ? activeBranches : scopeBranches;
    const scopeBranchIds = new Set(effectiveBranches.map((b) => b.id));
    const storeCount = Math.max(1, effectiveBranches.length);

    const distinctTxDates = Array.from(new Set(validTx.map((t) => t.dateISO))).sort();
    const workingDays =
      distinctTxDates.length > 0 ? distinctTxDates.length : Math.max(1, dateBounds.dayCount);
    const effectiveStartISO =
      distinctTxDates.length > 0 ? distinctTxDates[0] : dateBounds.startISO;
    const effectiveEndISO =
      distinctTxDates.length > 0 ? distinctTxDates[distinctTxDates.length - 1] : dateBounds.endISO;

    const endYear = Number(effectiveEndISO.slice(0, 4)) || 2026;
    const endMonth = Number(effectiveEndISO.slice(5, 7)) || 11;
    const daysInCurrMonth = new Date(Date.UTC(endYear, endMonth, 0)).getUTCDate() || 30;

    const getTxNetSalesDpp = (tx: Transaction) => resolveTransactionNetSalesDpp(tx);
    const dedupedValidTx = deduplicateTransactions(validTx);
    const dedupedPrevValidTx = deduplicateTransactions(prevValidTx);
    const netSales = dedupedValidTx.reduce((acc, t) => acc + getTxNetSalesDpp(t), 0);
    const prevNetSales = dedupedPrevValidTx.reduce((acc, t) => acc + getTxNetSalesDpp(t), 0);

    const totalTransactions = dedupedValidTx.length;
    const prevTransactionsCount = dedupedPrevValidTx.length;

    const spd = netSales / storeCount / workingDays;
    const std = totalTransactions / storeCount / workingDays;
    const apc = totalTransactions > 0 ? netSales / totalTransactions : 0;

    const prevApc = prevTransactionsCount > 0 ? prevNetSales / prevTransactionsCount : 0;

    const { targetNetSales, targetSpd, targetStd, targetApc } = resolvePeriodTargetMetrics(
      effectiveBranches,
      effectiveStartISO,
      effectiveEndISO,
      workingDays,
      storeCount
    );

    const lyStartISO = shiftYearISO(effectiveStartISO, -1);
    const lyEndISO = shiftYearISO(effectiveEndISO, -1);

    let lyLedgerTx: Transaction[] = [];
    const lyDateSetHijri = new Set<string>();

    if (calendarComparisonMode === 'hijriyah') {
      if (distinctTxDates.length > 0) {
        distinctTxDates.forEach((d) => {
          lyDateSetHijri.add(resolveMappedLyDate(d, hijriCalendarMap, 'hijriyah'));
        });
      } else {
        let cur = effectiveStartISO;
        let guard = 0;
        while (cur <= effectiveEndISO && guard < 400) {
          lyDateSetHijri.add(resolveMappedLyDate(cur, hijriCalendarMap, 'hijriyah'));
          cur = addDaysUTCISO(cur, 1);
          guard++;
        }
      }
      lyLedgerTx = transactions.filter(
        (tx) =>
          tx.status !== 'Retur' &&
          scopeBranchIds.has(tx.branchId) &&
          lyDateSetHijri.has(tx.dateISO)
      );
    } else {
      lyLedgerTx = transactions.filter(
        (tx) =>
          tx.status !== 'Retur' &&
          scopeBranchIds.has(tx.branchId) &&
          tx.dateISO >= lyStartISO &&
          tx.dateISO <= lyEndISO
      );
    }

    let lyNetSales = 0;
    let lyTotalTransactions = 0;
    let lyWorkingDays = workingDays;

    if (lyLedgerTx.length > 0) {
      lyNetSales = lyLedgerTx.reduce((s, t) => s + getTxNetSalesDpp(t), 0);
      lyTotalTransactions = lyLedgerTx.length;
      const lyDistinct = new Set(lyLedgerTx.map((t) => t.dateISO)).size;
      if (lyDistinct > 0) lyWorkingDays = lyDistinct;
    } else if (calendarComparisonMode === 'hijriyah') {
      const lyPerfMatched = canonicalPerfRecords.filter(
        (r) =>
          (resolvePerfNetSales(r) > 0 || r.stdActual > 0 || r.apcActual > 0) &&
          scopeBranchIds.has(r.branchId) &&
          lyDateSetHijri.has(r.dateISO)
      );
      if (lyPerfMatched.length > 0) {
        lyNetSales = lyPerfMatched.reduce((s, r) => s + resolvePerfNetSales(r), 0);
        lyTotalTransactions = Math.round(lyPerfMatched.reduce((s, r) => s + r.stdActual, 0));
        const lyDistinct = new Set(lyPerfMatched.map((r) => r.dateISO)).size;
        if (lyDistinct > 0) lyWorkingDays = lyDistinct;
      } else {
        const scopedHist = histBaselines.filter((h) => scopeBranchIds.has(h.branchId));
        const lyMonths = new Set(Array.from(lyDateSetHijri).map((d) => d.slice(0, 7)));
        const ytdFactor = Math.min(1, lyDateSetHijri.size / 330);
        const baseLyNs = scopedHist.reduce((s, h) => s + h.ytd2025Ns, 0);
        const baseLyTx = scopedHist.reduce(
          (s, h) => s + (h.ytd2025TxCount ?? Math.round(h.ytd2025Ns / 262000)),
          0
        );
        if (lyMonths.size <= 2 && workingDays <= daysInCurrMonth) {
          const dayFactor = workingDays / daysInCurrMonth;
          const baseMtdNs = scopedHist.reduce((s, h) => s + h.mtdLy1Ns, 0);
          const baseMtdTx = scopedHist.reduce(
            (s, h) => s + (h.mtdLy1TxCount ?? Math.round(h.mtdLy1Ns / 262000)),
            0
          );
          lyNetSales = Math.round((baseMtdNs > 0 ? baseMtdNs : baseLyNs / 12) * dayFactor);
          lyTotalTransactions = Math.round((baseMtdTx > 0 ? baseMtdTx : baseLyTx / 12) * dayFactor);
        } else {
          lyNetSales = Math.round(baseLyNs * ytdFactor);
          lyTotalTransactions = Math.round(baseLyTx * ytdFactor);
        }
      }
    } else {
      const scopedHist = histBaselines.filter((h) => scopeBranchIds.has(h.branchId));
      if (workingDays <= daysInCurrMonth && effectiveStartISO.slice(0, 7) === effectiveEndISO.slice(0, 7)) {
        const dayFactor = workingDays / daysInCurrMonth;
        const baseLyNs = scopedHist.reduce((s, h) => s + h.mtdLy1Ns, 0);
        const baseLyTx = scopedHist.reduce(
          (s, h) => s + (h.mtdLy1TxCount ?? Math.round(h.mtdLy1Ns / 262000)),
          0
        );
        lyNetSales = Math.round(baseLyNs * dayFactor);
        lyTotalTransactions = Math.round(baseLyTx * dayFactor);
      } else {
        const ytdFactor = Math.min(1, workingDays / 330);
        const baseLyNs = scopedHist.reduce((s, h) => s + h.ytd2025Ns, 0);
        const baseLyTx = scopedHist.reduce(
          (s, h) => s + (h.ytd2025TxCount ?? Math.round(h.ytd2025Ns / 262000)),
          0
        );
        lyNetSales = Math.round(baseLyNs * ytdFactor);
        lyTotalTransactions = Math.round(baseLyTx * ytdFactor);
      }
    }

    const lySpd = lyNetSales / storeCount / lyWorkingDays;
    const lyStd = lyTotalTransactions / storeCount / lyWorkingDays;
    const lyApc = lyTotalTransactions > 0 ? lyNetSales / lyTotalTransactions : 0;

    const isSameMonthRange =
      dateBounds.startISO.slice(0, 7) === dateBounds.endISO.slice(0, 7);
    let lmValidTx = prevValidTx.filter((t) => scopeBranchIds.has(t.branchId));
    let lmWorkingDays = workingDays;
    let lmStoreCount = storeCount;

    if (isSameMonthRange) {
      const lmStartISO = shiftMonthISO(dateBounds.startISO, -1);
      const lmEndISO = shiftMonthISO(dateBounds.endISO, -1);
      lmValidTx = transactions.filter(
        (tx) =>
          tx.status !== 'Retur' &&
          scopeBranchIds.has(tx.branchId) &&
          tx.dateISO >= lmStartISO &&
          tx.dateISO <= lmEndISO
      );
      const lmDistinct = new Set(lmValidTx.map((t) => t.dateISO)).size;
      const lmStoresDistinct = new Set(lmValidTx.map((t) => t.branchId)).size;
      lmWorkingDays = lmDistinct > 0 ? lmDistinct : workingDays;
      lmStoreCount = lmStoresDistinct > 0 ? lmStoresDistinct : storeCount;
    } else {
      const prevDistinct = new Set(lmValidTx.map((t) => t.dateISO)).size;
      const prevStoresDistinct = new Set(lmValidTx.map((t) => t.branchId)).size;
      lmWorkingDays = prevDistinct > 0 ? prevDistinct : workingDays;
      lmStoreCount = prevStoresDistinct > 0 ? prevStoresDistinct : storeCount;
    }

    const lmNetSales = lmValidTx.reduce((acc, t) => acc + getTxNetSalesDpp(t), 0);
    const lmTotalTransactions = lmValidTx.length;
    const lmSpd = lmNetSales / Math.max(1, lmStoreCount) / Math.max(1, lmWorkingDays);
    const lmStd = lmTotalTransactions / Math.max(1, lmStoreCount) / Math.max(1, lmWorkingDays);
    const lmApc = lmTotalTransactions > 0 ? lmNetSales / lmTotalTransactions : 0;

    const salesDeltaPct =
      prevNetSales > 0 ? ((netSales - prevNetSales) / prevNetSales) * 100 : 0;
    const txDeltaPct =
      prevTransactionsCount > 0
        ? ((totalTransactions - prevTransactionsCount) / prevTransactionsCount) * 100
        : 0;
    const apcDeltaPct = prevApc > 0 ? ((apc - prevApc) / prevApc) * 100 : 0;

    const returCount = filteredTransactions.filter((t) => t.status === 'Retur').length;

    return {
      storeCount,
      workingDays,
      netSales,
      prevNetSales,
      salesDeltaPct,
      totalTransactions,
      prevTransactions: prevTransactionsCount,
      txDeltaPct,
      spd,
      std,
      apc,
      prevApc,
      apcDeltaPct,
      returCount,
      targetNetSales,
      targetSpd,
      targetStd,
      targetApc,
      lyNetSales,
      lyTotalTransactions,
      lySpd,
      lyStd,
      lyApc,
      lmNetSales,
      lmTotalTransactions,
      lmSpd,
      lmStd,
      lmApc,
      nsGrowthLmPct: calcGrowth(netSales, lmNetSales),
      stdGrowthLmPct: calcGrowth(std, lmStd),
      apcGrowthLmPct: calcGrowth(apc, lmApc),
      spdGrowthLmPct: calcGrowth(spd, lmSpd),
      nsGrowthLyPct: calcGrowth(netSales, lyNetSales),
      stdGrowthLyPct: calcGrowth(std, lyStd),
      apcGrowthLyPct: calcGrowth(apc, lyApc),
      spdGrowthLyPct: calcGrowth(spd, lySpd),
      nsAchPct: calcAch(netSales, targetNetSales),
      stdAchPct: calcAch(std, targetStd),
      apcAchPct: calcAch(apc, targetApc),
      spdAchPct: calcAch(spd, targetSpd),
    };
  }, [
    usingImportedDailyPerf,
    filteredPerfRecords,
    canonicalPerfRecords,
    filteredTransactions,
    previousTransactions,
    accessibleBranches,
    filters.selectedBranchId,
    filters.searchQuery,
    dateBounds.dayCount,
    dateBounds.startISO,
    dateBounds.endISO,
    targetByBranchId,
    transactions,
    histBaselines,
    calendarComparisonMode,
    hijriCalendarMap,
    refreshVersion,
    masterTargetVersion,
  ]);

  const branchPerformance = useMemo<BranchPerformanceSummary[]>(() => {
    const activeBranches = filterBranchesBySelection(accessibleBranches, filters.selectedBranchId);

    const usePreAggregatedBranch =
      usingImportedDailyPerf && (!filters.searchQuery.trim() || filteredTransactions.length === 0);

    if (usePreAggregatedBranch) {
      const filteredByBranch = new Map<string, DailySalesPerfRecord[]>();
      filteredPerfRecords.forEach((r) => {
        const list = filteredByBranch.get(r.branchId);
        if (list) list.push(r);
        else filteredByBranch.set(r.branchId, [r]);
      });

      const globalLiveYears = new Set<number>();
      const allPerfByBranch = new Map<string, DailySalesPerfRecord[]>();
      canonicalPerfRecords.forEach((r) => {
        const ns = resolvePerfNetSales(r);
        if (ns <= 0 && r.stdActual <= 0 && r.apcActual <= 0) return;
        const yr = Number(r.dateISO.slice(0, 4));
        if (yr > 2000 && ns > 0) globalLiveYears.add(yr);
        const list = allPerfByBranch.get(r.branchId);
        if (list) list.push(r);
        else allPerfByBranch.set(r.branchId, [r]);
      });

      const targetList =
        isAllBranchesSelected(filters.selectedBranchId) && filteredByBranch.size > 0
          ? activeBranches.filter((b) => filteredByBranch.has(b.id))
          : activeBranches;

      return targetList.map((branch) => {
        const recs = filteredByBranch.get(branch.id) ?? [];
        const allBranchRecs = allPerfByBranch.get(branch.id) ?? [];
        const branchRecByDate = new Map<string, DailySalesPerfRecord>();
        allBranchRecs.forEach((r) => branchRecByDate.set(r.dateISO, r));

        const recDates = Array.from(new Set(recs.map((r) => r.dateISO))).sort();
        const brDays = Math.max(1, recDates.length);

        let netSales = 0;
        let stdSum = 0;
        let lmSales = 0;
        let lmTx = 0;
        let lySales = 0;
        let lyTx = 0;
        const lmSalesDates = new Set<string>();
        const lmTxDates = new Set<string>();

        recs.forEach((r) => {
          netSales += resolvePerfNetSales(r);
          stdSum += r.stdActual;

          const lmDateISO = shiftMonthISO(r.dateISO, -1);
          const lmRec = branchRecByDate.get(lmDateISO);
          const lmRecNs = lmRec ? resolvePerfNetSales(lmRec) : 0;
          const recLmSales = lmRecNs > 0 ? lmRecNs : r.spdLm;
          const recLmTx = (lmRec?.stdActual ?? 0) > 0 ? lmRec!.stdActual : r.stdLm;
          if (recLmSales > 0) {
            lmSales += recLmSales;
            lmSalesDates.add(lmRecNs > 0 ? lmDateISO : r.dateISO);
          }
          if (recLmTx > 0) {
            lmTx += recLmTx;
            lmTxDates.add((lmRec?.stdActual ?? 0) > 0 ? lmDateISO : r.dateISO);
          }

          if (r.source !== 'tx-aggregated' && r.spdLy > 0) {
            lySales += r.spdLy;
            lyTx += r.stdLy;
          }
        });

        const txCount = Math.round(stdSum);
        const spd = recs.length > 0 ? netSales / brDays : 0;
        const std = recs.length > 0 ? txCount / brDays : 0;
        const apc = txCount > 0 ? netSales / txCount : 0;

        const effStart = recDates[0] ?? dateBounds.startISO;
        const effEnd = recDates[recDates.length - 1] ?? dateBounds.endISO;
        const isSameMonth = dateBounds.startISO.slice(0, 7) === dateBounds.endISO.slice(0, 7);

        let lmSalesBrDays = lmSalesDates.size > 0 ? lmSalesDates.size : brDays;
        let lmTxBrDays = lmTxDates.size > 0 ? lmTxDates.size : brDays;

        if ((lmSales === 0 || lmTx === 0) && recs.length > 0) {
          const lmStartISO = isSameMonth
            ? shiftMonthISO(dateBounds.startISO, -1)
            : shiftDaysISO(dateBounds.startISO, -brDays);
          const lmEndISO = isSameMonth
            ? shiftMonthISO(dateBounds.endISO, -1)
            : shiftDaysISO(dateBounds.startISO, -1);

          const lmDates = new Set<string>();
          let fallbackLmSales = 0;
          let fallbackLmTx = 0;
          allBranchRecs.forEach((r) => {
            if (r.dateISO >= lmStartISO && r.dateISO <= lmEndISO) {
              fallbackLmSales += resolvePerfNetSales(r);
              fallbackLmTx += r.stdActual;
              lmDates.add(r.dateISO);
            }
          });
          if (lmSales === 0 && fallbackLmSales > 0) {
            lmSales = fallbackLmSales;
            if (lmDates.size > 0) lmSalesBrDays = lmDates.size;
          }
          if (lmTx === 0 && fallbackLmTx > 0) {
            lmTx = fallbackLmTx;
            if (lmDates.size > 0) lmTxBrDays = lmDates.size;
          }
        }

        let lyBrDays = brDays;
        const lyTargetYear = (Number(effEnd.slice(0, 4)) || 2026) - 1;
        const hasLiveLyYearAnywhere = globalLiveYears.has(lyTargetYear);

        if (calendarComparisonMode === 'hijriyah') {
          const lyDateSet = new Set<string>();
          recDates.forEach((d) => {
            lyDateSet.add(resolveMappedLyDate(d, hijriCalendarMap, 'hijriyah'));
          });
          const lyDatesFound = new Set<string>();
          let hijriLySales = 0;
          let hijriLyTx = 0;
          allBranchRecs.forEach((r) => {
            if (lyDateSet.has(r.dateISO)) {
              hijriLySales += resolvePerfNetSales(r);
              hijriLyTx += r.stdActual;
              lyDatesFound.add(r.dateISO);
            }
          });
          if (lyDatesFound.size > 0) {
            lySales = hijriLySales;
            lyTx = hijriLyTx;
            lyBrDays = lyDatesFound.size;
          } else if (hasLiveLyYearAnywhere) {
            lySales = 0;
            lyTx = 0;
          }
        } else if (recs.length > 0) {
          const lyStartISO = shiftYearISO(effStart, -1);
          const lyEndISO = shiftYearISO(effEnd, -1);
          const lyDatesFound = new Set<string>();
          let masehiLySales = 0;
          let masehiLyTx = 0;
          allBranchRecs.forEach((r) => {
            if (r.dateISO >= lyStartISO && r.dateISO <= lyEndISO) {
              masehiLySales += resolvePerfNetSales(r);
              masehiLyTx += r.stdActual;
              lyDatesFound.add(r.dateISO);
            }
          });
          if (lyDatesFound.size > 0) {
            lySales = masehiLySales;
            lyTx = masehiLyTx;
            lyBrDays = lyDatesFound.size;
          } else if (hasLiveLyYearAnywhere) {
            lySales = 0;
            lyTx = 0;
          } else if (lySales === 0) {
            const daysInEffMonth =
              new Date(
                Date.UTC(Number(effEnd.slice(0, 4)) || 2026, Number(effEnd.slice(5, 7)) || 11, 0)
              ).getUTCDate() || 30;
            const bHist = histBaselines.filter((h) => h.branchId === branch.id);
            const factor = brDays / daysInEffMonth;
            const baseLyNs = bHist.reduce((s, h) => s + h.mtdLy1Ns, 0);
            const baseLyTx = bHist.reduce(
              (s, h) => s + (h.mtdLy1TxCount ?? Math.round(h.mtdLy1Ns / 262000)),
              0
            );
            lySales = Math.round(baseLyNs * factor);
            lyTx = Math.round(baseLyTx * factor);
          }
        }

        const lmSpd = lmSales > 0 ? lmSales / Math.max(1, lmSalesBrDays) : 0;
        const lySpd = lyBrDays > 0 && lySales > 0 ? lySales / lyBrDays : 0;
        const lmStd = lmTx > 0 ? lmTx / Math.max(1, lmTxBrDays) : 0;
        const lyStd = lyBrDays > 0 && lyTx > 0 ? lyTx / lyBrDays : 0;
        const lmApc =
          lmStd > 0 && lmSpd > 0
            ? lmSpd / lmStd
            : lmTx > 0
              ? lmSales / lmTx
              : 0;
        const lyApc = lyTx > 0 ? lySales / lyTx : 0;

        const target = targetByBranchId.get(branch.id);
        const targetSpd = target?.dailySpdTarget ?? 3000000;
        const targetStd = target?.dailyStdTarget ?? 15;
        const targetApc = target?.apcTarget ?? 200000;
        const achievementPct = targetSpd > 0 ? (spd / targetSpd) * 100 : 0;

        return {
          branch,
          netSales,
          txCount,
          spd,
          std,
          apc,
          targetSpd,
          targetStd,
          targetApc,
          achievementPct,
          lmSpd,
          lySpd,
          lmStd,
          lyStd,
          lmApc,
          lyApc,
          spdGrowthLmPct: lmSpd > 0 ? ((spd - lmSpd) / lmSpd) * 100 : null,
          spdGrowthLyPct: lySpd > 0 ? ((spd - lySpd) / lySpd) * 100 : null,
        };
      });
    }

    const validFilteredTx = filteredTransactions.filter((tx) => tx.status !== 'Retur');
    const branchWithTxIds = new Set(validFilteredTx.map((tx) => tx.branchId));
    const targetBranches =
      isAllBranchesSelected(filters.selectedBranchId) && branchWithTxIds.size > 0
        ? activeBranches.filter((b) => branchWithTxIds.has(b.id))
        : activeBranches;

    const distinctRangeDates = Array.from(new Set(validFilteredTx.map((t) => t.dateISO))).sort();
    const effStart = distinctRangeDates[0] ?? dateBounds.startISO;
    const effEnd = distinctRangeDates[distinctRangeDates.length - 1] ?? dateBounds.endISO;
    const isSameMonth = dateBounds.startISO.slice(0, 7) === dateBounds.endISO.slice(0, 7);
    const daysInEffMonth =
      new Date(
        Date.UTC(Number(effEnd.slice(0, 4)) || 2026, Number(effEnd.slice(5, 7)) || 11, 0)
      ).getUTCDate() || 30;
    const lmStartISO = isSameMonth
      ? shiftMonthISO(dateBounds.startISO, -1)
      : shiftDaysISO(effStart, -kpiSummary.workingDays);
    const lmEndISO = isSameMonth
      ? shiftMonthISO(dateBounds.endISO, -1)
      : shiftDaysISO(effStart, -1);
    const lyStartISO = shiftYearISO(effStart, -1);
    const lyEndISO = shiftYearISO(effEnd, -1);

    return targetBranches.map((branch) => {
      const branchTx = validFilteredTx.filter((tx) => tx.branchId === branch.id);
      const brDistinctDates = new Set(branchTx.map((t) => t.dateISO)).size;
      const brDays = brDistinctDates > 0 ? brDistinctDates : Math.max(1, kpiSummary.workingDays);

      const getBranchTxDpp = (tx: Transaction) => resolveTransactionNetSalesDpp(tx);
      const dedupBranchTx = deduplicateTransactions(branchTx);
      const netSales = dedupBranchTx.reduce((sum, tx) => sum + getBranchTxDpp(tx), 0);
      const txCount = dedupBranchTx.length;
      const spd = dedupBranchTx.length > 0 ? netSales / brDays : 0;
      const std = dedupBranchTx.length > 0 ? txCount / brDays : 0;
      const apc = txCount > 0 ? netSales / txCount : 0;

      const lmBranchTx = transactions.filter(
        (tx) =>
          tx.branchId === branch.id &&
          tx.status !== 'Retur' &&
          tx.dateISO >= lmStartISO &&
          tx.dateISO <= lmEndISO
      );
      const lmDays = new Set(lmBranchTx.map((t) => t.dateISO)).size || brDays;
      const lmSales = lmBranchTx.reduce((s, t) => s + getBranchTxDpp(t), 0);
      const lmTx = lmBranchTx.length;
      const lmSpd = lmSales > 0 ? lmSales / lmDays : 0;
      const lmStd = lmTx > 0 ? lmTx / lmDays : 0;
      const lmApc = lmTx > 0 ? lmSales / lmTx : 0;

      let lyBranchTx: Transaction[] = [];
      const brLyHijriDates = new Set<string>();
      if (calendarComparisonMode === 'hijriyah') {
        const brDates = branchTx.map((t) => t.dateISO);
        if (brDates.length > 0) {
          brDates.forEach((d) =>
            brLyHijriDates.add(resolveMappedLyDate(d, hijriCalendarMap, 'hijriyah'))
          );
        } else {
          let cur = effStart;
          let guard = 0;
          while (cur <= effEnd && guard < 400) {
            brLyHijriDates.add(resolveMappedLyDate(cur, hijriCalendarMap, 'hijriyah'));
            cur = addDaysUTCISO(cur, 1);
            guard++;
          }
        }
        lyBranchTx = transactions.filter(
          (tx) =>
            tx.branchId === branch.id &&
            tx.status !== 'Retur' &&
            brLyHijriDates.has(tx.dateISO)
        );
      } else {
        lyBranchTx = transactions.filter(
          (tx) =>
            tx.branchId === branch.id &&
            tx.status !== 'Retur' &&
            tx.dateISO >= lyStartISO &&
            tx.dateISO <= lyEndISO
        );
      }
      let lySales = 0;
      let lyTx = 0;
      let lyDays = brDays;
      if (lyBranchTx.length > 0) {
        lySales = lyBranchTx.reduce((s, t) => s + getBranchTxDpp(t), 0);
        lyTx = lyBranchTx.length;
        lyDays = new Set(lyBranchTx.map((t) => t.dateISO)).size || brDays;
      } else {
        const bHist = histBaselines.filter((h) => h.branchId === branch.id);
        const factor = brDays / daysInEffMonth;
        const baseLyNs = bHist.reduce((s, h) => s + h.mtdLy1Ns, 0);
        const baseLyTx = bHist.reduce(
          (s, h) => s + (h.mtdLy1TxCount ?? Math.round(h.mtdLy1Ns / 262000)),
          0
        );
        lySales = Math.round(baseLyNs * factor);
        lyTx = Math.round(baseLyTx * factor);
      }
      const lySpd = lySales > 0 ? lySales / lyDays : 0;
      const lyStd = lyTx > 0 ? lyTx / lyDays : 0;
      const lyApc = lyTx > 0 ? lySales / lyTx : 0;

      const target = targetByBranchId.get(branch.id);
      const targetSpd = target?.dailySpdTarget ?? 3000000;
      const targetStd = target?.dailyStdTarget ?? 15;
      const targetApc = target?.apcTarget ?? 200000;
      const achievementPct = targetSpd > 0 ? (spd / targetSpd) * 100 : 0;

      return {
        branch,
        netSales,
        txCount,
        spd,
        std,
        apc,
        targetSpd,
        targetStd,
        targetApc,
        achievementPct,
        lmSpd,
        lySpd,
        lmStd,
        lyStd,
        lmApc,
        lyApc,
        spdGrowthLmPct: lmSpd > 0 ? ((spd - lmSpd) / lmSpd) * 100 : null,
        spdGrowthLyPct: lySpd > 0 ? ((spd - lySpd) / lySpd) * 100 : null,
      };
    });
  }, [
    accessibleBranches,
    targetByBranchId,
    filteredTransactions,
    usingImportedDailyPerf,
    filteredPerfRecords,
    canonicalPerfRecords,
    filters.selectedBranchId,
    filters.searchQuery,
    dateBounds.startISO,
    dateBounds.endISO,
    kpiSummary.workingDays,
    transactions,
    histBaselines,
    calendarComparisonMode,
    hijriCalendarMap,
    refreshVersion,
    masterTargetVersion,
  ]);

  // CRUD Implementations
  const addProduct = (product: Omit<Product, 'id'>) => {
    markIdbDirty('products');
    const newProd: Product = { ...product, id: `prd-${product.itemCode}-${Date.now()}` };
    setProducts((prev) => [newProd, ...prev]);
    pushToast(`Produk "${newProd.name}" (${newProd.itemCode}) berhasil ditambahkan`);
  };

  const updateProduct = (product: Product) => {
    markIdbDirty('products', 'dailyPerfRecords');
    const nextProducts = products.map((p) => (p.id === product.id ? product : p));
    setProducts(nextProducts);
    if (transactions.length > 0) {
      const now = new Date();
      const prevMonthStart = new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth() - 1, 1))
        .toISOString()
        .slice(0, 10);
      setDailyPerfRecords(
        syncTxAggregatedDailyPerf(transactions, dailyPerfRecords, nextProducts, branches, {
          preserveExistingGpBeforeISO: prevMonthStart,
        })
      );
    }
    pushToast(`Master Produk "${product.name}" diperbarui`);
  };

  const applyKkpPriceRevisions = (
    revisions: Array<{ itemCode: string; hpp?: number; price?: number }>
  ): number => {
    if (!revisions || revisions.length === 0) return 0;
    const revMap = new Map<string, { hpp?: number; price?: number }>();
    for (const r of revisions) {
      const ex = normalizeItemCodeExact(r.itemCode);
      const lo = normalizeItemCodeLoose(r.itemCode);
      if (ex) revMap.set(ex, r);
      if (lo) revMap.set(lo, r);
    }
    let updatedCount = 0;
    const nextProducts = products.map((p) => {
      const ex = normalizeItemCodeExact(p.itemCode);
      const lo = normalizeItemCodeLoose(p.itemCode);
      const rev = (ex && revMap.get(ex)) || (lo && revMap.get(lo));
      if (!rev) return p;
      const nextCost = rev.hpp !== undefined && rev.hpp > 0 ? rev.hpp : p.costPrice;
      const nextSell = rev.price !== undefined && rev.price > 0 ? rev.price : p.sellPrice;
      if (nextCost === p.costPrice && nextSell === p.sellPrice) return p;
      updatedCount++;
      return {
        ...p,
        costPrice: nextCost,
        sellPrice: nextSell,
      };
    });
    if (updatedCount === 0) return 0;

    markIdbDirty('products', 'dailyPerfRecords');
    latestProductsRef.current = nextProducts;
    setProducts(nextProducts);
    persistIdbNow('products', nextProducts);
    schedulePgDatasetSync('products', nextProducts, true);

    if (transactions.length > 0) {
      const prevPerf = latestDailyPerfRef.current;
      const nextPerf = syncTxAggregatedDailyPerf(
        transactions,
        prevPerf,
        nextProducts,
        branches,
        {
          ...(transactionsMetaRef.current.isPartial && transactionsMetaRef.current.loadedFromDateISO
            ? { preserveTxAggregatedBeforeISO: transactionsMetaRef.current.loadedFromDateISO }
            : {}),
          preserveExistingGpBeforeISO: getClosedMonthGpCutoffISO(),
        }
      );
      latestDailyPerfRef.current = nextPerf;
      persistIdbNow('dailyPerfRecords', nextPerf);
      syncDailyPerfDiff(prevPerf, nextPerf, false);
      setDailyPerfRecords(nextPerf);
    }
    return updatedCount;
  };

  const deleteProduct = (productId: string) => {
    markIdbDirty('products', 'itemTargets');
    const target = products.find((p) => p.id === productId);
    setProducts((prev) => prev.filter((p) => p.id !== productId));
    if (target) {
      const codeKey = target.itemCode.trim().toLowerCase();
      setItemTargets((prev) =>
        prev.filter((t) => t.itemCode.trim().toLowerCase() !== codeKey)
      );
    }
    pushToast(`Produk "${target?.name ?? ''}" dihapus dari Master Produk`, 'info');
  };

  const adjustStock = (
    productId: string,
    branchId: string,
    deltaOrAbsolute: number,
    mode: 'add' | 'set'
  ) => {
    markIdbDirty('products', 'dailyStockSnapshots');
    const targetProd = products.find((p) => p.id === productId);
    setProducts((prev) =>
      prev.map((p) => {
        if (p.id !== productId) return p;
        const current = p.stockByBranch[branchId] ?? 0;
        const nextVal = Math.max(0, mode === 'add' ? current + deltaOrAbsolute : deltaOrAbsolute);
        return {
          ...p,
          stockByBranch: {
            ...p.stockByBranch,
            [branchId]: nextVal,
          },
        };
      })
    );

    if (targetProd) {
      const current = targetProd.stockByBranch[branchId] ?? 0;
      const nextVal = Math.max(0, mode === 'add' ? current + deltaOrAbsolute : deltaOrAbsolute);
      setDailyStockSnapshots((prev) => {
        const filtered = prev.filter(
          (s) =>
            !(
              s.dateISO === REFERENCE_TODAY_ISO &&
              s.branchId === branchId &&
              s.itemCode.toLowerCase() === targetProd.itemCode.toLowerCase()
            )
        );
        return [
          ...filtered,
          {
            dateISO: REFERENCE_TODAY_ISO,
            branchId,
            itemCode: targetProd.itemCode,
            qty: nextVal,
          },
        ];
      });
    }
    pushToast('Stok produk berhasil diperbarui');
  };

  const addBranch = (branch: Omit<Branch, 'id'>) => {
    markIdbDirty('products');
    const newId = `br-${Date.now().toString(36)}`;
    const newBranch: Branch = { ...branch, id: newId };
    setBranches((prev) => [...prev, newBranch]);
    setTargets((prev) => [
      ...prev,
      { branchId: newId, dailySpdTarget: 2500000, dailyStdTarget: 12, apcTarget: 208000 },
    ]);
    setProducts((prev) =>
      prev.map((p) => ({
        ...p,
        stockByBranch: { ...p.stockByBranch, [newId]: 25 },
      }))
    );
    pushToast(`Outlet "${newBranch.name}" berhasil ditambahkan`);
  };

  const updateBranch = (branch: Branch) => {
    setBranches((prev) => prev.map((b) => (b.id === branch.id ? branch : b)));
    pushToast(`Outlet "${branch.name}" berhasil diperbarui`);
  };

  const deleteBranch = (branchId: string) => {
    if (branches.length <= 1) {
      pushToast('Minimal harus ada 1 outlet aktif', 'warning');
      return;
    }
    markIdbDirty('itemTargets', 'transactions', 'dailyStockSnapshots', 'dailyPerfRecords');
    const target = branches.find((b) => b.id === branchId);
    setBranches((prev) => prev.filter((b) => b.id !== branchId));
    setTargets((prev) => prev.filter((t) => t.branchId !== branchId));
    setItemTargets((prev) => prev.filter((t) => t.branchId !== branchId));
    setTransactions((prev) => prev.filter((tx) => tx.branchId !== branchId));
    setDailyStockSnapshots((prev) => prev.filter((s) => s.branchId !== branchId));
    setDailyPerfRecords((prev) => prev.filter((r) => r.branchId !== branchId));
    setHistBaselines((prev) => prev.filter((h) => h.branchId !== branchId));
    setAppUsers((prev) =>
      prev.map((u) => ({
        ...u,
        permissions: {
          ...u.permissions,
          allowedBranchIds: u.permissions.allowedBranchIds.filter((id) => id !== branchId),
        },
      }))
    );
    const selectedIds = parseSelectedBranchIds(filters.selectedBranchId);
    if (selectedIds.includes(branchId)) {
      const remainingIds = branches.filter((b) => b.id !== branchId).map((b) => b.id);
      setSelectedBranchId(
        encodeSelectedBranchIds(
          selectedIds.filter((id) => id !== branchId),
          remainingIds
        )
      );
    }
    pushToast(`Outlet "${target?.name ?? ''}" beserta datanya dihapus`, 'info');
  };

  const upsertTarget = (target: SalesTarget) => {
    setTargets((prev) => {
      const exists = prev.some((t) => t.branchId === target.branchId);
      if (exists) {
        return prev.map((t) => (t.branchId === target.branchId ? target : t));
      }
      return [...prev, target];
    });
    pushToast('Target SPD, STD & APC outlet disimpan');
  };

  const upsertItemTarget = (target: ItemTarget) => {
    markIdbDirty('itemTargets');
    setItemTargets((prev) => {
      const idx = prev.findIndex(
        (t) =>
          t.itemCode.toLowerCase() === target.itemCode.toLowerCase() &&
          t.branchId === target.branchId
      );
      if (idx >= 0) {
        const copy = [...prev];
        copy[idx] = target;
        return copy;
      }
      return [target, ...prev];
    });
    pushToast(`Target Item ${target.itemCode} & GM% disimpan`);
  };

  const syncDailyPerfDiff = useCallback(
    (
      prevPerf: DailySalesPerfRecord[],
      nextPerf: DailySalesPerfRecord[],
      forceReplace = false,
      deleteScope?: PgDatasetDeleteScope
    ) => {
      if (
        forceReplace ||
        (!deleteScope && !transactionsMetaRef.current.isPartial && nextPerf.length < prevPerf.length)
      ) {
        schedulePgDatasetSync('dailyPerfRecords', nextPerf, true);
        return;
      }
      const prevMap = new Map<string, DailySalesPerfRecord>();
      for (let i = 0; i < prevPerf.length; i++) {
        prevMap.set(prevPerf[i].id, prevPerf[i]);
      }
      const changed: DailySalesPerfRecord[] = [];
      for (let i = 0; i < nextPerf.length; i++) {
        const r = nextPerf[i];
        const old = prevMap.get(r.id);
        if (
          !old ||
          old.spdActual !== r.spdActual ||
          old.spdLm !== r.spdLm ||
          old.spdLy !== r.spdLy ||
          old.stdActual !== r.stdActual ||
          old.stdLm !== r.stdLm ||
          old.stdLy !== r.stdLy ||
          old.apcActual !== r.apcActual ||
          old.apcLm !== r.apcLm ||
          old.apcLy !== r.apcLy ||
          old.netSalesDpp !== r.netSalesDpp ||
          old.grossProfitActual !== r.grossProfitActual ||
          old.source !== r.source
        ) {
          changed.push(r);
        }
      }
      if (changed.length > 0 || deleteScope?.dates?.length) {
        schedulePgDatasetDelta('dailyPerfRecords', nextPerf, changed, deleteScope);
      } else {
        lastPgSyncedValueRef.current.dailyPerfRecords = nextPerf;
      }
    },
    [schedulePgDatasetSync, schedulePgDatasetDelta]
  );

  // Ask PostgreSQL to recompute daily_perf_records (including exact GP) across historical months
  // when Master Harga / Master Produk changes while transactions are partially hydrated in browser memory
  const recomputeServerDailyPerf = useCallback(
    async (months?: string[]) => {
      if (!dbConnected || !authUser) return;
      try {
        await waitForPgSyncIdle();
        const res = await apiFetch<{
          ok?: boolean;
          updatedCount?: number;
          dailyPerfRecords?: DailySalesPerfRecord[];
        }>('/api/workspace/recompute-daily-perf', {
          method: 'POST',
          body: JSON.stringify(months && months.length > 0 ? { months } : {}),
          silent: true,
          timeoutMs: 180_000,
        });
        if (res.ok && Array.isArray(res.data?.dailyPerfRecords)) {
          const freshPerf = deduplicateDailyPerfRecords(res.data.dailyPerfRecords);
          latestDailyPerfRef.current = freshPerf;
          lastPgSyncedValueRef.current.dailyPerfRecords = freshPerf;
          lastIdbWrittenRef.current.dailyPerfRecords = freshPerf;
          void idbSet('dailyPerfRecords', freshPerf);
          setDailyPerfRecords(freshPerf);
          setRefreshVersion((v) => v + 1);
          pushToastRef.current(
            `GP & performa harian (${(res.data.updatedCount ?? 0).toLocaleString('id-ID')} hari-toko) berhasil dihitung ulang dari Master Harga`,
            'success'
          );
        }
      } catch (err) {
        console.warn('[recomputeServerDailyPerf] Gagal hitung ulang GP di server:', err);
      }
    },
    [dbConnected, authUser, waitForPgSyncIdle]
  );

  // Bulk Import Handlers
  const importMasterProducts = (incoming: Product[], mode: 'merge' | 'replace' = 'merge') => {
    markIdbDirty('products', 'dailyPerfRecords');
    const existingByExact = new Map<string, Product>();
    const existingByLoose = new Map<string, Product>();
    for (let i = 0; i < products.length; i++) {
      const p = products[i];
      const k1 = normalizeItemCodeExact(p.sku || p.itemCode);
      const k2 = normalizeItemCodeExact(p.itemCode);
      const l1 = normalizeItemCodeLoose(p.sku || p.itemCode);
      const l2 = normalizeItemCodeLoose(p.itemCode);
      if (k1) existingByExact.set(k1, p);
      if (k2 && !existingByExact.has(k2)) existingByExact.set(k2, p);
      if (l1 && !existingByLoose.has(l1)) existingByLoose.set(l1, p);
      if (l2 && !existingByLoose.has(l2)) existingByLoose.set(l2, p);
    }

    const findExistingProduct = (p: Product): Product | undefined => {
      const k1 = normalizeItemCodeExact(p.sku || p.itemCode);
      const k2 = normalizeItemCodeExact(p.itemCode);
      const l1 = normalizeItemCodeLoose(p.sku || p.itemCode);
      const l2 = normalizeItemCodeLoose(p.itemCode);
      return (
        (k1 ? existingByExact.get(k1) : undefined) ??
        (k2 ? existingByExact.get(k2) : undefined) ??
        (l1 ? existingByLoose.get(l1) : undefined) ??
        (l2 ? existingByLoose.get(l2) : undefined)
      );
    };

    const mergeWithCrossMenuFields = (p: Product, existing?: Product): Product => {
      if (!existing) return p;
      const mergedDailyCost =
        p.dailyCostByDate || existing.dailyCostByDate
          ? { ...(existing.dailyCostByDate ?? {}), ...(p.dailyCostByDate ?? {}) }
          : undefined;
      const mergedDailySell =
        p.dailySellPriceByDate || existing.dailySellPriceByDate
          ? { ...(existing.dailySellPriceByDate ?? {}), ...(p.dailySellPriceByDate ?? {}) }
          : undefined;
      const mergedStock = { ...(existing.stockByBranch ?? {}), ...(p.stockByBranch ?? {}) };
      return {
        ...p,
        costPrice: p.costPrice > 0 ? p.costPrice : existing.costPrice,
        sellPrice: p.sellPrice > 0 ? p.sellPrice : existing.sellPrice,
        tag: p.tag && p.tag.trim() ? p.tag : existing.tag ?? '',
        stockByBranch: mergedStock,
        ...(mergedDailyCost ? { dailyCostByDate: mergedDailyCost } : {}),
        ...(mergedDailySell ? { dailySellPriceByDate: mergedDailySell } : {}),
      };
    };

    let nextProducts: Product[];
    const changedProducts: Product[] = [];
    if (mode === 'replace') {
      nextProducts = incoming.map((p) => mergeWithCrossMenuFields(p, findExistingProduct(p)));
    } else {
      const map = new Map<string, Product>();
      for (let i = 0; i < products.length; i++) {
        const p = products[i];
        map.set(normalizeItemCodeExact(p.sku || p.itemCode), p);
      }
      for (let i = 0; i < incoming.length; i++) {
        const p = incoming[i];
        const codeKey = normalizeItemCodeExact(p.sku || p.itemCode);
        const existing = map.get(codeKey) ?? findExistingProduct(p);
        const mergedProd = mergeWithCrossMenuFields(p, existing);
        map.set(codeKey, mergedProd);
        changedProducts.push(mergedProd);
      }
      nextProducts = Array.from(map.values());
    }
    latestProductsRef.current = nextProducts;
    persistIdbNow('products', nextProducts);
    if (mode === 'replace') {
      productDailyPricesPartialRef.current = false;
      schedulePgDatasetSync('products', nextProducts, true, true);
    } else {
      schedulePgDatasetDelta('products', nextProducts, changedProducts);
    }
    setProducts(nextProducts);
    if (transactions.length > 0) {
      if (dbConnected && transactionsMetaRef.current.isPartial) {
        window.setTimeout(() => {
          void recomputeServerDailyPerf();
        }, 300);
      } else {
        const txSnapshot = transactions;
        const perfSnapshot = dailyPerfRecords;
        const branchSnapshot = branches;
        window.setTimeout(() => {
          const now = new Date();
          const prevMonthStart = new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth() - 1, 1))
            .toISOString()
            .slice(0, 10);
          const nextPerf = syncTxAggregatedDailyPerf(
            txSnapshot,
            perfSnapshot,
            nextProducts,
            branchSnapshot,
            {
              ...(transactionsMetaRef.current.isPartial && transactionsMetaRef.current.loadedFromDateISO
                ? { preserveTxAggregatedBeforeISO: transactionsMetaRef.current.loadedFromDateISO }
                : {}),
              preserveExistingGpBeforeISO: prevMonthStart,
            }
          );
          latestDailyPerfRef.current = nextPerf;
          persistIdbNow('dailyPerfRecords', nextPerf);
          syncDailyPerfDiff(perfSnapshot, nextPerf, false);
          setDailyPerfRecords(nextPerf);
        }, 0);
      }
    }
    pushToast(
      `${incoming.length.toLocaleString('id-ID')} item Master Produk berhasil ${mode === 'replace' ? 'menggantikan data lama' : 'diupdate'}`
    );
  };

  const importTransactions = (
    incoming: Transaction[],
    mode: 'merge' | 'replace' = 'merge',
    autoCreatedProducts: Product[] = []
  ) => {
    markIdbDirty('transactions', 'dailyPerfRecords', ...(autoCreatedProducts.length > 0 ? ['products' as const] : []));

    let nextProducts = products;
    let addedProducts: Product[] = [];
    if (autoCreatedProducts.length > 0) {
      const existingCodes = new Set<string>();
      for (let i = 0; i < products.length; i++) {
        existingCodes.add(products[i].itemCode.trim().toLowerCase());
      }
      addedProducts = autoCreatedProducts.filter(
        (p) => !existingCodes.has(p.itemCode.trim().toLowerCase())
      );
      if (addedProducts.length > 0) {
        nextProducts = [...products, ...addedProducts];
        latestProductsRef.current = nextProducts;
        persistIdbNow('products', nextProducts);
        schedulePgDatasetDelta('products', nextProducts, addedProducts);
        setProducts(nextProducts);
      }
    }

    const uploadedDates = new Set<string>();
    const uploadedBranchIds = new Set<string>();
    let minIncomingDate = '';
    let maxIncomingDate = '';
    for (let i = 0; i < incoming.length; i++) {
      const t = incoming[i];
      if (t.dateISO) {
        uploadedDates.add(t.dateISO);
        if (!minIncomingDate || t.dateISO < minIncomingDate) minIncomingDate = t.dateISO;
        if (!maxIncomingDate || t.dateISO > maxIncomingDate) maxIncomingDate = t.dateISO;
      }
      uploadedBranchIds.add(t.branchId);
    }

    const multiBranch = uploadedBranchIds.size > 1;
    const map = new Map<string, Transaction>();
    if (mode === 'merge') {
      for (let i = 0; i < transactions.length; i++) {
        const t = transactions[i];
        const sameDate = uploadedDates.has(t.dateISO);
        const sameScope = multiBranch || uploadedBranchIds.has(t.branchId);
        // Refresh ONLY overlapping uploaded period (and branch if single-branch upload)
        if (sameDate && sameScope) continue;
        const key = buildTransactionDedupKey(t);
        if (key) map.set(key, t);
      }
    }
    const incomingDedupMap = new Map<string, Transaction>();
    for (let i = 0; i < incoming.length; i++) {
      const t = incoming[i];
      const key = buildTransactionDedupKey(t);
      if (key) {
        map.set(key, t);
        incomingDedupMap.set(key, t);
      }
    }
    const incomingDeduped = Array.from(incomingDedupMap.values());
    const nextList = Array.from(map.values()).sort((a, b) => {
      if (a.dateISO !== b.dateISO) return a.dateISO < b.dateISO ? 1 : -1;
      return a.timeStr < b.timeStr ? 1 : a.timeStr > b.timeStr ? -1 : 0;
    });

    latestTransactionsRef.current = nextList;
    persistIdbNow('transactions', nextList);
    if (mode === 'replace') {
      transactionsMetaRef.current.isPartial = false;
      transactionsMetaRef.current.loadedFromDateISO = '';
      setIsTransactionsPartial(false);
      setLoadedTxFromDateISO('');
      schedulePgDatasetSync('transactions', nextList, true, true);
    } else {
      schedulePgDatasetDelta('transactions', nextList, incomingDeduped, {
        dates: Array.from(uploadedDates),
        ...(!multiBranch && uploadedBranchIds.size > 0
          ? { branchIds: Array.from(uploadedBranchIds) }
          : {}),
      });
    }
    setTransactions(nextList);

    // Defer pre-aggregation one tick using latest refs so rapid uploads never merge stale snapshots
    window.setTimeout(() => {
      const prevPerf = latestDailyPerfRef.current;
      const nextPerf = syncTxAggregatedDailyPerf(
        latestTransactionsRef.current,
        deduplicateDailyPerfRecords(prevPerf),
        latestProductsRef.current,
        latestBranchesRef.current,
        mode === 'merge' && transactionsMetaRef.current.isPartial && transactionsMetaRef.current.loadedFromDateISO
          ? { preserveTxAggregatedBeforeISO: transactionsMetaRef.current.loadedFromDateISO }
          : undefined
      );
      latestDailyPerfRef.current = nextPerf;
      persistIdbNow('dailyPerfRecords', nextPerf);
      syncDailyPerfDiff(prevPerf, nextPerf, mode === 'replace');
      setDailyPerfRecords(nextPerf);
    }, 0);

    if (incoming.length > 0 && maxIncomingDate) {
      let maxExistingDate = '';
      for (let i = 0; i < transactions.length; i++) {
        if (transactions[i].dateISO > maxExistingDate) maxExistingDate = transactions[i].dateISO;
      }
      // Only auto-switch customDateRange if uploaded period is current/newer than existing data
      if (!maxExistingDate || maxIncomingDate >= maxExistingDate.slice(0, 4) + '-01-01') {
        const targetMonthKey = maxIncomingDate.slice(0, 7);
        let rangeStart = '';
        let rangeEnd = '';
        for (let i = 0; i < nextList.length; i++) {
          const d = nextList[i].dateISO;
          if (d.slice(0, 7) === targetMonthKey) {
            if (!rangeStart || d < rangeStart) rangeStart = d;
            if (!rangeEnd || d > rangeEnd) rangeEnd = d;
          }
        }
        setCustomDateRange(rangeStart || minIncomingDate, rangeEnd || maxIncomingDate);
      }
    }

    const autoProdNote =
      autoCreatedProducts.length > 0
        ? ` · +${autoCreatedProducts.length} produk baru dipetakan via Subcategory`
        : '';
    pushToast(
      mode === 'replace'
        ? `${incoming.length.toLocaleString('id-ID')} transaksi menggantikan data lama${autoProdNote}`
        : `${incoming.length.toLocaleString('id-ID')} transaksi (${uploadedDates.size} hari) di-refresh; periode lainnya dipertahankan${autoProdNote}`
    );
  };

  const importTargets = (
    incomingItems: ItemTarget[],
    incomingBranches: SalesTarget[],
    mode: 'merge' | 'replace' = 'merge'
  ) => {
    if (incomingItems.length > 0 || mode === 'replace') {
      markIdbDirty('itemTargets');
      let nextItems: ItemTarget[];
      if (mode === 'replace') {
        nextItems = incomingItems;
        schedulePgDatasetSync('itemTargets', nextItems, true);
      } else {
        const map = new Map<string, ItemTarget>();
        itemTargets.forEach((t) => map.set(`${t.itemCode.toLowerCase()}::${t.branchId}`, t));
        incomingItems.forEach((t) => map.set(`${t.itemCode.toLowerCase()}::${t.branchId}`, t));
        nextItems = Array.from(map.values());
        schedulePgDatasetDelta('itemTargets', nextItems, incomingItems);
      }
      persistIdbNow('itemTargets', nextItems);
      setItemTargets(nextItems);
    }
    if (incomingBranches.length > 0) {
      setTargets(incomingBranches);
    }
    pushToast(
      `Import target selesai (${incomingItems.length} item target & ${incomingBranches.length} target SPD outlet)`
    );
  };

  const importDailyStock = (
    incomingSnapshots: DailyStockSnapshot[],
    mode: 'merge' | 'replace' = 'merge',
    options?: { isOosReport?: boolean }
  ) => {
    const isOosOnlyImport =
      Boolean(options?.isOosReport) ||
      (incomingSnapshots.length > 0 && incomingSnapshots.every((s) => Boolean(s.isOosReport)));
    markIdbDirty('dailyStockSnapshots', ...(isOosOnlyImport ? [] : (['products'] as const)));
    const uploadedDates = new Set<string>();
    const uploadedBranchIds = new Set<string>();
    for (let i = 0; i < incomingSnapshots.length; i++) {
      uploadedDates.add(incomingSnapshots[i].dateISO);
      uploadedBranchIds.add(incomingSnapshots[i].branchId);
    }

    const map = new Map<string, DailyStockSnapshot>();
    const latestByKey = new Map<string, DailyStockSnapshot>();
    const recordLatest = (s: DailyStockSnapshot, lowerCode: string) => {
      const key = `${s.branchId}::${lowerCode}`;
      const existing = latestByKey.get(key);
      if (!existing || s.dateISO >= existing.dateISO) {
        latestByKey.set(key, s);
      }
    };

    if (mode === 'merge') {
      for (let i = 0; i < dailyStockSnapshots.length; i++) {
        const s = dailyStockSnapshots[i];
        const sameDate = uploadedDates.has(s.dateISO);
        const sameBranch = uploadedBranchIds.size === 0 || uploadedBranchIds.has(s.branchId);
        if (sameDate && sameBranch) {
          // For OOS-only report imports, preserve positive-stock snapshots (used by Report DSI)
          if (isOosOnlyImport && !s.isOosReport && s.qty > 0) {
            const lowerCode = s.itemCode.toLowerCase();
            map.set(`${s.dateISO}::${s.branchId}::${lowerCode}`, s);
            recordLatest(s, lowerCode);
          }
          continue;
        }
        const lowerCode = s.itemCode.toLowerCase();
        map.set(`${s.dateISO}::${s.branchId}::${lowerCode}`, s);
        recordLatest(s, lowerCode);
      }
    }
    const incomingDedupMap = new Map<string, DailyStockSnapshot>();
    for (let i = 0; i < incomingSnapshots.length; i++) {
      const s = incomingSnapshots[i];
      const lowerCode = s.itemCode.toLowerCase();
      const k = `${s.dateISO}::${s.branchId}::${lowerCode}`;
      map.set(k, s);
      incomingDedupMap.set(k, s);
      recordLatest(s, lowerCode);
    }
    const incomingDeduped = Array.from(incomingDedupMap.values());
    const nextSnapshots = Array.from(map.values());

    persistIdbNow('dailyStockSnapshots', nextSnapshots);
    if (mode === 'replace') {
      schedulePgDatasetSync('dailyStockSnapshots', nextSnapshots, true);
    } else {
      schedulePgDatasetDelta('dailyStockSnapshots', nextSnapshots, incomingDeduped, {
        dates: Array.from(uploadedDates),
        ...(uploadedBranchIds.size > 0 ? { branchIds: Array.from(uploadedBranchIds) } : {}),
        ...(isOosOnlyImport ? { oosOnly: true } : {}),
      });
    }
    setDailyStockSnapshots(nextSnapshots);

    // Only sync current products.stockByBranch on full daily stock imports (not OOS-only historical reports)
    if (!isOosOnlyImport) {
      const branchIds = branches.map((b) => b.id);
      const changedProducts: Product[] = [];
      const nextProductsForStock = products.map((p) => {
        const lowerCode = p.itemCode.toLowerCase();
        let changed = false;
        let nextStock: Record<string, number> | null = null;
        for (let b = 0; b < branchIds.length; b++) {
          const bid = branchIds[b];
          const snap = latestByKey.get(`${bid}::${lowerCode}`);
          const targetVal = snap ? snap.qty : mode === 'replace' ? 0 : undefined;
          if (targetVal !== undefined && p.stockByBranch[bid] !== targetVal) {
            if (!nextStock) nextStock = { ...p.stockByBranch };
            nextStock[bid] = targetVal;
            changed = true;
          }
        }
        if (changed && nextStock) {
          const updated = { ...p, stockByBranch: nextStock };
          changedProducts.push(updated);
          return updated;
        }
        return p;
      });
      if (changedProducts.length > 0) {
        latestProductsRef.current = nextProductsForStock;
        persistIdbNow('products', nextProductsForStock);
        schedulePgDatasetDelta('products', nextProductsForStock, changedProducts);
        setProducts(nextProductsForStock);
      }
    }

    pushToast(
      isOosOnlyImport
        ? `${incomingDeduped.length.toLocaleString('id-ID')} baris data OOS (${uploadedDates.size} tanggal · ${uploadedBranchIds.size} toko) berhasil diimpor`
        : mode === 'replace'
          ? `${incomingSnapshots.length.toLocaleString('id-ID')} baris stok harian menggantikan data lama`
          : `${incomingSnapshots.length.toLocaleString('id-ID')} baris stok (${uploadedDates.size} tanggal) di-refresh; tanggal lainnya dipertahankan`
    );
  };

  const importDailySalesPerformance = (
    incomingRecords: DailySalesPerfRecord[],
    discoveredBranches: Branch[],
    mode: 'merge' | 'replace' = 'merge'
  ) => {
    markIdbDirty('dailyPerfRecords', ...(discoveredBranches.length > 0 ? ['products' as const] : []));
    let nextBranches = branches;
    let nextProducts = products;
    const changedProductsForBranches: Product[] = [];

    if (discoveredBranches.length > 0) {
      const existingBranchIds = new Set(branches.map((b) => b.id));
      const toAdd = discoveredBranches.filter((b) => !existingBranchIds.has(b.id));
      if (toAdd.length > 0) {
        nextBranches = [...branches, ...toAdd];
        setBranches(nextBranches);
      }
      setTargets((prev) => {
        const existingIds = new Set(prev.map((t) => t.branchId));
        const newTargets: SalesTarget[] = [];
        discoveredBranches.forEach((b) => {
          if (existingIds.has(b.id)) return;
          const recs = incomingRecords.filter((r) => r.branchId === b.id);
          const avgSpd =
            recs.length > 0
              ? Math.round(recs.reduce((s, r) => s + r.spdActual, 0) / recs.length)
              : 10000000;
          const avgStd =
            recs.length > 0
              ? Math.max(1, Math.round(recs.reduce((s, r) => s + r.stdActual, 0) / recs.length))
              : 30;
          const avgApc = avgStd > 0 ? Math.round(avgSpd / avgStd) : 300000;
          newTargets.push({
            branchId: b.id,
            dailySpdTarget: avgSpd > 0 ? avgSpd : 10000000,
            dailyStdTarget: avgStd,
            apcTarget: avgApc,
          });
        });
        return newTargets.length > 0 ? [...prev, ...newTargets] : prev;
      });
      nextProducts = products.map((p) => {
        let changed = false;
        let nextStock: Record<string, number> | null = null;
        discoveredBranches.forEach((b) => {
          if (p.stockByBranch[b.id] === undefined) {
            if (!nextStock) nextStock = { ...p.stockByBranch };
            nextStock[b.id] = 20;
            changed = true;
          }
        });
        if (changed && nextStock) {
          const updated = { ...p, stockByBranch: nextStock };
          changedProductsForBranches.push(updated);
          return updated;
        }
        return p;
      });
      if (changedProductsForBranches.length > 0) {
        latestProductsRef.current = nextProducts;
        persistIdbNow('products', nextProducts);
        schedulePgDatasetDelta('products', nextProducts, changedProductsForBranches);
        setProducts(nextProducts);
      }
    }

    const prevPerf = latestDailyPerfRef.current;
    const prevByKey = new Map<string, DailySalesPerfRecord>();
    prevPerf.forEach((r) => {
      const k = buildDailyPerfDedupKey(r);
      if (k) prevByKey.set(k, r.id === k ? r : { ...r, id: k });
    });

    const nonZeroIncoming = incomingRecords
      .filter((r) => r.spdActual > 0 || r.stdActual > 0 || r.apcActual > 0)
      .map((r) => {
        const canonicalId = buildDailyPerfDedupKey(r) || r.id;
        return { ...r, id: canonicalId, source: 'imported' as const };
      });
    const uploadedDates = new Set(nonZeroIncoming.map((r) => r.dateISO));
    const uploadedBranchIds = new Set(nonZeroIncoming.map((r) => r.branchId));

    const round2Local = (v: number) => Math.round((v + Number.EPSILON) * 100) / 100;

    // Non-destructive merge: preserve existing verified Net Sales DPP & Gross Profit (e.g. 2024/2025 Master Sales)
    // when importing partial SPD/STD/APC files (such as STD-only pivot sheets).
    const mergedBase = (() => {
      const map = new Map<string, DailySalesPerfRecord>();
      if (mode === 'merge') {
        prevByKey.forEach((r, key) => {
          if (r.spdActual <= 0 && r.stdActual <= 0 && r.apcActual <= 0 && !(r.netSalesDpp && r.netSalesDpp > 0)) {
            return;
          }
          map.set(key, r);
        });
      }

      nonZeroIncoming.forEach((inc) => {
        const key = buildDailyPerfDedupKey(inc);
        if (!key) return;
        const existing = mode === 'merge' ? prevByKey.get(key) : undefined;
        if (!existing) {
          map.set(key, inc.id === key ? inc : { ...inc, id: key });
          return;
        }

        const existingDpp =
          typeof existing.netSalesDpp === 'number' &&
          Number.isFinite(existing.netSalesDpp) &&
          existing.netSalesDpp > 0
            ? existing.netSalesDpp
            : undefined;
        const existingGp =
          typeof existing.grossProfitActual === 'number' &&
          Number.isFinite(existing.grossProfitActual)
            ? existing.grossProfitActual
            : undefined;

        const finalSpd =
          existingDpp !== undefined
            ? existingDpp
            : inc.spdActual > 0
              ? inc.spdActual
              : existing.spdActual;
        const finalStd = inc.stdActual > 0 ? inc.stdActual : existing.stdActual;
        const finalApc =
          inc.apcActual > 0
            ? inc.apcActual
            : finalStd > 0 && finalSpd > 0
              ? round2Local(finalSpd / finalStd)
              : existing.apcActual;

        const finalSpdLm = inc.spdLm > 0 ? inc.spdLm : existing.spdLm;
        const finalSpdLy = inc.spdLy > 0 ? inc.spdLy : existing.spdLy;
        const finalStdLm = inc.stdLm > 0 ? inc.stdLm : existing.stdLm;
        const finalStdLy = inc.stdLy > 0 ? inc.stdLy : existing.stdLy;
        const finalApcLm = inc.apcLm > 0 ? inc.apcLm : existing.apcLm;
        const finalApcLy = inc.apcLy > 0 ? inc.apcLy : existing.apcLy;

        map.set(key, {
          ...existing,
          ...inc,
          id: key,
          source: 'imported' as const,
          siteName: existing.siteName || inc.siteName,
          dayLabel: existing.dayLabel || inc.dayLabel,
          spdActual: finalSpd,
          stdActual: finalStd,
          apcActual: finalApc,
          spdLm: finalSpdLm,
          spdLy: finalSpdLy,
          stdLm: finalStdLm,
          stdLy: finalStdLy,
          apcLm: finalApcLm,
          apcLy: finalApcLy,
          spdGrowthLmPct: inc.spdGrowthLmPct ?? existing.spdGrowthLmPct,
          spdGrowthLyPct: inc.spdGrowthLyPct ?? existing.spdGrowthLyPct,
          stdGrowthLmPct: inc.stdGrowthLmPct ?? existing.stdGrowthLmPct,
          stdGrowthLyPct: inc.stdGrowthLyPct ?? existing.stdGrowthLyPct,
          apcGrowthLmPct: inc.apcGrowthLmPct ?? existing.apcGrowthLmPct,
          apcGrowthLyPct: inc.apcGrowthLyPct ?? existing.apcGrowthLyPct,
          ...(existingDpp !== undefined ? { netSalesDpp: existingDpp } : {}),
          ...(existingGp !== undefined ? { grossProfitActual: existingGp } : {}),
        });
      });

      return Array.from(map.values());
    })();

    const nextRecords = syncTxAggregatedDailyPerf(
      latestTransactionsRef.current,
      mergedBase,
      nextProducts,
      nextBranches,
      mode === 'merge' && transactionsMetaRef.current.isPartial && transactionsMetaRef.current.loadedFromDateISO
        ? { preserveTxAggregatedBeforeISO: transactionsMetaRef.current.loadedFromDateISO }
        : undefined
    );
    latestDailyPerfRef.current = nextRecords;

    persistIdbNow('dailyPerfRecords', nextRecords);
    syncDailyPerfDiff(
      prevPerf,
      nextRecords,
      mode === 'replace',
      undefined
    );
    setDailyPerfRecords(nextRecords);

    if (nonZeroIncoming.length > 0) {
      const sortedIncomingDates = Array.from(uploadedDates).sort();
      const latestIncomingDate = sortedIncomingDates[sortedIncomingDates.length - 1];
      const latestExistingDate = prevPerf.reduce(
        (max, r) => (r.dateISO > max ? r.dateISO : max),
        ''
      );
      const shouldJumpRange =
        !latestExistingDate || latestIncomingDate.slice(0, 4) >= latestExistingDate.slice(0, 4);

      if (shouldJumpRange) {
        const targetMonthKey = latestIncomingDate.slice(0, 7);
        const sameMonthDates = Array.from(
          new Set(
            nextRecords
              .map((r) => r.dateISO)
              .filter((d) => d.slice(0, 7) === targetMonthKey)
          )
        ).sort();
        const rangeStart = sameMonthDates[0] ?? sortedIncomingDates[0];
        const rangeEnd = sameMonthDates[sameMonthDates.length - 1] ?? latestIncomingDate;
        setCustomDateRange(rangeStart, rangeEnd);
        setSelectedBranchId('all');
      }
    }

    pushToast(
      mode === 'replace'
        ? `${nonZeroIncoming.length} baris SPD, STD & APC menggantikan data lama`
        : `${nonZeroIncoming.length} baris SPD/STD/APC (${uploadedDates.size} hari${discoveredBranches.length > 0 ? ` · +${discoveredBranches.length} outlet baru` : ''}) di-refresh; periode lain tetap dipertahankan`
    );
  };

  const importMasterPrices = useCallback(
    (
      rows: Array<{
        itemCode: string;
        productName?: string;
        costPrice: number;
        sellPrice: number;
        dailyValuesByDate?: Record<string, number>;
        dailyCostByDate?: Record<string, number>;
        dailySellPriceByDate?: Record<string, number>;
      }>,
      options?: { mode?: 'merge' | 'replace'; targetMetric?: 'hpp' | 'price' | 'both' }
    ): number => {
      if (rows.length === 0) return 0;
      const mode = options?.mode ?? 'merge';
      const targetMetric = options?.targetMetric ?? 'both';

      markIdbDirty('products');
      markIdbDirty('dailyPerfRecords');

      type IncomingHargaRow = (typeof rows)[number];
      const byExact = new Map<string, IncomingHargaRow>();
      const byLoose = new Map<string, IncomingHargaRow>();
      rows.forEach((r) => {
        const exact = normalizeItemCodeExact(r.itemCode);
        const loose = normalizeItemCodeLoose(r.itemCode);
        if (exact) byExact.set(exact, r);
        if (loose) byLoose.set(loose, r);
      });

      const getLatestDateVal = (map?: Record<string, number>): number => {
        if (!map) return 0;
        const keys = Object.keys(map).filter((k) => (map[k] ?? 0) > 0);
        if (keys.length === 0) return 0;
        keys.sort();
        return map[keys[keys.length - 1]] ?? 0;
      };

      const matchedIncomingExact = new Set<string>();
      const changedProducts: Product[] = [];
      let updatedCount = 0;

      const nextProducts: Product[] = products.map((p) => {
        const k1 = normalizeItemCodeExact(p.sku || p.itemCode);
        const k2 = normalizeItemCodeExact(p.itemCode);
        const l1 = normalizeItemCodeLoose(p.sku || p.itemCode);
        const l2 = normalizeItemCodeLoose(p.itemCode);
        const match =
          (k1 ? byExact.get(k1) : undefined) ??
          (k2 ? byExact.get(k2) : undefined) ??
          (l1 ? byLoose.get(l1) : undefined) ??
          (l2 ? byLoose.get(l2) : undefined);

        if (!match) {
          if (mode === 'replace') {
            if (targetMetric === 'hpp' && p.dailyCostByDate) {
              const copy = { ...p };
              delete copy.dailyCostByDate;
              changedProducts.push(copy);
              return copy;
            }
            if (targetMetric === 'price' && p.dailySellPriceByDate) {
              const copy = { ...p };
              delete copy.dailySellPriceByDate;
              changedProducts.push(copy);
              return copy;
            }
          }
          return p;
        }

        const matchExactKey = normalizeItemCodeExact(match.itemCode);
        if (matchExactKey) matchedIncomingExact.add(matchExactKey);
        updatedCount++;

        const incomingDailyCost =
          targetMetric === 'hpp'
            ? match.dailyValuesByDate ?? match.dailyCostByDate
            : targetMetric === 'both'
              ? match.dailyCostByDate
              : undefined;
        const incomingDailySell =
          targetMetric === 'price'
            ? match.dailyValuesByDate ?? match.dailySellPriceByDate
            : targetMetric === 'both'
              ? match.dailySellPriceByDate
              : undefined;

        const nextDailyCost = incomingDailyCost
          ? mode === 'replace'
            ? { ...incomingDailyCost }
            : { ...(p.dailyCostByDate ?? {}), ...incomingDailyCost }
          : p.dailyCostByDate;

        const nextDailySell = incomingDailySell
          ? mode === 'replace'
            ? { ...incomingDailySell }
            : { ...(p.dailySellPriceByDate ?? {}), ...incomingDailySell }
          : p.dailySellPriceByDate;

        const latestDailyCost = getLatestDateVal(nextDailyCost);
        const latestDailySell = getLatestDateVal(nextDailySell);

        const nextCostPrice =
          targetMetric === 'price'
            ? p.costPrice
            : latestDailyCost > 0
              ? latestDailyCost
              : match.costPrice > 0
                ? match.costPrice
                : p.costPrice;

        const nextSellPrice =
          targetMetric === 'hpp'
            ? p.sellPrice
            : latestDailySell > 0
              ? latestDailySell
              : match.sellPrice > 0
                ? match.sellPrice
                : p.sellPrice;

        const updatedProd: Product = {
          ...p,
          costPrice: nextCostPrice,
          sellPrice: nextSellPrice,
          ...(nextDailyCost && Object.keys(nextDailyCost).length > 0
            ? { dailyCostByDate: nextDailyCost }
            : {}),
          ...(nextDailySell && Object.keys(nextDailySell).length > 0
            ? { dailySellPriceByDate: nextDailySell }
            : {}),
        };
        changedProducts.push(updatedProd);
        return updatedProd;
      });

      // Preserve unmatched SKUs from uploaded Avg Cost / Price file so they appear in Daftar Harga & GM%
      const nowStamp = Date.now();
      let addedCount = 0;
      rows.forEach((r, idx) => {
        const exactKey = normalizeItemCodeExact(r.itemCode);
        if (!exactKey || matchedIncomingExact.has(exactKey)) return;

        const dailyCostObj =
          targetMetric === 'hpp'
            ? r.dailyValuesByDate ?? r.dailyCostByDate
            : targetMetric === 'both'
              ? r.dailyCostByDate
              : undefined;
        const dailySellObj =
          targetMetric === 'price'
            ? r.dailyValuesByDate ?? r.dailySellPriceByDate
            : targetMetric === 'both'
              ? r.dailySellPriceByDate
              : undefined;

        const costVal =
          targetMetric === 'price'
            ? 0
            : getLatestDateVal(dailyCostObj) || r.costPrice || 0;
        const sellVal =
          targetMetric === 'hpp'
            ? 0
            : getLatestDateVal(dailySellObj) || r.sellPrice || 0;

        const addedProd: Product = {
          id: `prd-harga-${r.itemCode}-${nowStamp}-${idx}`,
          itemCode: r.itemCode,
          sku: r.itemCode,
          name: r.productName?.trim() || r.itemCode,
          dept: 'LAINNYA',
          subdept: 'LAINNYA',
          category: 'LAINNYA',
          subcategory: 'LAINNYA',
          baseUom: 'PC',
          costPrice: costVal,
          sellPrice: sellVal,
          ...(dailyCostObj && Object.keys(dailyCostObj).length > 0
            ? { dailyCostByDate: { ...dailyCostObj } }
            : {}),
          ...(dailySellObj && Object.keys(dailySellObj).length > 0
            ? { dailySellPriceByDate: { ...dailySellObj } }
            : {}),
          minStock: 10,
          tag: '',
          status: 'Active',
          stockByBranch: {},
        };
        nextProducts.push(addedProd);
        changedProducts.push(addedProd);
        addedCount++;
      });

      latestProductsRef.current = nextProducts;
      persistIdbNow('products', nextProducts);
      schedulePgDatasetDelta('products', nextProducts, changedProducts);
      setProducts(nextProducts);
      if (transactions.length > 0 || (dbConnected && transactionsMetaRef.current.isPartial)) {
        // Collect all affected YYYY-MM months from the uploaded price rows so PostgreSQL recomputes GP
        // even for historical months (e.g. Jan-Jul 2026) not loaded in browser RAM
        const uploadedMonthsSet = new Set<string>();
        for (let i = 0; i < rows.length; i++) {
          const r = rows[i];
          const maps = [r.dailyValuesByDate, r.dailyCostByDate];
          for (let m = 0; m < maps.length; m++) {
            const mp = maps[m];
            if (!mp) continue;
            const keys = Object.keys(mp);
            for (let k = 0; k < keys.length; k++) {
              if (/^\d{4}-\d{2}/.test(keys[k])) {
                uploadedMonthsSet.add(keys[k].slice(0, 7));
              }
            }
          }
        }
        const affectedMonths = Array.from(uploadedMonthsSet).sort();

        if (dbConnected && transactionsMetaRef.current.isPartial) {
          window.setTimeout(() => {
            void recomputeServerDailyPerf(affectedMonths.length > 0 ? affectedMonths : undefined);
          }, 350);
        } else {
          const txSnapshot = transactions;
          const branchSnapshot = branches;
          window.setTimeout(() => {
            const now = new Date();
            const prevMonthStart = new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth() - 1, 1))
              .toISOString()
              .slice(0, 10);
            const prevPerf = latestDailyPerfRef.current;
            const nextPerf = syncTxAggregatedDailyPerf(
              txSnapshot,
              prevPerf,
              nextProducts,
              branchSnapshot,
              {
                ...(transactionsMetaRef.current.isPartial && transactionsMetaRef.current.loadedFromDateISO
                  ? { preserveTxAggregatedBeforeISO: transactionsMetaRef.current.loadedFromDateISO }
                  : {}),
                preserveExistingGpBeforeISO: prevMonthStart,
              }
            );
            latestDailyPerfRef.current = nextPerf;
            persistIdbNow('dailyPerfRecords', nextPerf);
            syncDailyPerfDiff(prevPerf, nextPerf, false);
            setDailyPerfRecords(nextPerf);
          }, 0);
        }
      }
      const totalApplied = updatedCount + addedCount;
      pushToast(
        `Master Harga (${targetMetric === 'price' ? 'Price / Harga Jual' : targetMetric === 'hpp' ? 'Avg Cost / HPP' : 'HPP & Harga Jual'}) diterapkan untuk ${totalApplied.toLocaleString('id-ID')} SKU`
      );
      return totalApplied;
    },
    [
      markIdbDirty,
      persistIdbNow,
      schedulePgDatasetDelta,
      syncDailyPerfDiff,
      recomputeServerDailyPerf,
      dbConnected,
      products,
      transactions,
      branches,
    ]
  );

  const returnToLauncher = useCallback(() => {
    setPendingNavTarget({ moduleId: null, nodeId: null, menuKey: 'menu-utama' });
    startNavTransition(() => {
      setActiveModule(null);
      setActiveNavId(null);
      setActiveMenuRaw('menu-utama');
    });
  }, []);

  const selectNavNode = useCallback(
    (moduleId: MainModuleId, nodeId: string) => {
      const node = findNavNodeById(moduleId, nodeId);
      setPendingNavTarget({ moduleId, nodeId, menuKey: node?.targetMenu ?? 'menu-utama' });
      startNavTransition(() => {
        setActiveModule(moduleId);
        setActiveNavId(nodeId);
        if (!node) return;
        if (node.targetMenu) {
          if (node.targetMenu === 'master' && node.masterTab) {
            setMasterShortcut({
              tab: node.masterTab,
              scope: node.masterScope ?? 'all',
              importKind: node.importKind,
              nonce: Date.now(),
            });
          }
          setActiveMenuRaw(node.targetMenu);
        } else {
          setActiveMenuRaw('menu-utama');
        }
      });
    },
    []
  );

  const setActiveMenu = useCallback((menu: MenuKey) => {
    if (menu === 'menu-utama') {
      setPendingNavTarget({ moduleId: null, nodeId: null, menuKey: 'menu-utama' });
      startNavTransition(() => {
        setActiveModule(null);
        setActiveNavId(null);
        setActiveMenuRaw('menu-utama');
      });
      return;
    }
    if (menu === 'seting') {
      setPendingNavTarget({ moduleId: 'master', nodeId: 'seting', menuKey: 'seting' });
      startNavTransition(() => {
        setActiveModule('master');
        setActiveNavId('seting');
        setActiveMenuRaw('seting');
      });
      return;
    }
    const match = findNavByTargetMenu(menu);
    setPendingNavTarget({
      moduleId: match?.moduleId ?? null,
      nodeId: match?.node.id ?? null,
      menuKey: menu,
    });
    startNavTransition(() => {
      if (match) {
        setActiveModule(match.moduleId);
        setActiveNavId(match.node.id);
        if (match.node.targetMenu === 'master' && match.node.masterTab) {
          setMasterShortcut({
            tab: match.node.masterTab,
            scope: match.node.masterScope ?? 'all',
            importKind: match.node.importKind,
            nonce: Date.now(),
          });
        }
      }
      setActiveMenuRaw(menu);
    });
  }, []);

  const navigateToMasterImport = (kind: ImportKind = 'customer-invoices') => {
    if (kind === 'master-harga') {
      setPendingNavTarget({ moduleId: 'master', nodeId: 'mst-harga', menuKey: 'master' });
      startNavTransition(() => {
        setActiveModule('master');
        setActiveNavId('mst-harga');
        setActiveMenuRaw('master');
      });
      return;
    }
    if (kind === 'master-member') {
      setPendingNavTarget({ moduleId: 'master', nodeId: 'mst-member', menuKey: 'master' });
      startNavTransition(() => {
        setActiveModule('master');
        setActiveNavId('mst-member');
        setActiveMenuRaw('master');
      });
      return;
    }
    if (kind === 'master-social-media') {
      setPendingNavTarget({ moduleId: 'master', nodeId: 'mst-social-media', menuKey: 'master' });
      startNavTransition(() => {
        setActiveModule('master');
        setActiveNavId('mst-social-media');
        setActiveMenuRaw('master');
      });
      return;
    }
    if (kind === 'master-event-cs') {
      setPendingNavTarget({ moduleId: 'master', nodeId: 'mst-event-cs', menuKey: 'master' });
      startNavTransition(() => {
        setActiveModule('master');
        setActiveNavId('mst-event-cs');
        setActiveMenuRaw('master');
      });
      return;
    }
    if (kind === 'master-tag-product') {
      setPendingNavTarget({ moduleId: 'master', nodeId: 'mst-tag-product', menuKey: 'master' });
      startNavTransition(() => {
        setActiveModule('master');
        setActiveNavId('mst-tag-product');
        setActiveMenuRaw('master');
      });
      return;
    }

    const targetNodeId =
      kind === 'daily-stock' || kind === 'oos-report'
        ? 'mst-stok'
        : kind === 'master-product' || kind === 'targets'
          ? 'mst-product'
          : 'mst-sales';
    const targetScope: MasterScope =
      kind === 'daily-stock' || kind === 'oos-report'
        ? 'stok'
        : kind === 'master-product' || kind === 'targets'
          ? 'product'
          : 'sales';

    setPendingNavTarget({ moduleId: 'master', nodeId: targetNodeId, menuKey: 'master' });
    startNavTransition(() => {
      setMasterShortcut({
        tab: 'import',
        scope: targetScope,
        importKind: kind,
        nonce: Date.now(),
      });
      setActiveModule('master');
      setActiveNavId(targetNodeId);
      setActiveMenuRaw('master');
    });
  };

  // Sync in-app menu navigation with Browser History (Back/Forward arrows in top-left of browser)
  // so clicking the browser Back button returns to the previous dashboard menu instead of leaving the app.
  const navHistoryInitRef = useRef(false);
  const isPopStateNavRef = useRef(false);
  const lastNavHistoryKeyRef = useRef('');

  useEffect(() => {
    if (typeof window === 'undefined') return;
    const navKey = `${activeModule ?? ''}::${activeNavId ?? ''}::${activeMenu}`;
    const buildHash = (mod: MainModuleId | null, navId: string | null, menu: MenuKey): string => {
      if (menu === 'seting') return '#/seting';
      if (!mod && menu === 'menu-utama') return '#/menu-utama';
      if (mod && navId) return `#/${mod}/${navId}`;
      if (mod) return `#/${mod}`;
      return `#/${menu}`;
    };
    const statePayload = {
      __mdmktNav: true as const,
      activeModule,
      activeNavId,
      activeMenu,
    };
    const targetHash = buildHash(activeModule, activeNavId, activeMenu);

    if (!navHistoryInitRef.current) {
      navHistoryInitRef.current = true;
      lastNavHistoryKeyRef.current = navKey;
      try {
        window.history.replaceState(statePayload, '', targetHash);
      } catch {
        // ignore restricted history environments
      }
      return;
    }

    if (isPopStateNavRef.current) {
      isPopStateNavRef.current = false;
      lastNavHistoryKeyRef.current = navKey;
      return;
    }

    if (navKey === lastNavHistoryKeyRef.current) return;
    lastNavHistoryKeyRef.current = navKey;
    try {
      window.history.pushState(statePayload, '', targetHash);
    } catch {
      // ignore restricted history environments
    }
  }, [activeModule, activeNavId, activeMenu]);

  useEffect(() => {
    if (typeof window === 'undefined') return;
    const handlePopState = (event: PopStateEvent) => {
      const st = event.state as {
        __mdmktNav?: boolean;
        activeModule?: MainModuleId | null;
        activeNavId?: string | null;
        activeMenu?: MenuKey;
      } | null;

      if (st && st.__mdmktNav) {
        const nextMod = st.activeModule ?? null;
        const nextNav = st.activeNavId ?? null;
        const nextMenu = st.activeMenu ?? 'menu-utama';
        isPopStateNavRef.current = true;
        lastNavHistoryKeyRef.current = `${nextMod ?? ''}::${nextNav ?? ''}::${nextMenu}`;
        setPendingNavTarget({ moduleId: nextMod, nodeId: nextNav, menuKey: nextMenu });
        startNavTransition(() => {
          setActiveModule(nextMod);
          setActiveNavId(nextNav);
          if (nextMod && nextNav) {
            const node = findNavNodeById(nextMod, nextNav);
            if (node?.targetMenu === 'master' && node.masterTab) {
              setMasterShortcut({
                tab: node.masterTab,
                scope: node.masterScope ?? 'all',
                importKind: node.importKind,
                nonce: Date.now(),
              });
            }
          }
          setActiveMenuRaw(nextMenu);
        });
        return;
      }

      // Fallback if user hits Back onto a non-tagged hash entry inside the app
      const hash = window.location.hash.replace(/^#\/?/, '').trim();
      if (!hash || hash === 'menu-utama') {
        isPopStateNavRef.current = true;
        lastNavHistoryKeyRef.current = '::::menu-utama';
        setPendingNavTarget({ moduleId: null, nodeId: null, menuKey: 'menu-utama' });
        startNavTransition(() => {
          setActiveModule(null);
          setActiveNavId(null);
          setActiveMenuRaw('menu-utama');
        });
      }
    };

    window.addEventListener('popstate', handlePopState);
    return () => window.removeEventListener('popstate', handlePopState);
  }, []);

  // Keep latest dataset refs for Auto-Backup execution without stale closures
  const latestBackupDatasetsRef = useRef<{
    allData: RetailBackupDatasets;
    brandName: string;
    username: string;
    fullName: string;
  }>({
    allData: {
      transactions,
      dailyPerfRecords,
      dailyStockSnapshots,
      products,
      branches,
      targets,
      itemTargets,
      histBaselines,
      hijriCalendar,
      uploadLogs,
    },
    brandName: settings.storeBrandName,
    username: currentUser?.username ?? 'admin',
    fullName: currentUser?.fullName ?? settings.ownerName,
  });
  latestBackupDatasetsRef.current = {
    allData: {
      transactions,
      dailyPerfRecords,
      dailyStockSnapshots,
      products,
      branches,
      targets,
      itemTargets,
      histBaselines,
      hijriCalendar,
      uploadLogs,
    },
    brandName: settings.storeBrandName,
    username: currentUser?.username ?? 'admin',
    fullName: currentUser?.fullName ?? settings.ownerName,
  };

  const updateAutoBackupConfig = useCallback(
    async (patch: Partial<AutoBackupConfig>, options?: { silent?: boolean }) => {
      const merged: AutoBackupConfig = {
        ...autoBackupConfigRef.current,
        ...patch,
      };
      setAutoBackupConfig(merged);
      autoBackupConfigRef.current = merged;
      const res = await persistAutoBackupConfig(merged, options);
      setAutoBackupConfig(res.config);
      autoBackupConfigRef.current = res.config;
      if (res.resolvedFolderPath) {
        setAutoBackupServerPath(res.resolvedFolderPath);
      }
      return res;
    },
    []
  );

  const triggerAutoBackup = useCallback(
    async (trigger: AutoBackupTrigger, note?: string): Promise<AutoBackupExecutionResult> => {
      if (autoBackupRunningRef.current) {
        return {
          ok: false,
          fileName: '',
          sizeBytes: 0,
          savedToServer: false,
          savedToBrowserFolder: false,
          savedToIdb: false,
          error: 'Proses auto backup sedang berjalan.',
        };
      }
      autoBackupRunningRef.current = true;
      setIsAutoBackingUp(true);
      try {
        const snap = latestBackupDatasetsRef.current;
        const cfg = autoBackupConfigRef.current;
        const result = await executeAutoBackup({
          allData: snap.allData,
          brandName: snap.brandName,
          createdBy: { username: snap.username, fullName: snap.fullName },
          trigger,
          note,
          config: cfg,
        });

        if (result.ok) {
          const nowISO = new Date().toISOString();
          const todayLocal = getLocalDateISO();
          const patch: Partial<AutoBackupConfig> = {
            lastAutoBackupAtISO: nowISO,
            lastAutoBackupFileName: result.fileName,
            lastAutoBackupTrigger: trigger,
            ...(trigger === 'scheduled' ? { lastScheduledDateISO: todayLocal } : {}),
          };
          await updateAutoBackupConfig(patch, { silent: trigger !== 'manual' });
          if (result.serverFolderPath) {
            setAutoBackupServerPath(result.serverFolderPath);
          }

          const destParts: string[] = [];
          if (result.savedToBrowserFolder && result.browserFolderName) {
            destParts.push(`Folder "${result.browserFolderName}"`);
          }
          if (result.savedToServer) {
            destParts.push('Folder Lokal Server');
          }
          if (destParts.length === 0 && result.savedToIdb) {
            destParts.push('Pemulihan Browser');
          }
          const prefix =
            trigger === 'upload'
              ? 'Auto Backup pasca upload tersimpan'
              : trigger === 'scheduled'
                ? 'Auto Backup harian tersimpan'
                : 'Backup cepat tersimpan';
          pushToast(`${prefix} ke ${destParts.join(' + ')}`, 'info');
        } else {
          pushToast('Auto Backup gagal dijalankan. Cek pengaturan folder backup.', 'warning');
        }
        return result;
      } finally {
        autoBackupRunningRef.current = false;
        setIsAutoBackingUp(false);
      }
    },
    [pushToast, updateAutoBackupConfig]
  );

  // Daily Auto-Backup Scheduler (checks local clock every 30s)
  useEffect(() => {
    if (!authUser || !autoBackupConfig.dailyScheduleEnabled) return;

    const checkSchedule = () => {
      const cfg = autoBackupConfigRef.current;
      if (!cfg.dailyScheduleEnabled || autoBackupRunningRef.current) return;
      const todayISO = getLocalDateISO();
      if (cfg.lastScheduledDateISO === todayISO) return;
      const nowHHMM = getLocalTimeHHMM();
      if (nowHHMM >= cfg.scheduleTime) {
        // Optimistically stamp today's schedule date to prevent duplicate firing
        autoBackupConfigRef.current = { ...cfg, lastScheduledDateISO: todayISO };
        void triggerAutoBackup('scheduled', `Jadwal Harian ${cfg.scheduleTime}`);
      }
    };

    const initialTimer = window.setTimeout(checkSchedule, 6000);
    const interval = window.setInterval(checkSchedule, 30000);
    return () => {
      window.clearTimeout(initialTimer);
      window.clearInterval(interval);
    };
  }, [authUser, autoBackupConfig.dailyScheduleEnabled, autoBackupConfig.scheduleTime, triggerAutoBackup]);

  const recordUploadLog = (
    input: Omit<
      UploadLogEntry,
      'id' | 'uploadedAtISO' | 'uploadedByUsername' | 'uploadedByName'
    >
  ) => {
    const newEntry: UploadLogEntry = {
      id: `upl-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
      fileName: input.fileName,
      importKind: input.importKind,
      importMode: input.importMode,
      uploadedAtISO: new Date().toISOString(),
      uploadedByUsername: currentUser?.username ?? 'system',
      uploadedByName: currentUser?.fullName ?? 'System',
      rowCount: input.rowCount,
      coveredDates: Array.from(new Set(input.coveredDates)).sort().slice(0, 400),
      branchLabels: Array.from(new Set(input.branchLabels)).slice(0, 30),
      summaryText: input.summaryText,
    };
    const prevLogs = latestUploadLogsRef.current;
    const nextLogs = [newEntry, ...prevLogs].slice(0, 200);
    latestUploadLogsRef.current = nextLogs;
    schedulePgDatasetDelta('uploadLogs', nextLogs, [newEntry]);
    setUploadLogs(nextLogs);

    // Automatically create a server-side recovery backup AFTER PostgreSQL sync finishes (never competing with upload)
    if (autoBackupConfigRef.current.enabledOnUpload) {
      pendingUploadBackupNotesRef.current.push(`${input.importKind} (${input.fileName})`);
      if (postUploadBackupTimerRef.current) {
        window.clearTimeout(postUploadBackupTimerRef.current);
      }
      postUploadBackupTimerRef.current = window.setTimeout(() => {
        postUploadBackupTimerRef.current = null;
        void (async () => {
          await waitForPgSyncIdle();
          const notes = pendingUploadBackupNotesRef.current.splice(0);
          const noteStr = notes.slice(-3).join(', ');
          await triggerAutoBackup('upload', noteStr || input.fileName);
        })();
      }, 1200);
    }
  };

  const ensureFullProductDailyPrices = useCallback(async () => {
    if (!dbConnected || !authUser) return;
    if (!productDailyPricesPartialRef.current) return;
    if (fullProductPricesPromiseRef.current) {
      await fullProductPricesPromiseRef.current;
      return;
    }
    const loadPromise = (async () => {
      const res = await apiFetch<{
        ok?: boolean;
        pricesByProductId?: Record<
          string,
          { c?: Record<string, number>; s?: Record<string, number> }
        >;
      }>('/api/workspace/product-daily-prices', {
        silent: true,
        timeoutMs: 60_000,
      });
      if (!res.ok || !res.data?.pricesByProductId) return;
      const byId = res.data.pricesByProductId;
      productDailyPricesPartialRef.current = false;
      const currentProducts = latestProductsRef.current;
      let changed = false;
      const hydratedProducts = currentProducts.map((p) => {
        const entry = byId[p.id];
        if (!entry) return p;
        changed = true;
        return {
          ...p,
          ...(entry.c
            ? { dailyCostByDate: { ...entry.c, ...(p.dailyCostByDate ?? {}) } }
            : {}),
          ...(entry.s
            ? { dailySellPriceByDate: { ...entry.s, ...(p.dailySellPriceByDate ?? {}) } }
            : {}),
        };
      });
      if (changed) {
        latestProductsRef.current = hydratedProducts;
        lastPgSyncedValueRef.current.products = hydratedProducts;
        lastIdbWrittenRef.current.products = hydratedProducts;
        setProducts(hydratedProducts);
      }
    })().finally(() => {
      fullProductPricesPromiseRef.current = null;
    });
    fullProductPricesPromiseRef.current = loadPromise;
    await loadPromise;
  }, [dbConnected, authUser]);

  const deleteUploadLog = (logId: string) => {
    setUploadLogs((prev) => prev.filter((item) => item.id !== logId));
    pushToast('Catatan riwayat upload dihapus', 'info');
  };

  const clearUploadLogs = () => {
    setUploadLogs([]);
    pushToast('Seluruh riwayat upload file dikosongkan', 'info');
  };

  const updateSettings = (partial: Partial<AppSettings>) => {
    setSettings((prev) => ({ ...prev, ...partial }));
    pushToast('Pengaturan toko disimpan');
  };

  const saveBranchesAsDefaultTemplate = useCallback(async () => {
    const normalizedBranches = normalizeBranchCategories(branches);
    const payload: StoredDefaultBranchesTemplate = {
      savedAtISO: new Date().toISOString(),
      branches: normalizedBranches,
    };
    try {
      localStorage.setItem(STORAGE_KEYS.defaultBranchesTemplate, JSON.stringify(payload));
    } catch {}
    await idbSet('default_branches_template', payload);
    if (dbConnected) {
      await apiFetch('/api/reports/config/default_branches_template', {
        method: 'PUT',
        body: JSON.stringify({ data: payload }),
      });
    }
    setDefaultBranchesSavedAtISO(payload.savedAtISO);
    const tokoCount = normalizedBranches.filter((b) => (b.category ?? 'Toko') === 'Toko').length;
    const whCount = normalizedBranches.filter((b) => b.category === 'Warehouse').length;
    pushToast(
      `Template default Master Toko disimpan (${tokoCount} Toko, ${whCount} Warehouse)`
    );
  }, [branches, dbConnected, pushToast]);

  const saveCurrentDataAsDefault = useCallback(async () => {
    const normalizedBranches = normalizeBranchCategories(branches);
    const savedAtISO = new Date().toISOString();
    const meta: AppDefaultSnapshotMeta = {
      savedAtISO,
      savedByName: currentUser?.fullName ?? settings.ownerName ?? 'Admin',
      branchCount: normalizedBranches.length,
      productCount: products.length,
      txCount: transactions.length,
      perfCount: dailyPerfRecords.length,
      stockCount: dailyStockSnapshots.length,
      itemTargetCount: itemTargets.length,
    };
    const snapshot: StoredAppDefaultSnapshot = {
      meta,
      settings,
      calendarComparisonMode,
      branches: normalizedBranches,
      targets,
      products,
      itemTargets,
      transactions,
      dailyStockSnapshots,
      dailyPerfRecords,
      histBaselines,
      hijriCalendar,
      uploadLogs,
      tagRules: readTagProductRules(),
      groupBudgets: readGroupGmBudgets(),
      masterSubmenuDatasets: {
        'master-member': readStoredMasterDataset('master-member'),
        'master-social-media': readStoredMasterDataset('master-social-media'),
        'master-event-cs': readStoredMasterDataset('master-event-cs'),
      },
    };
    const branchTemplate: StoredDefaultBranchesTemplate = {
      savedAtISO,
      branches: normalizedBranches,
    };

    await Promise.all([
      idbSet('app_default_snapshot', snapshot),
      idbSet('default_branches_template', branchTemplate),
    ]);
    try {
      localStorage.setItem(STORAGE_KEYS.defaultSnapshotMeta, JSON.stringify(meta));
      localStorage.setItem(STORAGE_KEYS.defaultBranchesTemplate, JSON.stringify(branchTemplate));
    } catch {}

    if (dbConnected) {
      await Promise.all([
        apiFetch('/api/reports/config/app_default_snapshot', {
          method: 'PUT',
          body: JSON.stringify({ data: snapshot }),
        }),
        apiFetch('/api/reports/config/app_default_snapshot_meta', {
          method: 'PUT',
          body: JSON.stringify({ data: meta }),
        }),
        apiFetch('/api/reports/config/default_branches_template', {
          method: 'PUT',
          body: JSON.stringify({ data: branchTemplate }),
        }),
      ]);
    }

    setDefaultSnapshotMeta(meta);
    setDefaultBranchesSavedAtISO(savedAtISO);
    pushToast(
      `Semua data aktif disimpan sebagai Data Default Aplikasi (${products.length.toLocaleString('id-ID')} produk · ${transactions.length.toLocaleString('id-ID')} transaksi · ${normalizedBranches.length} toko/warehouse)`
    );
  }, [
    branches,
    calendarComparisonMode,
    currentUser?.fullName,
    dailyPerfRecords,
    dailyStockSnapshots,
    dbConnected,
    hijriCalendar,
    histBaselines,
    itemTargets,
    products,
    pushToast,
    settings,
    targets,
    transactions,
    uploadLogs,
  ]);

  const resetAllData = () => {
    void (async () => {
      markIdbDirty('products', 'itemTargets', 'transactions', 'dailyStockSnapshots', 'dailyPerfRecords');

      // Prefer user-saved application default snapshot (IndexedDB first, then PostgreSQL)
      let savedSnapshot = await idbGet<StoredAppDefaultSnapshot>('app_default_snapshot');
      if (!savedSnapshot && dbConnected) {
        const res = await apiFetch<{ data?: StoredAppDefaultSnapshot | null }>(
          '/api/reports/config/app_default_snapshot'
        );
        if (res.ok && res.data?.data) {
          savedSnapshot = res.data.data;
        }
      }

      if (savedSnapshot && Array.isArray(savedSnapshot.branches)) {
        const restoredBranches = normalizeBranchCategories(savedSnapshot.branches);
        const restoredProducts = savedSnapshot.products ?? [];
        const restoredTargets = savedSnapshot.targets ?? [];
        const restoredItemTargets = savedSnapshot.itemTargets ?? [];
        const restoredTx = savedSnapshot.transactions ?? [];
        const restoredSnaps = savedSnapshot.dailyStockSnapshots ?? [];
        const restoredPerf = savedSnapshot.dailyPerfRecords ?? [];
        const restoredHist = savedSnapshot.histBaselines ?? [];
        const restoredHijri =
          savedSnapshot.hijriCalendar ?? generateHijriCalendarRange(2023, 2028, 0);
        const restoredLogs = savedSnapshot.uploadLogs ?? [];
        const restoredSettings = savedSnapshot.settings ?? INITIAL_SETTINGS;
        const restoredMode = savedSnapshot.calendarComparisonMode ?? 'masehi';

        if (dbConnected) {
          Object.assign(lastPgSyncedValueRef.current, {
            settings: restoredSettings,
            calendarComparisonMode: restoredMode,
            branches: restoredBranches,
            products: restoredProducts,
            targets: restoredTargets,
            itemTargets: restoredItemTargets,
            transactions: restoredTx,
            dailyStockSnapshots: restoredSnaps,
            dailyPerfRecords: restoredPerf,
            histBaselines: restoredHist,
            hijriCalendar: restoredHijri,
            uploadLogs: restoredLogs,
          });
          void apiFetch('/api/workspace/reset', {
            method: 'POST',
            body: JSON.stringify({
              settings: restoredSettings,
              calendarComparisonMode: restoredMode,
              branches: restoredBranches,
              products: restoredProducts,
              targets: restoredTargets,
              itemTargets: restoredItemTargets,
              transactions: restoredTx,
              dailyStockSnapshots: restoredSnaps,
              dailyPerfRecords: restoredPerf,
              histBaselines: restoredHist,
              hijriCalendar: restoredHijri,
              uploadLogs: restoredLogs,
            }),
          });
        }
        persistIdbNow('products', restoredProducts);
        persistIdbNow('itemTargets', restoredItemTargets);
        persistIdbNow('transactions', restoredTx);
        persistIdbNow('dailyStockSnapshots', restoredSnaps);
        persistIdbNow('dailyPerfRecords', restoredPerf);

        setBranches(restoredBranches);
        setProducts(restoredProducts);
        setTargets(restoredTargets);
        setItemTargets(restoredItemTargets);
        setTransactions(restoredTx);
        setDailyStockSnapshots(restoredSnaps);
        setDailyPerfRecords(restoredPerf);
        setHistBaselines(restoredHist);
        setHijriCalendar(restoredHijri);
        setUploadLogs(restoredLogs);
        setSettings(restoredSettings);
        setCalendarComparisonMode(restoredMode);
        if (Array.isArray(savedSnapshot.tagRules) && savedSnapshot.tagRules.length > 0) {
          writeTagProductRules(savedSnapshot.tagRules);
        }
        if (savedSnapshot.groupBudgets) {
          writeGroupGmBudgets(savedSnapshot.groupBudgets);
        }
        if (savedSnapshot.masterSubmenuDatasets) {
          (['master-member', 'master-social-media', 'master-event-cs'] as const).forEach((k) => {
            const ds = savedSnapshot?.masterSubmenuDatasets?.[k];
            if (ds) writeStoredMasterDataset(k, ds);
          });
        }
        resetFilters();
        pushToast('Seluruh data berhasil dikembalikan ke Data Default Aplikasi yang tersimpan');
        return;
      }

      // Fallback: check custom default branches template, otherwise factory seed
      const savedBranchesTemplate =
        (await idbGet<StoredDefaultBranchesTemplate>('default_branches_template')) ??
        readStorage<StoredDefaultBranchesTemplate | null>(STORAGE_KEYS.defaultBranchesTemplate, () => null);
      const resetBranches =
        savedBranchesTemplate?.branches && savedBranchesTemplate.branches.length > 0
          ? normalizeBranchCategories(savedBranchesTemplate.branches)
          : INITIAL_BRANCHES;

      const freshTx = generateInitialTransactions();
      const freshSnapshots = generateInitialDailyStockSnapshots();
      const freshPerf = syncTxAggregatedDailyPerf(
        freshTx,
        [],
        INITIAL_PRODUCTS,
        resetBranches
      );
      const freshCalendar = generateHijriCalendarRange(2023, 2028, 0);
      const emptyLogs: UploadLogEntry[] = [];
      if (dbConnected) {
        Object.assign(lastPgSyncedValueRef.current, {
          settings: INITIAL_SETTINGS,
          calendarComparisonMode: 'masehi',
          branches: resetBranches,
          products: INITIAL_PRODUCTS,
          targets: INITIAL_TARGETS,
          itemTargets: INITIAL_ITEM_TARGETS,
          transactions: freshTx,
          dailyStockSnapshots: freshSnapshots,
          dailyPerfRecords: freshPerf,
          histBaselines: INITIAL_HIST_BASELINES,
          hijriCalendar: freshCalendar,
          uploadLogs: emptyLogs,
        });
        void apiFetch('/api/workspace/reset', {
          method: 'POST',
          body: JSON.stringify({
            settings: INITIAL_SETTINGS,
            calendarComparisonMode: 'masehi',
            branches: resetBranches,
            products: INITIAL_PRODUCTS,
            targets: INITIAL_TARGETS,
            itemTargets: INITIAL_ITEM_TARGETS,
            transactions: freshTx,
            dailyStockSnapshots: freshSnapshots,
            dailyPerfRecords: freshPerf,
            histBaselines: INITIAL_HIST_BASELINES,
            hijriCalendar: freshCalendar,
            uploadLogs: emptyLogs,
          }),
        });
      }
      persistIdbNow('products', INITIAL_PRODUCTS);
      persistIdbNow('itemTargets', INITIAL_ITEM_TARGETS);
      persistIdbNow('transactions', freshTx);
      persistIdbNow('dailyStockSnapshots', freshSnapshots);
      persistIdbNow('dailyPerfRecords', freshPerf);

      setBranches(resetBranches);
      setProducts(INITIAL_PRODUCTS);
      setTargets(INITIAL_TARGETS);
      setItemTargets(INITIAL_ITEM_TARGETS);
      setTransactions(freshTx);
      setDailyStockSnapshots(freshSnapshots);
      setDailyPerfRecords(freshPerf);
      setHistBaselines(INITIAL_HIST_BASELINES);
      setHijriCalendar(freshCalendar);
      setUploadLogs(emptyLogs);
      setSettings(INITIAL_SETTINGS);
      resetFilters();
      pushToast('Seluruh data berhasil direset ke dataset contoh awal');
    })();
  };

  const clearProducts = () => {
    markIdbDirty('products', 'itemTargets');
    setProducts([]);
    setItemTargets([]);
    setUploadLogs((prev) => prev.filter((l) => l.importKind !== 'master-product'));
    pushToast('Seluruh Master Produk & Target Item dikosongkan', 'info');
  };

  const clearTransactions = () => {
    transactionsMetaRef.current.isPartial = false;
    transactionsMetaRef.current.loadedFromDateISO = '';
    setIsTransactionsPartial(false);
    setLoadedTxFromDateISO('');
    markIdbDirty('transactions', 'dailyPerfRecords');
    latestTransactionsRef.current = [];
    schedulePgDatasetSync('transactions', [], true, true);
    setTransactions([]);
    setDailyPerfRecords((prev) => prev.filter((r) => r.source !== 'tx-aggregated'));
    setUploadLogs((prev) => prev.filter((l) => l.importKind !== 'customer-invoices'));
    pushToast('Seluruh data transaksi penjualan (invoices) dikosongkan', 'info');
  };

  const clearHistBaselines = () => {
    setHistBaselines([]);
    pushToast('Seluruh data histori (2024–2026) dikosongkan', 'info');
  };

  const clearDailyStock = () => {
    markIdbDirty('dailyStockSnapshots', 'products');
    setDailyStockSnapshots([]);
    setUploadLogs((prev) =>
      prev.filter((l) => l.importKind !== 'daily-stock' && l.importKind !== 'oos-report')
    );
    setProducts((prev) =>
      prev.map((p) => ({
        ...p,
        stockByBranch: Object.fromEntries(branches.map((b) => [b.id, 0])),
      }))
    );
    pushToast('Seluruh snapshot stok harian (OOS) & saldo stok dikosongkan', 'info');
  };

  const clearDailySalesPerformance = () => {
    markIdbDirty('dailyPerfRecords');
    const preserveOpts =
      transactionsMetaRef.current.isPartial && transactionsMetaRef.current.loadedFromDateISO
        ? { preserveTxAggregatedBeforeISO: transactionsMetaRef.current.loadedFromDateISO }
        : undefined;
    const txOnlyBase = latestDailyPerfRef.current.filter((r) => r.source === 'tx-aggregated');
    const nextPerf = syncTxAggregatedDailyPerf(
      transactions,
      txOnlyBase,
      products,
      branches,
      preserveOpts
    );
    latestDailyPerfRef.current = nextPerf;
    persistIdbNow('dailyPerfRecords', nextPerf);
    setDailyPerfRecords(nextPerf);
    setUploadLogs((prev) => prev.filter((l) => l.importKind !== 'daily-sales-perf'));
    pushToast('Seluruh data import SPD, STD & APC dikosongkan', 'info');
  };

  const clearAllDataEmpty = () => {
    transactionsMetaRef.current.isPartial = false;
    transactionsMetaRef.current.loadedFromDateISO = '';
    setIsTransactionsPartial(false);
    setLoadedTxFromDateISO('');
    markIdbDirty('products', 'itemTargets', 'transactions', 'dailyStockSnapshots', 'dailyPerfRecords');
    const emptyProducts: Product[] = [];
    const emptyItemTargets: ItemTarget[] = [];
    const emptyTx: Transaction[] = [];
    const emptySnaps: DailyStockSnapshot[] = [];
    const emptyPerf: DailySalesPerfRecord[] = [];
    const emptyHist: HistoricalStoreBaseline[] = [];
    const emptyLogs: UploadLogEntry[] = [];
    if (dbConnected) {
      Object.assign(lastPgSyncedValueRef.current, {
        products: emptyProducts,
        itemTargets: emptyItemTargets,
        transactions: emptyTx,
        dailyStockSnapshots: emptySnaps,
        dailyPerfRecords: emptyPerf,
        histBaselines: emptyHist,
        uploadLogs: emptyLogs,
      });
      void apiFetch('/api/workspace/clear', { method: 'POST' });
    }
    persistIdbNow('products', emptyProducts);
    persistIdbNow('itemTargets', emptyItemTargets);
    persistIdbNow('transactions', emptyTx);
    persistIdbNow('dailyStockSnapshots', emptySnaps);
    persistIdbNow('dailyPerfRecords', emptyPerf);

    setProducts(emptyProducts);
    setItemTargets(emptyItemTargets);
    setTransactions(emptyTx);
    setDailyStockSnapshots(emptySnaps);
    setDailyPerfRecords(emptyPerf);
    setHistBaselines(emptyHist);
    setUploadLogs(emptyLogs);
    setTargets(
      branches.map((b) => ({
        branchId: b.id,
        dailySpdTarget: 0,
        dailyStdTarget: 0,
        apcTarget: 0,
      }))
    );
    pushToast('Semua data transaksi, SPD/STD/APC, histori, produk & stok dikosongkan ke 0', 'info');
  };

  const deleteMasterDataByPeriod = (
    target: 'mst-sales' | 'mst-harga' | 'mst-stok' | 'mst-product',
    year: string,
    month: string
  ): { deletedCount: number; summary: string } => {
    const isAllPeriod = year === 'ALL' && month === 'ALL';
    const periodLabel = isAllPeriod
      ? 'Semua Periode'
      : year !== 'ALL' && month !== 'ALL'
        ? `${month}/${year}`
        : year !== 'ALL'
          ? `Tahun ${year}`
          : `Bulan ${month} (Semua Tahun)`;

    const pruneUploadLogs = (kinds: ImportKind[]) => {
      const kindSet = new Set(kinds);
      setUploadLogs((prev) =>
        prev.reduce<UploadLogEntry[]>((acc, log) => {
          if (!kindSet.has(log.importKind)) {
            acc.push(log);
            return acc;
          }
          if (isAllPeriod) return acc;
          const covered = Array.isArray(log.coveredDates) ? log.coveredDates : [];
          if (covered.length > 0) {
            const remaining = covered.filter((d) => !matchesYearMonthPeriod(d, year, month));
            if (remaining.length === 0) return acc;
            if (remaining.length < covered.length) {
              acc.push({
                ...log,
                coveredDates: remaining,
              });
              return acc;
            }
            acc.push(log);
            return acc;
          }
          if (matchesYearMonthPeriod(log.uploadedAtISO.slice(0, 10), year, month)) {
            return acc;
          }
          acc.push(log);
          return acc;
        }, [])
      );
    };

    const emitCleanRefresh = () => {
      setRefreshVersion((v) => v + 1);
      window.dispatchEvent(new CustomEvent('mdmkt:global-refresh'));
    };

    if (target === 'mst-sales') {
      const remainingTx = transactions.filter((tx) => !matchesYearMonthPeriod(tx.dateISO, year, month));
      const deletedTxCount = transactions.length - remainingTx.length;

      // Preserve ALL other periods' dailyPerfRecords (including tx-aggregated rows outside partial window, e.g. Jan-Sep 2026)
      // while removing ONLY the deleted period's rows so Report > Sales Perform stays 100% synced with Master > Sales
      const remainingPerfBase = dailyPerfRecords.filter(
        (r) => !matchesYearMonthPeriod(r.dateISO, year, month)
      );
      const deletedPerfCount = dailyPerfRecords.length - remainingPerfBase.length;

      const nextPerf = syncTxAggregatedDailyPerf(
        remainingTx,
        remainingPerfBase,
        products,
        branches,
        transactionsMetaRef.current.isPartial && transactionsMetaRef.current.loadedFromDateISO
          ? { preserveTxAggregatedBeforeISO: transactionsMetaRef.current.loadedFromDateISO }
          : undefined
      ).filter((r) => !matchesYearMonthPeriod(r.dateISO, year, month));

      latestTransactionsRef.current = remainingTx;
      latestDailyPerfRef.current = nextPerf;
      markIdbDirty('transactions', 'dailyPerfRecords');
      if (dbConnected) {
        // Cancel any pending debounced/queued sync jobs for transactions & dailyPerfRecords
        // so stale pre-delete snapshots can never overwrite PostgreSQL after delete-period runs
        for (const syncKey of ['transactions', 'dailyPerfRecords'] as const) {
          const timer = pgSyncTimersRef.current[syncKey];
          if (timer) {
            window.clearTimeout(timer);
            delete pgSyncTimersRef.current[syncKey];
          }
          delete pgSyncJobQueueRef.current[syncKey];
        }
        lastPgSyncedValueRef.current.transactions = remainingTx;
        lastPgSyncedValueRef.current.dailyPerfRecords = nextPerf;
        void (async () => {
          await waitForPgSyncIdle(15_000);
          await apiFetch('/api/workspace/transactions/delete-period', {
            method: 'POST',
            body: JSON.stringify({ year, month }),
            silent: true,
          });
        })();
        if (isAllPeriod) {
          transactionsMetaRef.current.isPartial = false;
          transactionsMetaRef.current.loadedFromDateISO = '';
          setIsTransactionsPartial(false);
          setLoadedTxFromDateISO('');
        }
      }
      persistIdbNow('transactions', remainingTx);
      persistIdbNow('dailyPerfRecords', nextPerf);
      setTransactions(remainingTx);
      setDailyPerfRecords(nextPerf);

      if (isAllPeriod) {
        setHistBaselines([]);
      } else if (histBaselines.length > 0 && month === 'ALL' && (year === '2024' || year === '2025')) {
        setHistBaselines((prev) =>
          prev.map((h) =>
            year === '2025'
              ? { ...h, mtdLy1Ns: 0, mtdLy1Gp: 0, mtdLy1TxCount: 0, ytd2025Ns: 0, ytd2025Gp: 0, ytd2025TxCount: 0 }
              : { ...h, mtdLy2Ns: 0, mtdLy2Gp: 0, ytd2024Ns: 0, ytd2024Gp: 0 }
          )
        );
      }

      pruneUploadLogs(['customer-invoices', 'daily-sales-perf']);
      emitCleanRefresh();

      const totalDeleted = deletedTxCount + deletedPerfCount;
      const summary =
        deletedTxCount > 0 || deletedPerfCount > 0
          ? `${deletedTxCount.toLocaleString('id-ID')} invoice & ${deletedPerfCount.toLocaleString('id-ID')} baris performa harian (${periodLabel}) berhasil dihapus`
          : `Tidak ada data Sales pada periode ${periodLabel}`;
      pushToast(summary, totalDeleted > 0 ? 'success' : 'info');
      return { deletedCount: totalDeleted, summary };
    }

    if (target === 'mst-harga') {
      let deletedEntries = 0;
      let affectedProducts = 0;

      const nextProducts = products.map((p) => {
        const nextDailyCost: Record<string, number> = {};
        const nextDailySell: Record<string, number> = {};
        let touched = false;

        if (p.dailyCostByDate) {
          Object.entries(p.dailyCostByDate).forEach(([dateISO, val]) => {
            if (matchesYearMonthPeriod(dateISO, year, month)) {
              deletedEntries += 1;
              touched = true;
            } else {
              nextDailyCost[dateISO] = val;
            }
          });
        }
        if (p.dailySellPriceByDate) {
          Object.entries(p.dailySellPriceByDate).forEach(([dateISO, val]) => {
            if (matchesYearMonthPeriod(dateISO, year, month)) {
              deletedEntries += 1;
              touched = true;
            } else {
              nextDailySell[dateISO] = val;
            }
          });
        }

        if (isAllPeriod) {
          if (p.costPrice > 0 || p.sellPrice > 0) {
            touched = true;
            deletedEntries += 1;
          }
          if (touched) affectedProducts += 1;
          return {
            ...p,
            costPrice: 0,
            sellPrice: 0,
            dailyCostByDate: undefined,
            dailySellPriceByDate: undefined,
          };
        }

        if (!touched) return p;
        affectedProducts += 1;
        return {
          ...p,
          dailyCostByDate: Object.keys(nextDailyCost).length > 0 ? nextDailyCost : undefined,
          dailySellPriceByDate: Object.keys(nextDailySell).length > 0 ? nextDailySell : undefined,
        };
      });

      const prevPerfHarga = latestDailyPerfRef.current;
      const nextPerf = syncTxAggregatedDailyPerf(
        transactions,
        prevPerfHarga,
        nextProducts,
        branches,
        transactionsMetaRef.current.isPartial && transactionsMetaRef.current.loadedFromDateISO
          ? { preserveTxAggregatedBeforeISO: transactionsMetaRef.current.loadedFromDateISO }
          : undefined
      );
      latestProductsRef.current = nextProducts;
      latestDailyPerfRef.current = nextPerf;
      markIdbDirty('products', 'dailyPerfRecords');
      persistIdbNow('products', nextProducts);
      persistIdbNow('dailyPerfRecords', nextPerf);
      setProducts(nextProducts);
      setDailyPerfRecords(nextPerf);
      if (dbConnected && transactionsMetaRef.current.isPartial) {
        lastPgSyncedValueRef.current.dailyPerfRecords = nextPerf;
        const targetMonths =
          year !== 'ALL' && month !== 'ALL' ? [`${year}-${month.padStart(2, '0')}`] : undefined;
        window.setTimeout(() => {
          void recomputeServerDailyPerf(targetMonths);
        }, 400);
      }
      pruneUploadLogs(['master-harga']);
      emitCleanRefresh();

      const summary =
        affectedProducts > 0
          ? `${deletedEntries.toLocaleString('id-ID')} entri harga pada ${affectedProducts.toLocaleString('id-ID')} SKU (${periodLabel}) berhasil dihapus`
          : `Tidak ada data Harga pada periode ${periodLabel}`;
      pushToast(summary, affectedProducts > 0 ? 'success' : 'info');
      return { deletedCount: deletedEntries, summary };
    }

    if (target === 'mst-stok') {
      const remainingSnaps = dailyStockSnapshots.filter(
        (s) => !matchesYearMonthPeriod(s.dateISO, year, month)
      );
      const deletedCount = dailyStockSnapshots.length - remainingSnaps.length;

      // Recompute product stockByBranch from latest remaining snapshots per branch (or 0 if none)
      const latestDateByBranch = new Map<string, string>();
      remainingSnaps.forEach((s) => {
        const prev = latestDateByBranch.get(s.branchId);
        if (!prev || s.dateISO > prev) latestDateByBranch.set(s.branchId, s.dateISO);
      });
      const latestQtyByItemBranch = new Map<string, number>();
      remainingSnaps.forEach((s) => {
        if (latestDateByBranch.get(s.branchId) !== s.dateISO) return;
        const key = `${s.itemCode.trim().toLowerCase()}::${s.branchId}`;
        latestQtyByItemBranch.set(key, s.qty);
      });

      const nextProducts = products.map((p) => {
        const nextStock: Record<string, number> = {};
        branches.forEach((b) => {
          const key = `${p.itemCode.trim().toLowerCase()}::${b.id}`;
          nextStock[b.id] = latestQtyByItemBranch.get(key) ?? 0;
        });
        return { ...p, stockByBranch: nextStock };
      });

      markIdbDirty('dailyStockSnapshots', 'products');
      persistIdbNow('dailyStockSnapshots', remainingSnaps);
      persistIdbNow('products', nextProducts);
      setDailyStockSnapshots(remainingSnaps);
      setProducts(nextProducts);
      pruneUploadLogs(['daily-stock', 'oos-report']);
      emitCleanRefresh();

      const summary =
        deletedCount > 0
          ? `${deletedCount.toLocaleString('id-ID')} snapshot stok harian (${periodLabel}) berhasil dihapus`
          : `Tidak ada data Stok pada periode ${periodLabel}`;
      pushToast(summary, deletedCount > 0 ? 'success' : 'info');
      return { deletedCount, summary };
    }

    // mst-product
    if (isAllPeriod) {
      const deletedCount = products.length;
      markIdbDirty('products', 'itemTargets');
      persistIdbNow('products', []);
      persistIdbNow('itemTargets', []);
      setProducts([]);
      setItemTargets([]);
      pruneUploadLogs(['master-product', 'targets']);
      emitCleanRefresh();
      const summary = `${deletedCount.toLocaleString('id-ID')} Master Produk & Target Item berhasil dikosongkan`;
      pushToast(summary, 'success');
      return { deletedCount, summary };
    }

    // Period-filtered product delete: match products whose daily price dates OR master-product upload logs match period
    const matchedProductLogs = uploadLogs.filter(
      (l) =>
        (l.importKind === 'master-product' || l.importKind === 'targets') &&
        ((l.coveredDates?.some((d) => matchesYearMonthPeriod(d, year, month)) ?? false) ||
          matchesYearMonthPeriod(l.uploadedAtISO.slice(0, 10), year, month))
    );

    const remainingProducts = products.filter((p) => {
      const costDates = Object.keys(p.dailyCostByDate ?? {});
      const sellDates = Object.keys(p.dailySellPriceByDate ?? {});
      const allDates = [...costDates, ...sellDates];
      if (allDates.length > 0) {
        const hasMatch = allDates.some((d) => matchesYearMonthPeriod(d, year, month));
        const hasOther = allDates.some((d) => !matchesYearMonthPeriod(d, year, month));
        if (hasMatch && !hasOther) return false;
      }
      return true;
    });

    let finalProducts = remainingProducts;
    let deletedCount = products.length - remainingProducts.length;
    if (deletedCount === 0 && matchedProductLogs.length > 0) {
      deletedCount = products.length;
      finalProducts = [];
    }

    if (deletedCount > 0) {
      const remainingCodes = new Set(finalProducts.map((p) => p.itemCode));
      const nextItemTargets = itemTargets.filter((it) => remainingCodes.has(it.itemCode));
      markIdbDirty('products', 'itemTargets');
      persistIdbNow('products', finalProducts);
      persistIdbNow('itemTargets', nextItemTargets);
      setProducts(finalProducts);
      setItemTargets(nextItemTargets);
      pruneUploadLogs(['master-product', 'targets']);
      emitCleanRefresh();
    }

    const summary =
      deletedCount > 0
        ? `${deletedCount.toLocaleString('id-ID')} data Master Product (${periodLabel}) berhasil dihapus`
        : `Tidak ada data Master Product pada periode ${periodLabel}`;
    pushToast(summary, deletedCount > 0 ? 'success' : 'info');
    return { deletedCount, summary };
  };

  const restoreBackupData = (
    backupData: Partial<RetailBackupDatasets>,
    selectedKeys: BackupDatasetKey[],
    mode: 'merge' | 'replace',
    meta?: { fileName?: string }
  ): {
    restoredDatasets: number;
    totalRowsRestored: number;
    restoredCounts: Partial<Record<BackupDatasetKey, number>>;
  } => {
    const selectedSet = new Set<BackupDatasetKey>(selectedKeys);
    const restoredCounts: Partial<Record<BackupDatasetKey, number>> = {};
    let restoredDatasets = 0;
    let totalRowsRestored = 0;

    let nextBranches = branches;
    let nextProducts = products;
    let nextTx = transactions;
    let nextPerf = dailyPerfRecords;
    let txOrPerfUpdated = false;

    if (selectedSet.has('branches') && Array.isArray(backupData.branches)) {
      const incoming = backupData.branches;
      nextBranches = mode === 'replace' ? incoming : mergeBranches(branches, incoming);
      setBranches(nextBranches);
      restoredCounts.branches = incoming.length;
      restoredDatasets += 1;
      totalRowsRestored += incoming.length;
    }

    if (selectedSet.has('products') && Array.isArray(backupData.products)) {
      markIdbDirty('products');
      const incoming = backupData.products;
      nextProducts = mode === 'replace' ? incoming : mergeProducts(products, incoming);
      latestProductsRef.current = nextProducts;
      persistIdbNow('products', nextProducts);
      productDailyPricesPartialRef.current = false;
      schedulePgDatasetSync('products', nextProducts, true, true);
      setProducts(nextProducts);
      restoredCounts.products = incoming.length;
      restoredDatasets += 1;
      totalRowsRestored += incoming.length;
    }

    if (selectedSet.has('targets') && Array.isArray(backupData.targets)) {
      const incoming = backupData.targets;
      setTargets((prev) => (mode === 'replace' ? incoming : mergeTargets(prev, incoming)));
      restoredCounts.targets = incoming.length;
      restoredDatasets += 1;
      totalRowsRestored += incoming.length;
    }

    if (selectedSet.has('itemTargets') && Array.isArray(backupData.itemTargets)) {
      markIdbDirty('itemTargets');
      const incoming = backupData.itemTargets;
      setItemTargets((prev) => (mode === 'replace' ? incoming : mergeItemTargets(prev, incoming)));
      restoredCounts.itemTargets = incoming.length;
      restoredDatasets += 1;
      totalRowsRestored += incoming.length;
    }

    if (selectedSet.has('transactions') && Array.isArray(backupData.transactions)) {
      markIdbDirty('transactions', 'dailyPerfRecords');
      const incoming = deduplicateTransactions(backupData.transactions);
      nextTx =
        mode === 'replace' ? incoming : mergeTransactions(transactions, incoming);
      latestTransactionsRef.current = nextTx;
      persistIdbNow('transactions', nextTx);
      if (mode === 'replace') {
        transactionsMetaRef.current = {
          ...transactionsMetaRef.current,
          isPartial: false,
          loadedFromDateISO: '',
        };
        setIsTransactionsPartial(false);
        setLoadedTxFromDateISO('');
      }
      schedulePgDatasetSync('transactions', nextTx, true, mode === 'replace');
      setTransactions(nextTx);
      txOrPerfUpdated = true;
      restoredCounts.transactions = incoming.length;
      restoredDatasets += 1;
      totalRowsRestored += incoming.length;
    }

    if (selectedSet.has('dailyStockSnapshots') && Array.isArray(backupData.dailyStockSnapshots)) {
      markIdbDirty('dailyStockSnapshots');
      const incoming = backupData.dailyStockSnapshots;
      setDailyStockSnapshots((prev) =>
        mode === 'replace' ? incoming : mergeDailyStockSnapshots(prev, incoming)
      );
      restoredCounts.dailyStockSnapshots = incoming.length;
      restoredDatasets += 1;
      totalRowsRestored += incoming.length;
    }

    if (selectedSet.has('dailyPerfRecords') && Array.isArray(backupData.dailyPerfRecords)) {
      markIdbDirty('dailyPerfRecords');
      const incoming = deduplicateDailyPerfRecords(backupData.dailyPerfRecords);
      nextPerf = mode === 'replace' ? incoming : mergeDailyPerfRecords(dailyPerfRecords, incoming);
      txOrPerfUpdated = true;
      restoredCounts.dailyPerfRecords = incoming.length;
      restoredDatasets += 1;
      totalRowsRestored += incoming.length;
    }

    if (txOrPerfUpdated) {
      const shouldResyncFromTx = selectedSet.has('transactions');
      const finalPerf = shouldResyncFromTx
        ? syncTxAggregatedDailyPerf(
            nextTx,
            nextPerf,
            nextProducts,
            nextBranches,
            {
              ...(transactionsMetaRef.current.isPartial && transactionsMetaRef.current.loadedFromDateISO
                ? { preserveTxAggregatedBeforeISO: transactionsMetaRef.current.loadedFromDateISO }
                : {}),
              preserveExistingGpBeforeISO: getClosedMonthGpCutoffISO(),
            }
          )
        : nextPerf;
      latestDailyPerfRef.current = finalPerf;
      persistIdbNow('dailyPerfRecords', finalPerf);
      schedulePgDatasetSync('dailyPerfRecords', finalPerf, true, true);
      setDailyPerfRecords(finalPerf);
    }

    if (selectedSet.has('histBaselines') && Array.isArray(backupData.histBaselines)) {
      const incoming = backupData.histBaselines;
      setHistBaselines((prev) =>
        mode === 'replace' ? incoming : mergeHistBaselines(prev, incoming)
      );
      restoredCounts.histBaselines = incoming.length;
      restoredDatasets += 1;
      totalRowsRestored += incoming.length;
    }

    if (selectedSet.has('uploadLogs') && Array.isArray(backupData.uploadLogs)) {
      const incoming = backupData.uploadLogs;
      setUploadLogs((prev) => (mode === 'replace' ? incoming : mergeUploadLogs(prev, incoming)));
      restoredCounts.uploadLogs = incoming.length;
      restoredDatasets += 1;
      totalRowsRestored += incoming.length;
    }

    if (selectedSet.has('hijriCalendar') && Array.isArray(backupData.hijriCalendar)) {
      const incoming = backupData.hijriCalendar;
      setHijriCalendar((prev) =>
        mode === 'replace' ? incoming : mergeHijriCalendar(prev, incoming)
      );
      restoredCounts.hijriCalendar = incoming.length;
      restoredDatasets += 1;
      totalRowsRestored += incoming.length;
    }

    const modeLabel = mode === 'replace' ? 'Timpa Data' : 'Gabung Data';
    const fileNote = meta?.fileName ? ` dari "${meta.fileName}"` : '';
    pushToast(
      `Pemulihan backup selesai (${modeLabel}): ${restoredDatasets} dataset (${totalRowsRestored.toLocaleString('id-ID')} baris) dipulihkan${fileNote}`,
      'success'
    );

    return { restoredDatasets, totalRowsRestored, restoredCounts };
  };

  // Master Kalender Pembanding (Masehi - Hijriyah) Actions
  const generateHijriCalendar = (
    startYear: number,
    endYear: number,
    offsetDays = 0,
    preserveManual = true
  ) => {
    const generated = generateHijriCalendarRange(
      startYear,
      endYear,
      offsetDays,
      hijriCalendar,
      preserveManual
    );
    setHijriCalendar(generated);
    pushToast(
      `Master Kalender berhasil di-generate (${generated.length.toLocaleString('id-ID')} hari · ${Math.min(startYear, endYear)}–${Math.max(startYear, endYear)})`
    );
  };

  const updateHijriCalendarEntry = (entry: HijriCalendarEntry) => {
    const updated: HijriCalendarEntry = {
      ...entry,
      hijriFormatted: formatHijriString(entry.hijriDay, entry.hijriMonth, entry.hijriYear),
      diffDays: calcAnnualShiftDays(entry.masehiISO, entry.lyMasehiISO),
      isManualOverride: true,
    };
    setHijriCalendar((prev) => {
      const exists = prev.some((e) => e.masehiISO === updated.masehiISO);
      const next = exists
        ? prev.map((e) => (e.masehiISO === updated.masehiISO ? updated : e))
        : [...prev, updated].sort((a, b) => a.masehiISO.localeCompare(b.masehiISO));
      return next;
    });
    pushToast(`Kalender tanggal ${updated.masehiISO} diperbarui secara manual`);
  };

  const adjustHijriCalendarOffset = (masehiISO: string, deltaDays: number) => {
    setHijriCalendar((prev) =>
      prev.map((e) => {
        if (e.masehiISO !== masehiISO) return e;
        const nextLyISO = addDaysUTCISO(e.lyMasehiISO, deltaDays);
        let nextDay = e.hijriDay + deltaDays;
        let nextMonth = e.hijriMonth;
        let nextMonthName = e.hijriMonthName;
        let nextYear = e.hijriYear;

        if (nextDay >= 1 && nextDay <= 30) {
          // Simple intra-month Sidang Isbat shift
        } else {
          const shifted = masehiToHijri(masehiISO, deltaDays);
          nextDay = shifted.hijriDay;
          nextMonth = shifted.hijriMonth;
          nextMonthName = shifted.hijriMonthName;
          nextYear = shifted.hijriYear;
        }

        const nextEvent =
          e.eventMusiman && e.eventMusiman !== 'Reguler'
            ? e.eventMusiman
            : detectSeasonalEvent(nextMonth, nextDay);

        return {
          ...e,
          hijriDay: nextDay,
          hijriMonth: nextMonth,
          hijriMonthName: nextMonthName,
          hijriYear: nextYear,
          hijriFormatted: formatHijriString(nextDay, nextMonth, nextYear),
          lyMasehiISO: nextLyISO,
          diffDays: calcAnnualShiftDays(e.masehiISO, nextLyISO),
          eventMusiman: nextEvent,
          isManualOverride: true,
        };
      })
    );
    pushToast(
      `Offset tanggal ${masehiISO} digeser ${deltaDays > 0 ? `+${deltaDays}` : deltaDays} hari`
    );
  };

  const importHijriCalendarEntries = (
    incoming: HijriCalendarEntry[],
    mode: 'merge' | 'replace' = 'merge'
  ) => {
    setHijriCalendar((prev) =>
      mode === 'replace'
        ? [...incoming].sort((a, b) => a.masehiISO.localeCompare(b.masehiISO))
        : mergeHijriCalendar(prev, incoming)
    );
    pushToast(
      `${incoming.length.toLocaleString('id-ID')} baris Master Kalender berhasil di-${
        mode === 'replace' ? 'timpa' : 'gabungkan'
      }`
    );
  };

  const resetHijriCalendarDefault = () => {
    const fresh = generateHijriCalendarRange(2023, 2028, 0);
    setHijriCalendar(fresh);
    pushToast('Master Kalender direset ke standar Ummul Qura (2023–2028)', 'info');
  };

  // App User Authentication & RBAC Management (Local PostgreSQL REST API + Preview Fallback)
  const loginWithUsername = async (
    username: string,
    password: string,
    rememberMe = true
  ): Promise<{ ok: boolean; error?: string }> => {
    const cleanIdentifier = username.trim().toLowerCase();
    if (!cleanIdentifier) {
      return { ok: false, error: 'Masukkan email atau username terlebih dahulu.' };
    }
    if (!password) {
      return { ok: false, error: 'Masukkan password Anda.' };
    }

    const res = await loginLocal(cleanIdentifier, password, rememberMe);
    if (!res.ok || !res.user) {
      return {
        ok: false,
        error: res.error || 'Email/username atau password salah.',
      };
    }

    const loggedUser = res.user;
    setActiveModule(null);
    setActiveNavId(null);
    setActiveMenuRaw('menu-utama');
    const loggedBranchIds = Array.isArray(loggedUser.permissions?.allowedBranchIds)
      ? loggedUser.permissions.allowedBranchIds
      : [];
    if (loggedBranchIds.length === 1) {
      setSelectedBranchId(loggedBranchIds[0]);
    } else {
      setSelectedBranchId('all');
    }
    pushToast(`Selamat datang, ${loggedUser.fullName} (@${loggedUser.username})`);
    return { ok: true };
  };

  const logoutAppUser = async (): Promise<void> => {
    await logoutLocal();
    pgWorkspaceHydratedRef.current = false;
    pgHydratedForUserRef.current = null;
    setActiveModule(null);
    setActiveNavId(null);
    setActiveMenuRaw('menu-utama');
    resetFilters();
    pushToast('Anda telah keluar dari sesi aplikasi', 'info');
  };

  const getRoleLabel = useCallback(
    (roleId: string): string => {
      const found = roleTemplates.find((r) => r.id === roleId);
      if (found) return found.name;
      return roleId;
    },
    [roleTemplates]
  );

  const addAppUser = async (input: {
    username: string;
    email?: string;
    fullName: string;
    role: UserRole;
    jobTitle?: string;
    password: string;
    isActive: boolean;
    permissions: UserPermissions;
  }): Promise<{ ok: boolean; error?: string }> => {
    const cleanUsername = normalizeUsername(input.username);
    if (!/^[a-z0-9._-]{3,32}$/.test(cleanUsername)) {
      return {
        ok: false,
        error: 'Username harus 3–32 karakter (huruf kecil, angka, titik, _ atau -).',
      };
    }
    if (input.password.length < 4) {
      return { ok: false, error: 'Password minimal 4 karakter.' };
    }
    const cleanPermissions = sanitizePermissions(input.permissions);
    const hasMenuAccess =
      (cleanPermissions.allowedNavIds?.length ?? 0) > 0 ||
      cleanPermissions.allowedMenus.length > 0;
    if (!hasMenuAccess) {
      return { ok: false, error: 'Pilih minimal 1 hak akses menu atau sub-menu untuk user.' };
    }

    if (dbConnected) {
      const res = await apiFetch<{ ok?: boolean; user?: AppUserAccount; error?: string }>(
        '/api/users',
        {
          method: 'POST',
          body: JSON.stringify({
            username: cleanUsername,
            email: input.email?.trim() || `${cleanUsername}@local.com`,
            fullName: input.fullName.trim() || cleanUsername,
            role: input.role,
            jobTitle: input.jobTitle?.trim(),
            password: input.password,
            isActive: input.isActive,
            permissions: cleanPermissions,
          }),
        }
      );
      if (!res.ok || !res.data?.user) {
        return { ok: false, error: res.error || 'Gagal menambahkan user.' };
      }
      const created = {
        ...res.data.user,
        permissions: sanitizePermissions(res.data.user.permissions),
      };
      setAppUsers((prev) => [...prev, created]);
      pushToast(`User "@${created.username}" beserta hak aksesnya berhasil ditambahkan`);
      return { ok: true };
    }

    if (appUsers.some((u) => normalizeUsername(u.username) === cleanUsername)) {
      return { ok: false, error: `Username "@${cleanUsername}" sudah digunakan.` };
    }
    const newUser: AppUserAccount = {
      id: `usr-${Date.now().toString(36)}`,
      email: input.email?.trim() || `${cleanUsername}@local.com`,
      username: cleanUsername,
      fullName: input.fullName.trim() || cleanUsername,
      role: input.role,
      ...(input.jobTitle?.trim() ? { jobTitle: input.jobTitle.trim() } : {}),
      passwordHash: hashUserPassword(cleanUsername, input.password),
      isActive: input.isActive,
      permissions: cleanPermissions,
      createdAtISO: new Date().toISOString(),
    };
    setAppUsers((prev) => [...prev, newUser]);
    pushToast(`User "@${newUser.username}" berhasil ditambahkan (mode preview lokal)`);
    return { ok: true };
  };

  const updateAppUser = async (
    userId: string,
    patch: {
      username?: string;
      email?: string;
      fullName?: string;
      role?: UserRole;
      jobTitle?: string;
      newPassword?: string;
      isActive?: boolean;
      permissions?: UserPermissions;
    }
  ): Promise<{ ok: boolean; error?: string }> => {
    const target = appUsers.find((u) => u.id === userId);
    if (!target) {
      return { ok: false, error: 'Akun user tidak ditemukan.' };
    }

    const nextUsername =
      patch.username !== undefined ? normalizeUsername(patch.username) : target.username;
    if (!/^[a-z0-9._-]{3,32}$/.test(nextUsername)) {
      return {
        ok: false,
        error: 'Username harus 3–32 karakter (huruf kecil, angka, titik, _ atau -).',
      };
    }

    const nextActive = patch.isActive !== undefined ? patch.isActive : target.isActive;
    const nextPermissions = patch.permissions
      ? sanitizePermissions(patch.permissions)
      : target.permissions;

    const hasMenuAccess =
      (nextPermissions.allowedNavIds?.length ?? 0) > 0 ||
      nextPermissions.allowedMenus.length > 0;
    if (!hasMenuAccess) {
      return { ok: false, error: 'User harus memiliki minimal 1 menu atau sub-menu yang dapat diakses.' };
    }

    if (currentUser && currentUser.id === userId && !nextActive) {
      return { ok: false, error: 'Tidak dapat menonaktifkan akun yang sedang Anda gunakan.' };
    }

    if (patch.newPassword && patch.newPassword.length < 4) {
      return { ok: false, error: 'Password baru minimal 4 karakter.' };
    }

    if (dbConnected) {
      const res = await apiFetch<{ ok?: boolean; user?: AppUserAccount; error?: string }>(
        `/api/users/${encodeURIComponent(userId)}`,
        {
          method: 'PUT',
          body: JSON.stringify({
            username: nextUsername,
            email: patch.email,
            fullName: patch.fullName,
            role: patch.role,
            jobTitle: patch.jobTitle,
            newPassword: patch.newPassword,
            isActive: nextActive,
            permissions: nextPermissions,
          }),
        }
      );
      if (!res.ok || !res.data?.user) {
        return { ok: false, error: res.error || 'Gagal memperbarui user.' };
      }
      const updated = {
        ...res.data.user,
        permissions: sanitizePermissions(res.data.user.permissions),
      };
      setAppUsers((prev) => prev.map((u) => (u.id === userId ? updated : u)));
      if (currentUser && currentUser.id === userId) {
        await refreshSession();
      }
      pushToast(`Pengaturan user "@${updated.username}" diperbarui`);
      return { ok: true };
    }

    if (
      appUsers.some(
        (u) => u.id !== userId && normalizeUsername(u.username) === nextUsername
      )
    ) {
      return { ok: false, error: `Username "@${nextUsername}" sudah digunakan user lain.` };
    }

    const remainingAdmins = appUsers.filter((u) => {
      if (u.id === userId) {
        return (
          nextActive &&
          nextPermissions.canManageUsers &&
          (nextPermissions.allowedMenus.includes('seting') ||
            Boolean(nextPermissions.allowedNavIds?.includes('seting')))
        );
      }
      return (
        u.isActive &&
        u.permissions.canManageUsers &&
        (u.permissions.allowedMenus.includes('seting') ||
          Boolean(u.permissions.allowedNavIds?.includes('seting')))
      );
    });

    if (remainingAdmins.length === 0) {
      return {
        ok: false,
        error:
          'Minimal harus ada 1 user aktif yang memiliki akses menu Seting & Kelola User agar sistem tidak terkunci.',
      };
    }

    const nextPasswordHash = patch.newPassword
      ? hashUserPassword(nextUsername, patch.newPassword)
      : target.passwordHash;

    setAppUsers((prev) =>
      prev.map((u) =>
        u.id === userId
          ? {
              ...u,
              username: nextUsername,
              ...(patch.email ? { email: patch.email } : {}),
              fullName: patch.fullName !== undefined ? patch.fullName.trim() || nextUsername : u.fullName,
              role: patch.role ?? u.role,
              ...(patch.jobTitle !== undefined ? { jobTitle: patch.jobTitle.trim() } : {}),
              isActive: nextActive,
              permissions: nextPermissions,
              passwordHash: nextPasswordHash,
            }
          : u
      )
    );
    pushToast(`Pengaturan user "@${nextUsername}" diperbarui`);
    return { ok: true };
  };

  const deleteAppUser = async (userId: string): Promise<{ ok: boolean; error?: string }> => {
    const target = appUsers.find((u) => u.id === userId);
    if (!target) return { ok: false, error: 'User tidak ditemukan.' };
    if (currentUser && currentUser.id === userId) {
      return { ok: false, error: 'Tidak dapat menghapus akun yang sedang login.' };
    }

    if (dbConnected) {
      const res = await apiFetch<{ ok?: boolean; error?: string }>(
        `/api/users/${encodeURIComponent(userId)}`,
        { method: 'DELETE' }
      );
      if (!res.ok) {
        return { ok: false, error: res.error || 'Gagal menghapus user.' };
      }
      setAppUsers((prev) => prev.filter((u) => u.id !== userId));
      pushToast(`User "@${target.username}" berhasil dihapus`, 'info');
      return { ok: true };
    }

    const remainingAdmins = appUsers.filter(
      (u) =>
        u.id !== userId &&
        u.isActive &&
        u.permissions.canManageUsers &&
        (u.permissions.allowedMenus.includes('seting') ||
          Boolean(u.permissions.allowedNavIds?.includes('seting')))
    );
    if (remainingAdmins.length === 0) {
      return {
        ok: false,
        error: 'Minimal harus tersisa 1 admin aktif yang dapat mengelola user.',
      };
    }
    setAppUsers((prev) => prev.filter((u) => u.id !== userId));
    pushToast(`User "@${target.username}" berhasil dihapus`, 'info');
    return { ok: true };
  };

  const addRoleTemplate = async (input: {
    name: string;
    description?: string;
    permissions: UserPermissions;
  }): Promise<{ ok: boolean; error?: string; role?: RoleTemplate }> => {
    const cleanName = input.name.trim();
    if (!cleanName) {
      return { ok: false, error: 'Nama Template Role wajib diisi.' };
    }
    const cleanPermissions = sanitizePermissions(input.permissions);
    const hasMenuAccess =
      (cleanPermissions.allowedNavIds?.length ?? 0) > 0 ||
      cleanPermissions.allowedMenus.length > 0;
    if (!hasMenuAccess) {
      return { ok: false, error: 'Pilih minimal 1 hak akses menu atau sub-menu pada template role.' };
    }

    if (dbConnected) {
      const res = await apiFetch<{ ok?: boolean; role?: RoleTemplate; error?: string }>(
        '/api/roles',
        {
          method: 'POST',
          body: JSON.stringify({
            name: cleanName,
            description: input.description?.trim() || '',
            permissions: cleanPermissions,
          }),
        }
      );
      if (!res.ok || !res.data?.role) {
        return { ok: false, error: res.error || 'Gagal menambahkan template role.' };
      }
      setRoleTemplates((prev) => [...prev, res.data!.role!]);
      pushToast(`Template Role "${res.data.role.name}" berhasil ditambahkan`);
      return { ok: true, role: res.data.role };
    }

    if (roleTemplates.some((r) => r.name.trim().toLowerCase() === cleanName.toLowerCase())) {
      return { ok: false, error: `Template Role "${cleanName}" sudah ada.` };
    }
    const slug = cleanName
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 24);
    const role: RoleTemplate = {
      id: `role-${slug || 'custom'}-${Date.now().toString(36)}`,
      name: cleanName,
      description: input.description?.trim() || '',
      permissions: cleanPermissions,
      isSystem: false,
      createdAtISO: new Date().toISOString(),
    };
    setRoleTemplates((prev) => [...prev, role]);
    pushToast(`Template Role "${role.name}" berhasil ditambahkan`);
    return { ok: true, role };
  };

  const updateRoleTemplate = async (
    roleId: string,
    patch: {
      name?: string;
      description?: string;
      permissions?: UserPermissions;
      syncAssignedUsers?: boolean;
    }
  ): Promise<{ ok: boolean; error?: string }> => {
    const target = roleTemplates.find((r) => r.id === roleId);
    if (!target) {
      return { ok: false, error: 'Template Role tidak ditemukan.' };
    }
    const nextName = patch.name !== undefined ? patch.name.trim() : target.name;
    if (!nextName) {
      return { ok: false, error: 'Nama Template Role tidak boleh kosong.' };
    }
    const nextPermissions = patch.permissions
      ? sanitizePermissions(patch.permissions)
      : target.permissions;
    const hasMenuAccess =
      (nextPermissions.allowedNavIds?.length ?? 0) > 0 ||
      nextPermissions.allowedMenus.length > 0;
    if (!hasMenuAccess) {
      return { ok: false, error: 'Template Role wajib memiliki minimal 1 akses menu atau sub-menu.' };
    }

    if (dbConnected) {
      const res = await apiFetch<{ ok?: boolean; error?: string }>(
        `/api/roles/${encodeURIComponent(roleId)}`,
        {
          method: 'PUT',
          body: JSON.stringify({
            name: nextName,
            description: patch.description,
            permissions: nextPermissions,
            syncAssignedUsers: patch.syncAssignedUsers,
          }),
        }
      );
      if (!res.ok) {
        return { ok: false, error: res.error || 'Gagal memperbarui template role.' };
      }
      if (patch.syncAssignedUsers && patch.permissions) {
        setAppUsers((prev) =>
          prev.map((u) =>
            u.role === roleId
              ? {
                  ...u,
                  permissions: {
                    ...nextPermissions,
                    allowedMenus: [...nextPermissions.allowedMenus],
                    ...(nextPermissions.allowedNavIds
                      ? { allowedNavIds: [...nextPermissions.allowedNavIds] }
                      : {}),
                    allowedBranchIds: [...nextPermissions.allowedBranchIds],
                  },
                }
              : u
          )
        );
      }
      setRoleTemplates((prev) =>
        prev.map((r) =>
          r.id === roleId
            ? {
                ...r,
                name: nextName,
                description:
                  patch.description !== undefined ? patch.description.trim() : r.description,
                permissions: nextPermissions,
                updatedAtISO: new Date().toISOString(),
              }
            : r
        )
      );
      if (patch.syncAssignedUsers && currentUser && currentUser.role === roleId) {
        await refreshSession();
      }
      pushToast(`Template Role "${nextName}" berhasil diperbarui`);
      return { ok: true };
    }

    if (
      roleTemplates.some(
        (r) => r.id !== roleId && r.name.trim().toLowerCase() === nextName.toLowerCase()
      )
    ) {
      return { ok: false, error: `Template Role "${nextName}" sudah digunakan.` };
    }

    if (patch.syncAssignedUsers && patch.permissions) {
      const remainingAdmins = appUsers.filter((u) => {
        const effPerms = u.role === roleId ? nextPermissions : u.permissions;
        return (
          u.isActive &&
          effPerms.canManageUsers &&
          (effPerms.allowedMenus.includes('seting') ||
            Boolean(effPerms.allowedNavIds?.includes('seting')))
        );
      });
      if (remainingAdmins.length === 0) {
        return {
          ok: false,
          error:
            'Sinkronisasi dibatalkan: minimal harus ada 1 admin aktif yang tetap memiliki akses Seting & Kelola User.',
        };
      }
      setAppUsers((prev) =>
        prev.map((u) =>
          u.role === roleId
            ? {
                ...u,
                permissions: {
                  ...nextPermissions,
                  allowedMenus: [...nextPermissions.allowedMenus],
                  ...(nextPermissions.allowedNavIds
                    ? { allowedNavIds: [...nextPermissions.allowedNavIds] }
                    : {}),
                  allowedBranchIds: [...nextPermissions.allowedBranchIds],
                },
              }
            : u
        )
      );
    }

    setRoleTemplates((prev) =>
      prev.map((r) =>
        r.id === roleId
          ? {
              ...r,
              name: nextName,
              description:
                patch.description !== undefined ? patch.description.trim() : r.description,
              permissions: nextPermissions,
              updatedAtISO: new Date().toISOString(),
            }
          : r
      )
    );
    pushToast(`Template Role "${nextName}" berhasil diperbarui`);
    return { ok: true };
  };

  const deleteRoleTemplate = async (roleId: string): Promise<{ ok: boolean; error?: string }> => {
    const target = roleTemplates.find((r) => r.id === roleId);
    if (!target) return { ok: false, error: 'Template Role tidak ditemukan.' };

    if (dbConnected) {
      const res = await apiFetch<{ ok?: boolean; error?: string }>(
        `/api/roles/${encodeURIComponent(roleId)}`,
        { method: 'DELETE' }
      );
      if (!res.ok) {
        return { ok: false, error: res.error || 'Gagal menghapus template role.' };
      }
      setRoleTemplates((prev) => prev.filter((r) => r.id !== roleId));
      pushToast(`Template Role "${target.name}" berhasil dihapus`, 'info');
      return { ok: true };
    }

    if (roleTemplates.length <= 1) {
      return { ok: false, error: 'Minimal harus tersisa 1 Template Role di master.' };
    }
    const assignedUsersCount = appUsers.filter((u) => u.role === roleId).length;
    if (assignedUsersCount > 0) {
      return {
        ok: false,
        error: `Template "${target.name}" sedang digunakan oleh ${assignedUsersCount} user. Ubah role user tersebut terlebih dahulu.`,
      };
    }
    setRoleTemplates((prev) => prev.filter((r) => r.id !== roleId));
    pushToast(`Template Role "${target.name}" berhasil dihapus`, 'info');
    return { ok: true };
  };

  const changeOwnPassword = async (
    currentPassword: string,
    newPassword: string
  ): Promise<{ ok: boolean; error?: string }> => {
    if (!currentUser) return { ok: false, error: 'Sesi login tidak ditemukan.' };
    if (newPassword.length < 4) {
      return { ok: false, error: 'Password baru minimal 4 karakter.' };
    }

    const res = await apiFetch<{ ok?: boolean; error?: string }>('/api/auth/change-password', {
      method: 'POST',
      body: JSON.stringify({ currentPassword, newPassword }),
    });
    if (!res.ok) {
      // Fallback if backend unreachable completely
      if (res.status === 0 && !dbConnected) {
        if (!verifyUserPassword(currentUser.username, currentPassword, currentUser.passwordHash)) {
          return { ok: false, error: 'Password saat ini salah.' };
        }
        const nextHash = hashUserPassword(currentUser.username, newPassword);
        setAppUsers((prev) =>
          prev.map((u) => (u.id === currentUser.id ? { ...u, passwordHash: nextHash } : u))
        );
        pushToast('Password akun Anda berhasil diperbarui');
        return { ok: true };
      }
      return { ok: false, error: res.error || 'Gagal memperbarui password.' };
    }

    pushToast('Password akun Anda berhasil diperbarui');
    return { ok: true };
  };

  const refreshWorkspaceData = useCallback(
    async (options?: { silent?: boolean; label?: string }) => {
      if (refreshInFlightRef.current) return;
      refreshInFlightRef.current = true;
      setIsRefreshingWorkspace(true);
      try {
        if (authUser) {
          const [usersRes, rolesRes, autoBackupRes] = await Promise.all([
            apiFetch<{ users?: AppUserAccount[]; dbConnected?: boolean }>('/api/users', {
              silent: true,
            }).catch(() => ({ ok: false as const, status: 0, data: undefined })),
            apiFetch<{ roles?: RoleTemplate[]; dbConnected?: boolean }>('/api/roles', {
              silent: true,
            }).catch(() => ({ ok: false as const, status: 0, data: undefined })),
            fetchServerAutoBackupConfig().catch(() => null),
          ]);
          if (autoBackupRes) {
            setAutoBackupConfig(autoBackupRes.config);
            if (autoBackupRes.resolvedFolderPath) {
              setAutoBackupServerPath(autoBackupRes.resolvedFolderPath);
            }
          }
          if (
            usersRes.ok &&
            usersRes.data?.dbConnected !== false &&
            Array.isArray(usersRes.data?.users) &&
            usersRes.data.users.length > 0
          ) {
            setAppUsers(sanitizeUserMenus(usersRes.data.users));
          }
          if (
            rolesRes.ok &&
            rolesRes.data?.dbConnected !== false &&
            Array.isArray(rolesRes.data?.roles) &&
            rolesRes.data.roles.length > 0
          ) {
            setRoleTemplates(
              rolesRes.data.roles.map((rt) => ({
                ...rt,
                permissions: sanitizePermissions({
                  ...rt.permissions,
                  allowedNavIds: Array.isArray(rt.permissions?.allowedNavIds)
                    ? rt.permissions.allowedNavIds
                    : deriveAllowedNavIdsFromMenus(rt.permissions?.allowedMenus ?? []),
                }),
              }))
            );
          }
        }

        if (dbConnected && authUser) {
          interface RefreshWorkspacePayload {
            seeded?: boolean;
            transactionsMeta?: {
              totalCount: number;
              loadedCount: number;
              minDateISO: string;
              maxDateISO: string;
              loadedFromDateISO: string;
              isPartial: boolean;
            };
            productsMeta?: {
              totalCount: number;
              dailyPricesPartial: boolean;
              dailyPricesFromDateISO: string;
            };
            settings?: AppSettings | null;
            calendarComparisonMode?: CalendarComparisonMode;
            branches?: Branch[];
            products?: Product[];
            targets?: SalesTarget[];
            itemTargets?: ItemTarget[];
            transactions?: Transaction[];
            dailyStockSnapshots?: DailyStockSnapshot[];
            dailyPerfRecords?: DailySalesPerfRecord[];
            histBaselines?: HistoricalStoreBaseline[];
            hijriCalendar?: HijriCalendarEntry[];
            uploadLogs?: UploadLogEntry[];
          }

          const wsRes = await apiFetch<RefreshWorkspacePayload>('/api/workspace', {
            silent: Boolean(options?.silent),
          }).catch(() => ({
            ok: false as const,
            status: 0,
            data: undefined,
          }));

          if (wsRes.ok && wsRes.data && wsRes.data.seeded) {
            const ws = wsRes.data;
            const pendingKeys = readPendingServerSyncKeys();
            const isPartialTx = Boolean(ws.transactionsMeta?.isPartial);
            if (ws.transactionsMeta) {
              transactionsMetaRef.current = {
                isPartial: isPartialTx,
                loadedFromDateISO: ws.transactionsMeta.loadedFromDateISO || '',
                minDateISO: ws.transactionsMeta.minDateISO || '',
                maxDateISO: ws.transactionsMeta.maxDateISO || '',
                totalCount:
                  ws.transactionsMeta.totalCount ??
                  (Array.isArray(ws.transactions) ? ws.transactions.length : 0),
              };
              setIsTransactionsPartial(isPartialTx);
              setLoadedTxFromDateISO(ws.transactionsMeta.loadedFromDateISO || '');
              loadedTxRangesRef.current.clear();
              inFlightTxRangesRef.current.clear();
            }
            if (ws.productsMeta) {
              productDailyPricesPartialRef.current = Boolean(ws.productsMeta.dailyPricesPartial);
              fullProductPricesPromiseRef.current = null;
            }

            const nextBranches =
              Array.isArray(ws.branches) && ws.branches.length > 0
                ? normalizeBranchCategories(ws.branches)
                : null;
            const nextProducts =
              !pendingKeys.has('products') && Array.isArray(ws.products) ? ws.products : null;
            const nextTargets =
              Array.isArray(ws.targets) && ws.targets.length > 0 ? ws.targets : null;
            const nextItemTargets =
              !pendingKeys.has('itemTargets') && Array.isArray(ws.itemTargets)
                ? ws.itemTargets
                : null;
            const nextTransactions =
              !pendingKeys.has('transactions') && Array.isArray(ws.transactions)
                ? deduplicateTransactions(ws.transactions)
                : null;
            const nextSnaps =
              !pendingKeys.has('dailyStockSnapshots') && Array.isArray(ws.dailyStockSnapshots)
                ? ws.dailyStockSnapshots
                : null;
            const nextPerf =
              !pendingKeys.has('dailyPerfRecords') && Array.isArray(ws.dailyPerfRecords)
                ? syncTxAggregatedDailyPerf(
                    nextTransactions ?? latestTransactionsRef.current,
                    deduplicateDailyPerfRecords(ws.dailyPerfRecords),
                    nextProducts ?? latestProductsRef.current,
                    nextBranches ?? latestBranchesRef.current,
                    {
                      ...(isPartialTx && ws.transactionsMeta?.loadedFromDateISO
                        ? { preserveTxAggregatedBeforeISO: ws.transactionsMeta.loadedFromDateISO }
                        : {}),
                      preserveExistingGpBeforeISO: getClosedMonthGpCutoffISO(),
                    }
                  )
                : null;
            const nextHist = Array.isArray(ws.histBaselines) ? ws.histBaselines : null;
            const nextHijri =
              Array.isArray(ws.hijriCalendar) && ws.hijriCalendar.length > 0
                ? ws.hijriCalendar
                : null;
            const nextLogs = Array.isArray(ws.uploadLogs) ? ws.uploadLogs : null;

            const syncedPatch: Record<string, unknown> = {
              ...(nextBranches ? { branches: nextBranches } : {}),
              ...(nextProducts ? { products: nextProducts } : {}),
              ...(nextTargets ? { targets: nextTargets } : {}),
              ...(nextItemTargets ? { itemTargets: nextItemTargets } : {}),
              ...(nextTransactions ? { transactions: nextTransactions } : {}),
              ...(nextSnaps ? { dailyStockSnapshots: nextSnaps } : {}),
              ...(nextPerf ? { dailyPerfRecords: nextPerf } : {}),
              ...(nextHist ? { histBaselines: nextHist } : {}),
              ...(nextHijri ? { hijriCalendar: nextHijri } : {}),
              ...(nextLogs ? { uploadLogs: nextLogs } : {}),
            };
            Object.entries(syncedPatch).forEach(([k, v]) => {
              lastPgSyncedValueRef.current[k] = v;
            });

            if (nextBranches) setBranches(nextBranches);
            if (nextProducts) {
              lastIdbWrittenRef.current.products = nextProducts;
              setProducts(nextProducts);
            }
            if (nextTargets) setTargets(nextTargets);
            if (nextItemTargets) {
              lastIdbWrittenRef.current.itemTargets = nextItemTargets;
              setItemTargets(nextItemTargets);
            }
            if (nextTransactions) {
              lastIdbWrittenRef.current.transactions = nextTransactions;
              setTransactions(nextTransactions);
            }
            if (nextSnaps) {
              lastIdbWrittenRef.current.dailyStockSnapshots = nextSnaps;
              setDailyStockSnapshots(nextSnaps);
            }
            if (nextPerf) {
              lastIdbWrittenRef.current.dailyPerfRecords = nextPerf;
              setDailyPerfRecords(nextPerf);
            }
            if (nextHist) setHistBaselines(nextHist);
            if (nextHijri) setHijriCalendar(nextHijri);
            if (nextLogs) setUploadLogs(nextLogs);
          }

          await Promise.all([
            hydrateMasterSubmenuDatasetsFromApi().catch(() => undefined),
            hydratePromoPeriodIndexesFromApi().catch(() => undefined),
            hydrateMemberReportFromApi().catch(() => undefined),
            hydrateBackupMetaFromApi().catch(() => undefined),
            hydrateTagProductRulesFromApi().catch(() => undefined),
            hydrateMasterTargetFromApi('store').catch(() => undefined),
            hydrateMasterTargetFromApi('marketplace').catch(() => undefined),
            hydrateMarketplaceSalesDatasetFromApi().catch(() => undefined),
            hydrateBudgetFinanceFromApi().catch(() => undefined),
          ]);
        } else {
          await hydrateMasterSubmenuDatasetsFromIdb().catch(() => undefined);
          await hydrateTagProductRulesFromApi().catch(() => undefined);
        }

        setRefreshVersion((v) => v + 1);
        setLastRefreshedAtISO(new Date().toISOString());
        window.dispatchEvent(new CustomEvent('mdmkt:global-refresh'));

        if (!options?.silent) {
          pushToast(options?.label || 'Data berhasil diperbarui');
        }
      } finally {
        refreshInFlightRef.current = false;
        window.setTimeout(() => setIsRefreshingWorkspace(false), 180);
      }
    },
    [authUser, dbConnected, pushToast]
  );

  return (
    <RetailStoreContext.Provider
      value={{
        activeMenu,
        activeModule,
        activeNavId,
        isNavigating: isPendingNav,
        pendingNavTarget,
        setActiveMenu,
        openModule: (moduleId: MainModuleId, initialNavId?: string) => {
          const allowedMenus = currentUser?.permissions.allowedMenus ?? [];
          const allowedNavIds = currentUser?.permissions.allowedNavIds;
          if (initialNavId) {
            selectNavNode(moduleId, initialNavId);
            return;
          }
          const firstLeaf = findFirstLeafForModule(moduleId, allowedMenus, allowedNavIds);
          if (firstLeaf) {
            selectNavNode(moduleId, firstLeaf.id);
          } else {
            setPendingNavTarget({ moduleId, nodeId: null });
            startNavTransition(() => {
              setActiveModule(moduleId);
              setActiveNavId(null);
            });
          }
        },
        selectNavNode,
        returnToLauncher,
        masterShortcut,
        navigateToMasterImport,
        branches,
        products,
        targets,
        itemTargets,
        transactions,
        isTransactionsPartial,
        loadedTxFromDateISO,
        ensureTransactionRangesLoaded,
        dailyStockSnapshots,
        dailyPerfRecords,
        histBaselines,
        hijriCalendar,
        hijriCalendarMap,
        calendarComparisonMode,
        setCalendarComparisonMode,
        uploadLogs,
        settings,
        filters,
        setSelectedBranchId,
        setDateRangePreset,
        setCustomDateRange,
        setSearchQuery,
        resetFilters,
        setDisplayUnit,
        productByItemCode,
        resolveItemHierarchy,
        isDataHydrated,
        dateBounds,
        filteredTransactions,
        previousTransactions,
        filteredPerfRecords,
        usingImportedDailyPerf,
        hasExplicitImportedPerf,
        kpiSummary,
        branchPerformance,
        addProduct,
        updateProduct,
        applyKkpPriceRevisions,
        deleteProduct,
        adjustStock,
        addBranch,
        updateBranch,
        deleteBranch,
        upsertTarget,
        upsertItemTarget,
        updateSettings,
        resetAllData,
        defaultSnapshotMeta,
        defaultBranchesSavedAtISO,
        saveBranchesAsDefaultTemplate,
        saveCurrentDataAsDefault,
        clearProducts,
        clearTransactions,
        clearHistBaselines,
        clearDailyStock,
        clearDailySalesPerformance,
        clearAllDataEmpty,
        deleteMasterDataByPeriod,
        refreshVersion,
        isRefreshingWorkspace,
        lastRefreshedAtISO,
        refreshWorkspaceData,
        importMasterProducts,
        importMasterPrices,
        importTransactions,
        importTargets,
        importDailyStock,
        importDailySalesPerformance,
        recordUploadLog,
        ensureFullProductDailyPrices,
        deleteUploadLog,
        clearUploadLogs,
        restoreBackupData,
        generateHijriCalendar,
        updateHijriCalendarEntry,
        adjustHijriCalendarOffset,
        importHijriCalendarEntries,
        resetHijriCalendarDefault,
        appUsers,
        roleTemplates,
        getRoleLabel,
        currentUser: scopedCurrentUser,
        accessibleBranches,
        loginWithUsername,
        logoutAppUser,
        addAppUser,
        updateAppUser,
        deleteAppUser,
        addRoleTemplate,
        updateRoleTemplate,
        deleteRoleTemplate,
        changeOwnPassword,
        autoBackupConfig,
        autoBackupServerPath,
        isAutoBackingUp,
        isSyncingToServer,
        updateAutoBackupConfig,
        triggerAutoBackup,
        toasts,
        pushToast,
        dismissToast,
      }}
    >
      {children}
    </RetailStoreContext.Provider>
  );
};

export function useRetailStore(): RetailStoreContextValue {
  const ctx = useContext(RetailStoreContext);
  if (!ctx) throw new Error('useRetailStore must be used within RetailStoreProvider');
  return ctx;
}
