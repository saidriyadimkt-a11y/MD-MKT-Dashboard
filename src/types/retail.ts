export type MenuKey =
  | 'menu-utama'
  | 'marketing-dashboard'
  | 'dm-meta'
  | 'dm-tiktok'
  | 'dm-google'
  | 'sales-perform'
  | 'report-spd-std-apc'
  | 'report-gm'
  | 'report-stok'
  | 'inv-product-view'
  | 'inv-mino-pkm'
  | 'inv-po-jwp'
  | 'inv-po-monitoring'
  | 'inv-po-report'
  | 'inv-forecast'
  | 'report-monthly-pptx'
  | 'report-member'
  | 'report-promo'
  | 'simulasi-promo'
  | 'simulasi-harga'
  | 'target-gm'
  | 'simulasi-target'
  | 'monitoring-upload'
  | 'ai-analisis'
  | 'master'
  | 'master-target'
  | 'master-tag-product'
  | 'master-kalender'
  | 'kpi'
  | 'budget-finance'
  | 'seting';

export type CalendarComparisonMode = 'masehi' | 'hijriyah';

export interface HijriCalendarEntry {
  masehiISO: string; // Primary Key: YYYY-MM-DD
  hijriDay: number; // 1-30
  hijriMonth: number; // 1-12
  hijriMonthName: string; // Muharram..Dzulhijjah
  hijriYear: number; // e.g. 1445..1450
  hijriFormatted: string; // DD/NamaBulan/YYYY e.g. 23/Rajab/1448
  lyMasehiISO: string; // Tanggal_Pembanding_LY (YYYY-MM-DD)
  diffDays: number; // Selisih hari tahunan (-10 / -11 hari per tahun)
  eventMusiman: string; // Pre-Ramadan | Ramadan | Idul Fitri | Haji | Reguler | dll
  isEdgeCase29?: boolean; // True jika tgl 30 dipetakan ke tgl 29 di tahun lalu
  isManualOverride?: boolean; // True jika hasil edit manual / import Excel
}

export type AiModelMode = 'fast' | 'standard' | 'deep' | 'agentic';

export interface AiGroundingSource {
  title: string;
  uri: string;
}

export interface AiTokenUsage {
  promptTokens: number;
  outputTokens: number;
  thinkingTokens: number;
  totalTokens: number;
}

export interface AiToolCallTrace {
  toolName: string;
  label: string;
  summary: string;
  rowCount?: number;
}

export interface AiChatMessage {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  modelUsed: string;
  tier?: AiModelMode;
  groundingSources: AiGroundingSource[];
  tokenUsage?: AiTokenUsage;
  toolsUsed?: AiToolCallTrace[];
  createdAtISO: string;
}

export interface AiChatSession {
  id: string;
  title: string;
  modelMode: AiModelMode;
  messageCount: number;
  updatedAtISO: string;
}

export type StoreType = 'Same Store' | 'New Store';
export type BranchCategory = 'Toko' | 'Warehouse';
export type DisplayUnit = 'full' | 'million' | 'billion';

export type PaymentMethod = 'QRIS' | 'Tunai' | 'Debit' | 'E-Wallet';
export type TransactionStatus = 'Selesai' | 'Proses' | 'Retur';
export type DateRangePreset = '7d' | '30d' | '6m' | 'custom';

export interface Branch {
  id: string;
  code: string;
  name: string;
  city: string;
  manager: string;
  category?: BranchCategory;
  storeType: StoreType;
  status: 'aktif' | 'nonaktif';
}

export interface Product {
  id: string;
  itemCode: string;
  sku: string;
  name: string;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  brand?: string;
  baseUom: string;
  costPrice: number;
  sellPrice: number;
  dailyCostByDate?: Record<string, number>;
  dailySellPriceByDate?: Record<string, number>;
  minStock: number;
  tag?: string;
  status?: 'Active' | 'Inactive';
  imageUrl?: string;
  stockByBranch: Record<string, number>;
}

export interface ItemTarget {
  id: string;
  itemCode: string;
  branchId: string; // 'all' or specific branch id
  targetNs: number;
  targetGp: number;
  targetGmPct: number;
}

export interface MonthlyBranchTarget {
  targetNs: number;
  targetGp: number;
}

export interface SalesTarget {
  branchId: string;
  dailySpdTarget: number;
  dailyStdTarget: number;
  apcTarget: number;
  /** Optional monthly NS & GP targets keyed by "YYYY-MM" (e.g. "2026-01".."2026-12") */
  monthlyTargets?: Record<string, MonthlyBranchTarget>;
}

export interface DailyStockSnapshot {
  dateISO: string;
  branchId: string;
  itemCode: string;
  qty: number;
  itemName?: string;
  tag?: string;
  tagValue?: string;
  status?: string;
  isOosReport?: boolean;
}

export interface HistoricalStoreBaseline {
  branchId: string;
  subdept: string;
  mtdLy2Ns: number; // Nov-24
  mtdLy2Gp: number;
  mtdLy1Ns: number; // Nov-25
  mtdLy1Gp: number;
  mtdLy1TxCount?: number; // Nov-25 transaction count
  ytd2024Ns: number;
  ytd2024Gp: number;
  ytd2025Ns: number;
  ytd2025Gp: number;
  ytd2025TxCount?: number; // 2025 transaction count
  ytd2026PriorNs: number; // Jan-May 2026 baseline before 180-day live ledger
  ytd2026PriorGp: number;
  ytd2026TargetNs: number;
  ytd2026TargetGp: number;
}

export interface TransactionItem {
  productId: string;
  itemCode: string;
  productName: string;
  sku: string;
  qty: number;
  baseUom?: string;
  unitPrice: number;
  discount: number;
  dpp: number;
  vat: number;
  total: number;
  imageUrl?: string;
  subcategory?: string;
  dept?: string;
  subdept?: string;
  category?: string;
  costAmount?: number;
  grossProfit?: number;
  tag?: string;
  roleGroup?: string;
}

export interface Transaction {
  id: string;
  receiptNo: string;
  dateISO: string; // YYYY-MM-DD
  timeStr: string; // HH:mm
  hour: number;
  branchId: string;
  customerId: string;
  customerName: string;
  cashierName: string;
  paymentMethod: PaymentMethod;
  status: TransactionStatus;
  items: TransactionItem[];
  totalAmount: number; // Total inc VAT / PPN
  totalDpp: number; // Net Sales DPP (NS - PPN)
}

export interface AppSettings {
  storeBrandName: string;
  ownerName: string;
  ownerRole: string;
  lowStockThreshold: number;
  displayUnit: DisplayUnit;
  themeMode: 'light' | 'dark';
}

export interface GlobalFilterState {
  selectedBranchId: string; // 'all' or branchId
  dateRangePreset: DateRangePreset;
  customStartDate: string;
  customEndDate: string;
  searchQuery: string;
}

export interface ToastMessage {
  id: string;
  title: string;
  type: 'success' | 'info' | 'warning';
}

export interface ResolvedHierarchy {
  itemCode: string;
  sku: string;
  name: string;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  costPrice: number;
  sellPrice: number;
  hasDailyCost?: boolean;
  tag?: string;
  status?: 'Active' | 'Inactive';
  roleGroup?: string;
  mapped: boolean;
  imageUrl?: string;
}

export type BuiltInUserRole = 'super_admin' | 'area_manager' | 'store_supervisor' | 'staff_laporan';
export type UserRole = string;
export type UserAccessMode = 'view_only' | 'edit';

export interface MenuActionPermission {
  view: boolean;
  edit: boolean;
  delete: boolean;
}

export interface UserPermissions {
  allowedMenus: MenuKey[];
  allowedNavIds?: string[]; // Granular leaf submenu IDs from ERP_MODULES + 'seting'
  /** Granular per-menu CRUD permissions keyed by navId */
  menuActions?: Record<string, MenuActionPermission>;
  allowedBranchIds: string[]; // Empty array means access to all branches
  accessMode?: UserAccessMode; // 'view_only' (Hanya Lihat) | 'edit' (Edit & Import)
  canExport: boolean;
  canImport: boolean;
  canEditMaster: boolean;
  canClearData: boolean;
  canManageUsers: boolean;
  /** Hak akses membuka tombol & panel Simulasi Harga di menu Merchandising > Inventory & Stock > Product View */
  canProductViewPriceSim?: boolean;
  /** Hak akses melihat & mengubah panel Koneksi & AI (Webhook, Phone Number ID, API Token) di Customer Service > Setting */
  canManageChatbotApi?: boolean;
  /** Hak akses membuka/kunci ulang periode pengisian bulanan KPI yang terkunci. */
  canUnlockKpiPeriod?: boolean;
  /** Versi tampilan Report Realisasi Budget: 'full' (Tahunan+Mingguan+Realisasi semua tim) | 'weekly_only' (Mingguan+Realisasi milik user/bagian) */
  budgetReportScope?: 'full' | 'weekly_only';
}

export interface RoleTemplate {
  id: string;
  name: string;
  description?: string;
  permissions: UserPermissions;
  isSystem?: boolean;
  createdAtISO: string;
  updatedAtISO?: string;
}

export interface AppUserAccount {
  id: string;
  email?: string;
  username: string;
  fullName: string;
  role: UserRole;
  jobTitle?: string;
  passwordHash: string;
  isActive: boolean;
  permissions: UserPermissions;
  createdAtISO: string;
  lastLoginISO?: string;
}

export interface DailySalesPerfRecord {
  id: string; // `${branchId}::${dateISO}`
  dateISO: string; // YYYY-MM-DD
  dayLabel: string; // e.g. "1 Sunday"
  branchId: string;
  siteName: string; // Original Site name from report, e.g. "Outlet Nyamplungan"
  spdActual: number;
  spdLm: number;
  spdLy: number;
  spdGrowthLmPct: number | null;
  spdGrowthLyPct: number | null;
  stdActual: number;
  stdLm: number;
  stdLy: number;
  stdGrowthLmPct: number | null;
  stdGrowthLyPct: number | null;
  apcActual: number;
  apcLm: number;
  apcLy: number;
  apcGrowthLmPct: number | null;
  apcGrowthLyPct: number | null;
  source?: 'imported' | 'tx-aggregated';
  grossProfitActual?: number;
  netSalesDpp?: number;
}

export type ImportKind =
  | 'customer-invoices'
  | 'master-product'
  | 'targets'
  | 'daily-stock'
  | 'oos-report'
  | 'daily-sales-perf'
  | 'master-harga'
  | 'master-member'
  | 'master-social-media'
  | 'master-event-cs'
  | 'master-tag-product';

export interface UploadLogEntry {
  id: string;
  fileName: string;
  importKind: ImportKind;
  importMode: 'merge' | 'replace';
  uploadedAtISO: string;
  uploadedByUsername: string;
  uploadedByName: string;
  rowCount: number;
  coveredDates: string[]; // Unique sorted YYYY-MM-DD dates (up to 400)
  branchLabels: string[];
  summaryText: string;
}

