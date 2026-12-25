import type { MainModuleId } from '../data/erpNavigation';

export type AppLanguage = 'id' | 'en';

export interface ModuleTranslation {
  title: string;
  subtitle: string;
}

export const MODULE_TRANSLATIONS: Record<AppLanguage, Record<MainModuleId, ModuleTranslation>> = {
  id: {
    marketing: {
      title: 'Marketing',
      subtitle: 'Promotions & Loyalty, Digital Marketing, Event & Program',
    },
    merchandising: {
      title: 'Merchandising',
      subtitle: 'Inventory & Stock, Target & Pricing',
    },
    'customer-service': {
      title: 'Customer Service',
      subtitle: 'Chatbot & Omnichannel, Service Operations',
    },
    marketplace: {
      title: 'Marketplace',
      subtitle: 'Planning & Ads (Target Simulation, Master Target & Ads)',
    },
    'analytic-report': {
      title: 'Report',
      subtitle: 'Sales & Margin, Promo/Stock/PO, Channel/Event/CS & AI Analytic',
    },
    master: {
      title: 'Master',
      subtitle: 'Data Import & Monitoring, Catalog/Stock/Price, Customer & Calendar',
    },
    kpi: {
      title: 'KPI',
      subtitle: 'Rencana Kinerja & Pencapaian Bulanan',
    },
    'budget-finance': {
      title: 'Budget & Finance',
      subtitle: 'Budget Tahunan, Pengajuan Mingguan, Pencairan & LPJ',
    },
  },
  en: {
    marketing: {
      title: 'Marketing',
      subtitle: 'Promotions & Loyalty, Digital Marketing, Event & Program',
    },
    merchandising: {
      title: 'Merchandising',
      subtitle: 'Inventory & Stock, Target & Pricing',
    },
    'customer-service': {
      title: 'Customer Service',
      subtitle: 'Chatbot & Omnichannel, Service Operations',
    },
    marketplace: {
      title: 'Marketplace',
      subtitle: 'Planning & Ads (Target Simulation, Master Target & Ads)',
    },
    'analytic-report': {
      title: 'Report',
      subtitle: 'Sales & Margin, Promo/Stock/PO, Channel/Event/CS & AI Analytic',
    },
    master: {
      title: 'Master',
      subtitle: 'Data Import & Monitoring, Catalog/Stock/Price, Customer & Calendar',
    },
    kpi: {
      title: 'KPI',
      subtitle: 'Performance Plan & Monthly Achievement',
    },
    'budget-finance': {
      title: 'Budget & Finance',
      subtitle: 'Annual Budget, Weekly Request, Disbursement & Settlement',
    },
  },
};

export const NAV_NODE_TRANSLATIONS: Record<AppLanguage, Record<string, string>> = {
  id: {
    // 1. Marketing
    'prm-kkp': 'Promo Worksheet (KKP)',
    'crm-member': 'Membership',
    'crm-campaign': 'Campaign',
    'crm-campaign-pengajuan': 'Submission',
    'crm-campaign-monitoring': 'Monitoring',
    'crm-campaign-report': 'Report',
    'crm-dm-meta': 'Meta',
    'crm-dm-tiktok': 'TikTok',
    'crm-dm-google': 'Google',
    'crm-event': 'Event',
    'crm-event-proposal': 'Proposal',
    'crm-event-jadwal': 'Event Schedule',
    'crm-program': 'Program',
    'crm-program-activity': 'Activity',
    'crm-program-monitoring': 'Monitoring',

    // 2. Merchandising
    'inv-product-view': 'Product View',
    'inv-mino-pkm': 'Minor - MPKM',
    'inv-flush-out': 'Monitoring Flush Out',
    'inv-flush-out-food': 'Food',
    'inv-flush-out-nonfood': 'Non-Food',
    'inv-monitoring-return': 'Monitoring Return',
    'inv-purchase-order': 'Purchase Order',
    'inv-po-jwp': 'JWP (Jadwal PO)',
    'inv-po-monitoring': 'Monitoring',
    'inv-forecast': 'Forecast',
    'tgt-simulasi-harga': 'Price Simulation',
    'tgt-target-gm': 'Target GM%',
    'tgt-simulasi-target-store': 'Target Simulation',
    'tgt-master-target-store': 'Master Target',

    // 3. Customer Service
    'crm-cs-chatbot-wa': 'WhatsApp',
    'crm-cs-chatbot-ig': 'Instagram',
    'crm-cs-chatbot-fb': 'Facebook',
    'crm-cs-chatbot-tt': 'TikTok',
    'crm-cs-chatbot-setting': 'Setting',
    'crm-cs-tickets': 'CS Tickets & Escalations',
    'crm-cs-overview': 'CS Overview',

    // 4. Marketplace
    'tgt-simulasi-target-marketplace': 'Target Simulation',
    'tgt-master-target-marketplace': 'Master Target',
    'mp-ads': 'Ads',

    // 5. Report
    'ar-sales-perform': 'Sales Perform',
    'ar-daily-sales': 'Daily Sales',
    'ar-gm': 'GM%',
    'ar-monthly-pptx': 'Monthly Report PPTX',
    'prm-report-promo': 'Promo Report',
    'ar-inventory': 'Inventory Report',
    'ar-inventory-oos': 'OOS',
    'ar-inventory-dsi': 'DSI',
    'ar-inventory-stock': 'Stock & Inventory Value',
    'inv-po-report': 'PO Report',
    'mp-report': 'Marketplace Report',
    'mp-report-sales': 'Sales',
    'mp-report-daily-sales': 'Daily Sales',
    'mp-report-promo': 'Promo',
    'mp-report-ads': 'Ads',
    'crm-event-report': 'Event Report',
    'ar-ai-analytic': 'AI Analytic',

    // 6. Master
    'mst-monitoring': 'Monitoring',
    'mst-sales': 'Sales',
    'mst-product': 'Product',
    'mst-tag-product': 'Tag Product',
    'mst-harga': 'Pricing',
    'mst-stok': 'Stock',
    'mst-member': 'Member',
    'mst-social-media': 'Social Media',
    'mst-event-cs': 'Event & CS',
    'mst-kalender': 'Calendar',

    // 7. KPI
    'kpi-dashboard': 'Rencana Kinerja & Pencapaian',
  },
  en: {
    // 1. Marketing
    'prm-kkp': 'Promo Worksheet (KKP)',
    'crm-member': 'Membership',
    'crm-campaign': 'Campaign',
    'crm-campaign-pengajuan': 'Submission',
    'crm-campaign-monitoring': 'Monitoring',
    'crm-campaign-report': 'Report',
    'crm-dm-meta': 'Meta',
    'crm-dm-tiktok': 'TikTok',
    'crm-dm-google': 'Google',
    'crm-event': 'Event',
    'crm-event-proposal': 'Proposal',
    'crm-event-jadwal': 'Event Schedule',
    'crm-program': 'Program',
    'crm-program-activity': 'Activity',
    'crm-program-monitoring': 'Monitoring',

    // 2. Merchandising
    'inv-product-view': 'Product View',
    'inv-mino-pkm': 'Minor - MPKM',
    'inv-flush-out': 'Monitoring Flush Out',
    'inv-flush-out-food': 'Food',
    'inv-flush-out-nonfood': 'Non-Food',
    'inv-monitoring-return': 'Monitoring Return',
    'inv-purchase-order': 'Purchase Order',
    'inv-po-jwp': 'JWP (Jadwal PO)',
    'inv-po-monitoring': 'Monitoring',
    'inv-forecast': 'Forecast',
    'tgt-simulasi-harga': 'Price Simulation',
    'tgt-target-gm': 'Target GM%',
    'tgt-simulasi-target-store': 'Target Simulation',
    'tgt-master-target-store': 'Master Target',

    // 3. Customer Service
    'crm-cs-chatbot-wa': 'WhatsApp',
    'crm-cs-chatbot-ig': 'Instagram',
    'crm-cs-chatbot-fb': 'Facebook',
    'crm-cs-chatbot-tt': 'TikTok',
    'crm-cs-chatbot-setting': 'Setting',
    'crm-cs-tickets': 'CS Tickets & Escalations',
    'crm-cs-overview': 'CS Overview',

    // 4. Marketplace
    'tgt-simulasi-target-marketplace': 'Target Simulation',
    'tgt-master-target-marketplace': 'Master Target',
    'mp-ads': 'Ads',

    // 5. Report
    'ar-sales-perform': 'Sales Perform',
    'ar-daily-sales': 'Daily Sales',
    'ar-gm': 'GM%',
    'ar-monthly-pptx': 'Monthly Report PPTX',
    'prm-report-promo': 'Promo Report',
    'ar-inventory': 'Inventory Report',
    'ar-inventory-oos': 'OOS',
    'ar-inventory-dsi': 'DSI',
    'ar-inventory-stock': 'Stock & Inventory Value',
    'inv-po-report': 'PO Report',
    'mp-report': 'Marketplace Report',
    'mp-report-sales': 'Sales',
    'mp-report-daily-sales': 'Daily Sales',
    'mp-report-promo': 'Promo',
    'mp-report-ads': 'Ads',
    'crm-event-report': 'Event Report',
    'ar-ai-analytic': 'AI Analytic',

    // 6. Master
    'mst-monitoring': 'Monitoring',
    'mst-sales': 'Sales',
    'mst-product': 'Product',
    'mst-tag-product': 'Tag Product',
    'mst-harga': 'Pricing',
    'mst-stok': 'Stock',
    'mst-member': 'Member',
    'mst-social-media': 'Social Media',
    'mst-event-cs': 'Event & CS',
    'mst-kalender': 'Calendar',

    // 7. KPI
    'kpi-dashboard': 'KPI Plan & Achievement',
  },
};

export const UI_TRANSLATIONS = {
  id: {
    brandTitle: 'MD & MKT Dashboard',
    // Login
    loginEmailLabel: 'Email / Username',
    loginEmailPlaceholder: 'Masukkan email atau username',
    loginPasswordLabel: 'Password',
    loginPasswordPlaceholder: 'Masukkan password',
    loginRemember: 'Ingat sesi',
    loginSubmit: 'Masuk',
    loginSubmitting: 'Memproses...',
    loginErrorFallback: 'Gagal masuk. Periksa email/username dan password Anda.',
    showPassword: 'Tampilkan password',
    hidePassword: 'Sembunyikan password',
    checkingSession: 'Memeriksa sesi login...',

    // TopBar
    mainMenu: 'Menu Utama',
    appSwitcherTitle: 'Daftar Main Menu',
    activeBadge: 'Aktif',
    openMainMenu: 'Halaman Utama',
    toggleSidebarShow: 'Tampilkan sidebar',
    toggleSidebarHide: 'Sembunyikan sidebar',
    switchToLight: 'Ubah ke Mode Cerah',
    switchToDark: 'Ubah ke Mode Gelap',
    fullscreenEnter: 'Layar Penuh',
    fullscreenExit: 'Keluar Layar Penuh',
    settingsAccess: 'Seting & Hak Akses',
    logout: 'Keluar Akun',
    loading: 'Memuat...',
    opening: 'Membuka...',
    refreshData: 'Refresh data dashboard',
    allStores: 'Semua Toko',
    allAccessStores: 'Semua Akses',
    days7: '7 Hari',
    days30: '30 Hari',
    months6: '6 Bulan',
    customDate: 'Custom Tanggal',
    done: 'Selesai',
    reset: 'Reset',
    onlyThis: 'Hanya',
    allStoresActive: 'Semua toko aktif',
    storesSelected: 'toko dipilih',

    // Smart Alerts
    smartAlertsTitle: 'Smart Alert',
    smartAlertsSubtitle: 'Notifikasi operasional & sistem real-time',
    smartAlertNormal: 'Semua sistem berjalan normal',
    smartAlertNormalDesc: 'Tidak ada peringatan kritis yang memerlukan tindakan segera.',
    smartAlertLowStock: 'Stok Produk Menipis',
    smartAlertLowStockDesc: 'SKU berada di bawah batas minimum stok.',
    smartAlertChatbot: 'Eskalasi Chatbot CS',
    smartAlertChatbotDesc: 'percakapan membutuhkan respons tim CS.',
    smartAlertSync: 'Sinkronisasi Database',
    smartAlertSyncDesc: 'Menyimpan perubahan terbaru ke PostgreSQL lokal...',

    // Blank Cover
    blankCoverHint: 'Pilih submenu di panel navigasi kiri untuk membuka halaman kerja.',
    blankCoverSectionLabel: 'Menu Induk Aktif',

    // Placeholder & Restricted
    placeholderReadyTitle: 'Modul Siap Dikembangkan',
    placeholderDefaultDesc:
      'Halaman ini sudah terpetakan pada struktur navigasi terbaru dan siap dikembangkan pada tahap berikutnya.',
    placeholderStatusBadge: 'Siap Pengembangan',
    backToMainMenu: 'Ke Main Menu',
    openAnalytics: 'Buka Analitik & Laporan',
    restrictedTitle: 'Akses Menu Dibatasi',
    restrictedDesc: 'tidak memiliki hak akses untuk membuka halaman ini. Hubungi administrator jika Anda membutuhkan akses.',
    selectMainMenu: 'Pilih Main Menu',

    // Chatbot Settings
    chatbotSettingsTitle: 'Pengaturan & Knowledge Base Chatbot',
    chatbotSettingsSubtitle:
      'Kelola AI Auto-Pilot, kredensial webhook/API, dan basis pengetahuan untuk seluruh kanal chatbot.',
    chatbotSaveSettings: 'Simpan Pengaturan',
    chatbotSavedToast: 'Pengaturan chatbot berhasil disimpan.',
    chatbotAutoPilot: 'AI Auto-Pilot Aktif',
    chatbotWebhookUrl: 'Webhook URL',
    chatbotAccountId: 'Account / Phone Number ID',
    chatbotApiToken: 'API Token',
    chatbotPersona: 'Persona & Gaya Bahasa Bot',
    chatbotStockInfo: 'Informasi Stok & Harga',
    chatbotActivePromos: 'Informasi Promo Aktif',
    chatbotBranches: 'Lokasi & Jam Operasional Cabang',
    chatbotReturnPolicy: 'Kebijakan Retur & Komplain',
  },
  en: {
    brandTitle: 'MD & MKT Dashboard',
    // Login
    loginEmailLabel: 'Email / Username',
    loginEmailPlaceholder: 'Enter email or username',
    loginPasswordLabel: 'Password',
    loginPasswordPlaceholder: 'Enter password',
    loginRemember: 'Remember me',
    loginSubmit: 'Sign In',
    loginSubmitting: 'Signing in...',
    loginErrorFallback: 'Sign in failed. Please check your email/username and password.',
    showPassword: 'Show password',
    hidePassword: 'Hide password',
    checkingSession: 'Checking session...',

    // TopBar
    mainMenu: 'Main Menu',
    appSwitcherTitle: 'Main Modules',
    activeBadge: 'Active',
    openMainMenu: 'Main Menu',
    toggleSidebarShow: 'Show sidebar',
    toggleSidebarHide: 'Hide sidebar',
    switchToLight: 'Switch to Light Mode',
    switchToDark: 'Switch to Dark Mode',
    fullscreenEnter: 'Fullscreen',
    fullscreenExit: 'Exit Fullscreen',
    settingsAccess: 'Settings & Access Control',
    logout: 'Sign Out',
    loading: 'Loading...',
    opening: 'Opening...',
    refreshData: 'Refresh dashboard data',
    allStores: 'All Stores',
    allAccessStores: 'All Access',
    days7: '7 Days',
    days30: '30 Days',
    months6: '6 Months',
    customDate: 'Custom Range',
    done: 'Done',
    reset: 'Reset',
    onlyThis: 'Only',
    allStoresActive: 'All active stores',
    storesSelected: 'stores selected',

    // Smart Alerts
    smartAlertsTitle: 'Smart Alerts',
    smartAlertsSubtitle: 'Real-time operational & system notifications',
    smartAlertNormal: 'All systems operating normally',
    smartAlertNormalDesc: 'No critical alerts require immediate action.',
    smartAlertLowStock: 'Low Stock Alert',
    smartAlertLowStockDesc: 'SKUs are currently below minimum stock threshold.',
    smartAlertChatbot: 'CS Chatbot Escalations',
    smartAlertChatbotDesc: 'conversations require human CS attention.',
    smartAlertSync: 'Database Sync',
    smartAlertSyncDesc: 'Saving latest changes to local PostgreSQL...',

    // Blank Cover
    blankCoverHint: 'Select a submenu item on the left sidebar to open the workspace.',
    blankCoverSectionLabel: 'Active Section',

    // Placeholder & Restricted
    placeholderReadyTitle: 'Module Ready',
    placeholderDefaultDesc:
      'This module is registered in the navigation hierarchy and ready for operational features in the next phase.',
    placeholderStatusBadge: 'Ready to Build',
    backToMainMenu: 'Main Menu',
    openAnalytics: 'Open Analytic & Report',
    restrictedTitle: 'Access Restricted',
    restrictedDesc: 'does not have permission to access this page. Contact an administrator if you need access.',
    selectMainMenu: 'Select Main Menu',

    // Chatbot Settings
    chatbotSettingsTitle: 'Chatbot Settings & Knowledge Base',
    chatbotSettingsSubtitle:
      'Manage AI Auto-Pilot, webhook/API credentials, and knowledge base across all chatbot channels.',
    chatbotSaveSettings: 'Save Settings',
    chatbotSavedToast: 'Chatbot settings saved successfully.',
    chatbotAutoPilot: 'AI Auto-Pilot Enabled',
    chatbotWebhookUrl: 'Webhook URL',
    chatbotAccountId: 'Account / Phone Number ID',
    chatbotApiToken: 'API Token',
    chatbotPersona: 'Bot Persona & Tone',
    chatbotStockInfo: 'Stock & Pricing Knowledge',
    chatbotActivePromos: 'Active Promotions Info',
    chatbotBranches: 'Store Locations & Hours',
    chatbotReturnPolicy: 'Return & Escalation Policy',
  },
} as const;

export type UiTranslationKey = keyof typeof UI_TRANSLATIONS.id;
