import React from 'react';
import {
  Megaphone,
  Tag,
  Sparkles,
  FileSpreadsheet,
  Users,
  Store,
  ShoppingBag,
  Target,
  Radio,
  BarChart3,
  Share2,
  Headphones,
  Calculator,
  BadgeDollarSign,
  Database,
  DollarSign,
  Boxes,
  UserCheck,
  Package,
  Tags,
  CalendarRange,
  CalendarCheck2,
  TrendingUp,
  FileBarChart2,
  BrainCircuit,
  Percent,
  Globe,
  PlaySquare,
  MapPin,
  Bot,
  MessageCircle,
  Instagram,
  Facebook,
  Settings2,
  ClipboardList,
  Ticket,
  CalendarDays,
  CalendarX,
  FileText,
  Activity,
  ShieldCheck,
  Layers,
  Palette,
  Presentation,
  Gauge,
  Award,
  RotateCcw,
} from 'lucide-react';
import { ImportKind, MenuKey } from '../types/retail';

export type MainModuleId =
  | 'marketing'
  | 'merchandising'
  | 'customer-service'
  | 'marketplace'
  | 'analytic-report'
  | 'master'
  | 'kpi'
  | 'budget-finance';

export type MasterScope = 'sales' | 'stok' | 'product' | 'all';

export type MasterDatasetKind =
  | 'master-harga'
  | 'master-member'
  | 'master-social-media'
  | 'master-event-cs'
  | 'master-tag-product';

export type ChatbotChannelKey = 'whatsapp' | 'instagram' | 'facebook' | 'tiktok';

export type TargetChannel = 'store' | 'marketplace';

export type ReportStockTab = 'overview' | 'oos' | 'dsi';

export interface ErpNavNode {
  id: string;
  label: string;
  icon: React.ComponentType<{ className?: string }>;
  /** Optional sidebar section/group heading displayed above top-level nodes */
  section?: string;
  /** Optional concise breadcrumb group label for 1-level leaves inside a section */
  sectionBreadcrumb?: string;
  targetMenu?: Exclude<MenuKey, 'menu-utama'>;
  targetChannel?: TargetChannel;
  stockTab?: ReportStockTab;
  masterTab?: 'produk' | 'cabang' | 'target' | 'import';
  masterScope?: MasterScope;
  masterDatasetKind?: MasterDatasetKind;
  chatbotChannel?: ChatbotChannelKey;
  isChatbotSettings?: boolean;
  importKind?: ImportKind;
  placeholderDescription?: string;
  children?: ErpNavNode[];
}

export interface ErpModuleConfig {
  id: MainModuleId;
  title: string;
  subtitle: string;
  icon: React.ComponentType<{ className?: string }>;
  nodes: ErpNavNode[];
}

export const ERP_MODULES: ErpModuleConfig[] = [
  // 1. MARKETING (MKT)
  {
    id: 'marketing',
    title: 'Marketing',
    subtitle: 'Promotions & Loyalty, Digital Marketing, Event & Program',
    icon: Megaphone,
    nodes: [
      // Section: Promotions & Loyalty
      {
        id: 'prm-kkp',
        label: 'Promo Worksheet (KKP)',
        icon: Calculator,
        section: 'Promotions & Loyalty',
        targetMenu: 'simulasi-promo',
      },
      {
        id: 'crm-member',
        label: 'Membership',
        icon: UserCheck,
        section: 'Promotions & Loyalty',
        targetMenu: 'report-member',
      },
      {
        id: 'crm-design',
        label: 'Design',
        icon: Palette,
        section: 'Promotions & Loyalty',
        children: [
          {
            id: 'crm-design-proposal',
            label: 'Proposal',
            icon: FileText,
          },
          {
            id: 'crm-design-schedule',
            label: 'Schedule',
            icon: CalendarRange,
          },
          {
            id: 'crm-design-report',
            label: 'Report',
            icon: FileBarChart2,
          },
        ],
      },
      // Section: Digital Marketing
      {
        id: 'crm-dm-meta',
        label: 'Meta',
        icon: Share2,
        section: 'Digital Marketing',
        targetMenu: 'dm-meta',
      },
      {
        id: 'crm-dm-tiktok',
        label: 'TikTok',
        icon: PlaySquare,
        section: 'Digital Marketing',
        targetMenu: 'dm-tiktok',
      },
      {
        id: 'crm-dm-google',
        label: 'Google',
        icon: MapPin,
        section: 'Digital Marketing',
        targetMenu: 'dm-google',
      },
      // Section: Event & Program
      {
        id: 'crm-event',
        label: 'Event',
        icon: CalendarDays,
        section: 'Event & Program',
        children: [
          {
            id: 'crm-event-proposal',
            label: 'Proposal',
            icon: FileText,
            placeholderDescription:
              'Pengajuan, review anggaran, dan persetujuan proposal event promosi toko maupun komunitas.',
          },
          {
            id: 'crm-event-jadwal',
            label: 'Event Schedule',
            icon: CalendarRange,
            placeholderDescription:
              'Kalender pelaksanaan jadwal event, penugasan outlet, dan timeline persiapan operasional.',
          },
          {
            id: 'crm-event-report',
            label: 'Report',
            icon: FileBarChart2,
            placeholderDescription:
              'Laporan rekapitulasi acara yang telah dilaksanakan beserta pencapaian sales.',
          },
        ],
      },
      {
        id: 'crm-program',
        label: 'Program',
        icon: ClipboardList,
        section: 'Event & Program',
        children: [
          {
            id: 'crm-program-activity',
            label: 'Activity',
            icon: Activity,
            placeholderDescription:
              'Catatan aktivitas tim event, kunjungan mitra, dan dokumentasi pelaksanaan program lapangan.',
          },
          {
            id: 'crm-program-monitoring',
            label: 'Monitoring',
            icon: ShieldCheck,
            placeholderDescription:
              'Monitoring progres kerjasama, status pencapaian target mitra, dan tindak lanjut program.',
          },
          {
            id: 'crm-campaign',
            label: 'Campaign',
            icon: Sparkles,
            children: [
              {
                id: 'crm-campaign-pengajuan',
                label: 'Submission',
                icon: FileText,
                placeholderDescription:
                  'Pengajuan kampanye promosi, voucher, dan program loyalitas pelanggan.',
              },
              {
                id: 'crm-campaign-monitoring',
                label: 'Monitoring',
                icon: ShieldCheck,
                placeholderDescription:
                  'Monitoring pelaksanaan campaign yang sedang berjalan dan pencapaian target.',
              },
              {
                id: 'crm-campaign-report',
                label: 'Report',
                icon: FileBarChart2,
                placeholderDescription:
                  'Laporan hasil dan evaluasi performa campaign promosi & loyalitas.',
              },
            ],
          },
        ],
      },
    ],
  },

  // 2. MERCHANDISING (MD)
  {
    id: 'merchandising',
    title: 'Merchandising',
    subtitle: 'Inventory & Stock, Target & Pricing',
    icon: Boxes,
    nodes: [
      // Section: Inventory & Stock
      {
        id: 'inv-product-view',
        label: 'Product View',
        icon: Package,
        section: 'Inventory & Stock',
        targetMenu: 'inv-product-view',
      },
      {
        id: 'inv-mino-pkm',
        label: 'Minor - MPKM',
        icon: Layers,
        section: 'Inventory & Stock',
        targetMenu: 'inv-mino-pkm',
      },
      {
        id: 'inv-flush-out',
        label: 'Monitoring Flush Out',
        icon: Gauge,
        section: 'Inventory & Stock',
        children: [
          {
            id: 'inv-flush-out-food',
            label: 'Food',
            icon: Package,
            placeholderDescription:
              'Simulasi promo flush out, monitoring tanggal expired (ED), dan rekap per toko item Food.',
          },
          {
            id: 'inv-flush-out-nonfood',
            label: 'Non-Food',
            icon: ShoppingBag,
            placeholderDescription:
              'Simulasi promo flush out, monitoring PO, GP, dan rekap per toko item Non-Food.',
          },
        ],
      },
      {
        id: 'inv-purchase-order',
        label: 'Purchase Order',
        icon: ShoppingBag,
        section: 'Inventory & Stock',
        children: [
          {
            id: 'inv-po-jwp',
            label: 'JWP (Jadwal PO)',
            icon: CalendarCheck2,
            targetMenu: 'inv-po-jwp',
          },
          {
            id: 'inv-po-monitoring',
            label: 'Monitoring',
            icon: Activity,
            targetMenu: 'inv-po-monitoring',
          },
        ],
      },
      {
        id: 'inv-forecast',
        label: 'Forecast',
        icon: TrendingUp,
        section: 'Inventory & Stock',
        targetMenu: 'inv-forecast',
      },
      {
        id: 'inv-monitoring-return',
        label: 'Monitoring Return',
        icon: RotateCcw,
        section: 'Inventory & Stock',
        placeholderDescription:
          'Monitoring return barang ke supplier, aging, SLA, nilai HPP, dan rasio terhadap Net Sales.',
      },
      // Section: Target & Pricing
      {
        id: 'tgt-simulasi-harga',
        label: 'Price Simulation',
        icon: BadgeDollarSign,
        section: 'Target & Pricing',
        targetMenu: 'simulasi-harga',
      },
      {
        id: 'tgt-target-gm',
        label: 'Target GM%',
        icon: Percent,
        section: 'Target & Pricing',
        targetMenu: 'target-gm',
      },
      {
        id: 'tgt-simulasi-target-store',
        label: 'Target Simulation',
        icon: Target,
        section: 'Target & Pricing',
        targetMenu: 'simulasi-target',
        targetChannel: 'store',
      },
      {
        id: 'tgt-master-target-store',
        label: 'Master Target',
        icon: FileBarChart2,
        section: 'Target & Pricing',
        children: [
          {
            id: 'tgt-master-target-store-annual',
            label: 'Target Tahunan',
            icon: FileBarChart2,
            targetMenu: 'master-target',
            targetChannel: 'store',
          },
          {
            id: 'tgt-master-target-store-daily',
            label: 'Target Bulanan',
            icon: CalendarCheck2,
            targetMenu: 'master-target',
            targetChannel: 'store',
          },
        ],
      },
    ],
  },

  // 3. CUSTOMER SERVICE (CS — Standalone)
  {
    id: 'customer-service',
    title: 'Customer Service',
    subtitle: 'Chatbot & Omnichannel, Service Operations',
    icon: Headphones,
    nodes: [
      // Section: Chatbot & Omnichannel
      {
        id: 'crm-cs-chatbot-wa',
        label: 'WhatsApp',
        icon: MessageCircle,
        section: 'Chatbot & Omnichannel',
        sectionBreadcrumb: 'Chatbot',
        chatbotChannel: 'whatsapp',
      },
      {
        id: 'crm-cs-chatbot-ig',
        label: 'Instagram',
        icon: Instagram,
        section: 'Chatbot & Omnichannel',
        sectionBreadcrumb: 'Chatbot',
        chatbotChannel: 'instagram',
      },
      {
        id: 'crm-cs-chatbot-fb',
        label: 'Facebook',
        icon: Facebook,
        section: 'Chatbot & Omnichannel',
        sectionBreadcrumb: 'Chatbot',
        chatbotChannel: 'facebook',
      },
      {
        id: 'crm-cs-chatbot-tt',
        label: 'TikTok',
        icon: PlaySquare,
        section: 'Chatbot & Omnichannel',
        sectionBreadcrumb: 'Chatbot',
        chatbotChannel: 'tiktok',
      },
      {
        id: 'crm-cs-chatbot-setting',
        label: 'Setting',
        icon: Settings2,
        section: 'Chatbot & Omnichannel',
        sectionBreadcrumb: 'Chatbot',
        isChatbotSettings: true,
      },
      // Section: Service Operations
      {
        id: 'crm-cs-tickets',
        label: 'CS Tickets & Escalations',
        icon: Ticket,
        section: 'Service Operations',
        placeholderDescription:
          'Antrean tiket komplain pelanggan, eskalasi dari chatbot AI, dan pelacakan penyelesaian CS.',
      },
      {
        id: 'crm-cs-overview',
        label: 'CS Overview',
        icon: BarChart3,
        section: 'Service Operations',
        placeholderDescription:
          'Ringkasan SLA layanan pelanggan, volume interaksi per kanal, dan kepuasan pelanggan secara real-time.',
      },
    ],
  },

  // 4. MARKETPLACE (MP)
  {
    id: 'marketplace',
    title: 'Marketplace',
    subtitle: 'Planning & Ads (Target Simulation, Master Target & Ads)',
    icon: Store,
    nodes: [
      // Section: Planning & Ads
      {
        id: 'tgt-simulasi-target-marketplace',
        label: 'Target Simulation',
        icon: Target,
        section: 'Planning & Ads',
        targetMenu: 'simulasi-target',
        targetChannel: 'marketplace',
      },
      {
        id: 'tgt-master-target-marketplace',
        label: 'Master Target',
        icon: FileBarChart2,
        section: 'Planning & Ads',
        children: [
          {
            id: 'tgt-master-target-marketplace-annual',
            label: 'Target Tahunan',
            icon: FileBarChart2,
            targetMenu: 'master-target',
            targetChannel: 'marketplace',
          },
          {
            id: 'tgt-master-target-marketplace-daily',
            label: 'Target Bulanan',
            icon: CalendarCheck2,
            targetMenu: 'master-target',
            targetChannel: 'marketplace',
          },
        ],
      },
      {
        id: 'mp-ads',
        label: 'Ads',
        icon: Radio,
        section: 'Planning & Ads',
        placeholderDescription:
          'Monitoring biaya iklan marketplace, ROAS, impresi, dan konversi toko online.',
      },
    ],
  },

  // 5. REPORT (Analytic & Report — Central Reporting Hub)
  {
    id: 'analytic-report',
    title: 'Report',
    subtitle: 'Sales & Margin, Promo/Stock/PO, Channel/Event/CS & AI Analytic',
    icon: BarChart3,
    nodes: [
      // Section: Sales & Margin
      {
        id: 'ar-sales-perform',
        label: 'Sales Perform',
        icon: TrendingUp,
        section: 'Sales & Margin',
        targetMenu: 'sales-perform',
      },
      {
        id: 'ar-daily-sales',
        label: 'Daily Sales',
        icon: FileBarChart2,
        section: 'Sales & Margin',
        targetMenu: 'report-spd-std-apc',
      },
      {
        id: 'ar-gm',
        label: 'GM%',
        icon: Percent,
        section: 'Sales & Margin',
        targetMenu: 'report-gm',
      },
      {
        id: 'ar-monthly-pptx',
        label: 'Monthly Report PPTX',
        icon: Presentation,
        section: 'Sales & Margin',
        targetMenu: 'report-monthly-pptx',
      },
      // Section: Promo, Stock & PO
      {
        id: 'prm-report-promo',
        label: 'Promo Report',
        icon: FileSpreadsheet,
        section: 'Promo, Stock & PO',
        targetMenu: 'report-promo',
      },
      {
        id: 'ar-inventory',
        label: 'Inventory Report',
        icon: Boxes,
        section: 'Promo, Stock & PO',
        children: [
          {
            id: 'ar-inventory-oos',
            label: 'OOS',
            icon: CalendarX,
            targetMenu: 'report-stok',
            stockTab: 'oos',
          },
          {
            id: 'ar-inventory-dsi',
            label: 'DSI',
            icon: Gauge,
            targetMenu: 'report-stok',
            stockTab: 'dsi',
          },
          {
            id: 'ar-inventory-stock',
            label: 'Stock & Inventory Value',
            icon: Boxes,
            targetMenu: 'report-stok',
            stockTab: 'overview',
          },
        ],
      },
      {
        id: 'inv-po-report',
        label: 'PO Report',
        icon: FileBarChart2,
        section: 'Promo, Stock & PO',
        targetMenu: 'inv-po-report',
      },
      // Section: Channel, Event & CS
      {
        id: 'mp-report',
        label: 'Marketplace Report',
        icon: Store,
        section: 'Channel, Event & CS',
        children: [
          {
            id: 'mp-report-sales',
            label: 'Sales',
            icon: TrendingUp,
            placeholderDescription:
              'Rekap penjualan bersih marketplace per toko, SKU, dan periode.',
          },
          {
            id: 'mp-report-daily-sales',
            label: 'Daily Sales',
            icon: CalendarDays,
            placeholderDescription:
              'Laporan harian detail marketplace: SPD, TCD, STD, APC, dan rincian per jam.',
          },
          {
            id: 'mp-report-promo',
            label: 'Promo',
            icon: Tag,
            placeholderDescription:
              'Evaluasi performa voucher, flash sale, dan kampanye marketplace.',
          },
          {
            id: 'mp-report-ads',
            label: 'Ads',
            icon: Sparkles,
            placeholderDescription:
              'Laporan detail kinerja iklan berbayar marketplace per kampanye.',
          },
        ],
      },
      {
        id: 'crm-event-report',
        label: 'Event Report',
        icon: FileBarChart2,
        section: 'Channel, Event & CS',
        placeholderDescription:
          'Evaluasi hasil penjualan, traffic pengunjung, dan ROI event yang telah dilaksanakan.',
      },
      // Section: Intelligence
      {
        id: 'ar-ai-analytic',
        label: 'AI Analytic',
        icon: BrainCircuit,
        section: 'Intelligence',
        targetMenu: 'ai-analisis',
      },
    ],
  },

  // 6. MASTER (Master Data)
  {
    id: 'master',
    title: 'Master',
    subtitle: 'Data Import & Monitoring, Catalog/Stock/Price, Customer & Calendar',
    icon: Database,
    nodes: [
      // Section: Data Import & Monitoring
      {
        id: 'mst-monitoring',
        label: 'Monitoring',
        icon: CalendarCheck2,
        section: 'Data Import & Monitoring',
        targetMenu: 'monitoring-upload',
      },
      {
        id: 'mst-sales',
        label: 'Sales',
        icon: Database,
        section: 'Data Import & Monitoring',
        targetMenu: 'master',
        masterTab: 'import',
        masterScope: 'sales',
        importKind: 'customer-invoices',
      },
      // Section: Catalog, Stock & Price
      {
        id: 'mst-product',
        label: 'Product',
        icon: Package,
        section: 'Catalog, Stock & Price',
        targetMenu: 'master',
        masterTab: 'produk',
        masterScope: 'product',
      },
      {
        id: 'mst-tag-product',
        label: 'Tag Product',
        icon: Tags,
        section: 'Catalog, Stock & Price',
        targetMenu: 'master-tag-product',
        placeholderDescription:
          'Role Master Tag Product manual dengan ceklist kondisi Toko/Grosir & DC serta Role of Category Group.',
      },
      {
        id: 'mst-harga',
        label: 'Pricing',
        icon: DollarSign,
        section: 'Catalog, Stock & Price',
        masterDatasetKind: 'master-harga',
        placeholderDescription:
          'Import dan pengelolaan Master Data Harga (HPP, Harga Jual, dan margin per Item Code).',
      },
      {
        id: 'mst-stok',
        label: 'Stock',
        icon: Boxes,
        section: 'Catalog, Stock & Price',
        targetMenu: 'master',
        masterTab: 'import',
        masterScope: 'stok',
        importKind: 'daily-stock',
      },
      // Section: Customer, Channel & Schedule
      {
        id: 'mst-member',
        label: 'Member',
        icon: UserCheck,
        section: 'Customer, Channel & Schedule',
        masterDatasetKind: 'master-member',
        placeholderDescription:
          'Import dan pengelolaan Master Data Member pelanggan, tier keanggotaan, dan poin.',
      },
      {
        id: 'mst-social-media',
        label: 'Social Media',
        icon: Share2,
        section: 'Customer, Channel & Schedule',
        masterDatasetKind: 'master-social-media',
        placeholderDescription:
          'Import dan pengelolaan Master Akun kanal media sosial resmi (Meta, TikTok, IG).',
      },
      {
        id: 'mst-event-cs',
        label: 'Event & CS',
        icon: Headphones,
        section: 'Customer, Channel & Schedule',
        masterDatasetKind: 'master-event-cs',
        placeholderDescription:
          'Import dan pengelolaan Master Event Promosi & kategori layanan CS per outlet.',
      },
      {
        id: 'mst-kalender',
        label: 'Calendar',
        icon: CalendarRange,
        section: 'Customer, Channel & Schedule',
        targetMenu: 'master-kalender',
      },
    ],
  },

  // 7. KPI (Standalone Performance Management Module)
  {
    id: 'kpi',
    title: 'KPI',
    subtitle: 'Rencana Kinerja & Pencapaian Bulanan',
    icon: Award,
    nodes: [
      {
        id: 'kpi-dashboard',
        label: 'Rencana Kinerja & Pencapaian',
        icon: Award,
        section: 'KPI',
        targetMenu: 'kpi',
      },
    ],
  },
  {
    id: 'budget-finance',
    title: 'Budget & Finance',
    subtitle: 'Budget Tahunan, Mingguan, Pencairan & LPJ',
    icon: BadgeDollarSign,
    nodes: [
      {
        id: 'bf-master',
        label: 'Master Budget Tahunan',
        icon: FileSpreadsheet,
        section: 'ANGGARAN & PENGAJUAN',
        targetMenu: 'budget-finance',
      },
      {
        id: 'bf-weekly',
        label: 'Form Pengajuan',
        icon: ClipboardList,
        section: 'ANGGARAN & PENGAJUAN',
        targetMenu: 'budget-finance',
      },
      {
        id: 'bf-disbursement',
        label: 'Monitoring Anggaran',
        icon: DollarSign,
        section: 'MONITORING & LPJ',
        targetMenu: 'budget-finance',
      },
      {
        id: 'bf-lpj',
        label: 'Laporan Pertanggung Jawaban Anggaran',
        icon: FileText,
        section: 'MONITORING & LPJ',
        targetMenu: 'budget-finance',
      },
      {
        id: 'bf-report',
        label: 'Report Realisasi Budget',
        icon: BarChart3,
        section: 'MONITORING & LPJ',
        targetMenu: 'budget-finance',
      },
    ],
  },
];

export const ERP_MODULE_MAP: Record<MainModuleId, ErpModuleConfig> = {
  marketing: ERP_MODULES[0],
  merchandising: ERP_MODULES[1],
  'customer-service': ERP_MODULES[2],
  marketplace: ERP_MODULES[3],
  'analytic-report': ERP_MODULES[4],
  master: ERP_MODULES[5],
  kpi: ERP_MODULES[6],
  'budget-finance': ERP_MODULES[7],
};

export function findNavNodeById(moduleId: MainModuleId, nodeId: string | null): ErpNavNode | null {
  if (!nodeId) return null;
  const mod = ERP_MODULE_MAP[moduleId];
  if (!mod) return null;

  const dfs = (list: ErpNavNode[]): ErpNavNode | null => {
    for (const item of list) {
      if (item.id === nodeId) return item;
      if (item.children) {
        const found = dfs(item.children);
        if (found) return found;
      }
    }
    return null;
  };
  return dfs(mod.nodes);
}

export function findNavTrailById(moduleId: MainModuleId, nodeId: string | null): ErpNavNode[] {
  if (!nodeId) return [];
  const mod = ERP_MODULE_MAP[moduleId];
  if (!mod) return [];

  const dfs = (list: ErpNavNode[], trail: ErpNavNode[]): ErpNavNode[] | null => {
    for (const item of list) {
      const nextTrail = [...trail, item];
      if (item.id === nodeId) return nextTrail;
      if (item.children) {
        const found = dfs(item.children, nextTrail);
        if (found) return found;
      }
    }
    return null;
  };
  return dfs(mod.nodes, []) ?? [];
}

export function findAncestorIds(moduleId: MainModuleId, nodeId: string | null): string[] {
  const trail = findNavTrailById(moduleId, nodeId);
  if (trail.length <= 1) return [];
  return trail.slice(0, -1).map((n) => n.id);
}

export interface LeafNavDescriptor {
  id: string;
  moduleId: MainModuleId;
  moduleTitle: string;
  node: ErpNavNode;
  pathLabels: string[];
  pathText: string;
}

export function getAllLeafNavNodes(): LeafNavDescriptor[] {
  const result: LeafNavDescriptor[] = [];
  const walk = (
    moduleId: MainModuleId,
    moduleTitle: string,
    nodes: ErpNavNode[],
    trail: string[]
  ) => {
    for (const node of nodes) {
      const nextTrail = [...trail, node.label];
      if (node.children && node.children.length > 0) {
        walk(moduleId, moduleTitle, node.children, nextTrail);
      } else {
        result.push({
          id: node.id,
          moduleId,
          moduleTitle,
          node,
          pathLabels: nextTrail,
          pathText: nextTrail.join(' › '),
        });
      }
    }
  };
  for (const mod of ERP_MODULES) {
    walk(mod.id, mod.title, mod.nodes, []);
  }
  return result;
}

export function getAllSelectableNavIds(): string[] {
  return [...getAllLeafNavNodes().map((l) => l.id), 'seting'];
}

export function deriveAllowedNavIdsFromMenus(allowedMenus: MenuKey[]): string[] {
  const allowedSet = new Set(allowedMenus);
  const leaves = getAllLeafNavNodes();
  const ids: string[] = [];
  for (const leaf of leaves) {
    if (leaf.node.targetMenu) {
      if (allowedSet.has(leaf.node.targetMenu)) {
        ids.push(leaf.id);
      }
    } else if (
      allowedSet.has('sales-perform') ||
      allowedSet.has('master') ||
      allowedSet.has('report-stok') ||
      allowedSet.has('seting')
    ) {
      ids.push(leaf.id);
    }
  }
  if (
    allowedSet.has('marketing-dashboard') ||
    allowedSet.has('simulasi-promo') ||
    allowedSet.has('report-promo') ||
    allowedSet.has('report-member') ||
    allowedSet.has('sales-perform') ||
    allowedSet.has('seting')
  ) {
    ids.push(
      'crm-member',
      'crm-design-proposal',
      'crm-design-schedule',
      'crm-design-report',
      'crm-campaign-pengajuan',
      'crm-campaign-monitoring',
      'crm-campaign-report',
      'crm-dm-meta',
      'crm-dm-tiktok',
      'crm-dm-google',
      'crm-cs-chatbot-wa',
      'crm-cs-chatbot-ig',
      'crm-cs-chatbot-fb',
      'crm-cs-chatbot-tt',
      'crm-cs-chatbot-setting'
    );
  }
  if (allowedSet.has('master-target') || allowedSet.has('master') || allowedSet.has('simulasi-target')) {
    ids.push(
      'tgt-master-target-store',
      'tgt-master-target-store-annual',
      'tgt-master-target-store-daily',
      'tgt-master-target-marketplace',
      'tgt-master-target-marketplace-annual',
      'tgt-master-target-marketplace-daily'
    );
  }
  if (allowedSet.has('simulasi-target')) {
    ids.push('tgt-simulasi-target-store', 'tgt-simulasi-target-marketplace');
  }
  if (allowedSet.has('seting')) {
    ids.push('seting');
  }
  if (
    allowedSet.has('report-monthly-pptx') ||
    allowedSet.has('sales-perform') ||
    allowedSet.has('report-gm') ||
    allowedSet.has('report-stok') ||
    allowedSet.has('seting')
  ) {
    ids.push('ar-monthly-pptx');
  }
  if (
    allowedSet.has('inv-po-jwp') ||
    allowedSet.has('inv-po-monitoring') ||
    allowedSet.has('inv-po-report') ||
    allowedSet.has('report-stok') ||
    allowedSet.has('master') ||
    allowedSet.has('sales-perform') ||
    allowedSet.has('seting')
  ) {
    ids.push(
      'inv-po-jwp',
      'inv-po-monitoring',
      'inv-po-report',
      'inv-forecast',
      'inv-flush-out-food',
      'inv-flush-out-nonfood',
      'inv-monitoring-return'
    );
  }
  return Array.from(new Set(ids));
}

export function deriveAllowedMenusFromNavIds(allowedNavIds: string[]): MenuKey[] {
  const navSet = new Set(allowedNavIds);
  const leaves = getAllLeafNavNodes();
  const menus = new Set<MenuKey>();
  for (const leaf of leaves) {
    if (!navSet.has(leaf.id)) continue;
    if (leaf.node.targetMenu) {
      menus.add(leaf.node.targetMenu);
    } else if (leaf.node.masterDatasetKind) {
      menus.add('master');
    }
  }
  if (navSet.has('seting')) {
    menus.add('seting');
  }
  return Array.from(menus);
}

/**
 * Maps legacy 4-module nav IDs stored on existing user accounts in PostgreSQL
 * to the updated 7-module nav IDs so no existing user loses access.
 */
const LEGACY_NAV_ID_ALIASES: Record<string, string[]> = {
  // Old Marketing -> CRM & Promosi & Marketplace
  'mkt-promosi-promo-simulasi': ['prm-kkp'],
  'mkt-promosi-promo-report': ['prm-report-promo'],
  'mkt-promosi-membership': ['crm-member'],
  'mkt-dm-meta': ['crm-dm-meta'],
  'mkt-dm-tiktok': ['crm-dm-tiktok'],
  'mkt-dm-google': ['crm-dm-google'],
  'mkt-social-meta': ['crm-dm-meta'],
  'mkt-social-tiktok': ['crm-dm-tiktok', 'crm-dm-google'],
  'mkt-event-report': [
    'crm-event-report',
    'crm-event-proposal',
    'crm-event-jadwal',
    'crm-program-activity',
    'crm-program-monitoring',
  ],
  'mkt-event-cs-event': [
    'crm-event-report',
    'crm-event-proposal',
    'crm-event-jadwal',
    'crm-program-activity',
    'crm-program-monitoring',
  ],
  'mkt-cs-report': [
    'crm-cs-overview',
    'crm-cs-tickets',
    'crm-cs-chatbot-wa',
    'crm-cs-chatbot-ig',
    'crm-cs-chatbot-fb',
    'crm-cs-chatbot-tt',
    'crm-cs-chatbot-setting',
  ],
  'mkt-event-cs-cs': [
    'crm-cs-overview',
    'crm-cs-tickets',
    'crm-cs-chatbot-wa',
    'crm-cs-chatbot-ig',
    'crm-cs-chatbot-fb',
    'crm-cs-chatbot-tt',
    'crm-cs-chatbot-setting',
  ],
  'mkt-marketplace-target': ['tgt-simulasi-target-marketplace'],
  'mp-simulasi-target': ['tgt-simulasi-target-marketplace'],
  'mkt-marketplace-ads': ['mp-ads'],
  'mkt-marketplace-report-sales': ['mp-report-sales'],
  'mkt-marketplace-report-promo': ['mp-report-promo'],
  'mkt-marketplace-report-ads': ['mp-report-ads'],

  // Old Merchandise -> Target
  'tgt-simulasi-target': ['tgt-simulasi-target-store', 'tgt-simulasi-target-marketplace'],
  'md-simulasi-target': [
    'tgt-simulasi-target-store',
    'tgt-simulasi-target-marketplace',
    'tgt-master-target-store',
    'tgt-master-target-marketplace',
  ],
  'mrc-target-planning': [
    'tgt-simulasi-target-store',
    'tgt-simulasi-target-marketplace',
    'tgt-master-target-store',
    'tgt-master-target-marketplace',
  ],
  'md-simulasi-harga': ['tgt-simulasi-harga', 'tgt-target-gm'],
  'mrc-simulasi-harga': ['tgt-simulasi-harga', 'tgt-target-gm'],
  'tgt-master-target-store': [
    'tgt-master-target-store-annual',
    'tgt-master-target-store-daily',
  ],
  'tgt-master-target-marketplace': [
    'tgt-master-target-marketplace-annual',
    'tgt-master-target-marketplace-daily',
  ],
  'tgt-master-target': [
    'tgt-master-target-store',
    'tgt-master-target-store-annual',
    'tgt-master-target-store-daily',
    'tgt-master-target-marketplace',
    'tgt-master-target-marketplace-annual',
    'tgt-master-target-marketplace-daily',
  ],
  'mst-target': [
    'tgt-master-target-store',
    'tgt-master-target-store-annual',
    'tgt-master-target-store-daily',
    'tgt-master-target-marketplace',
    'tgt-master-target-marketplace-annual',
    'tgt-master-target-marketplace-daily',
  ],

  // Old Report -> Analytic & Report
  'rpt-sales-performance': ['ar-sales-perform'],
  'rpt-daily-sales': ['ar-daily-sales'],
  'rpt-report-gm': ['ar-gm'],
  'rpt-monthly-report': ['ar-monthly-pptx'],
  'rpt-inventory': [
    'ar-inventory-oos',
    'ar-inventory-dsi',
    'ar-inventory-stock',
    'inv-product-view',
    'inv-mino-pkm',
    'inv-po-jwp',
    'inv-po-monitoring',
    'inv-forecast',
    'inv-po-report',
  ],
  'ar-inventory': ['ar-inventory-oos', 'ar-inventory-dsi', 'ar-inventory-stock'],
  'rpt-ai-analisa': ['ar-ai-analytic'],
  'rpt-ai-analisis': ['ar-ai-analytic'],
};

export function getEffectiveAllowedNavSet(permissions?: {
  allowedMenus: MenuKey[];
  allowedNavIds?: string[];
}): Set<string> {
  if (!permissions) return new Set();
  const allowedMenus = permissions.allowedMenus ?? [];
  const validSelectableIds = new Set(getAllSelectableNavIds());

  // When explicit granular `allowedNavIds` are saved (e.g. from Seting > Hak Akses),
  // strictly respect the admin's exact checked/unchecked selections instead of force-re-adding menus.
  if (Array.isArray(permissions.allowedNavIds)) {
    // Legacy empty-array record that only had `allowedMenus` populated: migrate once from menus
    if (permissions.allowedNavIds.length === 0 && allowedMenus.length > 0) {
      return new Set(deriveAllowedNavIdsFromMenus(allowedMenus));
    }

    const out = new Set<string>();
    for (const rawId of permissions.allowedNavIds) {
      if (validSelectableIds.has(rawId)) {
        out.add(rawId);
      } else {
        const mapped = LEGACY_NAV_ID_ALIASES[rawId];
        if (mapped) {
          mapped.forEach((m) => {
            if (validSelectableIds.has(m)) out.add(m);
          });
        }
      }
    }
    if (out.size > 0 && validSelectableIds.has('kpi-dashboard')) {
      out.add('kpi-dashboard');
    }
    const hasExplicitBf = Array.from(out).some((id) => id.startsWith('bf-'));
    if (out.size > 0 && !hasExplicitBf) {
      if (out.has('seting') && validSelectableIds.has('bf-master')) {
        out.add('bf-master');
      }
      for (const bfId of ['bf-weekly', 'bf-disbursement', 'bf-lpj', 'bf-report']) {
        if (validSelectableIds.has(bfId)) out.add(bfId);
      }
    }
    if (out.has('prm-kkp') || out.has('crm-member') || out.has('seting')) {
      for (const campId of [
        'crm-design-proposal',
        'crm-design-schedule',
        'crm-design-report',
        'crm-campaign-pengajuan',
        'crm-campaign-monitoring',
        'crm-campaign-report',
      ]) {
        if (validSelectableIds.has(campId)) out.add(campId);
      }
    }
    if (
      out.has('inv-product-view') ||
      out.has('inv-mino-pkm') ||
      out.has('inv-po-jwp') ||
      out.has('inv-po-monitoring') ||
      out.has('seting')
    ) {
      if (validSelectableIds.has('inv-flush-out-food')) out.add('inv-flush-out-food');
      if (validSelectableIds.has('inv-flush-out-nonfood')) out.add('inv-flush-out-nonfood');
      if (validSelectableIds.has('inv-forecast')) out.add('inv-forecast');
      if (validSelectableIds.has('inv-monitoring-return')) out.add('inv-monitoring-return');
    }
    if (out.has('mp-report-sales') || out.has('seting')) {
      if (validSelectableIds.has('mp-report-daily-sales')) out.add('mp-report-daily-sales');
    }
    if (out.has('seting')) {
      for (const mtId of [
        'tgt-master-target-store-annual',
        'tgt-master-target-store-daily',
        'tgt-master-target-marketplace-annual',
        'tgt-master-target-marketplace-daily',
      ]) {
        if (validSelectableIds.has(mtId)) out.add(mtId);
      }
    }
    return out;
  }

  const derived = new Set(deriveAllowedNavIdsFromMenus(allowedMenus));
  if (derived.size > 0 && validSelectableIds.has('kpi-dashboard')) {
    derived.add('kpi-dashboard');
  }
  const hasDerivedBf = Array.from(derived).some((id) => id.startsWith('bf-'));
  if (derived.size > 0 && !hasDerivedBf) {
    if (derived.has('seting') && validSelectableIds.has('bf-master')) {
      derived.add('bf-master');
    }
    for (const bfId of ['bf-weekly', 'bf-disbursement', 'bf-lpj', 'bf-report']) {
      if (validSelectableIds.has(bfId)) derived.add(bfId);
    }
  }
  return derived;
}

export function isNavNodeAllowed(
  node: ErpNavNode,
  allowedSet: Set<MenuKey>,
  allowedNavSet?: Set<string>
): boolean {
  if (node.children && node.children.length > 0) {
    return node.children.some((child) => isNavNodeAllowed(child, allowedSet, allowedNavSet));
  }
  if (allowedNavSet) {
    return allowedNavSet.has(node.id);
  }
  if (node.targetMenu) {
    return allowedSet.has(node.targetMenu);
  }
  return (
    allowedSet.has('sales-perform') ||
    allowedSet.has('master') ||
    allowedSet.has('report-stok') ||
    allowedSet.has('seting')
  );
}

export function isModuleAccessible(
  moduleId: MainModuleId,
  allowedMenus: MenuKey[],
  allowedNavIds?: string[]
): boolean {
  const allowedSet = new Set(allowedMenus);
  const allowedNavSet = Array.isArray(allowedNavIds)
    ? getEffectiveAllowedNavSet({ allowedMenus, allowedNavIds })
    : undefined;
  const mod = ERP_MODULE_MAP[moduleId];
  if (!mod) return false;
  return mod.nodes.some((n) => isNavNodeAllowed(n, allowedSet, allowedNavSet));
}

export function findFirstLeafForModule(
  moduleId: MainModuleId,
  allowedMenus: MenuKey[],
  allowedNavIds?: string[]
): ErpNavNode | null {
  const mod = ERP_MODULE_MAP[moduleId];
  if (!mod) return null;
  const allowedSet = new Set(allowedMenus);
  const allowedNavSet = Array.isArray(allowedNavIds)
    ? getEffectiveAllowedNavSet({ allowedMenus, allowedNavIds })
    : undefined;

  const leaves: ErpNavNode[] = [];
  const collectLeaves = (list: ErpNavNode[]) => {
    for (const item of list) {
      if (item.children && item.children.length > 0) {
        collectLeaves(item.children);
      } else if (isNavNodeAllowed(item, allowedSet, allowedNavSet)) {
        leaves.push(item);
      }
    }
  };
  collectLeaves(mod.nodes);

  const developedLeaf = leaves.find((l) =>
    Boolean(l.targetMenu || l.chatbotChannel || l.isChatbotSettings || l.id === 'mp-report-sales')
  );
  return developedLeaf ?? leaves[0] ?? null;
}

export function findNavByTargetMenu(
  menuKey: MenuKey,
  masterTab?: 'produk' | 'cabang' | 'target' | 'import'
): { moduleId: MainModuleId; node: ErpNavNode } | null {
  for (const mod of ERP_MODULES) {
    const stack = [...mod.nodes];
    while (stack.length > 0) {
      const node = stack.shift()!;
      if (node.targetMenu === menuKey) {
        if (!masterTab || node.masterTab === masterTab) {
          return { moduleId: mod.id, node };
        }
      }
      if (node.children) {
        stack.push(...node.children);
      }
    }
  }
  for (const mod of ERP_MODULES) {
    const stack = [...mod.nodes];
    while (stack.length > 0) {
      const node = stack.shift()!;
      if (node.targetMenu === menuKey) {
        return { moduleId: mod.id, node };
      }
      if (node.children) {
        stack.push(...node.children);
      }
    }
  }
  return null;
}
