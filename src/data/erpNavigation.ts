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
  Presentation,
  Gauge,
} from 'lucide-react';
import { ImportKind, MenuKey } from '../types/retail';

export type MainModuleId =
  | 'inventory'
  | 'marketing'
  | 'customer-service'
  | 'target'
  | 'master'
  | 'marketplace'
  | 'analytic-report';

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
  {
    id: 'inventory',
    title: 'Inventori',
    subtitle: 'Product View, Minor - MPKM, dan Purchase Order (JWP, Monitoring & Report)',
    icon: Boxes,
    nodes: [
      {
        id: 'inv-product-view',
        label: 'Product View',
        icon: Package,
        targetMenu: 'inv-product-view',
      },
      {
        id: 'inv-mino-pkm',
        label: 'Minor - MPKM',
        icon: Layers,
        targetMenu: 'inv-mino-pkm',
      },
      {
        id: 'inv-purchase-order',
        label: 'Purchase Order',
        icon: ShoppingBag,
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
          {
            id: 'inv-po-report',
            label: 'Report',
            icon: FileBarChart2,
            targetMenu: 'inv-po-report',
          },
        ],
      },
    ],
  },
  {
    id: 'marketing',
    title: 'Marketing',
    subtitle: 'CRM (Digital Marketing & Membership), Event, Program & Promosi',
    icon: Megaphone,
    nodes: [
      {
        id: 'mkt-crm',
        label: 'CRM',
        icon: Users,
        children: [
          {
            id: 'crm-digital-marketing',
            label: 'Digital Marketing',
            icon: Globe,
            children: [
              {
                id: 'crm-dm-meta',
                label: 'Meta',
                icon: Share2,
                targetMenu: 'dm-meta',
              },
              {
                id: 'crm-dm-tiktok',
                label: 'Tiktok',
                icon: PlaySquare,
                targetMenu: 'dm-tiktok',
              },
              {
                id: 'crm-dm-google',
                label: 'Google',
                icon: MapPin,
                targetMenu: 'dm-google',
              },
            ],
          },
          {
            id: 'crm-membership',
            label: 'Membership',
            icon: Users,
            children: [
              {
                id: 'crm-member',
                label: 'Member',
                icon: UserCheck,
                targetMenu: 'report-member',
              },
            ],
          },
        ],
      },
      {
        id: 'crm-event',
        label: 'Event',
        icon: CalendarDays,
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
            label: 'Jadwal Event',
            icon: CalendarRange,
            placeholderDescription:
              'Kalender pelaksanaan jadwal event, penugasan outlet, dan timeline persiapan operasional.',
          },
          {
            id: 'crm-event-report',
            label: 'Report',
            icon: FileBarChart2,
            placeholderDescription:
              'Evaluasi hasil penjualan, traffic pengunjung, dan ROI setiap pelaksanaan event.',
          },
        ],
      },
      {
        id: 'crm-program',
        label: 'Program',
        icon: ClipboardList,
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
        ],
      },
      {
        id: 'mkt-promosi',
        label: 'Promosi',
        icon: Megaphone,
        children: [
          {
            id: 'prm-kkp',
            label: 'Kertas Kerja Promo (KKP)',
            icon: Calculator,
            targetMenu: 'simulasi-promo',
          },
        ],
      },
    ],
  },
  {
    id: 'customer-service',
    title: 'Customer Service',
    subtitle: 'Chatbot, Overview & Report, serta Tiket & Eskalasi CS',
    icon: Headphones,
    nodes: [
      {
        id: 'crm-cs-chatbot',
        label: 'Chatbot',
        icon: Bot,
        children: [
          {
            id: 'crm-cs-chatbot-wa',
            label: 'Whatsapp',
            icon: MessageCircle,
            chatbotChannel: 'whatsapp',
          },
          {
            id: 'crm-cs-chatbot-ig',
            label: 'Instagram',
            icon: Instagram,
            chatbotChannel: 'instagram',
          },
          {
            id: 'crm-cs-chatbot-fb',
            label: 'Facebook',
            icon: Facebook,
            chatbotChannel: 'facebook',
          },
          {
            id: 'crm-cs-chatbot-tt',
            label: 'Tiktok',
            icon: PlaySquare,
            chatbotChannel: 'tiktok',
          },
          {
            id: 'crm-cs-chatbot-setting',
            label: 'Setting',
            icon: Settings2,
            isChatbotSettings: true,
          },
        ],
      },
      {
        id: 'crm-cs-overview',
        label: 'Overview & Report',
        icon: BarChart3,
        placeholderDescription:
          'Ringkasan SLA layanan pelanggan, volume interaksi per kanal, dan evaluasi kepuasan pelanggan.',
      },
      {
        id: 'crm-cs-tickets',
        label: 'Tiket & Eskalasi CS',
        icon: Ticket,
        placeholderDescription:
          'Antrean tiket komplain pelanggan, eskalasi dari chatbot AI, dan pelacakan penyelesaian CS.',
      },
    ],
  },
  {
    id: 'target',
    title: 'Target',
    subtitle: 'Simulasi Harga, Target GM%, Simulasi Target & Master Target',
    icon: Target,
    nodes: [
      {
        id: 'tgt-simulasi-harga',
        label: 'Simulasi Harga',
        icon: BadgeDollarSign,
        targetMenu: 'simulasi-harga',
      },
      {
        id: 'tgt-target-gm',
        label: 'Target GM%',
        icon: Percent,
        targetMenu: 'target-gm',
      },
      {
        id: 'tgt-simulasi-target',
        label: 'Simulasi Target',
        icon: Target,
        children: [
          {
            id: 'tgt-simulasi-target-store',
            label: 'Store',
            icon: Store,
            targetMenu: 'simulasi-target',
            targetChannel: 'store',
          },
          {
            id: 'tgt-simulasi-target-marketplace',
            label: 'Marketplace',
            icon: ShoppingBag,
            targetMenu: 'simulasi-target',
            targetChannel: 'marketplace',
          },
        ],
      },
      {
        id: 'tgt-master-target',
        label: 'Master Target',
        icon: FileBarChart2,
        children: [
          {
            id: 'tgt-master-target-store',
            label: 'Store',
            icon: Store,
            targetMenu: 'master-target',
            targetChannel: 'store',
          },
          {
            id: 'tgt-master-target-marketplace',
            label: 'Marketplace',
            icon: ShoppingBag,
            targetMenu: 'master-target',
            targetChannel: 'marketplace',
          },
        ],
      },
    ],
  },
  {
    id: 'master',
    title: 'Master',
    subtitle: 'Monitoring, Sales, Product, Harga, Stok & Kalender',
    icon: Database,
    nodes: [
      {
        id: 'mst-monitoring',
        label: 'Monitoring',
        icon: CalendarCheck2,
        targetMenu: 'monitoring-upload',
      },
      {
        id: 'mst-sales',
        label: 'Sales',
        icon: Database,
        targetMenu: 'master',
        masterTab: 'import',
        masterScope: 'sales',
        importKind: 'customer-invoices',
      },
      {
        id: 'mst-product',
        label: 'Product',
        icon: Package,
        targetMenu: 'master',
        masterTab: 'produk',
        masterScope: 'product',
      },
      {
        id: 'mst-harga',
        label: 'Harga',
        icon: DollarSign,
        masterDatasetKind: 'master-harga',
        placeholderDescription:
          'Import dan pengelolaan Master Data Harga (HPP, Harga Jual, dan margin per Item Code).',
      },
      {
        id: 'mst-stok',
        label: 'Stok',
        icon: Boxes,
        targetMenu: 'master',
        masterTab: 'import',
        masterScope: 'stok',
        importKind: 'daily-stock',
      },
      {
        id: 'mst-tag-product',
        label: 'Tag Product',
        icon: Tags,
        targetMenu: 'master-tag-product',
        placeholderDescription:
          'Role Master Tag Product manual dengan ceklist kondisi Toko/Grosir & DC serta Role of Category Group.',
      },
      {
        id: 'mst-member',
        label: 'Member',
        icon: UserCheck,
        masterDatasetKind: 'master-member',
        placeholderDescription:
          'Import dan pengelolaan Master Data Member pelanggan, tier keanggotaan, dan poin.',
      },
      {
        id: 'mst-social-media',
        label: 'Social Media',
        icon: Share2,
        masterDatasetKind: 'master-social-media',
        placeholderDescription:
          'Import dan pengelolaan Master Akun kanal media sosial resmi (Meta, TikTok, IG).',
      },
      {
        id: 'mst-event-cs',
        label: 'Event & CS',
        icon: Headphones,
        masterDatasetKind: 'master-event-cs',
        placeholderDescription:
          'Import dan pengelolaan Master Event Promosi & kategori layanan CS per outlet.',
      },
      {
        id: 'mst-kalender',
        label: 'Kalender',
        icon: CalendarRange,
        targetMenu: 'master-kalender',
      },
    ],
  },
  {
    id: 'marketplace',
    title: 'Marketplace',
    subtitle: 'Simulasi Target, Ads & Report Marketplace',
    icon: Store,
    nodes: [
      {
        id: 'mp-simulasi-target',
        label: 'Simulasi Target',
        icon: Target,
        placeholderDescription:
          'Perencanaan dan simulasi target penjualan kanal marketplace per periode.',
      },
      {
        id: 'mp-ads',
        label: 'Ads',
        icon: Radio,
        placeholderDescription:
          'Monitoring biaya iklan marketplace, ROAS, impresi, dan konversi toko online.',
      },
      {
        id: 'mp-report',
        label: 'Report',
        icon: BarChart3,
        children: [
          {
            id: 'mp-report-sales',
            label: 'Sales',
            icon: TrendingUp,
            placeholderDescription:
              'Rekap penjualan bersih marketplace per toko, SKU, dan periode.',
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
    ],
  },
  {
    id: 'analytic-report',
    title: 'Analitik & Laporan',
    subtitle: 'Sales Perform, Daily Sales, GM%, Inventory & AI Analytic',
    icon: BarChart3,
    nodes: [
      {
        id: 'ar-sales-perform',
        label: 'Sales Perform',
        icon: TrendingUp,
        targetMenu: 'sales-perform',
      },
      {
        id: 'ar-daily-sales',
        label: 'Daily Sales',
        icon: FileBarChart2,
        targetMenu: 'report-spd-std-apc',
      },
      {
        id: 'ar-gm',
        label: 'GM%',
        icon: Percent,
        targetMenu: 'report-gm',
      },
      {
        id: 'prm-report-promo',
        label: 'Report Promo',
        icon: FileSpreadsheet,
        targetMenu: 'report-promo',
      },
      {
        id: 'ar-inventory',
        label: 'Inventory',
        icon: Boxes,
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
            label: 'Stock dan Nilai Persediaan',
            icon: Boxes,
            targetMenu: 'report-stok',
            stockTab: 'overview',
          },
        ],
      },
      {
        id: 'ar-monthly-pptx',
        label: 'Monthly Report PPTX',
        icon: Presentation,
        targetMenu: 'report-monthly-pptx',
      },
      {
        id: 'ar-ai-analytic',
        label: 'AI Analytic',
        icon: BrainCircuit,
        targetMenu: 'ai-analisis',
      },
    ],
  },
];

export const ERP_MODULE_MAP: Record<MainModuleId, ErpModuleConfig> = {
  inventory: ERP_MODULES[0],
  marketing: ERP_MODULES[1],
  'customer-service': ERP_MODULES[2],
  target: ERP_MODULES[3],
  master: ERP_MODULES[4],
  marketplace: ERP_MODULES[5],
  'analytic-report': ERP_MODULES[6],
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
    ids.push('tgt-master-target-store', 'tgt-master-target-marketplace');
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
    ids.push('inv-po-jwp', 'inv-po-monitoring', 'inv-po-report');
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
  'mkt-event-report': ['crm-event-report', 'crm-event-proposal', 'crm-event-jadwal'],
  'mkt-event-cs-event': ['crm-event-report', 'crm-event-proposal', 'crm-event-jadwal'],
  'mkt-cs-report': ['crm-cs-overview', 'crm-cs-tickets'],
  'mkt-event-cs-cs': ['crm-cs-overview', 'crm-cs-tickets'],
  'mkt-marketplace-target': ['mp-simulasi-target'],
  'mkt-marketplace-ads': ['mp-ads'],
  'mkt-marketplace-report-sales': ['mp-report-sales'],
  'mkt-marketplace-report-promo': ['mp-report-promo'],
  'mkt-marketplace-report-ads': ['mp-report-ads'],

  // Old Merchandise -> Target
  'tgt-simulasi-target': ['tgt-simulasi-target-store', 'tgt-simulasi-target-marketplace'],
  'md-simulasi-target': ['tgt-simulasi-target-store', 'tgt-simulasi-target-marketplace'],
  'mrc-target-planning': ['tgt-simulasi-target-store', 'tgt-simulasi-target-marketplace'],
  'md-simulasi-harga': ['tgt-simulasi-harga'],
  'mrc-simulasi-harga': ['tgt-simulasi-harga'],
  'tgt-master-target': ['tgt-master-target-store', 'tgt-master-target-marketplace'],
  'mst-target': ['tgt-master-target-store', 'tgt-master-target-marketplace'],

  // Old Report -> Analytic & Report
  'rpt-sales-performance': ['ar-sales-perform'],
  'rpt-daily-sales': ['ar-daily-sales'],
  'rpt-report-gm': ['ar-gm'],
  'rpt-inventory': ['ar-inventory-oos', 'ar-inventory-dsi', 'ar-inventory-stock', 'inv-mino-pkm'],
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
  if (Array.isArray(permissions.allowedNavIds)) {
    const out = new Set<string>();
    for (const rawId of permissions.allowedNavIds) {
      out.add(rawId);
      const mapped = LEGACY_NAV_ID_ALIASES[rawId];
      if (mapped) mapped.forEach((m) => out.add(m));
    }

    // Sync target & merchandise menus
    if (allowedMenus.includes('simulasi-target')) {
      out.add('tgt-simulasi-target-store');
      out.add('tgt-simulasi-target-marketplace');
    }
    if (allowedMenus.includes('simulasi-harga')) {
      out.add('tgt-simulasi-harga');
      out.add('tgt-target-gm');
    }
    if (allowedMenus.includes('target-gm')) out.add('tgt-target-gm');
    if (allowedMenus.includes('master-target') || allowedMenus.includes('master') || allowedMenus.includes('simulasi-target')) {
      out.add('tgt-master-target-store');
      out.add('tgt-master-target-marketplace');
    }

    // Sync Analytic & Report menus
    if (allowedMenus.includes('sales-perform')) out.add('ar-sales-perform');
    if (allowedMenus.includes('report-spd-std-apc')) out.add('ar-daily-sales');
    if (
      allowedMenus.includes('report-gm') ||
      out.has('ar-daily-sales') ||
      out.has('ar-sales-perform')
    ) {
      out.add('ar-gm');
    }
    if (allowedMenus.includes('report-stok')) {
      out.add('ar-inventory-oos');
      out.add('ar-inventory-dsi');
      out.add('ar-inventory-stock');
      out.add('inv-mino-pkm');
    }
    const hasAnyArInventory =
      out.has('ar-inventory') ||
      out.has('ar-inventory-oos') ||
      out.has('ar-inventory-dsi') ||
      out.has('ar-inventory-stock');
    if (
      allowedMenus.includes('inv-product-view') ||
      allowedMenus.includes('inv-mino-pkm') ||
      allowedMenus.includes('inv-po-jwp') ||
      allowedMenus.includes('inv-po-monitoring') ||
      allowedMenus.includes('inv-po-report') ||
      allowedMenus.includes('report-stok') ||
      allowedMenus.includes('master') ||
      allowedMenus.includes('sales-perform') ||
      allowedMenus.includes('seting') ||
      out.has('inv-mino-pkm') ||
      hasAnyArInventory
    ) {
      out.add('inv-product-view');
      out.add('inv-mino-pkm');
      out.add('inv-po-jwp');
      out.add('inv-po-monitoring');
      out.add('inv-po-report');
    }
    if (
      allowedMenus.includes('report-monthly-pptx') ||
      allowedMenus.includes('sales-perform') ||
      allowedMenus.includes('report-gm') ||
      allowedMenus.includes('report-stok') ||
      allowedMenus.includes('seting') ||
      out.has('ar-sales-perform') ||
      hasAnyArInventory
    ) {
      out.add('ar-monthly-pptx');
    }
    if (allowedMenus.includes('ai-analisis')) out.add('ar-ai-analytic');

    // Sync Promosi menus
    if (allowedMenus.includes('simulasi-promo')) out.add('prm-kkp');
    if (
      allowedMenus.includes('report-promo') ||
      allowedMenus.includes('simulasi-promo') ||
      out.has('prm-kkp')
    ) {
      out.add('prm-report-promo');
    }

    // Sync CRM & Digital Marketing & CS Chatbot menus
    const hasAnyCrmOrMarketing =
      allowedMenus.includes('marketing-dashboard') ||
      allowedMenus.includes('simulasi-promo') ||
      allowedMenus.includes('report-promo') ||
      allowedMenus.includes('report-member') ||
      allowedMenus.includes('dm-meta') ||
      allowedMenus.includes('dm-tiktok') ||
      allowedMenus.includes('dm-google') ||
      allowedMenus.includes('seting') ||
      Array.from(out).some((id) => id.startsWith('crm-') || id.startsWith('mkt-'));

    if (hasAnyCrmOrMarketing) {
      out.add('crm-member');
      out.add('crm-dm-meta');
      out.add('crm-dm-tiktok');
      out.add('crm-dm-google');
      out.add('crm-event-proposal');
      out.add('crm-event-jadwal');
      out.add('crm-event-report');
      out.add('crm-program-activity');
      out.add('crm-program-monitoring');
      out.add('crm-cs-overview');
      out.add('crm-cs-chatbot-wa');
      out.add('crm-cs-chatbot-ig');
      out.add('crm-cs-chatbot-fb');
      out.add('crm-cs-chatbot-tt');
      out.add('crm-cs-chatbot-setting');
      out.add('crm-cs-tickets');
    }

    if (allowedMenus.includes('report-member')) out.add('crm-member');
    if (allowedMenus.includes('dm-meta')) out.add('crm-dm-meta');
    if (allowedMenus.includes('dm-tiktok')) out.add('crm-dm-tiktok');
    if (allowedMenus.includes('dm-google')) out.add('crm-dm-google');

    // Sync Master & Marketplace
    if (allowedMenus.includes('master-tag-product') || allowedMenus.includes('master')) {
      out.add('mst-tag-product');
    }
    if (allowedMenus.includes('master') || allowedMenus.includes('seting')) {
      out.add('inv-mino-pkm');
      out.add('mp-simulasi-target');
      out.add('mp-ads');
      out.add('mp-report-sales');
      out.add('mp-report-promo');
      out.add('mp-report-ads');
    }

    return out;
  }
  return new Set(deriveAllowedNavIdsFromMenus(allowedMenus));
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
