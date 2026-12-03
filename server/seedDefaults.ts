import type { BuiltInUserRole, MenuKey, RoleTemplate, UserPermissions } from '../src/types/retail.ts';

const ALL_NAV_IDS_FOR_ADMIN: string[] = [
  'mkt-promosi-promo-simulasi',
  'mkt-promosi-promo-report',
  'mkt-promosi-membership',
  'mkt-marketplace-target',
  'mkt-marketplace-ads',
  'mkt-marketplace-report-sales',
  'mkt-marketplace-report-promo',
  'mkt-marketplace-report-ads',
  'mkt-social-meta',
  'mkt-social-tiktok',
  'mkt-event-report',
  'mkt-cs-report',
  'md-simulasi-target',
  'md-simulasi-harga',
  'mst-sales',
  'mst-harga',
  'mst-stok',
  'mst-member',
  'mst-social-media',
  'mst-event-cs',
  'mst-product',
  'mst-tag-product',
  'mst-kalender',
  'mst-monitoring',
  'rpt-sales-performance',
  'rpt-daily-sales',
  'rpt-report-gm',
  'rpt-monthly-report',
  'rpt-inventory',
  'rpt-ai-analisa',
  'seting',
];

export const SERVER_ROLE_PRESETS: Record<
  BuiltInUserRole,
  { label: string; description: string; permissions: UserPermissions }
> = {
  super_admin: {
    label: 'Super Admin',
    description: 'Akses penuh seluruh menu, semua outlet, import/export, master & kelola user',
    permissions: {
      allowedMenus: [
        'sales-perform',
        'report-spd-std-apc',
        'report-gm',
        'report-stok',
        'report-member',
        'simulasi-promo',
        'simulasi-harga',
        'simulasi-target',
        'monitoring-upload',
        'ai-analisis',
        'master',
        'master-tag-product',
        'master-kalender',
        'seting',
      ],
      allowedNavIds: ALL_NAV_IDS_FOR_ADMIN,
      allowedBranchIds: [],
      canExport: true,
      canImport: true,
      canEditMaster: true,
      canClearData: true,
      canManageUsers: true,
    },
  },
  area_manager: {
    label: 'Area Manager',
    description: 'Akses analisa & laporan semua cabang beserta AI Analisa Data',
    permissions: {
      allowedMenus: [
        'sales-perform',
        'report-spd-std-apc',
        'report-gm',
        'report-stok',
        'report-member',
        'simulasi-promo',
        'simulasi-harga',
        'simulasi-target',
        'monitoring-upload',
        'ai-analisis',
        'master',
        'master-tag-product',
        'master-kalender',
      ],
      allowedNavIds: ALL_NAV_IDS_FOR_ADMIN.filter((id) => id !== 'seting'),
      allowedBranchIds: [],
      canExport: true,
      canImport: true,
      canEditMaster: true,
      canClearData: false,
      canManageUsers: false,
    },
  },
  store_supervisor: {
    label: 'Kepala Toko',
    description: 'Pantau performa & stok cabang tertentu tanpa akses hapus/seting user',
    permissions: {
      allowedMenus: [
        'sales-perform',
        'report-spd-std-apc',
        'report-gm',
        'report-stok',
        'report-member',
        'simulasi-promo',
        'monitoring-upload',
        'master-kalender',
      ],
      allowedNavIds: [
        'mkt-promosi-promo-simulasi',
        'mkt-promosi-membership',
        'mst-kalender',
        'mst-monitoring',
        'rpt-sales-performance',
        'rpt-daily-sales',
        'rpt-report-gm',
        'rpt-inventory',
      ],
      allowedBranchIds: ['br-ngl'],
      canExport: true,
      canImport: false,
      canEditMaster: false,
      canClearData: false,
      canManageUsers: false,
    },
  },
  staff_laporan: {
    label: 'Staff Laporan',
    description: 'Akses lihat laporan sales perform & stok harian tanpa ubah master data',
    permissions: {
      allowedMenus: ['sales-perform', 'report-gm', 'report-stok', 'report-member'],
      allowedNavIds: [
        'mkt-promosi-membership',
        'rpt-sales-performance',
        'rpt-report-gm',
        'rpt-inventory',
      ],
      allowedBranchIds: [],
      canExport: false,
      canImport: false,
      canEditMaster: false,
      canClearData: false,
      canManageUsers: false,
    },
  },
};

export const SERVER_INITIAL_ROLE_TEMPLATES: RoleTemplate[] = (
  Object.keys(SERVER_ROLE_PRESETS) as BuiltInUserRole[]
).map((roleKey) => {
  const preset = SERVER_ROLE_PRESETS[roleKey];
  return {
    id: roleKey,
    name: preset.label,
    description: preset.description,
    isSystem: true,
    createdAtISO: '2026-01-01T08:00:00.000Z',
    permissions: {
      ...preset.permissions,
      allowedMenus: [...preset.permissions.allowedMenus] as MenuKey[],
      allowedNavIds: [...(preset.permissions.allowedNavIds ?? [])],
      allowedBranchIds: [...preset.permissions.allowedBranchIds],
    },
  };
});

export interface ServerSeedUserSpec {
  id: string;
  email: string;
  username: string;
  fullName: string;
  role: string;
  jobTitle: string;
  isActive: boolean;
  permissions: UserPermissions;
  createdAtISO: string;
}

/**
 * Default Super Admin profile metadata for fresh database initialization.
 * Passwords are NEVER hardcoded here — always supplied via environment variables
 * (`ADMIN_INITIAL_PASSWORD`) or generated securely on first boot / via `npm run admin:set-password`.
 */
export const SERVER_DEFAULT_ADMIN_SPEC: ServerSeedUserSpec = {
  id: 'usr-admin',
  email: 'admin@local.com',
  username: 'admin',
  fullName: 'Administrator Sistem',
  role: 'super_admin',
  jobTitle: 'Administrator Sistem',
  isActive: true,
  permissions: SERVER_ROLE_PRESETS.super_admin.permissions,
  createdAtISO: '2026-01-01T08:00:00.000Z',
};
