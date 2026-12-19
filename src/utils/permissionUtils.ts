import type { MenuActionPermission, UserAccessMode, UserPermissions } from '../types/retail';

/**
 * Determine whether a user's permissions represent 'view_only' (Hanya Lihat)
 * or 'edit' (Edit & Import). Falls back cleanly for legacy permission records
 * that were saved before `accessMode` existed.
 */
export function resolveUserAccessMode(
  permissions?: Partial<UserPermissions> | null
): UserAccessMode {
  if (!permissions) return 'view_only';
  if (permissions.menuActions) {
    const anyWrite = Object.values(permissions.menuActions).some((a) => a.edit || a.delete);
    if (anyWrite) return 'edit';
  }
  if (permissions.accessMode === 'view_only') return 'view_only';
  if (permissions.accessMode === 'edit') {
    // If explicitly marked 'edit' but every write capability was unchecked, treat as view_only
    if (
      !permissions.canEditMaster &&
      !permissions.canImport &&
      !permissions.canClearData &&
      !permissions.canManageUsers
    ) {
      return 'view_only';
    }
    return 'edit';
  }
  return permissions.canEditMaster ||
    permissions.canImport ||
    permissions.canClearData ||
    permissions.canManageUsers
    ? 'edit'
    : 'view_only';
}

export function getMenuActionPermission(
  permissions?: Partial<UserPermissions> | null,
  navId?: string | null
): MenuActionPermission {
  if (!permissions) return { view: false, edit: false, delete: false };
  if (navId && permissions.menuActions && permissions.menuActions[navId]) {
    const a = permissions.menuActions[navId];
    const view = Boolean(a.view || a.edit || a.delete);
    return {
      view,
      edit: view && Boolean(a.edit),
      delete: view && Boolean(a.delete),
    };
  }
  const hasView = navId
    ? Array.isArray(permissions.allowedNavIds)
      ? permissions.allowedNavIds.includes(navId)
      : true
    : true;
  const legacyEdit =
    permissions.accessMode !== 'view_only' && Boolean(permissions.canEditMaster || permissions.canImport);
  const legacyDelete =
    permissions.accessMode !== 'view_only' && Boolean(permissions.canClearData);
  return {
    view: hasView,
    edit: hasView && legacyEdit,
    delete: hasView && legacyDelete,
  };
}

export function buildInitialMenuActions(
  navIds: string[],
  permissions?: Partial<UserPermissions> | null
): Record<string, MenuActionPermission> {
  const existing = permissions?.menuActions ?? {};
  const out: Record<string, MenuActionPermission> = {};
  const legacyEdit =
    permissions?.accessMode !== 'view_only' &&
    Boolean(permissions?.canEditMaster || permissions?.canImport);
  const legacyDelete =
    permissions?.accessMode !== 'view_only' && Boolean(permissions?.canClearData);

  for (const id of navIds) {
    if (existing[id]) {
      const a = existing[id];
      const view = Boolean(a.view || a.edit || a.delete);
      out[id] = { view, edit: view && Boolean(a.edit), delete: view && Boolean(a.delete) };
    } else {
      out[id] = { view: true, edit: legacyEdit, delete: legacyDelete };
    }
  }
  return out;
}

export function withActiveMenuPermissions(
  permissions: UserPermissions,
  activeNavId?: string | null
): UserPermissions {
  if (!activeNavId || !permissions.menuActions || !permissions.menuActions[activeNavId]) {
    return permissions;
  }
  const act = getMenuActionPermission(permissions, activeNavId);
  return {
    ...permissions,
    accessMode: act.edit || act.delete ? 'edit' : 'view_only',
    canEditMaster: act.edit,
    canImport: act.edit,
    canClearData: act.delete,
  };
}

export function isViewOnlyPermissions(
  permissions?: Partial<UserPermissions> | null
): boolean {
  return resolveUserAccessMode(permissions) === 'view_only';
}

export function canUserEditData(
  permissions?: Partial<UserPermissions> | null,
  navId?: string | null
): boolean {
  if (!permissions) return false;
  if (navId && permissions.menuActions?.[navId]) {
    return getMenuActionPermission(permissions, navId).edit;
  }
  if (isViewOnlyPermissions(permissions)) return false;
  return Boolean(permissions.canEditMaster);
}

export function canUserImportData(
  permissions?: Partial<UserPermissions> | null,
  navId?: string | null
): boolean {
  if (!permissions) return false;
  if (navId && permissions.menuActions?.[navId]) {
    return getMenuActionPermission(permissions, navId).edit;
  }
  if (isViewOnlyPermissions(permissions)) return false;
  return Boolean(permissions.canImport);
}

export function canUserDeleteData(
  permissions?: Partial<UserPermissions> | null,
  navId?: string | null
): boolean {
  if (!permissions) return false;
  if (navId && permissions.menuActions?.[navId]) {
    return getMenuActionPermission(permissions, navId).delete;
  }
  if (isViewOnlyPermissions(permissions)) return false;
  return Boolean(permissions.canClearData);
}

/**
 * Hak akses khusus tombol & panel Simulasi Harga pada menu Merchandising > Inventory & Stock > Product View.
 * Jika sudah diatur eksplisit di Seting Hak Akses User, mengikuti nilai boolean tersebut;
 * untuk akun lama sebelum opsi ini ada, fallback ke izin Edit/Admin.
 */
export function canUserProductViewPriceSim(
  permissions?: Partial<UserPermissions> | null
): boolean {
  if (!permissions) return false;
  if (typeof permissions.canProductViewPriceSim === 'boolean') {
    return permissions.canProductViewPriceSim;
  }
  return Boolean(permissions.canManageUsers || permissions.canEditMaster);
}

/**
 * Hak akses melihat & mengelola panel Koneksi & API (Webhook URL, Phone Number ID, API Token)
 * di Customer Service > Setting.
 * Default: hanya aktif untuk super_admin atau user dengan izin Kelola User, sehingga Admin CS tidak melihatnya
 * kecuali diaktifkan secara eksplisit di Seting Hak Akses User.
 */
export function canUserManageChatbotApi(
  permissions?: Partial<UserPermissions> | null,
  role?: string | null
): boolean {
  if (permissions && typeof permissions.canManageChatbotApi === 'boolean') {
    return permissions.canManageChatbotApi;
  }
  return Boolean(role === 'super_admin' || permissions?.canManageUsers);
}

/** Hak membuka dan mengunci ulang periode pengisian bulanan KPI yang terkunci. */
export function canUserUnlockKpiPeriod(
  permissions?: Partial<UserPermissions> | null,
  role?: string | null
): boolean {
  if (permissions && typeof permissions.canUnlockKpiPeriod === 'boolean') {
    return permissions.canUnlockKpiPeriod;
  }
  return Boolean(role === 'super_admin' || permissions?.canManageUsers);
}
