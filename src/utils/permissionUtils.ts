import type { UserAccessMode, UserPermissions } from '../types/retail';

/**
 * Determine whether a user's permissions represent 'view_only' (Hanya Lihat)
 * or 'edit' (Edit & Import). Falls back cleanly for legacy permission records
 * that were saved before `accessMode` existed.
 */
export function resolveUserAccessMode(
  permissions?: Partial<UserPermissions> | null
): UserAccessMode {
  if (!permissions) return 'view_only';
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

export function isViewOnlyPermissions(
  permissions?: Partial<UserPermissions> | null
): boolean {
  return resolveUserAccessMode(permissions) === 'view_only';
}

export function canUserEditData(
  permissions?: Partial<UserPermissions> | null
): boolean {
  if (!permissions || isViewOnlyPermissions(permissions)) return false;
  return Boolean(permissions.canEditMaster);
}

export function canUserImportData(
  permissions?: Partial<UserPermissions> | null
): boolean {
  if (!permissions || isViewOnlyPermissions(permissions)) return false;
  return Boolean(permissions.canImport);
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
