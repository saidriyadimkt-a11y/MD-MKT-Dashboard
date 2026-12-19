import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Save,
  Sun,
  Moon,
  Download,
  RotateCcw,
  AlertCircle,
  Trash2,
  Users,
  Plus,
  Pencil,
  Shield,
  KeyRound,
  CheckCircle2,
  XCircle,
  X,
  Eye,
  EyeOff,
  Store,
  Layers,
  ChevronDown,
  UserPlus,
  HardDriveDownload,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { AvatarThumb } from '../common/ProductThumb';
import { MANAGER_AVATAR_PATH } from '../../data/seedData';
import {
  deriveAllowedMenusFromNavIds,
  deriveAllowedNavIdsFromMenus,
  getEffectiveAllowedNavSet,
} from '../../data/erpNavigation';
import {
  AppUserAccount,
  MenuActionPermission,
  RoleTemplate,
  UserAccessMode,
  UserPermissions,
  UserRole,
} from '../../types/retail';
import {
  buildInitialMenuActions,
  canUserManageChatbotApi,
  canUserProductViewPriceSim,
  canUserUnlockKpiPeriod,
  resolveUserAccessMode,
} from '../../utils/permissionUtils';
import {
  MenuPermissionTree,
  summarizeNavPermissions,
} from './MenuPermissionTree';
import { AutoBackupSettingsPanel } from './AutoBackupSettingsPanel';

type SetingTab = 'users' | 'roles' | 'profile' | 'autobackup' | 'data';

const DEFAULT_NEW_PERMISSIONS: UserPermissions = {
  allowedMenus: ['sales-perform', 'report-spd-std-apc', 'report-stok', 'report-member'],
  allowedNavIds: [
    'ar-sales-perform',
    'ar-daily-sales',
    'ar-inventory-stock',
    'crm-member',
  ],
  allowedBranchIds: [],
  accessMode: 'view_only',
  canExport: true,
  canImport: false,
  canEditMaster: false,
  canClearData: false,
  canManageUsers: false,
  canProductViewPriceSim: false,
  canManageChatbotApi: false,
  canUnlockKpiPeriod: false,
};

function applyAccessModeToPermissions(
  prev: UserPermissions,
  mode: UserAccessMode
): UserPermissions {
  if (mode === 'view_only') {
    return {
      ...prev,
      accessMode: 'view_only',
      canImport: false,
      canEditMaster: false,
      canClearData: false,
      canManageUsers: false,
    };
  }
  return {
    ...prev,
    accessMode: 'edit',
    canImport: true,
    canEditMaster: true,
  };
}

function toggleFeaturePermission(
  prev: UserPermissions,
  key:
    | 'canExport'
    | 'canImport'
    | 'canEditMaster'
    | 'canClearData'
    | 'canManageUsers'
    | 'canProductViewPriceSim'
    | 'canManageChatbotApi'
    | 'canUnlockKpiPeriod',
  checked: boolean
): UserPermissions {
  const next: UserPermissions = { ...prev, [key]: checked };
  const hasAnyWrite =
    next.canImport || next.canEditMaster || next.canClearData || next.canManageUsers;
  return {
    ...next,
    accessMode: hasAnyWrite ? 'edit' : 'view_only',
  };
}

export const SetingView: React.FC = () => {
  const {
    settings,
    branches,
    products,
    targets,
    transactions,
    appUsers,
    roleTemplates,
    getRoleLabel,
    currentUser,
    updateSettings,
    addAppUser,
    updateAppUser,
    deleteAppUser,
    addRoleTemplate,
    updateRoleTemplate,
    deleteRoleTemplate,
    changeOwnPassword,
    pushToast,
  } = useRetailStore();

  const canManageUsers = currentUser?.permissions.canManageUsers ?? false;
  const canExport = currentUser?.permissions.canExport ?? false;

  const [activeTab, setActiveTab] = useState<SetingTab>('users');

  // Header "+ Tambah" Quick Menu Dropdown
  const [plusMenuOpen, setPlusMenuOpen] = useState(false);
  const plusMenuRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!plusMenuOpen) return;
    const handleOutside = (e: MouseEvent) => {
      if (plusMenuRef.current && !plusMenuRef.current.contains(e.target as Node)) {
        setPlusMenuOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, [plusMenuOpen]);

  // Store & Profile Form
  const [storeBrandName, setStoreBrandName] = useState(settings.storeBrandName);
  const [ownerName, setOwnerName] = useState(settings.ownerName);
  const [ownerRole, setOwnerRole] = useState(settings.ownerRole);
  const [lowStockThreshold, setLowStockThreshold] = useState(settings.lowStockThreshold);

  useEffect(() => {
    setStoreBrandName(settings.storeBrandName);
    setOwnerName(settings.ownerName);
    setOwnerRole(settings.ownerRole);
    setLowStockThreshold(settings.lowStockThreshold);
  }, [
    settings.storeBrandName,
    settings.ownerName,
    settings.ownerRole,
    settings.lowStockThreshold,
  ]);

  // User Management Filter & Delete Confirm
  const [userSearch, setUserSearch] = useState('');
  const [confirmDeleteUserId, setConfirmDeleteUserId] = useState<string | null>(null);

  // Add / Edit User Modal State (no Jabatan / Keterangan field)
  const [userModalOpen, setUserModalOpen] = useState(false);
  const [editingUser, setEditingUser] = useState<AppUserAccount | null>(null);
  const [formUsername, setFormUsername] = useState('');
  const [formFullName, setFormFullName] = useState('');
  const [formRole, setFormRole] = useState<UserRole>(
    roleTemplates[0]?.id ?? 'store_supervisor'
  );
  const [formPassword, setFormPassword] = useState('');
  const [showFormPassword, setShowFormPassword] = useState(false);
  const [formIsActive, setFormIsActive] = useState(true);
  const [formPermissions, setFormPermissions] = useState<UserPermissions>(
    DEFAULT_NEW_PERMISSIONS
  );
  const [userFormError, setUserFormError] = useState<string | null>(null);
  const [isSavingUser, setIsSavingUser] = useState(false);

  // Master Role Template Filter & Modal State
  const [roleSearch, setRoleSearch] = useState('');
  const [confirmDeleteRoleId, setConfirmDeleteRoleId] = useState<string | null>(null);
  const [roleModalOpen, setRoleModalOpen] = useState(false);
  const [editingRole, setEditingRole] = useState<RoleTemplate | null>(null);
  const [roleNameInput, setRoleNameInput] = useState('');
  const [roleDescInput, setRoleDescInput] = useState('');
  const [rolePermissionsInput, setRolePermissionsInput] = useState<UserPermissions>(
    DEFAULT_NEW_PERMISSIONS
  );
  const [syncRoleToUsers, setSyncRoleToUsers] = useState(true);
  const [roleFormError, setRoleFormError] = useState<string | null>(null);
  const [isSavingRole, setIsSavingRole] = useState(false);

  // Change Own Password State
  const [currPass, setCurrPass] = useState('');
  const [newPass, setNewPass] = useState('');
  const [confirmPass, setConfirmPass] = useState('');
  const [passError, setPassError] = useState<string | null>(null);

  const filteredUsers = useMemo(() => {
    const q = userSearch.trim().toLowerCase();
    if (!q) return appUsers;
    return appUsers.filter(
      (u) =>
        u.username.toLowerCase().includes(q) ||
        u.fullName.toLowerCase().includes(q) ||
        getRoleLabel(u.role).toLowerCase().includes(q)
    );
  }, [appUsers, userSearch, getRoleLabel]);

  const filteredRoles = useMemo(() => {
    const q = roleSearch.trim().toLowerCase();
    if (!q) return roleTemplates;
    return roleTemplates.filter(
      (r) =>
        r.name.toLowerCase().includes(q) ||
        (r.description || '').toLowerCase().includes(q)
    );
  }, [roleTemplates, roleSearch]);

  const openAddUserModal = () => {
    setPlusMenuOpen(false);
    const defaultRole =
      roleTemplates.find((r) => r.id === 'store_supervisor') ??
      roleTemplates[0];
    const basePerms = defaultRole?.permissions ?? DEFAULT_NEW_PERMISSIONS;
    const baseNavIds = Array.isArray(basePerms.allowedNavIds)
      ? [...basePerms.allowedNavIds]
      : deriveAllowedNavIdsFromMenus(basePerms.allowedMenus);

    setEditingUser(null);
    setFormUsername('');
    setFormFullName('');
    setFormRole(defaultRole?.id ?? 'store_supervisor');
    setFormPassword('');
    setShowFormPassword(false);
    setFormIsActive(true);
    setFormPermissions({
      ...basePerms,
      allowedMenus: deriveAllowedMenusFromNavIds(baseNavIds),
      allowedNavIds: baseNavIds,
      menuActions: buildInitialMenuActions(baseNavIds, basePerms),
      allowedBranchIds: [...basePerms.allowedBranchIds],
    });
    setUserFormError(null);
    setUserModalOpen(true);
  };

  const openEditUserModal = (u: AppUserAccount) => {
    const navIds = Array.from(getEffectiveAllowedNavSet(u.permissions));
    setEditingUser(u);
    setFormUsername(u.username);
    setFormFullName(u.fullName);
    setFormRole(u.role);
    setFormPassword('');
    setShowFormPassword(false);
    setFormIsActive(u.isActive);
    setFormPermissions({
      allowedMenus: [...u.permissions.allowedMenus],
      allowedNavIds: navIds,
      menuActions: buildInitialMenuActions(navIds, u.permissions),
      allowedBranchIds: [...u.permissions.allowedBranchIds],
      accessMode: resolveUserAccessMode(u.permissions),
      canExport: u.permissions.canExport,
      canImport: u.permissions.canImport,
      canEditMaster: u.permissions.canEditMaster,
      canClearData: u.permissions.canClearData,
      canManageUsers: u.permissions.canManageUsers,
      canProductViewPriceSim: u.permissions.canProductViewPriceSim,
      canManageChatbotApi: u.permissions.canManageChatbotApi,
      budgetReportScope: u.permissions.budgetReportScope,
    });
    setUserFormError(null);
    setUserModalOpen(true);
  };

  const handleApplyRoleTemplate = (roleId: UserRole) => {
    setFormRole(roleId);
    const template = roleTemplates.find((r) => r.id === roleId);
    if (!template) return;
    const navIds = Array.from(getEffectiveAllowedNavSet(template.permissions));

    setFormPermissions({
      allowedMenus: deriveAllowedMenusFromNavIds(navIds),
      allowedNavIds: navIds,
      menuActions: buildInitialMenuActions(navIds, template.permissions),
      allowedBranchIds: [...template.permissions.allowedBranchIds],
      accessMode: resolveUserAccessMode(template.permissions),
      canExport: template.permissions.canExport,
      canImport: template.permissions.canImport,
      canEditMaster: template.permissions.canEditMaster,
      canClearData: template.permissions.canClearData,
      canManageUsers: template.permissions.canManageUsers,
      canProductViewPriceSim: template.permissions.canProductViewPriceSim,
      canManageChatbotApi: template.permissions.canManageChatbotApi,
      budgetReportScope: template.permissions.budgetReportScope,
    });
  };

  const handleUserNavIdsChange = (nextNavIds: string[]) => {
    setFormPermissions((prev) => ({
      ...prev,
      allowedNavIds: nextNavIds,
      allowedMenus: deriveAllowedMenusFromNavIds(nextNavIds),
    }));
  };

  const handleUserMenuActionsChange = (
    nextMenuActions: Record<string, MenuActionPermission>,
    nextNavIds: string[]
  ) => {
    const anyEdit = Object.values(nextMenuActions).some((a) => a.edit);
    const anyDelete = Object.values(nextMenuActions).some((a) => a.delete);
    setFormPermissions((prev) => ({
      ...prev,
      menuActions: nextMenuActions,
      allowedNavIds: nextNavIds,
      allowedMenus: deriveAllowedMenusFromNavIds(nextNavIds),
      accessMode: anyEdit || anyDelete ? 'edit' : prev.accessMode,
      canEditMaster: anyEdit ? true : prev.canEditMaster,
      canImport: anyEdit ? true : prev.canImport,
      canClearData: anyDelete ? true : prev.canClearData,
    }));
  };

  const toggleUserBranchPermission = (branchId: string) => {
    setFormPermissions((prev) => {
      const exists = prev.allowedBranchIds.includes(branchId);
      const nextBranches = exists
        ? prev.allowedBranchIds.filter((id) => id !== branchId)
        : [...prev.allowedBranchIds, branchId];
      return { ...prev, allowedBranchIds: nextBranches };
    });
  };

  const handleSaveUserModal = async (e: React.FormEvent) => {
    e.preventDefault();
    if (isSavingUser) return;
    setUserFormError(null);
    setIsSavingUser(true);
    try {
      if (editingUser) {
        const res = await updateAppUser(editingUser.id, {
          username: formUsername,
          fullName: formFullName,
          role: formRole,
          newPassword: formPassword.trim() ? formPassword : undefined,
          isActive: formIsActive,
          permissions: formPermissions,
        });
        if (!res.ok) {
          setUserFormError(res.error || 'Gagal memperbarui user.');
          return;
        }
      } else {
        const res = await addAppUser({
          username: formUsername,
          fullName: formFullName,
          role: formRole,
          password: formPassword,
          isActive: formIsActive,
          permissions: formPermissions,
        });
        if (!res.ok) {
          setUserFormError(res.error || 'Gagal menambahkan user.');
          return;
        }
      }
      setUserModalOpen(false);
    } finally {
      setIsSavingUser(false);
    }
  };

  const handleToggleUserActive = async (u: AppUserAccount) => {
    const res = await updateAppUser(u.id, { isActive: !u.isActive });
    if (!res.ok && res.error) {
      pushToast(res.error, 'warning');
    }
  };

  const handleDeleteUser = async (userId: string) => {
    const res = await deleteAppUser(userId);
    if (!res.ok && res.error) {
      pushToast(res.error, 'warning');
    }
    setConfirmDeleteUserId(null);
  };

  // Master Template Role Modal handlers
  const openAddRoleModal = () => {
    setPlusMenuOpen(false);
    setActiveTab('roles');
    setEditingRole(null);
    setRoleNameInput('');
    setRoleDescInput('');
    setRolePermissionsInput({
      ...DEFAULT_NEW_PERMISSIONS,
      allowedMenus: [...DEFAULT_NEW_PERMISSIONS.allowedMenus],
      allowedNavIds: [...(DEFAULT_NEW_PERMISSIONS.allowedNavIds ?? [])],
      menuActions: buildInitialMenuActions(
        DEFAULT_NEW_PERMISSIONS.allowedNavIds ?? [],
        DEFAULT_NEW_PERMISSIONS
      ),
      allowedBranchIds: [],
    });
    setSyncRoleToUsers(false);
    setRoleFormError(null);
    setRoleModalOpen(true);
  };

  const openEditRoleModal = (role: RoleTemplate) => {
    const navIds = Array.from(getEffectiveAllowedNavSet(role.permissions));
    setEditingRole(role);
    setRoleNameInput(role.name);
    setRoleDescInput(role.description || '');
    setRolePermissionsInput({
      allowedMenus: [...role.permissions.allowedMenus],
      allowedNavIds: navIds,
      menuActions: buildInitialMenuActions(navIds, role.permissions),
      allowedBranchIds: [...role.permissions.allowedBranchIds],
      accessMode: resolveUserAccessMode(role.permissions),
      canExport: role.permissions.canExport,
      canImport: role.permissions.canImport,
      canEditMaster: role.permissions.canEditMaster,
      canClearData: role.permissions.canClearData,
      canManageUsers: role.permissions.canManageUsers,
      canProductViewPriceSim: role.permissions.canProductViewPriceSim,
      canManageChatbotApi: role.permissions.canManageChatbotApi,
      budgetReportScope: role.permissions.budgetReportScope,
    });
    setSyncRoleToUsers(true);
    setRoleFormError(null);
    setRoleModalOpen(true);
  };

  const handleRoleNavIdsChange = (nextNavIds: string[]) => {
    setRolePermissionsInput((prev) => ({
      ...prev,
      allowedNavIds: nextNavIds,
      allowedMenus: deriveAllowedMenusFromNavIds(nextNavIds),
    }));
  };

  const handleRoleMenuActionsChange = (
    nextMenuActions: Record<string, MenuActionPermission>,
    nextNavIds: string[]
  ) => {
    const anyEdit = Object.values(nextMenuActions).some((a) => a.edit);
    const anyDelete = Object.values(nextMenuActions).some((a) => a.delete);
    setRolePermissionsInput((prev) => ({
      ...prev,
      menuActions: nextMenuActions,
      allowedNavIds: nextNavIds,
      allowedMenus: deriveAllowedMenusFromNavIds(nextNavIds),
      accessMode: anyEdit || anyDelete ? 'edit' : prev.accessMode,
      canEditMaster: anyEdit ? true : prev.canEditMaster,
      canImport: anyEdit ? true : prev.canImport,
      canClearData: anyDelete ? true : prev.canClearData,
    }));
  };

  const toggleRoleBranchPermission = (branchId: string) => {
    setRolePermissionsInput((prev) => {
      const exists = prev.allowedBranchIds.includes(branchId);
      const nextBranches = exists
        ? prev.allowedBranchIds.filter((id) => id !== branchId)
        : [...prev.allowedBranchIds, branchId];
      return { ...prev, allowedBranchIds: nextBranches };
    });
  };

  const handleSaveRoleModal = async (e: React.FormEvent) => {
    e.preventDefault();
    if (isSavingRole) return;
    setRoleFormError(null);
    setIsSavingRole(true);
    try {
      if (editingRole) {
        const res = await updateRoleTemplate(editingRole.id, {
          name: roleNameInput,
          description: roleDescInput,
          permissions: rolePermissionsInput,
          syncAssignedUsers: syncRoleToUsers,
        });
        if (!res.ok) {
          setRoleFormError(res.error || 'Gagal memperbarui template role.');
          return;
        }
      } else {
        const res = await addRoleTemplate({
          name: roleNameInput,
          description: roleDescInput,
          permissions: rolePermissionsInput,
        });
        if (!res.ok) {
          setRoleFormError(res.error || 'Gagal menambahkan template role.');
          return;
        }
      }
      setRoleModalOpen(false);
    } finally {
      setIsSavingRole(false);
    }
  };

  const handleDeleteRole = async (roleId: string) => {
    const res = await deleteRoleTemplate(roleId);
    if (!res.ok && res.error) {
      pushToast(res.error, 'warning');
    }
    setConfirmDeleteRoleId(null);
  };

  const handleChangeOwnPasswordSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setPassError(null);
    if (newPass !== confirmPass) {
      setPassError('Konfirmasi password baru tidak sama.');
      return;
    }
    const res = await changeOwnPassword(currPass, newPass);
    if (!res.ok) {
      setPassError(res.error || 'Gagal memperbarui password.');
      return;
    }
    setCurrPass('');
    setNewPass('');
    setConfirmPass('');
  };

  const handleSaveProfile = (e: React.FormEvent) => {
    e.preventDefault();
    updateSettings({
      storeBrandName: storeBrandName.trim() || 'MD & MKT Dashboard',
      ownerName: ownerName.trim() || 'Andi Pratama',
      ownerRole: ownerRole.trim() || 'Area Manager',
      lowStockThreshold: Math.max(1, Number(lowStockThreshold)),
    });
  };

  const handleDownloadBackup = () => {
    const payload = {
      exportedAt: new Date().toISOString(),
      settings,
      branches,
      products,
      targets,
      transactions,
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `retailpulse-backup-${new Date().toISOString().slice(0, 10)}.json`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
    pushToast('Backup data JSON berhasil diunduh');
  };

  const summarizeBranchAccess = (branchIds: string[]) => {
    if (branchIds.length === 0) return 'Semua Toko';
    const names = branchIds
      .map((id) => branches.find((b) => b.id === id)?.name.replace('Outlet ', '') ?? id)
      .filter(Boolean);
    return names.join(', ');
  };

  const summarizeFeaturePermissions = (p: UserPermissions) => {
    const list: string[] = [];
    if (p.canExport) list.push('Ekspor');
    if (p.canImport) list.push('Import');
    if (p.canEditMaster) list.push('Edit');
    if (p.canClearData) list.push('Hapus Data');
    if (p.canManageUsers) list.push('Kelola User');
    if (canUserProductViewPriceSim(p)) list.push('Simulasi Harga (PV)');
    if (canUserUnlockKpiPeriod(p)) list.push('Buka Periode KPI');
    return list.length > 0 ? list.join(' · ') : 'Hanya Lihat';
  };

  const renderAccessModeBadge = (p: UserPermissions) => {
    const mode = resolveUserAccessMode(p);
    if (mode === 'view_only') {
      return (
        <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[10px] font-bold bg-amber-50 text-amber-800 border border-amber-200 dark:bg-amber-950/50 dark:text-amber-300 dark:border-amber-800">
          <Eye className="w-3 h-3" />
          <span>Hanya Lihat</span>
        </span>
      );
    }
    return (
      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[10px] font-bold bg-emerald-50 text-emerald-700 border border-emerald-200 dark:bg-emerald-950/50 dark:text-emerald-300 dark:border-emerald-800">
        <Pencil className="w-3 h-3" />
        <span>Edit &amp; Import</span>
      </span>
    );
  };

  const selfNavSummary = useMemo(
    () => (currentUser ? summarizeNavPermissions(currentUser.permissions) : null),
    [currentUser]
  );

  return (
    <div className="space-y-5 max-w-6xl">
      {/* Header + Menu "+" untuk Tambah User & Seting Hak Akses / Master Role */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
            Seting &amp; Hak Akses
          </h1>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <TableRefreshButton />
          {canManageUsers && (
            /* Menu "+" Dropdown */
            <div ref={plusMenuRef} className="relative">
              <button
                type="button"
                onClick={() => setPlusMenuOpen((v) => !v)}
                aria-expanded={plusMenuOpen}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs sm:text-sm font-semibold transition-colors whitespace-nowrap shadow-xs"
              >
                <Plus className="w-4 h-4" />
                <span>Tambah User &amp; Hak Akses</span>
                <ChevronDown className="w-3.5 h-3.5 opacity-85" />
              </button>

              {plusMenuOpen && (
                <div className="absolute right-0 mt-2 w-64 rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-xl p-1.5 z-50">
                  <button
                    type="button"
                    onClick={openAddUserModal}
                    className="w-full flex items-start gap-2.5 px-3 py-2.5 rounded-xl text-left hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors"
                  >
                    <UserPlus className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0 mt-0.5" />
                    <div>
                      <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                        + Tambah User &amp; Hak Akses
                      </div>
                      <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                        Buat akun login &amp; atur akses per menu/submenu
                      </div>
                    </div>
                  </button>
                  <button
                    type="button"
                    onClick={openAddRoleModal}
                    className="w-full flex items-start gap-2.5 px-3 py-2.5 rounded-xl text-left hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors"
                  >
                    <Layers className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0 mt-0.5" />
                    <div>
                      <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                        + Tambah Template Role (Manual)
                      </div>
                      <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                        Buat template role baru di Master Role
                      </div>
                    </div>
                  </button>
                </div>
              )}
            </div>
          )}
        </div>
      </div>

      {/* Segmented Navigation Tabs */}
      <div className="inline-flex flex-wrap items-center gap-1 p-1.5 rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800">
        {(
          [
            { id: 'users' as const, label: `User & Hak Akses (${appUsers.length})`, icon: Users },
            ...(canManageUsers
              ? [
                  {
                    id: 'roles' as const,
                    label: `Master Template Role (${roleTemplates.length})`,
                    icon: Layers,
                  },
                ]
              : []),
            { id: 'profile' as const, label: 'Profil Toko & Tema', icon: Store },
            { id: 'autobackup' as const, label: 'Auto Backup', icon: HardDriveDownload },
            { id: 'data' as const, label: 'Manajemen Data Lokal', icon: RotateCcw },
          ]
        ).map((tab) => {
          const Icon = tab.icon;
          const active = activeTab === tab.id;
          return (
            <button
              key={tab.id}
              type="button"
              onClick={() => setActiveTab(tab.id)}
              className={`inline-flex items-center gap-2 px-4 py-2 rounded-xl text-xs sm:text-sm font-semibold transition-colors whitespace-nowrap ${
                active
                  ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white shadow-xs'
                  : 'text-[#7A6A22] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-800'
              }`}
            >
              <Icon className="w-4 h-4" />
              <span>{tab.label}</span>
            </button>
          );
        })}
      </div>

      {/* TAB 1: USER & HAK AKSES */}
      {activeTab === 'users' && (
        <div className="space-y-5">
          {canManageUsers ? (
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <h2 className="text-base font-bold text-[#5C4E0E] dark:text-white">
                  Daftar Akun User &amp; Matriks Hak Akses
                </h2>

                <div className="flex flex-wrap items-center gap-2">
                  <TableRefreshButton size="xs" />
                  <input
                    type="text"
                    value={userSearch}
                    onChange={(e) => setUserSearch(e.target.value)}
                    placeholder="Cari username, nama, role..."
                    className="px-3.5 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/30 w-full sm:w-56"
                  />
                  <button
                    type="button"
                    onClick={openAddUserModal}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-[#D4CCB0] dark:border-indigo-700/70 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-indigo-950/50 dark:hover:bg-indigo-950 text-[#5C4E0E] dark:text-indigo-200 text-xs font-semibold transition-colors whitespace-nowrap"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>Tambah User</span>
                  </button>
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs sm:text-sm">
                  <thead>
                    <tr className="border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/70 dark:bg-slate-800/40 text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
                      <th className="py-2.5 px-3">Username &amp; Nama</th>
                      <th className="py-2.5 px-3">Template Role</th>
                      <th className="py-2.5 px-3">Akses Menu &amp; Sub Menu</th>
                      <th className="py-2.5 px-3">Akses Toko</th>
                      <th className="py-2.5 px-3">Izin Fitur</th>
                      <th className="py-2.5 px-3">Status</th>
                      <th className="py-2.5 px-3 text-right">Aksi</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800/80">
                    {filteredUsers.map((u) => {
                      const isSelf = currentUser?.id === u.id;
                      const roleLabel = getRoleLabel(u.role);
                      const navSum = summarizeNavPermissions(u.permissions);
                      const moduleBreakdown = navSum.byModule
                        .filter((m) => m.selected > 0)
                        .map((m) => `${m.title} (${m.selected}/${m.total})`)
                        .join(' · ');

                      return (
                        <tr
                          key={u.id}
                          className="hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40 transition-colors"
                        >
                          <td className="py-3 px-3 whitespace-nowrap">
                            <div className="font-semibold text-[#5C4E0E] dark:text-white">
                              {u.fullName}
                              {isSelf && (
                                <span className="ml-1.5 text-[11px] font-semibold text-[#7A6A22] dark:text-indigo-400">
                                  (Sedang Login)
                                </span>
                              )}
                            </div>
                            <div className="text-xs font-mono-num text-[#7A6A22] dark:text-slate-400">
                              @{u.username}
                            </div>
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap">
                            <span className="inline-flex items-center px-2.5 py-1 rounded-lg bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200">
                              {roleLabel}
                            </span>
                          </td>
                          <td className="py-3 px-3" title={navSum.selectedLabels.join('\n')}>
                            <div className="text-xs font-mono-num font-bold text-[#5C4E0E] dark:text-slate-200">
                              {navSum.totalSelected} / {navSum.totalAvailable} sub-menu
                            </div>
                            <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 max-w-[260px] truncate">
                              {moduleBreakdown || 'Belum ada menu'}
                            </div>
                          </td>
                          <td className="py-3 px-3 text-xs text-slate-700 dark:text-slate-300 max-w-[160px] truncate">
                            {summarizeBranchAccess(u.permissions.allowedBranchIds)}
                          </td>
                          <td className="py-3 px-3 text-[11px] text-[#7A6A22] dark:text-slate-400 max-w-[220px]">
                            <div className="mb-1">{renderAccessModeBadge(u.permissions)}</div>
                            <div className="truncate">{summarizeFeaturePermissions(u.permissions)}</div>
                          </td>
                          <td className="py-3 px-3 whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => handleToggleUserActive(u)}
                              disabled={isSelf}
                              title={
                                isSelf
                                  ? 'Tidak dapat menonaktifkan akun sendiri'
                                  : 'Klik untuk ubah status aktif'
                              }
                              className={`inline-flex items-center gap-1 text-xs font-semibold disabled:opacity-70 disabled:cursor-not-allowed ${
                                u.isActive
                                  ? 'text-emerald-600 dark:text-emerald-400'
                                  : 'text-slate-400 dark:text-slate-500'
                              }`}
                            >
                              {u.isActive ? (
                                <>
                                  <CheckCircle2 className="w-3.5 h-3.5" />
                                  <span>Aktif</span>
                                </>
                              ) : (
                                <>
                                  <XCircle className="w-3.5 h-3.5" />
                                  <span>Nonaktif</span>
                                </>
                              )}
                            </button>
                          </td>
                          <td className="py-3 px-3 text-right whitespace-nowrap">
                            {confirmDeleteUserId === u.id ? (
                              <div className="inline-flex items-center gap-1.5">
                                <button
                                  type="button"
                                  onClick={() => handleDeleteUser(u.id)}
                                  className="px-2.5 py-1 rounded-lg bg-rose-600 text-white text-xs font-semibold hover:bg-rose-700"
                                >
                                  Hapus
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setConfirmDeleteUserId(null)}
                                  className="px-2 py-1 rounded-lg text-xs text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
                                >
                                  Batal
                                </button>
                              </div>
                            ) : (
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => openEditUserModal(u)}
                                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-semibold text-[#7A6A22] dark:text-indigo-400 hover:bg-[#FAF5E4] dark:hover:bg-indigo-950/40 transition-colors"
                                  title="Edit Hak Akses & Password"
                                >
                                  <Pencil className="w-3.5 h-3.5" />
                                  <span>Hak Akses</span>
                                </button>
                                {!isSelf && (
                                  <button
                                    type="button"
                                    onClick={() => setConfirmDeleteUserId(u.id)}
                                    className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 transition-colors"
                                    title="Hapus User"
                                  >
                                    <Trash2 className="w-4 h-4" />
                                  </button>
                                )}
                              </div>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          ) : (
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-6 space-y-3">
              <div className="flex items-center gap-2 text-sm font-bold text-[#5C4E0E] dark:text-white">
                <Shield className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
                <span>Ringkasan Hak Akses Akun Anda</span>
              </div>
              <p className="text-xs text-[#7A6A22] dark:text-slate-400">
                Pengelolaan user lain hanya dapat dilakukan oleh administrator dengan izin <strong>Kelola User</strong>. Berikut cakupan akses akun{' '}
                <strong className="font-mono-num">@{currentUser?.username}</strong> ({currentUser ? getRoleLabel(currentUser.role) : '-'}):
              </p>
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 pt-2 text-xs">
                <div>
                  <div className="text-[#7A6A22] dark:text-slate-400 mb-1">Menu &amp; Sub-menu Diizinkan</div>
                  <div className="font-medium text-[#5C4E0E] dark:text-slate-200">
                    {selfNavSummary && selfNavSummary.selectedLabels.length > 0
                      ? selfNavSummary.selectedLabels.join(', ')
                      : '-'}
                  </div>
                </div>
                <div>
                  <div className="text-[#7A6A22] dark:text-slate-400 mb-1">Cakupan Outlet</div>
                  <div className="font-medium text-[#5C4E0E] dark:text-slate-200">
                    {summarizeBranchAccess(currentUser?.permissions.allowedBranchIds ?? [])}
                  </div>
                </div>
                <div>
                  <div className="text-[#7A6A22] dark:text-slate-400 mb-1">Izin Fitur</div>
                  <div className="font-medium text-[#5C4E0E] dark:text-slate-200">
                    {currentUser ? summarizeFeaturePermissions(currentUser.permissions) : '-'}
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* Change Own Password Card */}
          <form
            onSubmit={handleChangeOwnPasswordSubmit}
            className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 space-y-4 max-w-2xl"
          >
            <div className="flex items-center gap-2.5">
              <KeyRound className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
              <h3 className="text-sm font-bold text-[#5C4E0E] dark:text-white">
                Ubah Password Akun Saya (@{currentUser?.username})
              </h3>
            </div>

            {passError && (
              <div className="flex items-center gap-2 p-3 rounded-xl bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-900 text-xs text-rose-700 dark:text-rose-300">
                <AlertCircle className="w-4 h-4 shrink-0" />
                <span>{passError}</span>
              </div>
            )}

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1">
                  Password Saat Ini
                </label>
                <input
                  type="password"
                  required
                  value={currPass}
                  onChange={(e) => setCurrPass(e.target.value)}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1">
                  Password Baru
                </label>
                <input
                  type="password"
                  required
                  minLength={4}
                  value={newPass}
                  onChange={(e) => setNewPass(e.target.value)}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1">
                  Ulangi Password Baru
                </label>
                <input
                  type="password"
                  required
                  minLength={4}
                  value={confirmPass}
                  onChange={(e) => setConfirmPass(e.target.value)}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                />
              </div>
            </div>

            <div className="flex justify-end">
              <button
                type="submit"
                className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-slate-100 dark:text-slate-900 dark:hover:bg-white text-white text-xs font-semibold transition-colors"
              >
                <KeyRound className="w-3.5 h-3.5" />
                <span>Perbarui Password</span>
              </button>
            </div>
          </form>
        </div>
      )}

      {/* TAB 2: MASTER TEMPLATE ROLE (MANUAL) */}
      {activeTab === 'roles' && canManageUsers && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <h2 className="text-base font-bold text-[#5C4E0E] dark:text-white">
              Master Template Role
            </h2>

            <div className="flex flex-wrap items-center gap-2">
              <TableRefreshButton size="xs" />
              <input
                type="text"
                value={roleSearch}
                onChange={(e) => setRoleSearch(e.target.value)}
                placeholder="Cari nama template role..."
                className="px-3.5 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/30 w-full sm:w-56"
              />
              <button
                type="button"
                onClick={openAddRoleModal}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors whitespace-nowrap"
              >
                <Plus className="w-4 h-4" />
                <span>Tambah Template Role</span>
              </button>
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs sm:text-sm">
              <thead>
                <tr className="border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/70 dark:bg-slate-800/40 text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
                  <th className="py-2.5 px-3">Nama Template Role</th>
                  <th className="py-2.5 px-3">Akses Menu &amp; Sub Menu</th>
                  <th className="py-2.5 px-3">Akses Toko</th>
                  <th className="py-2.5 px-3">Izin Fitur</th>
                  <th className="py-2.5 px-3 text-right">Dipakai</th>
                  <th className="py-2.5 px-3 text-right">Aksi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800/80">
                {filteredRoles.map((role) => {
                  const navSum = summarizeNavPermissions(role.permissions);
                  const moduleBreakdown = navSum.byModule
                    .filter((m) => m.selected > 0)
                    .map((m) => `${m.title} (${m.selected}/${m.total})`)
                    .join(' · ');
                  const userCount = appUsers.filter((u) => u.role === role.id).length;

                  return (
                    <tr
                      key={role.id}
                      className="hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40 transition-colors"
                    >
                      <td className="py-3 px-3">
                        <div className="font-bold text-[#5C4E0E] dark:text-white">
                          {role.name}
                        </div>
                        {role.description && (
                          <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 max-w-[240px]">
                            {role.description}
                          </div>
                        )}
                      </td>
                      <td className="py-3 px-3" title={navSum.selectedLabels.join('\n')}>
                        <div className="text-xs font-mono-num font-bold text-[#5C4E0E] dark:text-slate-200">
                          {navSum.totalSelected} / {navSum.totalAvailable} sub-menu
                        </div>
                        <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 max-w-[260px] truncate">
                          {moduleBreakdown || 'Belum ada menu'}
                        </div>
                      </td>
                      <td className="py-3 px-3 text-xs text-slate-700 dark:text-slate-300 max-w-[160px] truncate">
                        {summarizeBranchAccess(role.permissions.allowedBranchIds)}
                      </td>
                      <td className="py-3 px-3 text-[11px] text-[#7A6A22] dark:text-slate-400 max-w-[220px]">
                        <div className="mb-1">{renderAccessModeBadge(role.permissions)}</div>
                        <div className="truncate">{summarizeFeaturePermissions(role.permissions)}</div>
                      </td>
                      <td className="py-3 px-3 text-right font-mono-num text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap">
                        {userCount} user
                      </td>
                      <td className="py-3 px-3 text-right whitespace-nowrap">
                        {confirmDeleteRoleId === role.id ? (
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => handleDeleteRole(role.id)}
                              className="px-2.5 py-1 rounded-lg bg-rose-600 text-white text-xs font-semibold hover:bg-rose-700"
                            >
                              Hapus
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteRoleId(null)}
                              className="px-2 py-1 rounded-lg text-xs text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
                            >
                              Batal
                            </button>
                          </div>
                        ) : (
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => openEditRoleModal(role)}
                              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-semibold text-[#7A6A22] dark:text-indigo-400 hover:bg-[#FAF5E4] dark:hover:bg-indigo-950/40 transition-colors"
                              title="Edit Template Role"
                            >
                              <Pencil className="w-3.5 h-3.5" />
                              <span>Edit</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteRoleId(role.id)}
                              disabled={userCount > 0 || roleTemplates.length <= 1}
                              title={
                                userCount > 0
                                  ? `Tidak bisa dihapus karena dipakai ${userCount} user`
                                  : 'Hapus Template Role'
                              }
                              className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 transition-colors disabled:opacity-35 disabled:cursor-not-allowed"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </div>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* TAB 3: PROFIL TOKO & TEMA */}
      {activeTab === 'profile' && (
        <div className="space-y-5 max-w-4xl">
          <form
            onSubmit={handleSaveProfile}
            className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-6 space-y-5"
          >
            <div className="flex items-center gap-4 pb-4 border-b border-[#EFE9D4] dark:border-slate-800">
              <AvatarThumb src={MANAGER_AVATAR_PATH} name={ownerName} />
              <h2 className="text-base font-bold text-[#5C4E0E] dark:text-white">
                Profil Toko &amp; Penanggung Jawab
              </h2>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1.5">
                  Nama Brand / Jaringan Toko
                </label>
                <input
                  type="text"
                  required
                  value={storeBrandName}
                  onChange={(e) => setStoreBrandName(e.target.value)}
                  className="w-full px-3.5 py-2.5 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1.5">
                  Nama Penanggung Jawab Default
                </label>
                <input
                  type="text"
                  required
                  value={ownerName}
                  onChange={(e) => setOwnerName(e.target.value)}
                  className="w-full px-3.5 py-2.5 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1.5">
                  Peran Penanggung Jawab
                </label>
                <input
                  type="text"
                  value={ownerRole}
                  onChange={(e) => setOwnerRole(e.target.value)}
                  className="w-full px-3.5 py-2.5 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1.5">
                  Ambang Batas Global Stok Menipis (Unit)
                </label>
                <input
                  type="number"
                  min={1}
                  max={500}
                  value={lowStockThreshold}
                  onChange={(e) => setLowStockThreshold(Number(e.target.value))}
                  className="w-full px-3.5 py-2.5 text-sm font-mono-num rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30"
                />
              </div>
            </div>

            <div className="flex justify-end pt-2">
              <button
                type="submit"
                className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-sm font-semibold transition-colors"
              >
                <Save className="w-4 h-4" />
                <span>Simpan Pengaturan</span>
              </button>
            </div>
          </form>

          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-6 flex flex-wrap items-center justify-between gap-4">
            <h2 className="text-base font-bold text-[#5C4E0E] dark:text-white">
              Mode Tampilan Dashboard
            </h2>

            <div className="flex items-center gap-2 p-1 rounded-xl bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700">
              <button
                type="button"
                onClick={() => updateSettings({ themeMode: 'light' })}
                className={`inline-flex items-center gap-2 px-3.5 py-2 rounded-lg text-xs font-semibold transition-colors ${
                  settings.themeMode === 'light'
                    ? 'bg-white text-[#5C4E0E] shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400'
                }`}
              >
                <Sun className="w-4 h-4 text-amber-500" />
                <span>Mode Terang</span>
              </button>
              <button
                type="button"
                onClick={() => updateSettings({ themeMode: 'dark' })}
                className={`inline-flex items-center gap-2 px-3.5 py-2 rounded-lg text-xs font-semibold transition-colors ${
                  settings.themeMode === 'dark'
                    ? 'bg-slate-700 text-white shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-400'
                }`}
              >
                <Moon className="w-4 h-4 text-indigo-400" />
                <span>Mode Gelap</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* TAB 4: AUTO BACKUP */}
      {activeTab === 'autobackup' && <AutoBackupSettingsPanel />}

      {/* TAB 5: MANAJEMEN DATA LOKAL */}
      {activeTab === 'data' && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-6 space-y-4 max-w-4xl">
          <div className="flex flex-wrap items-center gap-2">
            <h2 className="text-base font-bold text-[#5C4E0E] dark:text-white">
              Manajemen Data &amp; Backup Lokal
            </h2>
            <span className="px-2.5 py-0.5 rounded-full text-[11px] font-mono-num font-semibold bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-300">
              {transactions.length.toLocaleString('id-ID')} Transaksi · {products.length.toLocaleString('id-ID')} SKU · {branches.length} Cabang
            </span>
          </div>

          <div className="flex flex-wrap items-center gap-3 pt-1">
            {canExport && (
              <button
                type="button"
                onClick={handleDownloadBackup}
                className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8] dark:hover:bg-slate-700 text-xs sm:text-sm font-medium transition-colors"
              >
                <Download className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
                <span>Unduh Backup JSON</span>
              </button>
            )}
          </div>
        </div>
      )}

      {/* ADD / EDIT USER & PERMISSIONS MODAL */}
      {userModalOpen && (
        <div
          className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-[1px]"
          onClick={() => setUserModalOpen(false)}
        >
          <form
            onSubmit={handleSaveUserModal}
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-3xl rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 shadow-2xl p-6 space-y-5 max-h-[92vh] overflow-y-auto"
          >
            <div className="flex items-center justify-between pb-3 border-b border-[#EFE9D4] dark:border-slate-800">
              <h3 className="text-base font-bold text-[#5C4E0E] dark:text-white">
                {editingUser
                  ? `Edit User & Hak Akses (@${editingUser.username})`
                  : 'Tambah User & Seting Hak Akses'}
              </h3>
              <button
                type="button"
                onClick={() => setUserModalOpen(false)}
                className="p-1.5 rounded-lg text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {userFormError && (
              <div className="flex items-start gap-2 p-3 rounded-xl bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-900 text-xs text-rose-700 dark:text-rose-300">
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                <span>{userFormError}</span>
              </div>
            )}

            {/* Account Identity & Password (without Jabatan/Keterangan) */}
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1">
                  Username Login
                </label>
                <input
                  type="text"
                  required
                  value={formUsername}
                  onChange={(e) => setFormUsername(e.target.value)}
                  placeholder="contoh: supervisor.sby"
                  className="w-full px-3 py-2 text-sm font-mono-num rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1">
                  Nama Lengkap
                </label>
                <input
                  type="text"
                  required
                  value={formFullName}
                  onChange={(e) => setFormFullName(e.target.value)}
                  placeholder="Contoh: Siti Rahma"
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div>
                <div className="flex items-center justify-between mb-1">
                  <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300">
                    Template Role (dari Master Role)
                  </label>
                  <button
                    type="button"
                    onClick={() => {
                      setUserModalOpen(false);
                      setActiveTab('roles');
                    }}
                    className="text-[11px] font-semibold text-[#7A6A22] dark:text-indigo-400 hover:underline"
                  >
                    Kelola Master Role
                  </button>
                </div>
                <select
                  value={formRole}
                  onChange={(e) => handleApplyRoleTemplate(e.target.value as UserRole)}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                >
                  {roleTemplates.map((rt) => (
                    <option key={rt.id} value={rt.id}>
                      {rt.name}
                    </option>
                  ))}
                  {!roleTemplates.some((rt) => rt.id === formRole) && (
                    <option value={formRole}>{getRoleLabel(formRole)}</option>
                  )}
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1">
                  {editingUser ? 'Password Baru (Opsional)' : 'Password Awal'}
                </label>
                <div className="relative">
                  <input
                    type={showFormPassword ? 'text' : 'password'}
                    required={!editingUser}
                    value={formPassword}
                    onChange={(e) => setFormPassword(e.target.value)}
                    placeholder={editingUser ? 'Kosongkan jika tetap' : 'Minimal 4 karakter'}
                    className="w-full pl-3 pr-10 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                  />
                  <button
                    type="button"
                    onClick={() => setShowFormPassword((v) => !v)}
                    className="p-1.5 text-slate-400 hover:text-slate-700 absolute right-1.5 top-1/2 -translate-y-1/2"
                  >
                    {showFormPassword ? (
                      <EyeOff className="w-4 h-4" />
                    ) : (
                      <Eye className="w-4 h-4" />
                    )}
                  </button>
                </div>
              </div>

              <div className="sm:col-span-2 pt-0.5">
                <label className="inline-flex items-center gap-2.5 text-xs font-medium text-[#5C4E0E] dark:text-slate-200 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={formIsActive}
                    onChange={(e) => setFormIsActive(e.target.checked)}
                    className="w-4 h-4 rounded border-[#C9C09D] text-[#7A6A22] dark:text-[#F9A602] focus:ring-[#7A6A22]"
                  />
                  <span>Akun Aktif (diizinkan login ke aplikasi)</span>
                </label>
              </div>
            </div>

            {/* 1. Granular Menu & Submenu Permissions */}
            <div className="pt-3 border-t border-[#EFE9D4] dark:border-slate-800">
              <MenuPermissionTree
                selectedNavIds={formPermissions.allowedNavIds ?? []}
                menuActions={formPermissions.menuActions}
                fallbackPermissions={formPermissions}
                onChange={handleUserNavIdsChange}
                onChangeMenuActions={handleUserMenuActionsChange}
              />
            </div>

            {/* 2. Branch Access Scope */}
            <div className="pt-3 border-t border-[#EFE9D4] dark:border-slate-800 space-y-2.5">
              <div className="flex items-center justify-between">
                <span className="text-xs font-bold text-[#5C4E0E] dark:text-slate-100">
                  2. Batasan Akses Toko
                </span>
                <label className="inline-flex items-center gap-2 text-xs font-medium text-[#7A6A22] dark:text-slate-300 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={formPermissions.allowedBranchIds.length === 0}
                    onChange={(e) =>
                      setFormPermissions((prev) => ({
                        ...prev,
                        allowedBranchIds: e.target.checked
                          ? []
                          : branches[0]
                            ? [branches[0].id]
                            : [],
                      }))
                    }
                    className="w-4 h-4 rounded border-[#C9C09D] text-[#7A6A22] dark:text-[#F9A602] focus:ring-[#7A6A22]"
                  />
                  <span>Buka Semua Toko</span>
                </label>
              </div>

              {formPermissions.allowedBranchIds.length > 0 && (
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  {branches.map((b) => {
                    const checked = formPermissions.allowedBranchIds.includes(b.id);
                    return (
                      <label
                        key={b.id}
                        className={`flex items-center justify-between gap-2 px-3 py-2 rounded-xl border text-xs cursor-pointer ${
                          checked
                            ? 'border-[#7A6A22]/50 bg-[#FAF5E4] text-[#5C4E0E] font-semibold dark:border-[#F9A602]/60 dark:bg-indigo-950/30 dark:text-white'
                            : 'border-[#E8E2CC] dark:border-slate-700 text-slate-500 dark:text-slate-400'
                        }`}
                      >
                        <span className="flex items-center gap-2 truncate">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleUserBranchPermission(b.id)}
                            className="w-4 h-4 rounded border-[#C9C09D] text-[#7A6A22] dark:text-[#F9A602] focus:ring-[#7A6A22]"
                          />
                          <span className="truncate">{b.name}</span>
                        </span>
                        <span className="font-mono-num text-[11px] text-[#7A6A22] dark:text-slate-400">
                          {b.code}
                        </span>
                      </label>
                    );
                  })}
                </div>
              )}
            </div>

            {/* 3. Mode Akses (Hanya Lihat vs Edit & Import) + Action / Feature Permissions */}
            <div className="pt-3 border-t border-[#EFE9D4] dark:border-slate-800 space-y-3">
              <div className="text-xs font-bold text-[#5C4E0E] dark:text-slate-100">
                3. Mode Hak Akses &amp; Izin Fitur
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                {(() => {
                  const activeMode = resolveUserAccessMode(formPermissions);
                  return (
                    <>
                      <button
                        type="button"
                        onClick={() =>
                          setFormPermissions((prev) =>
                            applyAccessModeToPermissions(prev, 'view_only')
                          )
                        }
                        className={`flex items-center gap-2.5 px-3.5 py-2.5 rounded-xl border text-left transition-colors cursor-pointer ${
                          activeMode === 'view_only'
                            ? 'border-amber-400 bg-amber-50/90 text-amber-900 dark:border-amber-500 dark:bg-amber-950/45 dark:text-amber-200 ring-1 ring-amber-400/50'
                            : 'border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800/50 text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FDF9EC] dark:hover:bg-slate-800'
                        }`}
                      >
                        <div className="w-8 h-8 rounded-lg bg-amber-100/90 dark:bg-amber-900/50 text-amber-700 dark:text-amber-300 flex items-center justify-center shrink-0">
                          <Eye className="w-4 h-4" />
                        </div>
                        <div className="min-w-0">
                          <div className="text-xs font-bold">Hanya Lihat (View Only)</div>
                          <div className="text-[11px] opacity-80 truncate">
                            Tidak bisa edit, simpan, atau import data
                          </div>
                        </div>
                      </button>

                      <button
                        type="button"
                        onClick={() =>
                          setFormPermissions((prev) => applyAccessModeToPermissions(prev, 'edit'))
                        }
                        className={`flex items-center gap-2.5 px-3.5 py-2.5 rounded-xl border text-left transition-colors cursor-pointer ${
                          activeMode === 'edit'
                            ? 'border-emerald-500 bg-emerald-50/90 text-emerald-900 dark:border-emerald-500 dark:bg-emerald-950/45 dark:text-emerald-200 ring-1 ring-emerald-500/40'
                            : 'border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800/50 text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FDF9EC] dark:hover:bg-slate-800'
                        }`}
                      >
                        <div className="w-8 h-8 rounded-lg bg-emerald-100/90 dark:bg-emerald-900/50 text-emerald-700 dark:text-emerald-300 flex items-center justify-center shrink-0">
                          <Pencil className="w-4 h-4" />
                        </div>
                        <div className="min-w-0">
                          <div className="text-xs font-bold">Edit &amp; Import</div>
                          <div className="text-[11px] opacity-80 truncate">
                            Bisa ubah data, simpan simulasi &amp; import Excel
                          </div>
                        </div>
                      </button>
                    </>
                  );
                })()}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 text-xs">
                {(
                  [
                    {
                      key: 'canExport' as const,
                      label: 'Ekspor Excel/CSV & Cetak Laporan PDF',
                      isWrite: false,
                    },
                    {
                      key: 'canImport' as const,
                      label: 'Import File Excel / CSV (Master & Simulasi)',
                      isWrite: true,
                    },
                    {
                      key: 'canEditMaster' as const,
                      label: 'Edit, Tambah, Simpan & Posting Data',
                      isWrite: true,
                    },
                    {
                      key: 'canClearData' as const,
                      label: 'Hapus Data Tabel / Reset Data',
                      isWrite: true,
                    },
                    {
                      key: 'canManageUsers' as const,
                      label: 'Kelola Akun User & Master Role',
                      isWrite: true,
                    },
                    {
                      key: 'canProductViewPriceSim' as const,
                      label: 'Tombol Simulasi Harga (Product View)',
                      isWrite: false,
                    },
                    {
                      key: 'canManageChatbotApi' as const,
                      label: 'Koneksi & API Chatbot CS (Webhook & Token)',
                      isWrite: false,
                    },
                    {
                      key: 'canUnlockKpiPeriod' as const,
                      label: 'Buka & Kunci Ulang Periode KPI',
                      isWrite: false,
                    },
                  ]
                ).map((perm) => {
                  const lockedByViewOnly =
                    perm.isWrite && resolveUserAccessMode(formPermissions) === 'view_only';
                  const isChecked =
                    perm.key === 'canProductViewPriceSim'
                      ? canUserProductViewPriceSim(formPermissions)
                      : perm.key === 'canManageChatbotApi'
                        ? canUserManageChatbotApi(formPermissions, formRole)
                        : perm.key === 'canUnlockKpiPeriod'
                          ? canUserUnlockKpiPeriod(formPermissions, formRole)
                          : Boolean(formPermissions[perm.key]);
                  return (
                    <label
                      key={perm.key}
                      className={`flex items-center gap-2.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 ${
                        lockedByViewOnly
                          ? 'opacity-50 cursor-not-allowed bg-slate-50 dark:bg-slate-900/40'
                          : 'cursor-pointer hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50'
                      }`}
                    >
                      <input
                        type="checkbox"
                        disabled={lockedByViewOnly}
                        checked={isChecked}
                        onChange={(e) =>
                          setFormPermissions((prev) =>
                            toggleFeaturePermission(prev, perm.key, e.target.checked)
                          )
                        }
                        className="w-4 h-4 rounded border-[#C9C09D] text-[#7A6A22] dark:text-[#F9A602] focus:ring-[#7A6A22]"
                      />
                      <span>{perm.label}</span>
                    </label>
                  );
                })}
              </div>
              <div className="mt-3 pt-3 border-t border-[#EFE9D4] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2">
                <span className="text-xs font-bold text-[#5C4E0E] dark:text-slate-200">
                  Versi Report Realisasi Budget:
                </span>
                <select
                  value={
                    formPermissions.budgetReportScope ??
                    (formRole.toLowerCase().includes('manager') ||
                    formRole.toLowerCase().includes('super')
                      ? 'full'
                      : 'weekly_only')
                  }
                  onChange={(e) =>
                    setFormPermissions((prev) => ({
                      ...prev,
                      budgetReportScope: e.target.value as 'full' | 'weekly_only',
                    }))
                  }
                  className="px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-white"
                >
                  <option value="full">Full (Tahunan, Mingguan &amp; Realisasi Semua Tim)</option>
                  <option value="weekly_only">Level SPV (List Detail per Tahun / Bulan / Week / Dokumen)</option>
                </select>
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-3 border-t border-[#EFE9D4] dark:border-slate-800">
              <button
                type="button"
                onClick={() => setUserModalOpen(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-sm font-medium text-[#7A6A22] dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="submit"
                disabled={isSavingUser}
                className="px-5 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 disabled:opacity-60 text-white text-sm font-semibold transition-colors"
              >
                {isSavingUser
                  ? 'Menyimpan...'
                  : editingUser
                    ? 'Simpan Perubahan'
                    : 'Buat Akun User'}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* ADD / EDIT MASTER ROLE TEMPLATE MODAL */}
      {roleModalOpen && (
        <div
          className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-[1px]"
          onClick={() => setRoleModalOpen(false)}
        >
          <form
            onSubmit={handleSaveRoleModal}
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-3xl rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 shadow-2xl p-6 space-y-5 max-h-[92vh] overflow-y-auto"
          >
            <div className="flex items-center justify-between pb-3 border-b border-[#EFE9D4] dark:border-slate-800">
              <h3 className="text-base font-bold text-[#5C4E0E] dark:text-white">
                {editingRole
                  ? `Edit Master Template Role (${editingRole.name})`
                  : 'Tambah Master Template Role (Manual)'}
              </h3>
              <button
                type="button"
                onClick={() => setRoleModalOpen(false)}
                className="p-1.5 rounded-lg text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {roleFormError && (
              <div className="flex items-start gap-2 p-3 rounded-xl bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-900 text-xs text-rose-700 dark:text-rose-300">
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                <span>{roleFormError}</span>
              </div>
            )}

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1">
                  Nama Template Role
                </label>
                <input
                  type="text"
                  required
                  value={roleNameInput}
                  onChange={(e) => setRoleNameInput(e.target.value)}
                  placeholder="Contoh: Staff Promo / Merchandiser"
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-[#7A6A22] dark:text-slate-300 mb-1">
                  Cakupan / Deskripsi Role (Opsional)
                </label>
                <input
                  type="text"
                  value={roleDescInput}
                  onChange={(e) => setRoleDescInput(e.target.value)}
                  placeholder="Contoh: Akses khusus modul Marketing & Promo"
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                />
              </div>
            </div>

            {editingRole && (
              <label className="inline-flex items-center gap-2.5 text-xs font-medium text-[#5C4E0E] dark:text-slate-200 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={syncRoleToUsers}
                  onChange={(e) => setSyncRoleToUsers(e.target.checked)}
                  className="w-4 h-4 rounded border-[#C9C09D] text-[#7A6A22] dark:text-[#F9A602] focus:ring-[#7A6A22]"
                />
                <span>
                  Terapkan perubahan hak akses ini ke seluruh user yang menggunakan role &ldquo;{editingRole.name}&rdquo;
                </span>
              </label>
            )}

            {/* 1. Granular Menu & Submenu Permissions */}
            <div className="pt-3 border-t border-[#EFE9D4] dark:border-slate-800">
              <MenuPermissionTree
                selectedNavIds={rolePermissionsInput.allowedNavIds ?? []}
                menuActions={rolePermissionsInput.menuActions}
                fallbackPermissions={rolePermissionsInput}
                onChange={handleRoleNavIdsChange}
                onChangeMenuActions={handleRoleMenuActionsChange}
              />
            </div>

            {/* 2. Branch Access Scope */}
            <div className="pt-3 border-t border-[#EFE9D4] dark:border-slate-800 space-y-2.5">
              <div className="flex items-center justify-between">
                <span className="text-xs font-bold text-[#5C4E0E] dark:text-slate-100">
                  2. Batasan Akses Toko Default
                </span>
                <label className="inline-flex items-center gap-2 text-xs font-medium text-[#7A6A22] dark:text-slate-300 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={rolePermissionsInput.allowedBranchIds.length === 0}
                    onChange={(e) =>
                      setRolePermissionsInput((prev) => ({
                        ...prev,
                        allowedBranchIds: e.target.checked
                          ? []
                          : branches[0]
                            ? [branches[0].id]
                            : [],
                      }))
                    }
                    className="w-4 h-4 rounded border-[#C9C09D] text-[#7A6A22] dark:text-[#F9A602] focus:ring-[#7A6A22]"
                  />
                  <span>Buka Semua Toko</span>
                </label>
              </div>

              {rolePermissionsInput.allowedBranchIds.length > 0 && (
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  {branches.map((b) => {
                    const checked = rolePermissionsInput.allowedBranchIds.includes(b.id);
                    return (
                      <label
                        key={b.id}
                        className={`flex items-center justify-between gap-2 px-3 py-2 rounded-xl border text-xs cursor-pointer ${
                          checked
                            ? 'border-[#7A6A22]/50 bg-[#FAF5E4] text-[#5C4E0E] font-semibold dark:border-[#F9A602]/60 dark:bg-indigo-950/30 dark:text-white'
                            : 'border-[#E8E2CC] dark:border-slate-700 text-slate-500 dark:text-slate-400'
                        }`}
                      >
                        <span className="flex items-center gap-2 truncate">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleRoleBranchPermission(b.id)}
                            className="w-4 h-4 rounded border-[#C9C09D] text-[#7A6A22] dark:text-[#F9A602] focus:ring-[#7A6A22]"
                          />
                          <span className="truncate">{b.name}</span>
                        </span>
                        <span className="font-mono-num text-[11px] text-[#7A6A22] dark:text-slate-400">
                          {b.code}
                        </span>
                      </label>
                    );
                  })}
                </div>
              )}
            </div>

            {/* 3. Mode Akses (Hanya Lihat vs Edit & Import) + Action / Feature Permissions */}
            <div className="pt-3 border-t border-[#EFE9D4] dark:border-slate-800 space-y-3">
              <div className="text-xs font-bold text-[#5C4E0E] dark:text-slate-100">
                3. Mode Hak Akses &amp; Izin Fitur Default
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                {(() => {
                  const activeMode = resolveUserAccessMode(rolePermissionsInput);
                  return (
                    <>
                      <button
                        type="button"
                        onClick={() =>
                          setRolePermissionsInput((prev) =>
                            applyAccessModeToPermissions(prev, 'view_only')
                          )
                        }
                        className={`flex items-center gap-2.5 px-3.5 py-2.5 rounded-xl border text-left transition-colors cursor-pointer ${
                          activeMode === 'view_only'
                            ? 'border-amber-400 bg-amber-50/90 text-amber-900 dark:border-amber-500 dark:bg-amber-950/45 dark:text-amber-200 ring-1 ring-amber-400/50'
                            : 'border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800/50 text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FDF9EC] dark:hover:bg-slate-800'
                        }`}
                      >
                        <div className="w-8 h-8 rounded-lg bg-amber-100/90 dark:bg-amber-900/50 text-amber-700 dark:text-amber-300 flex items-center justify-center shrink-0">
                          <Eye className="w-4 h-4" />
                        </div>
                        <div className="min-w-0">
                          <div className="text-xs font-bold">Hanya Lihat (View Only)</div>
                          <div className="text-[11px] opacity-80 truncate">
                            Tidak bisa edit, simpan, atau import data
                          </div>
                        </div>
                      </button>

                      <button
                        type="button"
                        onClick={() =>
                          setRolePermissionsInput((prev) =>
                            applyAccessModeToPermissions(prev, 'edit')
                          )
                        }
                        className={`flex items-center gap-2.5 px-3.5 py-2.5 rounded-xl border text-left transition-colors cursor-pointer ${
                          activeMode === 'edit'
                            ? 'border-emerald-500 bg-emerald-50/90 text-emerald-900 dark:border-emerald-500 dark:bg-emerald-950/45 dark:text-emerald-200 ring-1 ring-emerald-500/40'
                            : 'border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800/50 text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FDF9EC] dark:hover:bg-slate-800'
                        }`}
                      >
                        <div className="w-8 h-8 rounded-lg bg-emerald-100/90 dark:bg-emerald-900/50 text-emerald-700 dark:text-emerald-300 flex items-center justify-center shrink-0">
                          <Pencil className="w-4 h-4" />
                        </div>
                        <div className="min-w-0">
                          <div className="text-xs font-bold">Edit &amp; Import</div>
                          <div className="text-[11px] opacity-80 truncate">
                            Bisa ubah data, simpan simulasi &amp; import Excel
                          </div>
                        </div>
                      </button>
                    </>
                  );
                })()}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 text-xs">
                {(
                  [
                    {
                      key: 'canExport' as const,
                      label: 'Ekspor Excel/CSV & Cetak Laporan PDF',
                      isWrite: false,
                    },
                    {
                      key: 'canImport' as const,
                      label: 'Import File Excel / CSV (Master & Simulasi)',
                      isWrite: true,
                    },
                    {
                      key: 'canEditMaster' as const,
                      label: 'Edit, Tambah, Simpan & Posting Data',
                      isWrite: true,
                    },
                    {
                      key: 'canClearData' as const,
                      label: 'Hapus Data Tabel / Reset Data',
                      isWrite: true,
                    },
                    {
                      key: 'canManageUsers' as const,
                      label: 'Kelola Akun User & Master Role',
                      isWrite: true,
                    },
                    {
                      key: 'canProductViewPriceSim' as const,
                      label: 'Tombol Simulasi Harga (Product View)',
                      isWrite: false,
                    },
                    {
                      key: 'canManageChatbotApi' as const,
                      label: 'Koneksi & API Chatbot CS (Webhook & Token)',
                      isWrite: false,
                    },
                    {
                      key: 'canUnlockKpiPeriod' as const,
                      label: 'Buka & Kunci Ulang Periode KPI',
                      isWrite: false,
                    },
                  ]
                ).map((perm) => {
                  const lockedByViewOnly =
                    perm.isWrite && resolveUserAccessMode(rolePermissionsInput) === 'view_only';
                  const isChecked =
                    perm.key === 'canProductViewPriceSim'
                      ? canUserProductViewPriceSim(rolePermissionsInput)
                      : perm.key === 'canManageChatbotApi'
                        ? canUserManageChatbotApi(rolePermissionsInput, editingRole?.id)
                        : perm.key === 'canUnlockKpiPeriod'
                          ? canUserUnlockKpiPeriod(rolePermissionsInput, editingRole?.id)
                          : Boolean(rolePermissionsInput[perm.key]);
                  return (
                    <label
                      key={perm.key}
                      className={`flex items-center gap-2.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 ${
                        lockedByViewOnly
                          ? 'opacity-50 cursor-not-allowed bg-slate-50 dark:bg-slate-900/40'
                          : 'cursor-pointer hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50'
                      }`}
                    >
                      <input
                        type="checkbox"
                        disabled={lockedByViewOnly}
                        checked={isChecked}
                        onChange={(e) =>
                          setRolePermissionsInput((prev) =>
                            toggleFeaturePermission(prev, perm.key, e.target.checked)
                          )
                        }
                        className="w-4 h-4 rounded border-[#C9C09D] text-[#7A6A22] dark:text-[#F9A602] focus:ring-[#7A6A22]"
                      />
                      <span>{perm.label}</span>
                    </label>
                  );
                })}
              </div>
              <div className="mt-3 pt-3 border-t border-[#EFE9D4] dark:border-slate-800 flex flex-wrap items-center justify-between gap-2">
                <span className="text-xs font-bold text-[#5C4E0E] dark:text-slate-200">
                  Versi Report Realisasi Budget:
                </span>
                <select
                  value={
                    rolePermissionsInput.budgetReportScope ??
                    (editingRole?.id?.toLowerCase().includes('manager') ||
                    editingRole?.id?.toLowerCase().includes('super')
                      ? 'full'
                      : 'weekly_only')
                  }
                  onChange={(e) =>
                    setRolePermissionsInput((prev) => ({
                      ...prev,
                      budgetReportScope: e.target.value as 'full' | 'weekly_only',
                    }))
                  }
                  className="px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-white"
                >
                  <option value="full">Full (Tahunan, Mingguan &amp; Realisasi Semua Tim)</option>
                  <option value="weekly_only">Level SPV (List Detail per Tahun / Bulan / Week / Dokumen)</option>
                </select>
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-3 border-t border-[#EFE9D4] dark:border-slate-800">
              <button
                type="button"
                onClick={() => setRoleModalOpen(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-sm font-medium text-[#7A6A22] dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="submit"
                disabled={isSavingRole}
                className="px-5 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 disabled:opacity-60 text-white text-sm font-semibold transition-colors"
              >
                {isSavingRole
                  ? 'Menyimpan...'
                  : editingRole
                    ? 'Simpan Template Role'
                    : 'Simpan Template Baru'}
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
};
