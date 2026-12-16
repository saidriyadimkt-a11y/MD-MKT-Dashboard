import React, { useEffect, useMemo, useRef, useState } from 'react';
import { ChevronDown, ChevronRight, Settings } from 'lucide-react';
import {
  ERP_MODULES,
  ErpNavNode,
  getAllLeafNavNodes,
  getAllSelectableNavIds,
  getEffectiveAllowedNavSet,
} from '../../data/erpNavigation';
import { MenuActionPermission, UserPermissions } from '../../types/retail';
import { buildInitialMenuActions } from '../../utils/permissionUtils';

interface TriCheckboxProps {
  checked: boolean;
  indeterminate?: boolean;
  onChange: () => void;
  ariaLabel?: string;
}

const TriCheckbox: React.FC<TriCheckboxProps> = ({
  checked,
  indeterminate = false,
  onChange,
  ariaLabel,
}) => {
  const ref = useRef<HTMLInputElement | null>(null);
  useEffect(() => {
    if (ref.current) {
      ref.current.indeterminate = indeterminate && !checked;
    }
  }, [indeterminate, checked]);

  return (
    <input
      ref={ref}
      type="checkbox"
      checked={checked}
      onChange={onChange}
      aria-label={ariaLabel}
      className="w-4 h-4 rounded border-[#C9C09D] dark:border-slate-600 text-[#7A6A22] dark:text-[#F9A602] focus:ring-[#7A6A22] dark:focus:ring-[#F9A602] cursor-pointer shrink-0"
    />
  );
};

function collectNodeLeafIds(node: ErpNavNode): string[] {
  if (!node.children || node.children.length === 0) {
    return [node.id];
  }
  return node.children.flatMap(collectNodeLeafIds);
}

export function summarizeNavPermissions(permissions: UserPermissions): {
  totalSelected: number;
  totalAvailable: number;
  byModule: Array<{ id: string; title: string; selected: number; total: number }>;
  selectedLabels: string[];
} {
  const navSet = getEffectiveAllowedNavSet(permissions);
  const allLeaves = getAllLeafNavNodes();
  const byModule: Array<{ id: string; title: string; selected: number; total: number }> =
    ERP_MODULES.map((mod) => {
      const modLeaves = allLeaves.filter((l) => l.moduleId === mod.id);
      const selected = modLeaves.filter((l) => navSet.has(l.id)).length;
      return {
        id: mod.id,
        title: mod.title,
        selected,
        total: modLeaves.length,
      };
    });

  const setingSelected = navSet.has('seting') ? 1 : 0;
  byModule.push({
    id: 'sistem',
    title: 'Seting',
    selected: setingSelected,
    total: 1,
  });

  const totalSelected = byModule.reduce((sum, m) => sum + m.selected, 0);
  const totalAvailable = byModule.reduce((sum, m) => sum + m.total, 0);

  const selectedLabels = allLeaves
    .filter((l) => navSet.has(l.id))
    .map((l) => `${l.moduleTitle}: ${l.pathText}`);
  if (setingSelected) {
    selectedLabels.push('Seting & Hak Akses');
  }

  return {
    totalSelected,
    totalAvailable,
    byModule,
    selectedLabels,
  };
}

interface MenuPermissionTreeProps {
  selectedNavIds: string[];
  menuActions?: Record<string, MenuActionPermission>;
  fallbackPermissions?: Partial<UserPermissions>;
  onChange: (nextNavIds: string[]) => void;
  onChangeMenuActions?: (
    nextMenuActions: Record<string, MenuActionPermission>,
    nextNavIds: string[]
  ) => void;
}

type ActionField = 'view' | 'edit' | 'delete' | 'all';

export const MenuPermissionTree: React.FC<MenuPermissionTreeProps> = ({
  selectedNavIds,
  menuActions,
  fallbackPermissions,
  onChange,
  onChangeMenuActions,
}) => {
  const allSelectableIds = useMemo(() => getAllSelectableNavIds(), []);
  const selectedSet = useMemo(() => new Set(selectedNavIds), [selectedNavIds]);

  const effectiveActions = useMemo<Record<string, MenuActionPermission>>(() => {
    const base = buildInitialMenuActions(selectedNavIds, fallbackPermissions);
    const merged: Record<string, MenuActionPermission> = {};
    for (const id of allSelectableIds) {
      if (menuActions && menuActions[id]) {
        const a = menuActions[id];
        const view = Boolean(a.view || a.edit || a.delete);
        merged[id] = { view, edit: view && Boolean(a.edit), delete: view && Boolean(a.delete) };
      } else if (selectedSet.has(id) && base[id]) {
        merged[id] = base[id];
      } else {
        merged[id] = { view: false, edit: false, delete: false };
      }
    }
    return merged;
  }, [allSelectableIds, selectedNavIds, selectedSet, menuActions, fallbackPermissions]);

  const commitActions = (nextMap: Record<string, MenuActionPermission>) => {
    const nextNavIds = allSelectableIds.filter((id) => Boolean(nextMap[id]?.view));
    if (onChangeMenuActions) {
      onChangeMenuActions(nextMap, nextNavIds);
    } else {
      onChange(nextNavIds);
    }
  };

  const toggleActionForIds = (ids: string[], field: ActionField) => {
    if (ids.length === 0) return;
    const nextMap: Record<string, MenuActionPermission> = { ...effectiveActions };
    if (field === 'all') {
      const allFull = ids.every((id) => {
        const a = nextMap[id];
        return Boolean(a?.view && a?.edit && a?.delete);
      });
      for (const id of ids) {
        nextMap[id] = allFull
          ? { view: false, edit: false, delete: false }
          : { view: true, edit: true, delete: true };
      }
    } else if (field === 'view') {
      const allView = ids.every((id) => Boolean(nextMap[id]?.view));
      for (const id of ids) {
        const cur = nextMap[id] ?? { view: false, edit: false, delete: false };
        nextMap[id] = allView
          ? { view: false, edit: false, delete: false }
          : { ...cur, view: true };
      }
    } else if (field === 'edit') {
      const allEdit = ids.every((id) => Boolean(nextMap[id]?.edit));
      for (const id of ids) {
        const cur = nextMap[id] ?? { view: false, edit: false, delete: false };
        nextMap[id] = allEdit
          ? { ...cur, edit: false }
          : { ...cur, view: true, edit: true };
      }
    } else {
      const allDel = ids.every((id) => Boolean(nextMap[id]?.delete));
      for (const id of ids) {
        const cur = nextMap[id] ?? { view: false, edit: false, delete: false };
        nextMap[id] = allDel
          ? { ...cur, delete: false }
          : { ...cur, view: true, delete: true };
      }
    }
    commitActions(nextMap);
  };

  const [expandedKeys, setExpandedKeys] = useState<Set<string>>(
    () => new Set([...ERP_MODULES.map((m) => m.id), 'sistem'])
  );

  const toggleExpand = (key: string) => {
    setExpandedKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const getBatchStatus = (ids: string[], field: ActionField) => {
    if (ids.length === 0) return { checked: false, indeterminate: false };
    let count = 0;
    for (const id of ids) {
      const a = effectiveActions[id];
      const ok =
        field === 'all'
          ? Boolean(a?.view && a?.edit && a?.delete)
          : Boolean(a?.[field]);
      if (ok) count++;
    }
    return {
      checked: count === ids.length,
      indeterminate: count > 0 && count < ids.length,
    };
  };

  const renderActionColumns = (ids: string[], labelPrefix: string, isLeaf = false) => {
    const viewSt = getBatchStatus(ids, 'view');
    const editSt = getBatchStatus(ids, 'edit');
    const delSt = getBatchStatus(ids, 'delete');
    const allSt = getBatchStatus(ids, 'all');

    const cols: Array<{ field: ActionField; label: string; st: { checked: boolean; indeterminate: boolean } }> = [
      { field: 'view', label: 'View', st: viewSt },
      { field: 'edit', label: 'Edit', st: editSt },
      { field: 'delete', label: 'Delete', st: delSt },
      { field: 'all', label: 'All', st: allSt },
    ];

    return (
      <div
        className="grid grid-cols-4 items-center w-[216px] sm:w-[232px] shrink-0 text-center"
        onClick={(e) => e.stopPropagation()}
      >
        {cols.map((col) => (
          <label
            key={col.field}
            title={`${col.label} — ${labelPrefix}`}
            className="inline-flex items-center justify-center py-0.5 cursor-pointer select-none"
          >
            {isLeaf ? (
              <input
                type="checkbox"
                checked={col.st.checked}
                onChange={() => toggleActionForIds(ids, col.field)}
                aria-label={`${col.label} ${labelPrefix}`}
                className={`w-3.5 h-3.5 rounded border-[#C9C09D] dark:border-slate-600 focus:ring-[#7A6A22] dark:focus:ring-[#F9A602] cursor-pointer ${
                  col.field === 'delete'
                    ? 'text-rose-600 dark:text-rose-500'
                    : col.field === 'all'
                      ? 'text-emerald-600 dark:text-emerald-500'
                      : 'text-[#7A6A22] dark:text-[#F9A602]'
                }`}
              />
            ) : (
              <TriCheckbox
                checked={col.st.checked}
                indeterminate={col.st.indeterminate}
                onChange={() => toggleActionForIds(ids, col.field)}
                ariaLabel={`${col.label} semua ${labelPrefix}`}
              />
            )}
          </label>
        ))}
      </div>
    );
  };

  const allExpanded = ERP_MODULES.every((m) => expandedKeys.has(m.id)) && expandedKeys.has('sistem');
  const allSelected =
    allSelectableIds.length > 0 && allSelectableIds.every((id) => selectedSet.has(id));

  const handleToggleAllExpand = () => {
    if (allExpanded) {
      setExpandedKeys(new Set());
    } else {
      setExpandedKeys(new Set([...ERP_MODULES.map((m) => m.id), 'sistem']));
    }
  };

  const renderSubTree = (nodes: ErpNavNode[], depth: number): React.ReactNode => {
    return (
      <div className={depth === 0 ? 'space-y-2' : 'space-y-1.5 mt-1.5 pl-4 border-l border-[#E8E2CC] dark:border-slate-700/80'}>
        {nodes.map((node) => {
          const Icon = node.icon;
          const hasChildren = Boolean(node.children && node.children.length > 0);
          if (hasChildren && node.children) {
            const leafIds = collectNodeLeafIds(node);
            const selectedCount = leafIds.filter((id) => selectedSet.has(id)).length;
            const groupChecked = leafIds.length > 0 && selectedCount === leafIds.length;
            const groupIndeterminate = selectedCount > 0 && selectedCount < leafIds.length;

            return (
              <div
                key={node.id}
                className="rounded-xl border border-[#E8E2CC]/80 dark:border-slate-800 bg-[#FDF9EC]/45 dark:bg-slate-900/40 p-2.5"
              >
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-2 min-w-0 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100">
                    <Icon className="w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
                    <span className="truncate">{node.label}</span>
                    <span className="font-mono-num text-[10px] font-semibold text-[#7A6A22] dark:text-slate-400">
                      ({selectedCount}/{leafIds.length})
                    </span>
                  </div>
                  {renderActionColumns(leafIds, node.label, false)}
                </div>
                {renderSubTree(node.children, depth + 1)}
              </div>
            );
          }

          const act = effectiveActions[node.id] ?? { view: false, edit: false, delete: false };
          const checked = act.view;
          return (
            <div
              key={node.id}
              className={`flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg border text-xs transition-colors select-none ${
                checked
                  ? 'border-[#7A6A22]/45 bg-[#FAF5E4] text-[#5C4E0E] font-semibold dark:border-[#F9A602]/60 dark:bg-indigo-950/35 dark:text-white'
                  : 'border-[#E8E2CC]/75 bg-white text-slate-600 hover:bg-[#FDF9EC] dark:border-slate-800 dark:bg-slate-900/70 dark:text-slate-300 dark:hover:bg-slate-800/60'
              }`}
            >
              <span
                onClick={() => toggleActionForIds([node.id], 'view')}
                className="flex items-center gap-2 min-w-0 flex-1 cursor-pointer"
              >
                <Icon className="w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
                <span className="truncate">{node.label}</span>
              </span>
              {renderActionColumns([node.id], node.label, true)}
            </div>
          );
        })}
      </div>
    );
  };

  return (
    <div className="space-y-3">
      {/* Header Controls */}
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="text-xs font-bold text-[#5C4E0E] dark:text-slate-100">
          1. Detail Hak Akses Menu Navigasi &amp; Sub Menu{' '}
          <span className="font-mono-num font-semibold text-[#7A6A22] dark:text-indigo-400 ml-1">
            ({selectedNavIds.length}/{allSelectableIds.length} aktif)
          </span>
        </div>

        <div className="flex items-center gap-2 text-xs">
          <button
            type="button"
            onClick={handleToggleAllExpand}
            className="px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-[#7A6A22] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-700 font-medium transition-colors"
          >
            {allExpanded ? 'Tutup Semua' : 'Buka Semua'}
          </button>
          <button
            type="button"
            onClick={() => toggleActionForIds(allSelectableIds, 'all')}
            className="px-2.5 py-1 rounded-lg bg-[#FAF5E4] dark:bg-indigo-950/50 border border-[#D4CCB0] dark:border-indigo-800/70 text-[#5C4E0E] dark:text-indigo-300 font-semibold hover:bg-[#DDD5B8] dark:hover:bg-indigo-950 transition-colors"
          >
            {allSelected ? 'Batal Pilih Semua' : 'Pilih Semua (View/Edit/Delete)'}
          </button>
        </div>
      </div>

      {/* Main Modules Accordion Cards */}
      <div className="space-y-2.5">
        {ERP_MODULES.map((mod) => {
          const ModIcon = mod.icon;
          const modLeafIds = mod.nodes.flatMap(collectNodeLeafIds);
          const selectedCount = modLeafIds.filter((id) => selectedSet.has(id)).length;
          const modChecked = modLeafIds.length > 0 && selectedCount === modLeafIds.length;
          const modIndeterminate = selectedCount > 0 && selectedCount < modLeafIds.length;
          const isExpanded = expandedKeys.has(mod.id);

          return (
            <div
              key={mod.id}
              className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden"
            >
              <div className="flex items-center justify-between gap-2 px-3.5 py-2.5 bg-[#FAF5E4]/85 dark:bg-slate-800/70 border-b border-[#E8E2CC]/70 dark:border-slate-800">
                <div className="flex items-center gap-2 min-w-0">
                  <button
                    type="button"
                    onClick={() => toggleExpand(mod.id)}
                    aria-label={isExpanded ? `Tutup detail ${mod.title}` : `Buka detail ${mod.title}`}
                    className="p-0.5 rounded-md text-[#7A6A22] dark:text-slate-300 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 transition-colors"
                  >
                    {isExpanded ? (
                      <ChevronDown className="w-4 h-4" />
                    ) : (
                      <ChevronRight className="w-4 h-4" />
                    )}
                  </button>
                  <button
                    type="button"
                    onClick={() => toggleExpand(mod.id)}
                    className="flex items-center gap-2 min-w-0 text-left"
                  >
                    <ModIcon className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
                    <span className="text-xs sm:text-sm font-bold text-[#5C4E0E] dark:text-white truncate">
                      Menu {mod.title}
                    </span>
                    <span className="font-mono-num text-[11px] font-semibold px-1.5 py-0.5 rounded-md bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200">
                      {selectedCount}/{modLeafIds.length}
                    </span>
                  </button>
                </div>

                <div className="flex items-center gap-2 shrink-0">
                  {renderActionColumns(modLeafIds, `Menu ${mod.title}`, false)}
                </div>
              </div>

              {isExpanded && (
                <div className="p-3 bg-white dark:bg-slate-900 space-y-2">
                  <div className="flex items-center justify-between px-2.5 py-1 rounded-lg bg-[#FDF9EC] dark:bg-slate-800/60 border border-[#E8E2CC]/80 dark:border-slate-800 text-[10px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
                    <span>Detail Menu</span>
                    <div className="grid grid-cols-4 w-[216px] sm:w-[232px] shrink-0 text-center">
                      <span>View</span>
                      <span>Edit</span>
                      <span>Delete</span>
                      <span>All</span>
                    </div>
                  </div>
                  {renderSubTree(mod.nodes, 0)}
                </div>
              )}
            </div>
          );
        })}

        {/* Sistem & Pengaturan (Seting) */}
        <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden">
          <div className="flex items-center justify-between gap-2 px-3.5 py-2.5 bg-[#FAF5E4]/85 dark:bg-slate-800/70">
            <div
              onClick={() => toggleActionForIds(['seting'], 'view')}
              className="flex items-center gap-2.5 min-w-0 cursor-pointer select-none"
            >
              <Settings className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
              <span className="text-xs sm:text-sm font-bold text-[#5C4E0E] dark:text-white">
                Menu Sistem — Seting &amp; Hak Akses
              </span>
              <span className="font-mono-num text-[11px] font-semibold px-1.5 py-0.5 rounded-md bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200">
                {selectedSet.has('seting') ? '1/1' : '0/1'}
              </span>
            </div>
            {renderActionColumns(['seting'], 'Seting & Hak Akses', true)}
          </div>
        </div>
      </div>
    </div>
  );
};
