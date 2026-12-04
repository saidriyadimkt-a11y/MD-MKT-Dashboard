import React, { useEffect, useMemo, useRef, useState } from 'react';
import { ChevronDown, ChevronRight, Settings } from 'lucide-react';
import {
  ERP_MODULES,
  ErpNavNode,
  getAllLeafNavNodes,
  getAllSelectableNavIds,
  getEffectiveAllowedNavSet,
} from '../../data/erpNavigation';
import { UserPermissions } from '../../types/retail';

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
  onChange: (nextNavIds: string[]) => void;
}

export const MenuPermissionTree: React.FC<MenuPermissionTreeProps> = ({
  selectedNavIds,
  onChange,
}) => {
  const allSelectableIds = useMemo(() => getAllSelectableNavIds(), []);
  const selectedSet = useMemo(() => new Set(selectedNavIds), [selectedNavIds]);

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

  const toggleIdsBatch = (ids: string[]) => {
    if (ids.length === 0) return;
    const allChecked = ids.every((id) => selectedSet.has(id));
    const next = new Set(selectedNavIds);
    if (allChecked) {
      ids.forEach((id) => next.delete(id));
    } else {
      ids.forEach((id) => next.add(id));
    }
    onChange(Array.from(next));
  };

  const toggleSingleId = (id: string) => {
    const next = new Set(selectedNavIds);
    if (next.has(id)) next.delete(id);
    else next.add(id);
    onChange(Array.from(next));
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
                  <label className="flex items-center gap-2 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 cursor-pointer select-none">
                    <TriCheckbox
                      checked={groupChecked}
                      indeterminate={groupIndeterminate}
                      onChange={() => toggleIdsBatch(leafIds)}
                      ariaLabel={`Pilih semua submenu ${node.label}`}
                    />
                    <Icon className="w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
                    <span>{node.label}</span>
                  </label>
                  <span className="font-mono-num text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
                    {selectedCount}/{leafIds.length}
                  </span>
                </div>
                {renderSubTree(node.children, depth + 1)}
              </div>
            );
          }

          const checked = selectedSet.has(node.id);
          return (
            <label
              key={node.id}
              className={`flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg border text-xs cursor-pointer transition-colors select-none ${
                checked
                  ? 'border-[#7A6A22]/45 bg-[#FAF5E4] text-[#5C4E0E] font-semibold dark:border-[#F9A602]/60 dark:bg-indigo-950/35 dark:text-white'
                  : 'border-[#E8E2CC]/75 bg-white text-slate-600 hover:bg-[#FDF9EC] dark:border-slate-800 dark:bg-slate-900/70 dark:text-slate-300 dark:hover:bg-slate-800/60'
              }`}
            >
              <span className="flex items-center gap-2 min-w-0">
                <input
                  type="checkbox"
                  checked={checked}
                  onChange={() => toggleSingleId(node.id)}
                  className="w-3.5 h-3.5 rounded border-[#C9C09D] dark:border-slate-600 text-[#7A6A22] dark:text-[#F9A602] focus:ring-[#7A6A22] dark:focus:ring-[#F9A602] shrink-0"
                />
                <Icon className="w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
                <span className="truncate">{node.label}</span>
              </span>
            </label>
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
            onClick={() =>
              onChange(allSelected ? [] : [...allSelectableIds])
            }
            className="px-2.5 py-1 rounded-lg bg-[#FAF5E4] dark:bg-indigo-950/50 border border-[#D4CCB0] dark:border-indigo-800/70 text-[#5C4E0E] dark:text-indigo-300 font-semibold hover:bg-[#DDD5B8] dark:hover:bg-indigo-950 transition-colors"
          >
            {allSelected ? 'Batal Pilih Semua' : 'Pilih Semua Menu'}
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
                <div className="flex items-center gap-2.5 min-w-0">
                  <TriCheckbox
                    checked={modChecked}
                    indeterminate={modIndeterminate}
                    onChange={() => toggleIdsBatch(modLeafIds)}
                    ariaLabel={`Pilih semua sub menu di ${mod.title}`}
                  />
                  <button
                    type="button"
                    onClick={() => toggleExpand(mod.id)}
                    className="flex items-center gap-2 min-w-0 text-left"
                  >
                    <ModIcon className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
                    <span className="text-xs sm:text-sm font-bold text-[#5C4E0E] dark:text-white truncate">
                      Menu {mod.title}
                    </span>
                  </button>
                </div>

                <div className="flex items-center gap-2 shrink-0">
                  <span className="font-mono-num text-[11px] font-semibold px-2 py-0.5 rounded-md bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200">
                    {selectedCount}/{modLeafIds.length} sub-menu
                  </span>
                  <button
                    type="button"
                    onClick={() => toggleExpand(mod.id)}
                    aria-label={isExpanded ? `Tutup detail ${mod.title}` : `Buka detail ${mod.title}`}
                    className="p-1 rounded-lg text-[#7A6A22] dark:text-slate-300 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 transition-colors"
                  >
                    {isExpanded ? (
                      <ChevronDown className="w-4 h-4" />
                    ) : (
                      <ChevronRight className="w-4 h-4" />
                    )}
                  </button>
                </div>
              </div>

              {isExpanded && (
                <div className="p-3 bg-white dark:bg-slate-900">
                  {renderSubTree(mod.nodes, 0)}
                </div>
              )}
            </div>
          );
        })}

        {/* Sistem & Pengaturan (Seting) */}
        <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-white dark:bg-slate-900 overflow-hidden">
          <div className="flex items-center justify-between gap-2 px-3.5 py-2.5 bg-[#FAF5E4]/85 dark:bg-slate-800/70">
            <label className="flex items-center gap-2.5 min-w-0 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={selectedSet.has('seting')}
                onChange={() => toggleSingleId('seting')}
                className="w-4 h-4 rounded border-[#C9C09D] dark:border-slate-600 text-[#7A6A22] dark:text-[#F9A602] focus:ring-[#7A6A22] dark:focus:ring-[#F9A602] shrink-0"
              />
              <Settings className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
              <span className="text-xs sm:text-sm font-bold text-[#5C4E0E] dark:text-white">
                Menu Sistem — Seting &amp; Hak Akses
              </span>
            </label>
            <span className="font-mono-num text-[11px] font-semibold px-2 py-0.5 rounded-md bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200">
              {selectedSet.has('seting') ? '1/1 aktif' : '0/1 aktif'}
            </span>
          </div>
        </div>
      </div>
    </div>
  );
};
