import React, { useEffect, useMemo, useState } from 'react';
import {
  Check,
  Pencil,
  Plus,
  Save,
  Search,
  Tags,
  Trash2,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import {
  DC_FLAG_LEGEND,
  GroupGmBudgetMap,
  ROLE_CATEGORY_GROUPS,
  RoleCategoryGroup,
  TOKO_FLAG_LEGEND,
  TagProductRule,
  readGroupGmBudgets,
  readTagProductRules,
  resolveDefaultRoleGroupByTag,
  resolveRoleCategoryGroup,
  writeGroupGmBudgets,
  writeTagProductRules,
} from '../../utils/tagProductRules';

interface TagFormState {
  tag: string;
  description: string;
  keterangan: string;
  toko: { o: boolean; p: boolean; j: boolean; r: boolean };
  dc: { o: boolean; p: boolean; t: boolean; r: boolean };
  highlightType: 'none' | 'primary' | 'grosir';
  roleGroupMode: 'auto' | RoleCategoryGroup;
}

const EMPTY_FORM: TagFormState = {
  tag: '',
  description: '',
  keterangan: '',
  toko: { o: false, p: false, j: true, r: true },
  dc: { o: false, p: false, t: true, r: true },
  highlightType: 'none',
  roleGroupMode: 'auto',
};

function cloneRules(list: TagProductRule[]): TagProductRule[] {
  return list.map((r) => ({
    ...r,
    toko: { ...r.toko },
    dc: { ...r.dc },
  }));
}

export const MasterTagProductView: React.FC = () => {
  const { currentUser, products, pushToast } = useRetailStore();
  const canEditMaster = currentUser?.permissions.canEditMaster ?? false;

  const [rules, setRules] = useState<TagProductRule[]>(() => readTagProductRules());
  const [isEditingMatrix, setIsEditingMatrix] = useState(false);
  const [matrixDraft, setMatrixDraft] = useState<TagProductRule[]>(() =>
    cloneRules(readTagProductRules())
  );

  const [groupBudgets, setGroupBudgets] = useState<GroupGmBudgetMap>(() => readGroupGmBudgets());
  const [budgetDraft, setBudgetDraft] = useState<GroupGmBudgetMap>(() => readGroupGmBudgets());
  const [editingBudgets, setEditingBudgets] = useState(false);

  const [searchQuery, setSearchQuery] = useState('');

  const [modalOpen, setModalOpen] = useState(false);
  const [editingRule, setEditingRule] = useState<TagProductRule | null>(null);
  const [form, setForm] = useState<TagFormState>(EMPTY_FORM);

  useEffect(() => {
    const sync = () => {
      const latest = readTagProductRules();
      setRules(latest);
      setMatrixDraft(cloneRules(latest));
      const b = readGroupGmBudgets();
      setGroupBudgets(b);
      setBudgetDraft(b);
    };
    window.addEventListener('mdmkt:tag-rules-updated', sync);
    window.addEventListener('mdmkt:data-hydrated', sync);
    return () => {
      window.removeEventListener('mdmkt:tag-rules-updated', sync);
      window.removeEventListener('mdmkt:data-hydrated', sync);
    };
  }, []);

  // Active rules source: live draft while editing so Role of Category Group table updates in real-time
  const activeRules = isEditingMatrix ? matrixDraft : rules;

  // Count how many Master Products use each tag
  const productCountByTag = useMemo(() => {
    const map = new Map<string, number>();
    products.forEach((p) => {
      const t = (p.tag ?? '').trim().toUpperCase();
      if (!t) return;
      map.set(t, (map.get(t) ?? 0) + 1);
    });
    return map;
  }, [products]);

  const roleGroupSummary = useMemo(() => {
    return ROLE_CATEGORY_GROUPS.map((grp) => {
      const matchingTags = activeRules
        .filter((r) => resolveRoleCategoryGroup(r.tag, activeRules) === grp)
        .map((r) => r.tag);
      const skuCount = matchingTags.reduce((sum, t) => sum + (productCountByTag.get(t) ?? 0), 0);
      return {
        group: grp,
        tags: matchingTags,
        skuCount,
        budgetPct: groupBudgets[grp],
      };
    });
  }, [activeRules, productCountByTag, groupBudgets]);

  const filteredRules = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return activeRules;
    return activeRules.filter((r) => {
      const effRole = resolveRoleCategoryGroup(r.tag, activeRules) || '';
      return (
        r.tag.toLowerCase().includes(q) ||
        r.description.toLowerCase().includes(q) ||
        r.keterangan.toLowerCase().includes(q) ||
        effRole.toLowerCase().includes(q)
      );
    });
  }, [activeRules, searchQuery]);

  const handleStartEditMatrix = () => {
    if (!canEditMaster) return;
    setMatrixDraft(cloneRules(rules));
    setIsEditingMatrix(true);
  };

  const handleCancelEditMatrix = () => {
    setMatrixDraft(cloneRules(rules));
    setIsEditingMatrix(false);
  };

  const handleSaveMatrix = () => {
    if (!canEditMaster) return;
    const committed = cloneRules(matrixDraft);
    setRules(committed);
    writeTagProductRules(committed);
    setIsEditingMatrix(false);
    pushToast('Perubahan matriks Master Tag Product & Role Group berhasil disimpan.');
  };

  const handleToggleFlag = (
    ruleId: string,
    section: 'toko' | 'dc',
    flagKey: string
  ) => {
    if (!canEditMaster || !isEditingMatrix) return;
    setMatrixDraft((prev) =>
      prev.map((r) => {
        if (r.id !== ruleId) return r;
        if (section === 'toko') {
          const k = flagKey as keyof TagProductRule['toko'];
          return { ...r, toko: { ...r.toko, [k]: !r.toko[k] } };
        }
        const k = flagKey as keyof TagProductRule['dc'];
        return { ...r, dc: { ...r.dc, [k]: !r.dc[k] } };
      })
    );
  };

  const handleChangeInlineRoleGroup = (ruleId: string, nextRole: RoleCategoryGroup) => {
    if (!canEditMaster || !isEditingMatrix) return;
    setMatrixDraft((prev) =>
      prev.map((r) => {
        if (r.id !== ruleId) return r;
        return {
          ...r,
          roleGroupOverride: nextRole,
        };
      })
    );
  };

  const openAddModal = () => {
    setEditingRule(null);
    setForm({
      ...EMPTY_FORM,
      toko: { ...EMPTY_FORM.toko },
      dc: { ...EMPTY_FORM.dc },
    });
    setModalOpen(true);
  };

  const openEditModal = (rule: TagProductRule) => {
    setEditingRule(rule);
    setForm({
      tag: rule.tag,
      description: rule.description,
      keterangan: rule.keterangan,
      toko: { ...rule.toko },
      dc: { ...rule.dc },
      highlightType: rule.highlightType ?? 'none',
      roleGroupMode: rule.roleGroupOverride !== undefined ? rule.roleGroupOverride : 'auto',
    });
    setModalOpen(true);
  };

  const handleSaveRule = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanTag = form.tag.trim().toUpperCase();
    if (!cleanTag || !form.description.trim()) {
      pushToast('Kode Tag dan Description wajib diisi.', 'warning');
      return;
    }

    const sourceList = isEditingMatrix ? matrixDraft : rules;
    const dup = sourceList.find(
      (r) => r.tag.trim().toUpperCase() === cleanTag && r.id !== editingRule?.id
    );
    if (dup) {
      pushToast(`Kode Tag "${cleanTag}" sudah terdaftar.`, 'warning');
      return;
    }

    const overrideVal = form.roleGroupMode === 'auto' ? undefined : form.roleGroupMode;

    if (editingRule) {
      const updatedList = sourceList.map((r) =>
        r.id === editingRule.id
          ? {
              ...r,
              tag: cleanTag,
              description: form.description.trim().toUpperCase(),
              keterangan: form.keterangan.trim(),
              toko: { ...form.toko },
              dc: { ...form.dc },
              highlightType: form.highlightType,
              roleGroupOverride: overrideVal,
            }
          : r
      );
      if (isEditingMatrix) {
        setMatrixDraft(updatedList);
      } else {
        setRules(updatedList);
        setMatrixDraft(cloneRules(updatedList));
        writeTagProductRules(updatedList);
      }
      pushToast(`Tag Produk "${cleanTag}" berhasil diperbarui.`);
    } else {
      const created: TagProductRule = {
        id: `tag-${cleanTag}-${Date.now()}`,
        no: sourceList.length + 1,
        tag: cleanTag,
        description: form.description.trim().toUpperCase(),
        keterangan: form.keterangan.trim(),
        toko: { ...form.toko },
        dc: { ...form.dc },
        highlightType: form.highlightType,
        roleGroupOverride: overrideVal,
      };
      const updatedList = [...sourceList, created];
      if (isEditingMatrix) {
        setMatrixDraft(updatedList);
      } else {
        setRules(updatedList);
        setMatrixDraft(cloneRules(updatedList));
        writeTagProductRules(updatedList);
      }
      pushToast(`Tag Produk "${cleanTag}" berhasil ditambahkan.`);
    }

    setModalOpen(false);
  };

  const handleDeleteRule = (rule: TagProductRule) => {
    if (!canEditMaster || !isEditingMatrix) return;
    setMatrixDraft((prev) => prev.filter((r) => r.id !== rule.id));
    pushToast(`Tag "${rule.tag}" dihapus dari draft. Klik Simpan untuk menerapkan.`, 'info');
  };

  const handleSaveBudgets = () => {
    writeGroupGmBudgets(budgetDraft);
    setGroupBudgets(budgetDraft);
    setEditingBudgets(false);
    pushToast('Target GM% per Role of Category Group berhasil disimpan.');
  };

  const previewAutoRole = resolveDefaultRoleGroupByTag(form.tag);

  return (
    <div className="space-y-5">
      {/* Clean Page Header */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-5 py-4 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3">
          <div className="w-9 h-9 rounded-xl bg-[#DDD5B8]/60 dark:bg-indigo-950/60 text-[#5C4E0E] dark:text-indigo-300 flex items-center justify-center shrink-0">
            <Tags className="w-5 h-5" />
          </div>
          <h1 className="font-display text-lg sm:text-xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
            Master Tag Produk &amp; Role of Category Group
          </h1>
        </div>
        <TableRefreshButton />
      </div>

      {/* Role of Category Group & Target GM% Configuration */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 pb-3 mb-4 border-b border-[#E8E2CC] dark:border-slate-800">
          <div>
            <h2 className="text-sm font-bold text-[#5C4E0E] dark:text-white">
              Role of Category Group &amp; Target GM% (Budget)
            </h2>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400">
              Terhubung otomatis dengan kolom Role Group pada tabel Master Tag Product dan Report GM%.
            </p>
          </div>
          {canEditMaster && (
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              {editingBudgets ? (
                <>
                  <button
                    type="button"
                    onClick={handleSaveBudgets}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold"
                  >
                    <Save className="w-3.5 h-3.5" />
                    <span>Simpan Budget</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setBudgetDraft(groupBudgets);
                      setEditingBudgets(false);
                    }}
                    className="px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-medium text-[#5C4E0E] dark:text-slate-300"
                  >
                    Batal
                  </button>
                </>
              ) : (
                <button
                  type="button"
                  onClick={() => {
                    setBudgetDraft(groupBudgets);
                    setEditingBudgets(true);
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors whitespace-nowrap"
                >
                  <Pencil className="w-3.5 h-3.5" />
                  <span>Ubah Target GM%</span>
                </button>
              )}
            </div>
          )}
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
          {roleGroupSummary.map((item) => (
            <div
              key={item.group}
              className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-800/40 p-3.5 flex flex-col justify-between gap-2"
            >
              <div className="flex items-start justify-between gap-2">
                <div className="text-xs font-bold text-[#5C4E0E] dark:text-white tracking-tight">
                  {item.group}
                </div>
                {editingBudgets ? (
                  <div className="flex items-center gap-1">
                    <input
                      type="number"
                      step="0.1"
                      min={0}
                      max={100}
                      value={budgetDraft[item.group]}
                      onChange={(e) =>
                        setBudgetDraft((prev) => ({
                          ...prev,
                          [item.group]: Number(e.target.value),
                        }))
                      }
                      className="w-16 px-2 py-0.5 text-right font-mono-num text-xs rounded-lg border border-[#D4CAA8] dark:border-slate-600 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white"
                    />
                    <span className="text-xs font-mono-num text-[#7A6A22] dark:text-slate-400">%</span>
                  </div>
                ) : (
                  <span className="font-mono-num text-sm font-bold text-[#5C4E0E] dark:text-indigo-300">
                    {item.budgetPct.toFixed(2).replace('.', ',')}%
                  </span>
                )}
              </div>
              <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 leading-relaxed">
                <span>Tag: </span>
                <span className="font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-200">
                  {item.tags.length > 0 ? item.tags.join(', ') : '-'}
                </span>
              </div>
              <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 font-mono-num">
                {item.skuCount} SKU di Master Produk
              </div>
            </div>
          ))}
        </div>
      </div>

      {/* Main Master Tag Product Matrix Table (Full Width) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
        {/* Table Title & Toolbar */}
        <div className="p-4 border-b border-[#E8E2CC] dark:border-slate-800 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          {/* Top-left clean title without detail subtitle */}
          <h2 className="text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white tracking-tight shrink-0">
            Master Tag Product
          </h2>

          {/* Right Toolbar: Search, Semua, Edit / Simpan, + Tambah Tag Manual */}
          <div className="flex flex-wrap items-center gap-2">
            <TableRefreshButton size="xs" />
            <div className="relative w-full sm:w-64">
              <Search className="w-4 h-4 text-[#7A6A22] dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Cari kode tag, deskripsi, atau keterangan..."
                className="w-full pl-9 pr-3 py-1.5 text-xs sm:text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-800 text-[#5C4E0E] dark:text-white placeholder:text-[#9A8B4A] dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/40"
              />
            </div>

            <button
              type="button"
              onClick={() => setSearchQuery('')}
              className="px-3 py-1.5 rounded-xl text-xs font-semibold bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white transition-colors whitespace-nowrap"
            >
              Semua ({activeRules.length})
            </button>

            {canEditMaster &&
              (isEditingMatrix ? (
                <>
                  <button
                    type="button"
                    onClick={handleSaveMatrix}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold transition-colors whitespace-nowrap"
                  >
                    <Save className="w-3.5 h-3.5" />
                    <span>Simpan</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleCancelEditMatrix}
                    className="px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FDF9EC] dark:hover:bg-slate-800 transition-colors whitespace-nowrap"
                  >
                    Batal
                  </button>
                </>
              ) : (
                <button
                  type="button"
                  onClick={handleStartEditMatrix}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#CFC49E] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors whitespace-nowrap"
                >
                  <Pencil className="w-3.5 h-3.5" />
                  <span>Edit</span>
                </button>
              ))}

            {canEditMaster && (
              <button
                type="button"
                onClick={openAddModal}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors whitespace-nowrap"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Tambah Tag Manual</span>
              </button>
            )}
          </div>
        </div>

        {/* Checklist Matrix Table (Frozen Header & First Column) */}
        <div className="overflow-auto max-h-[68vh] relative">
          <table className="w-full text-left border-separate border-spacing-0 text-xs">
            <thead className="sticky top-0 z-20">
              <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100">
                <th
                  rowSpan={2}
                  className="sticky left-0 z-30 py-2.5 px-2.5 text-center font-bold bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#CFC49E] dark:border-slate-700 w-10 min-w-[42px]"
                >
                  NO
                </th>
                <th
                  rowSpan={2}
                  className="py-2.5 px-2.5 text-center font-bold bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#CFC49E]/70 dark:border-slate-700 w-12"
                >
                  TAG
                </th>
                <th
                  rowSpan={2}
                  className="py-2.5 px-3 font-bold bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#CFC49E]/70 dark:border-slate-700 min-w-[165px]"
                >
                  DESCRIPTION
                </th>
                <th
                  rowSpan={2}
                  className="py-2.5 px-3 font-bold bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#CFC49E]/70 dark:border-slate-700 min-w-[240px]"
                >
                  KETERANGAN
                </th>
                <th
                  rowSpan={2}
                  className="py-2.5 px-2.5 font-bold bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#CFC49E]/70 dark:border-slate-700 min-w-[155px]"
                >
                  ROLE GROUP
                </th>
                <th
                  colSpan={4}
                  className="py-1.5 px-2 text-center font-bold bg-[#DDD5B8] dark:bg-slate-800 border-r border-b border-[#CFC49E]/70 dark:border-slate-700"
                >
                  TOKO / GROSIR
                </th>
                <th
                  colSpan={4}
                  className="py-1.5 px-2 text-center font-bold bg-[#DDD5B8] dark:bg-slate-800 border-r border-b border-[#CFC49E]/70 dark:border-slate-700"
                >
                  DC
                </th>
                {canEditMaster && isEditingMatrix && (
                  <th
                    rowSpan={2}
                    className="py-2.5 px-2.5 text-center font-bold bg-[#DDD5B8] dark:bg-slate-800 border-b border-[#CFC49E] dark:border-slate-700 w-20"
                  >
                    AKSI
                  </th>
                )}
              </tr>
              <tr className="bg-[#E6DFC7] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200">
                {TOKO_FLAG_LEGEND.map((f) => (
                  <th
                    key={`th-toko-${f.key}`}
                    title={`Toko: ${f.label}`}
                    className="py-1.5 px-2 text-center font-mono-num font-bold bg-[#E6DFC7] dark:bg-slate-800 border-b border-r border-[#CFC49E]/70 dark:border-slate-700 w-9"
                  >
                    {f.code}
                  </th>
                ))}
                {DC_FLAG_LEGEND.map((f) => (
                  <th
                    key={`th-dc-${f.key}`}
                    title={`DC: ${f.label}`}
                    className="py-1.5 px-2 text-center font-mono-num font-bold bg-[#E6DFC7] dark:bg-slate-800 border-b border-r border-[#CFC49E]/70 dark:border-slate-700 w-9"
                  >
                    {f.code}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {filteredRules.map((rule, idx) => {
                const roleGrp = resolveRoleCategoryGroup(rule.tag, activeRules);
                const rowBg =
                  rule.highlightType === 'primary'
                    ? 'bg-[#FDF6D3]/70 dark:bg-amber-950/20'
                    : rule.highlightType === 'grosir'
                      ? 'bg-[#F8ECD0]/70 dark:bg-orange-950/15'
                      : 'bg-white dark:bg-slate-900';
                const stickyFirstColBg =
                  rule.highlightType === 'primary'
                    ? 'bg-[#FDF7DC] dark:bg-[#1f1912] group-hover:bg-[#F3EBC8] dark:group-hover:bg-slate-800'
                    : rule.highlightType === 'grosir'
                      ? 'bg-[#FAF1DB] dark:bg-[#1f1713] group-hover:bg-[#EFE4C7] dark:group-hover:bg-slate-800'
                      : 'bg-white dark:bg-slate-900 group-hover:bg-[#F6F2E4] dark:group-hover:bg-slate-800';
                return (
                  <tr
                    key={rule.id}
                    className={`group ${rowBg} hover:bg-[#DDD5B8]/25 dark:hover:bg-slate-800/60 transition-colors`}
                  >
                    <td
                      className={`sticky left-0 z-10 py-2 px-2.5 text-center font-mono-num text-[#7A6A22] dark:text-slate-400 border-b border-r border-[#E8E2CC] dark:border-slate-800 transition-colors ${stickyFirstColBg}`}
                    >
                      {idx + 1}
                    </td>
                    <td className="py-2 px-2.5 text-center font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300 border-b border-r border-[#E8E2CC]/70 dark:border-slate-800">
                      {rule.tag}
                    </td>
                    <td className="py-2 px-3 font-semibold text-[#3E3407] dark:text-slate-100 border-b border-r border-[#E8E2CC]/70 dark:border-slate-800 whitespace-nowrap">
                      {rule.description}
                    </td>
                    <td className="py-2 px-3 text-[#5C4E0E]/90 dark:text-slate-300 border-b border-r border-[#E8E2CC]/70 dark:border-slate-800">
                      {rule.keterangan}
                    </td>
                    <td className="py-1.5 px-2 border-b border-r border-[#E8E2CC]/70 dark:border-slate-800 whitespace-nowrap">
                      {isEditingMatrix && canEditMaster ? (
                        <select
                          value={roleGrp}
                          onChange={(e) =>
                            handleChangeInlineRoleGroup(
                              rule.id,
                              e.target.value as RoleCategoryGroup
                            )
                          }
                          aria-label={`Role Group untuk tag ${rule.tag}`}
                          className="w-full px-2 py-1 text-[11px] font-semibold rounded-lg border border-[#CFC49E] dark:border-slate-600 bg-white dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/40"
                        >
                          <option value="">- (Tanpa Group)</option>
                          {ROLE_CATEGORY_GROUPS.map((g) => (
                            <option key={g} value={g}>
                              {g}
                            </option>
                          ))}
                        </select>
                      ) : roleGrp ? (
                        <span className="font-semibold text-[11px] text-[#5C4E0E] dark:text-indigo-300">
                          {roleGrp}
                        </span>
                      ) : (
                        <span className="text-[11px] text-slate-400 dark:text-slate-500">-</span>
                      )}
                    </td>

                    {/* TOKO / GROSIR: O, P, J, R */}
                    {TOKO_FLAG_LEGEND.map((f) => {
                      const checked = rule.toko[f.key];
                      return (
                        <td
                          key={`${rule.id}-toko-${f.key}`}
                          className={`p-1 text-center border-b border-r border-[#E8E2CC]/70 dark:border-slate-800 ${
                            checked ? 'bg-rose-100/80 dark:bg-rose-950/45' : ''
                          }`}
                        >
                          <button
                            type="button"
                            disabled={!canEditMaster || !isEditingMatrix}
                            onClick={() => handleToggleFlag(rule.id, 'toko', f.key)}
                            title={
                              isEditingMatrix
                                ? `Klik untuk ubah Toko ${f.code} (${f.label})`
                                : `Toko ${f.code} (${f.label}): ${checked ? 'Aktif' : 'Nonaktif'}`
                            }
                            aria-label={`Toko ${f.code} untuk tag ${rule.tag}`}
                            className={`w-7 h-7 mx-auto rounded-md flex items-center justify-center transition-colors ${
                              checked
                                ? 'text-rose-700 dark:text-rose-300 font-bold'
                                : isEditingMatrix
                                  ? 'text-slate-300 dark:text-slate-600 hover:text-[#5C4E0E] dark:hover:text-slate-300'
                                  : 'text-transparent'
                            } ${
                              canEditMaster && isEditingMatrix
                                ? 'cursor-pointer hover:bg-black/5 dark:hover:bg-white/10 ring-1 ring-inset ring-transparent hover:ring-[#CFC49E]'
                                : 'cursor-default'
                            }`}
                          >
                            {checked ? <Check className="w-4 h-4 stroke-[2.5]" /> : isEditingMatrix ? '·' : ''}
                          </button>
                        </td>
                      );
                    })}

                    {/* DC: O, P, T, R */}
                    {DC_FLAG_LEGEND.map((f) => {
                      const checked = rule.dc[f.key];
                      return (
                        <td
                          key={`${rule.id}-dc-${f.key}`}
                          className={`p-1 text-center border-b border-r border-[#E8E2CC]/70 dark:border-slate-800 ${
                            checked ? 'bg-rose-100/80 dark:bg-rose-950/45' : ''
                          }`}
                        >
                          <button
                            type="button"
                            disabled={!canEditMaster || !isEditingMatrix}
                            onClick={() => handleToggleFlag(rule.id, 'dc', f.key)}
                            title={
                              isEditingMatrix
                                ? `Klik untuk ubah DC ${f.code} (${f.label})`
                                : `DC ${f.code} (${f.label}): ${checked ? 'Aktif' : 'Nonaktif'}`
                            }
                            aria-label={`DC ${f.code} untuk tag ${rule.tag}`}
                            className={`w-7 h-7 mx-auto rounded-md flex items-center justify-center transition-colors ${
                              checked
                                ? 'text-rose-700 dark:text-rose-300 font-bold'
                                : isEditingMatrix
                                  ? 'text-slate-300 dark:text-slate-600 hover:text-[#5C4E0E] dark:hover:text-slate-300'
                                  : 'text-transparent'
                            } ${
                              canEditMaster && isEditingMatrix
                                ? 'cursor-pointer hover:bg-black/5 dark:hover:bg-white/10 ring-1 ring-inset ring-transparent hover:ring-[#CFC49E]'
                                : 'cursor-default'
                            }`}
                          >
                            {checked ? <Check className="w-4 h-4 stroke-[2.5]" /> : isEditingMatrix ? '·' : ''}
                          </button>
                        </td>
                      );
                    })}

                    {canEditMaster && isEditingMatrix && (
                      <td className="py-1.5 px-2 text-center whitespace-nowrap border-b border-[#E8E2CC]/70 dark:border-slate-800">
                        <div className="inline-flex items-center gap-0.5">
                          <button
                            type="button"
                            onClick={() => openEditModal(rule)}
                            className="p-1.5 rounded-lg text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-indigo-400 hover:bg-[#DDD5B8]/50 dark:hover:bg-slate-800"
                            title="Edit Detail Tag"
                          >
                            <Pencil className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => handleDeleteRule(rule)}
                            className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40"
                            title="Hapus Tag"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </td>
                    )}
                  </tr>
                );
              })}
              {filteredRules.length === 0 && (
                <tr>
                  <td
                    colSpan={canEditMaster && isEditingMatrix ? 14 : 13}
                    className="py-10 text-center text-xs text-[#7A6A22] dark:text-slate-400 border-b border-[#E8E2CC]/70 dark:border-slate-800"
                  >
                    Tidak ada Tag Produk yang cocok dengan filter pencarian.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {/* Keterangan Ceklist Panel (Below Master Tag Table: Left = Toko, Right = DC) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5">
        <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
          {/* Left: Ceklist Toko */}
          <div>
            <h3 className="text-xs font-bold text-[#5C4E0E] dark:text-white mb-2.5">
              Keterangan Ceklist — Toko / Grosir
            </h3>
            <table className="w-full text-xs border border-[#E8E2CC] dark:border-slate-800 rounded-xl overflow-hidden">
              <tbody className="divide-y divide-[#E8E2CC] dark:divide-slate-800">
                {TOKO_FLAG_LEGEND.map((item) => (
                  <tr key={`leg-toko-${item.code}`}>
                    <td className="py-2 px-3 w-12 text-center font-mono-num font-bold bg-[#DDD5B8]/50 dark:bg-slate-800 text-[#5C4E0E] dark:text-amber-300 border-r border-[#E8E2CC] dark:border-slate-700">
                      {item.code}
                    </td>
                    <td className="py-2 px-3 text-[#5C4E0E] dark:text-slate-300">
                      {item.label}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          {/* Right: Ceklist DC */}
          <div>
            <h3 className="text-xs font-bold text-[#5C4E0E] dark:text-white mb-2.5">
              Keterangan Ceklist — DC
            </h3>
            <table className="w-full text-xs border border-[#E8E2CC] dark:border-slate-800 rounded-xl overflow-hidden">
              <tbody className="divide-y divide-[#E8E2CC] dark:divide-slate-800">
                {DC_FLAG_LEGEND.map((item) => (
                  <tr key={`leg-dc-${item.code}`}>
                    <td className="py-2 px-3 w-12 text-center font-mono-num font-bold bg-[#DDD5B8]/50 dark:bg-slate-800 text-[#5C4E0E] dark:text-amber-300 border-r border-[#E8E2CC] dark:border-slate-700">
                      {item.code}
                    </td>
                    <td className="py-2 px-3 text-[#5C4E0E] dark:text-slate-300">
                      {item.label}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>

      {/* Aturan Formula Role of Category Group (Below Keterangan Ceklist: Clean Wide Horizontal 4-Column Borderless Layout) */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-5 py-4">
        <h3 className="text-xs font-bold text-[#5C4E0E] dark:text-white mb-3">
          Aturan Formula Role of Category Group
        </h3>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-x-8 gap-y-3 text-xs">
          {roleGroupSummary.map((item) => (
            <div key={`formula-${item.group}`} className="min-w-0 space-y-1">
              <div className="text-[11px] font-bold tracking-wide text-[#5C4E0E] dark:text-indigo-300">
                {item.group}
              </div>
              <div className="font-mono-num text-xs text-[#7A6A22] dark:text-slate-300 leading-relaxed break-words">
                {item.tags.length > 0 ? item.tags.join(', ') : '-'}
              </div>
            </div>
          ))}
        </div>
      </div>

      {/* Add / Edit Manual Tag Modal */}
      {modalOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/45 backdrop-blur-[1px]"
          onClick={() => setModalOpen(false)}
        >
          <form
            onSubmit={handleSaveRule}
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-lg rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 shadow-xl p-6 space-y-4 max-h-[90vh] overflow-y-auto"
          >
            <div className="flex items-center justify-between">
              <h3 className="text-base font-bold text-[#5C4E0E] dark:text-white">
                {editingRule ? `Edit Tag Produk (${editingRule.tag})` : 'Tambah Tag Produk Manual'}
              </h3>
              <button
                type="button"
                onClick={() => setModalOpen(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div>
                <label className="block text-xs font-medium text-[#5C4E0E] dark:text-slate-300 mb-1">
                  Kode Tag
                </label>
                <input
                  type="text"
                  required
                  maxLength={8}
                  placeholder="Misal: O, F, M, 1"
                  value={form.tag}
                  onChange={(e) => setForm({ ...form, tag: e.target.value.toUpperCase() })}
                  className="w-full px-3 py-2 text-sm font-mono-num font-bold uppercase rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                />
              </div>
              <div className="sm:col-span-2">
                <label className="block text-xs font-medium text-[#5C4E0E] dark:text-slate-300 mb-1">
                  Description
                </label>
                <input
                  type="text"
                  required
                  placeholder="Contoh: ONE HUNDRED ITEM"
                  value={form.description}
                  onChange={(e) => setForm({ ...form, description: e.target.value })}
                  className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                />
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-[#5C4E0E] dark:text-slate-300 mb-1">
                Keterangan
              </label>
              <textarea
                rows={2}
                placeholder="Penjelasan aturan barang / pergerakan stok..."
                value={form.keterangan}
                onChange={(e) => setForm({ ...form, keterangan: e.target.value })}
                className="w-full px-3 py-2 text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
              />
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-[#5C4E0E] dark:text-slate-300 mb-1">
                  Role of Category Group
                </label>
                <select
                  value={form.roleGroupMode}
                  onChange={(e) =>
                    setForm({
                      ...form,
                      roleGroupMode: e.target.value as TagFormState['roleGroupMode'],
                    })
                  }
                  className="w-full px-3 py-2 text-xs sm:text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                >
                  <option value="auto">
                    Otomatis Formula ({previewAutoRole || 'Kosong / Lainnya'})
                  </option>
                  {ROLE_CATEGORY_GROUPS.map((g) => (
                    <option key={g} value={g}>
                      {g}
                    </option>
                  ))}
                  <option value="">Kosong / Tanpa Group</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-[#5C4E0E] dark:text-slate-300 mb-1">
                  Penanda Baris
                </label>
                <select
                  value={form.highlightType}
                  onChange={(e) =>
                    setForm({
                      ...form,
                      highlightType: e.target.value as TagFormState['highlightType'],
                    })
                  }
                  className="w-full px-3 py-2 text-xs sm:text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-[#5C4E0E] dark:text-white"
                >
                  <option value="none">Normal</option>
                  <option value="primary">Utama (B / F / M / O)</option>
                  <option value="grosir">Khusus Grosir (U / V / W)</option>
                </select>
              </div>
            </div>

            {/* Checklists for TOKO/GROSIR & DC */}
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 pt-1">
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-700 p-3 space-y-2 bg-[#FDF9EC]/50 dark:bg-slate-800/40">
                <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                  Ceklist TOKO / GROSIR
                </div>
                {TOKO_FLAG_LEGEND.map((f) => (
                  <label
                    key={`chk-toko-${f.key}`}
                    className="flex items-center gap-2 text-xs text-[#5C4E0E] dark:text-slate-300 cursor-pointer"
                  >
                    <input
                      type="checkbox"
                      checked={form.toko[f.key]}
                      onChange={(e) =>
                        setForm({
                          ...form,
                          toko: { ...form.toko, [f.key]: e.target.checked },
                        })
                      }
                      className="rounded border-[#CFC49E] text-[#7A6A22] focus:ring-[#7A6A22]"
                    />
                    <span className="font-mono-num font-bold w-4">{f.code}</span>
                    <span>{f.label}</span>
                  </label>
                ))}
              </div>

              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-700 p-3 space-y-2 bg-[#FDF9EC]/50 dark:bg-slate-800/40">
                <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                  Ceklist DC
                </div>
                {DC_FLAG_LEGEND.map((f) => (
                  <label
                    key={`chk-dc-${f.key}`}
                    className="flex items-center gap-2 text-xs text-[#5C4E0E] dark:text-slate-300 cursor-pointer"
                  >
                    <input
                      type="checkbox"
                      checked={form.dc[f.key]}
                      onChange={(e) =>
                        setForm({
                          ...form,
                          dc: { ...form.dc, [f.key]: e.target.checked },
                        })
                      }
                      className="rounded border-[#CFC49E] text-[#7A6A22] focus:ring-[#7A6A22]"
                    />
                    <span className="font-mono-num font-bold w-4">{f.code}</span>
                    <span>{f.label}</span>
                  </label>
                ))}
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setModalOpen(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs sm:text-sm font-medium text-[#5C4E0E] dark:text-slate-300"
              >
                Batal
              </button>
              <button
                type="submit"
                className="px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs sm:text-sm font-semibold"
              >
                Simpan Tag Produk
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
};
