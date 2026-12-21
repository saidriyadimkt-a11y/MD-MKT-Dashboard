import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ChevronDown,
  ChevronRight,
  ChevronsDownUp,
  ChevronsUpDown,
  Download,
  Filter,
  Percent,
  RotateCcw,
  Save,
  Search,
  Upload,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { canUserImportData } from '../../utils/permissionUtils';
import { ExcelFilterOption, ExcelFilterPopover } from '../common/ExcelFilterPopover';
import { ModuleTablePagination } from '../common/ModuleTablePagination';
import {
  MASTER_TARGET_GM_UPDATED_EVENT,
  MasterTargetGmConfig,
  PPN_DIVISOR,
  TargetGmRule,
  TargetGmRuleLevel,
  buildDefaultRoleGmRules,
  ceilTo500,
  exportWorkbookXLSX,
  extractRuleItemCode,
  isActiveMasterProduct,
  loadMasterTargetGmConfigAsync,
  parseExcelObjects,
  parseFlexibleNumber,
  readMasterTargetGmConfig,
  resolveLatestMasterHarga,
  resolveTargetGmForRow,
  writeMasterTargetGmConfig,
} from '../../utils/promoMerchEngine';
import {
  computeWeightedGmPct,
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
} from '../../utils/gmMetrics';
import {
  TagProductRule,
  buildMasterTagItemIndex,
  normalizeTagCode,
  readTagProductRules,
  resolveRoleCategoryGroup,
} from '../../utils/tagProductRules';
import { formatIDR, formatPercent } from '../../utils/formatters';

type HierarchyLevel = 'dept' | 'subdept' | 'category' | 'subcategory' | 'itemCode';
type FilterDim = 'dept' | 'subdept' | 'category' | 'subcategory' | 'ruleStatus' | 'item';

interface EnrichedItemRow {
  itemCode: string;
  itemName: string;
  dept: string;
  subdept: string;
  category: string;
  subcategory: string;
  tagProduct: string;
  productRole: string;
  hpp: number;
  actualHargaJual: number;
  actualGmPct: number;
  targetGmPct: number;
  sumberTarget: string;
  hasDirectItemRule: boolean;
  suggestedHarga: number;
}

interface TreeFlatRow {
  nodeKey: string;
  level: HierarchyLevel;
  depth: 0 | 1 | 2 | 3 | 4;
  label: string;
  subLabel?: string;
  ruleValue: string;
  skuCount: number;
  hasChildren: boolean;
  isExpanded: boolean;
  directRulePct: number | null;
  effectiveTargetGmPct: number;
  targetSourceLabel: string;
  avgActualGmPct: number;
  hpp?: number;
  actualHargaJual?: number;
  suggestedHarga?: number;
  tagProduct?: string;
  productRole?: string;
}

const LEVEL_BADGE: Record<HierarchyLevel, { label: string; cls: string }> = {
  dept: {
    label: 'DEPT',
    cls: 'bg-sky-100 text-sky-800 dark:bg-sky-950/60 dark:text-sky-300 border-sky-200 dark:border-sky-800',
  },
  subdept: {
    label: 'SUBDEPT',
    cls: 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300 border-emerald-200 dark:border-emerald-800',
  },
  category: {
    label: 'CAT',
    cls: 'bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300 border-amber-200 dark:border-amber-800',
  },
  subcategory: {
    label: 'SUBCAT',
    cls: 'bg-violet-100 text-violet-800 dark:bg-violet-950/60 dark:text-violet-300 border-violet-200 dark:border-violet-800',
  },
  itemCode: {
    label: 'ITEM',
    cls: 'bg-indigo-100 text-indigo-800 dark:bg-indigo-950/60 dark:text-indigo-300 border-indigo-200 dark:border-indigo-800',
  },
};

function normalizeRuleKey(level: TargetGmRuleLevel, rawVal: string): string {
  const trimmed = String(rawVal || '').trim();
  if (!trimmed) return '';
  if (level === 'itemCode') {
    const code = extractRuleItemCode(trimmed);
    return normalizeItemCodeExact(code) || code.toLowerCase();
  }
  return trimmed.replace(/\s+/g, ' ').toLowerCase();
}

function pickExcelCell(row: Record<string, unknown>, candidates: string[]): unknown {
  const keys = Object.keys(row);
  for (let c = 0; c < candidates.length; c++) {
    const target = candidates[c].toLowerCase();
    for (let k = 0; k < keys.length; k++) {
      if (keys[k].trim().toLowerCase() === target) {
        const val = row[keys[k]];
        if (val !== undefined && val !== null && String(val).trim() !== '') return val;
      }
    }
  }
  for (let c = 0; c < candidates.length; c++) {
    const target = candidates[c].toLowerCase();
    for (let k = 0; k < keys.length; k++) {
      if (keys[k].trim().toLowerCase().includes(target)) {
        const val = row[keys[k]];
        if (val !== undefined && val !== null && String(val).trim() !== '') return val;
      }
    }
  }
  return undefined;
}

function parseGmPctCell(rawVal: unknown): number | null {
  if (rawVal === undefined || rawVal === null) return null;
  const str = String(rawVal).trim();
  if (!str) return null;
  const hasPctSymbol = str.includes('%');
  const parsed = parseFlexibleNumber(str.replace(/%/g, '').trim());
  if (!Number.isFinite(parsed) || parsed <= 0) return null;
  const normalized = !hasPctSymbol && parsed > 0 && parsed < 1 ? parsed * 100 : parsed;
  return Math.max(1, Math.min(95, Math.round(normalized * 100) / 100));
}

function parseImportLevel(rawVal: unknown): HierarchyLevel | null {
  const s = String(rawVal ?? '')
    .trim()
    .toLowerCase()
    .replace(/[\s_.-]+/g, '');
  if (!s) return null;
  if (s === 'dept' || s === 'department') return 'dept';
  if (s === 'subdept' || s === 'subdepartment') return 'subdept';
  if (s === 'cat' || s === 'category' || s === 'kategori') return 'category';
  if (s === 'subcat' || s === 'subcategory' || s === 'subkategori') return 'subcategory';
  if (s === 'item' || s === 'itemcode' || s === 'itemcodename' || s === 'sku' || s === 'produk') {
    return 'itemCode';
  }
  return null;
}

export const TargetGmView: React.FC = () => {
  const { products, currentUser, pushToast } = useRetailStore();
  const canImport = canUserImportData(currentUser?.permissions);
  const canExport = currentUser?.permissions.canExport ?? false;

  const [targetGmTotalPct, setTargetGmTotalPct] = useState<number>(() => {
    const cfg = readMasterTargetGmConfig();
    return cfg?.targetGmTotalPct ?? 30;
  });
  const [rules, setRules] = useState<TargetGmRule[]>(() => {
    const cfg = readMasterTargetGmConfig();
    return cfg && cfg.rules.length > 0 ? cfg.rules : buildDefaultRoleGmRules();
  });
  const [isDirty, setIsDirty] = useState(false);

  // Live Master Tag Product rules
  const [liveTagRules, setLiveTagRules] = useState<TagProductRule[]>(() => readTagProductRules());
  useEffect(() => {
    const onTagSync = () => setLiveTagRules(readTagProductRules());
    window.addEventListener('mdmkt:tag-rules-updated', onTagSync);
    window.addEventListener('mdmkt:master-dataset-updated', onTagSync);
    return () => {
      window.removeEventListener('mdmkt:tag-rules-updated', onTagSync);
      window.removeEventListener('mdmkt:master-dataset-updated', onTagSync);
    };
  }, []);

  // Hydrate persisted Master Target GM% from IndexedDB / PostgreSQL on mount & live event
  useEffect(() => {
    let active = true;
    void loadMasterTargetGmConfigAsync().then((cfg) => {
      if (!active || !cfg) return;
      setTargetGmTotalPct(cfg.targetGmTotalPct);
      if (cfg.rules.length > 0) setRules(cfg.rules);
    });
    const onGmUpdated = (ev: Event) => {
      const detail = (ev as CustomEvent<MasterTargetGmConfig>)?.detail;
      if (detail && Array.isArray(detail.rules)) {
        setTargetGmTotalPct(detail.targetGmTotalPct);
        setRules(detail.rules);
        setIsDirty(false);
      }
    };
    window.addEventListener(MASTER_TARGET_GM_UPDATED_EVENT, onGmUpdated);
    return () => {
      active = false;
      window.removeEventListener(MASTER_TARGET_GM_UPDATED_EVENT, onGmUpdated);
    };
  }, []);

  // Expand / collapse tree state
  const [expandedNodes, setExpandedNodes] = useState<Set<string>>(() => new Set());

  // Standardized Excel-style multi-select filters (AGENTS.md)
  const [selectedDepts, setSelectedDepts] = useState<string[]>([]);
  const [selectedSubdepts, setSelectedSubdepts] = useState<string[]>([]);
  const [selectedCategories, setSelectedCategories] = useState<string[]>([]);
  const [selectedSubcategories, setSelectedSubcategories] = useState<string[]>([]);
  const [selectedRuleStatuses, setSelectedRuleStatuses] = useState<string[]>([]);
  const [selectedItems, setSelectedItems] = useState<string[]>([]);
  const [openFilter, setOpenFilter] = useState<FilterDim | null>(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(100);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const filterTriggerRefs: Record<FilterDim, React.RefObject<HTMLButtonElement | null>> = {
    dept: useRef<HTMLButtonElement | null>(null),
    subdept: useRef<HTMLButtonElement | null>(null),
    category: useRef<HTMLButtonElement | null>(null),
    subcategory: useRef<HTMLButtonElement | null>(null),
    ruleStatus: useRef<HTMLButtonElement | null>(null),
    item: useRef<HTMLButtonElement | null>(null),
  };

  const masterTagIndex = useMemo(() => buildMasterTagItemIndex(liveTagRules), [liveTagRules]);

  // Direct rule lookup map by level::normalizedKey
  const directRuleLookup = useMemo(() => {
    const map = new Map<string, TargetGmRule>();
    const itemLooseMap = new Map<string, TargetGmRule>();
    for (let i = 0; i < rules.length; i++) {
      const r = rules[i];
      const norm = normalizeRuleKey(r.level, r.value);
      if (norm && !map.has(`${r.level}::${norm}`)) {
        map.set(`${r.level}::${norm}`, r);
      }
      if (r.level === 'itemCode') {
        const loose = normalizeItemCodeLoose(extractRuleItemCode(r.value));
        if (loose && !itemLooseMap.has(loose)) itemLooseMap.set(loose, r);
      }
    }
    return { map, itemLooseMap };
  }, [rules]);

  const getDirectRule = (level: HierarchyLevel, val: string): TargetGmRule | null => {
    const norm = normalizeRuleKey(level, val);
    if (!norm) return null;
    const hit = directRuleLookup.map.get(`${level}::${norm}`);
    if (hit) return hit;
    if (level === 'itemCode') {
      const loose = normalizeItemCodeLoose(val);
      if (loose) return directRuleLookup.itemLooseMap.get(loose) ?? null;
    }
    return null;
  };

  // Active Master Products enriched with actual GM% & resolved Target GM%
  const allItems = useMemo<EnrichedItemRow[]>(() => {
    const active = products.filter(isActiveMasterProduct);
    return active.map((p) => {
      const latestHarga = resolveLatestMasterHarga(p);
      const hpp = Math.max(0, latestHarga.hpp || p.costPrice || 0);
      const actualHargaJual = Math.max(0, latestHarga.sellPrice || p.sellPrice || 0);
      const actualDpp = actualHargaJual / PPN_DIVISOR;
      const actualGmPct = computeWeightedGmPct(actualDpp - hpp, actualDpp);

      const tagHit = masterTagIndex.lookup(p.sku || p.itemCode, p.itemCode, p.name);
      const resolvedTag = normalizeTagCode(tagHit?.tag || p.tag || '', liveTagRules);
      const tagProduct = resolvedTag || '-';
      const productRole =
        resolveRoleCategoryGroup(resolvedTag, liveTagRules) || tagHit?.roleGroup || 'LAINNYA';

      const rowForResolve = {
        itemCode: p.itemCode,
        dept: p.dept || 'LAINNYA',
        subdept: p.subdept || 'LAINNYA',
        category: p.category || 'LAINNYA',
        subcategory: p.subcategory || 'LAINNYA',
        tagProduct,
        productRole,
      };
      const { targetGmPct, sumberTarget } = resolveTargetGmForRow(
        rowForResolve,
        targetGmTotalPct,
        rules
      );
      const clampedFrac = Math.min(0.95, Math.max(0.01, targetGmPct / 100));
      const suggestedHarga =
        hpp > 0 ? ceilTo500((hpp / (1 - clampedFrac)) * PPN_DIVISOR) : Math.round(actualHargaJual);
      const hasDirectItemRule = Boolean(getDirectRule('itemCode', p.itemCode));

      return {
        itemCode: p.itemCode,
        itemName: p.name,
        dept: rowForResolve.dept,
        subdept: rowForResolve.subdept,
        category: rowForResolve.category,
        subcategory: rowForResolve.subcategory,
        tagProduct,
        productRole,
        hpp,
        actualHargaJual,
        actualGmPct,
        targetGmPct,
        sumberTarget,
        hasDirectItemRule,
        suggestedHarga,
      };
    });
  }, [products, masterTagIndex, liveTagRules, targetGmTotalPct, rules, directRuleLookup]);

  // Rule breakdown counters for KPI strip
  const ruleCounts = useMemo(() => {
    let dept = 0;
    let subdept = 0;
    let category = 0;
    let subcategory = 0;
    let itemCode = 0;
    rules.forEach((r) => {
      if (r.level === 'dept') dept++;
      else if (r.level === 'subdept') subdept++;
      else if (r.level === 'category') category++;
      else if (r.level === 'subcategory') subcategory++;
      else if (r.level === 'itemCode') itemCode++;
    });
    return { dept, subdept, category, subcategory, itemCode, total: dept + subdept + category + subcategory + itemCode };
  }, [rules]);

  // Cascading Excel filter options
  const deptOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    allItems.forEach((r) => counts.set(r.dept, (counts.get(r.dept) ?? 0) + 1));
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [allItems]);

  const itemsAfterDept = useMemo(() => {
    if (selectedDepts.length === 0) return allItems;
    const set = new Set(selectedDepts);
    return allItems.filter((r) => set.has(r.dept));
  }, [allItems, selectedDepts]);

  const subdeptOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    itemsAfterDept.forEach((r) => counts.set(r.subdept, (counts.get(r.subdept) ?? 0) + 1));
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [itemsAfterDept]);

  const itemsAfterSubdept = useMemo(() => {
    if (selectedSubdepts.length === 0) return itemsAfterDept;
    const set = new Set(selectedSubdepts);
    return itemsAfterDept.filter((r) => set.has(r.subdept));
  }, [itemsAfterDept, selectedSubdepts]);

  const categoryOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    itemsAfterSubdept.forEach((r) => counts.set(r.category, (counts.get(r.category) ?? 0) + 1));
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [itemsAfterSubdept]);

  const itemsAfterCategory = useMemo(() => {
    if (selectedCategories.length === 0) return itemsAfterSubdept;
    const set = new Set(selectedCategories);
    return itemsAfterSubdept.filter((r) => set.has(r.category));
  }, [itemsAfterSubdept, selectedCategories]);

  const subcategoryOptions = useMemo<ExcelFilterOption[]>(() => {
    const counts = new Map<string, number>();
    itemsAfterCategory.forEach((r) =>
      counts.set(r.subcategory, (counts.get(r.subcategory) ?? 0) + 1)
    );
    return Array.from(counts.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, c]) => ({ value: v, label: v, rightText: c }));
  }, [itemsAfterCategory]);

  const itemsAfterSubcat = useMemo(() => {
    if (selectedSubcategories.length === 0) return itemsAfterCategory;
    const set = new Set(selectedSubcategories);
    return itemsAfterCategory.filter((r) => set.has(r.subcategory));
  }, [itemsAfterCategory, selectedSubcategories]);

  const ruleStatusOptions = useMemo<ExcelFilterOption[]>(() => {
    let customCnt = 0;
    let defaultCnt = 0;
    itemsAfterSubcat.forEach((r) => {
      const isCustom =
        r.sumberTarget !== 'Target GM% Total' && r.sumberTarget !== 'Product Role';
      if (isCustom) customCnt++;
      else defaultCnt++;
    });
    return [
      { value: 'custom', label: 'Ada Aturan Hierarki/Item', rightText: customCnt },
      { value: 'default', label: 'Default / Product Role', rightText: defaultCnt },
    ];
  }, [itemsAfterSubcat]);

  const itemsAfterStatus = useMemo(() => {
    if (selectedRuleStatuses.length === 0) return itemsAfterSubcat;
    const set = new Set(selectedRuleStatuses);
    return itemsAfterSubcat.filter((r) => {
      const isCustom =
        r.sumberTarget !== 'Target GM% Total' && r.sumberTarget !== 'Product Role';
      return set.has(isCustom ? 'custom' : 'default');
    });
  }, [itemsAfterSubcat, selectedRuleStatuses]);

  const itemFilterOptions = useMemo<ExcelFilterOption[]>(
    () =>
      itemsAfterStatus.map((r) => ({
        value: r.itemCode,
        label: r.itemCode,
        subLabel: r.itemName,
        searchText: `${r.itemCode} ${r.itemName}`,
      })),
    [itemsAfterStatus]
  );

  const filteredItems = useMemo(() => {
    let list = itemsAfterStatus;
    if (selectedItems.length > 0) {
      const set = new Set(selectedItems);
      list = list.filter((r) => set.has(r.itemCode));
    }
    const q = searchQuery.trim().toLowerCase();
    if (q) {
      list = list.filter(
        (r) =>
          r.itemCode.toLowerCase().includes(q) ||
          r.itemName.toLowerCase().includes(q) ||
          r.dept.toLowerCase().includes(q) ||
          r.subdept.toLowerCase().includes(q) ||
          r.category.toLowerCase().includes(q) ||
          r.subcategory.toLowerCase().includes(q)
      );
    }
    return list;
  }, [itemsAfterStatus, selectedItems, searchQuery]);

  // Build hierarchical tree: Dept -> Subdept -> Category -> Subcategory -> Item
  const { visibleRows, allExpandableKeys } = useMemo(() => {
    interface SubcatBucket {
      name: string;
      items: EnrichedItemRow[];
    }
    interface CatBucket {
      name: string;
      subcats: Map<string, SubcatBucket>;
      items: EnrichedItemRow[];
    }
    interface SubdeptBucket {
      name: string;
      cats: Map<string, CatBucket>;
      items: EnrichedItemRow[];
    }
    interface DeptBucket {
      name: string;
      subdepts: Map<string, SubdeptBucket>;
      items: EnrichedItemRow[];
    }

    const deptMap = new Map<string, DeptBucket>();
    for (let i = 0; i < filteredItems.length; i++) {
      const it = filteredItems[i];
      let d = deptMap.get(it.dept);
      if (!d) {
        d = { name: it.dept, subdepts: new Map(), items: [] };
        deptMap.set(it.dept, d);
      }
      d.items.push(it);

      let sd = d.subdepts.get(it.subdept);
      if (!sd) {
        sd = { name: it.subdept, cats: new Map(), items: [] };
        d.subdepts.set(it.subdept, sd);
      }
      sd.items.push(it);

      let c = sd.cats.get(it.category);
      if (!c) {
        c = { name: it.category, subcats: new Map(), items: [] };
        sd.cats.set(it.category, c);
      }
      c.items.push(it);

      let sc = c.subcats.get(it.subcategory);
      if (!sc) {
        sc = { name: it.subcategory, items: [] };
        c.subcats.set(it.subcategory, sc);
      }
      sc.items.push(it);
    }

    const rows: TreeFlatRow[] = [];
    const expandable: string[] = [];

    const avgGm = (arr: EnrichedItemRow[]) => {
      if (arr.length === 0) return 0;
      const sum = arr.reduce((acc, x) => acc + x.actualGmPct, 0);
      return sum / arr.length;
    };
    const avgTarget = (arr: EnrichedItemRow[]) => {
      if (arr.length === 0) return targetGmTotalPct;
      const sum = arr.reduce((acc, x) => acc + x.targetGmPct, 0);
      return sum / arr.length;
    };

    const sortedDepts = Array.from(deptMap.values()).sort((a, b) => a.name.localeCompare(b.name));
    sortedDepts.forEach((d) => {
      const dKey = `d::${d.name}`;
      expandable.push(dKey);
      const dExpanded = expandedNodes.has(dKey);
      const dDirect = getDirectRule('dept', d.name);

      rows.push({
        nodeKey: dKey,
        level: 'dept',
        depth: 0,
        label: d.name,
        ruleValue: d.name,
        skuCount: d.items.length,
        hasChildren: d.subdepts.size > 0,
        isExpanded: dExpanded,
        directRulePct: dDirect ? dDirect.targetGmPct : null,
        effectiveTargetGmPct: dDirect ? dDirect.targetGmPct : avgTarget(d.items),
        targetSourceLabel: dDirect ? 'Custom: Dept' : 'Rata-rata / Default',
        avgActualGmPct: avgGm(d.items),
      });

      if (!dExpanded) return;

      const sortedSubdepts = Array.from(d.subdepts.values()).sort((a, b) =>
        a.name.localeCompare(b.name)
      );
      sortedSubdepts.forEach((sd) => {
        const sdKey = `${dKey}||sd::${sd.name}`;
        expandable.push(sdKey);
        const sdExpanded = expandedNodes.has(sdKey);
        const sdDirect = getDirectRule('subdept', sd.name);
        const inheritedPct = sdDirect?.targetGmPct ?? dDirect?.targetGmPct ?? null;

        rows.push({
          nodeKey: sdKey,
          level: 'subdept',
          depth: 1,
          label: sd.name,
          ruleValue: sd.name,
          skuCount: sd.items.length,
          hasChildren: sd.cats.size > 0,
          isExpanded: sdExpanded,
          directRulePct: sdDirect ? sdDirect.targetGmPct : null,
          effectiveTargetGmPct: inheritedPct ?? avgTarget(sd.items),
          targetSourceLabel: sdDirect
            ? 'Custom: Subdept'
            : dDirect
              ? 'Warisan: Dept'
              : 'Rata-rata / Default',
          avgActualGmPct: avgGm(sd.items),
        });

        if (!sdExpanded) return;

        const sortedCats = Array.from(sd.cats.values()).sort((a, b) =>
          a.name.localeCompare(b.name)
        );
        sortedCats.forEach((c) => {
          const cKey = `${sdKey}||c::${c.name}`;
          expandable.push(cKey);
          const cExpanded = expandedNodes.has(cKey);
          const cDirect = getDirectRule('category', c.name);
          const inheritedCatPct =
            cDirect?.targetGmPct ?? sdDirect?.targetGmPct ?? dDirect?.targetGmPct ?? null;

          rows.push({
            nodeKey: cKey,
            level: 'category',
            depth: 2,
            label: c.name,
            ruleValue: c.name,
            skuCount: c.items.length,
            hasChildren: c.subcats.size > 0,
            isExpanded: cExpanded,
            directRulePct: cDirect ? cDirect.targetGmPct : null,
            effectiveTargetGmPct: inheritedCatPct ?? avgTarget(c.items),
            targetSourceLabel: cDirect
              ? 'Custom: Category'
              : sdDirect
                ? 'Warisan: Subdept'
                : dDirect
                  ? 'Warisan: Dept'
                  : 'Rata-rata / Default',
            avgActualGmPct: avgGm(c.items),
          });

          if (!cExpanded) return;

          const sortedSubcats = Array.from(c.subcats.values()).sort((a, b) =>
            a.name.localeCompare(b.name)
          );
          sortedSubcats.forEach((sc) => {
            const scKey = `${cKey}||sc::${sc.name}`;
            expandable.push(scKey);
            const scExpanded = expandedNodes.has(scKey);
            const scDirect = getDirectRule('subcategory', sc.name);
            const inheritedScPct =
              scDirect?.targetGmPct ??
              cDirect?.targetGmPct ??
              sdDirect?.targetGmPct ??
              dDirect?.targetGmPct ??
              null;

            rows.push({
              nodeKey: scKey,
              level: 'subcategory',
              depth: 3,
              label: sc.name,
              ruleValue: sc.name,
              skuCount: sc.items.length,
              hasChildren: sc.items.length > 0,
              isExpanded: scExpanded,
              directRulePct: scDirect ? scDirect.targetGmPct : null,
              effectiveTargetGmPct: inheritedScPct ?? avgTarget(sc.items),
              targetSourceLabel: scDirect
                ? 'Custom: Subcategory'
                : cDirect
                  ? 'Warisan: Category'
                  : sdDirect
                    ? 'Warisan: Subdept'
                    : dDirect
                      ? 'Warisan: Dept'
                      : 'Rata-rata / Default',
              avgActualGmPct: avgGm(sc.items),
            });

            if (!scExpanded) return;

            const sortedItems = [...sc.items].sort((a, b) => a.itemName.localeCompare(b.itemName));
            sortedItems.forEach((it) => {
              const itDirect = getDirectRule('itemCode', it.itemCode);
              rows.push({
                nodeKey: `${scKey}||it::${it.itemCode}`,
                level: 'itemCode',
                depth: 4,
                label: it.itemCode,
                subLabel: it.itemName,
                ruleValue: it.itemCode,
                skuCount: 1,
                hasChildren: false,
                isExpanded: false,
                directRulePct: itDirect ? itDirect.targetGmPct : null,
                effectiveTargetGmPct: it.targetGmPct,
                targetSourceLabel: itDirect ? 'Custom: Item' : it.sumberTarget,
                avgActualGmPct: it.actualGmPct,
                hpp: it.hpp,
                actualHargaJual: it.actualHargaJual,
                suggestedHarga: it.suggestedHarga,
                tagProduct: it.tagProduct,
                productRole: it.productRole,
              });
            });
          });
        });
      });
    });

    return { visibleRows: rows, allExpandableKeys: expandable };
  }, [filteredItems, expandedNodes, directRuleLookup, targetGmTotalPct]);

  // Auto-expand matching branches when user types in Search or selects specific Items,
  // while keeping manual expand/collapse toggles 100% functional afterwards.
  useEffect(() => {
    const hasSearch = searchQuery.trim().length > 0 || selectedItems.length > 0;
    if (!hasSearch) return;
    const keysToOpen = new Set<string>();
    for (let i = 0; i < filteredItems.length; i++) {
      const it = filteredItems[i];
      const dKey = `d::${it.dept}`;
      const sdKey = `${dKey}||sd::${it.subdept}`;
      const cKey = `${sdKey}||c::${it.category}`;
      const scKey = `${cKey}||sc::${it.subcategory}`;
      keysToOpen.add(dKey);
      keysToOpen.add(sdKey);
      keysToOpen.add(cKey);
      keysToOpen.add(scKey);
    }
    setExpandedNodes(keysToOpen);
  }, [searchQuery, selectedItems, filteredItems]);

  const pagedRows = useMemo(() => {
    const start = (page - 1) * pageSize;
    const slice = visibleRows.slice(start, start + pageSize);
    if (start <= 0 || slice.length === 0 || slice[0].depth === 0) {
      return slice;
    }
    // Preserve parent hierarchy context (DEPT > SUBDEPT > CAT > SUBCAT) at top of page 2+
    const ancestors: TreeFlatRow[] = [];
    let neededDepth = slice[0].depth - 1;
    for (let i = start - 1; i >= 0 && neededDepth >= 0; i--) {
      if (visibleRows[i].depth === neededDepth) {
        ancestors.unshift(visibleRows[i]);
        neededDepth -= 1;
      }
    }
    return [...ancestors, ...slice];
  }, [visibleRows, page, pageSize]);

  // Rule mutation helpers
  const upsertDirectRule = (level: HierarchyLevel, value: string, nextPct: number) => {
    const cleanPct = Math.max(1, Math.min(95, Math.round(nextPct * 100) / 100));
    const normTarget = normalizeRuleKey(level, value);
    const looseTarget = level === 'itemCode' ? normalizeItemCodeLoose(value) : '';
    setRules((prev) => {
      const kept = prev.filter((r) => {
        if (r.level !== level) return true;
        if (normalizeRuleKey(r.level, r.value) === normTarget) return false;
        if (
          level === 'itemCode' &&
          looseTarget &&
          normalizeItemCodeLoose(extractRuleItemCode(r.value)) === looseTarget
        ) {
          return false;
        }
        return true;
      });
      return [
        {
          id: `tgm-${level}-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
          level,
          value,
          targetGmPct: cleanPct,
        },
        ...kept,
      ];
    });
    setIsDirty(true);
  };

  const clearDirectRule = (level: HierarchyLevel, value: string) => {
    const normTarget = normalizeRuleKey(level, value);
    const looseTarget = level === 'itemCode' ? normalizeItemCodeLoose(value) : '';
    setRules((prev) =>
      prev.filter((r) => {
        if (r.level !== level) return true;
        if (normalizeRuleKey(r.level, r.value) === normTarget) return false;
        if (
          level === 'itemCode' &&
          looseTarget &&
          normalizeItemCodeLoose(extractRuleItemCode(r.value)) === looseTarget
        ) {
          return false;
        }
        return true;
      })
    );
    setIsDirty(true);
  };

  const handleSave = () => {
    writeMasterTargetGmConfig({
      targetGmTotalPct,
      rules,
    });
    setIsDirty(false);
    pushToast(
      `Master Target GM% disimpan (${ruleCounts.total} aturan hierarki/item aktif) & tersinkron ke Simulasi Harga.`,
      'success'
    );
  };

  const handleToggleNode = (nodeKey: string) => {
    setExpandedNodes((prev) => {
      const next = new Set(prev);
      if (next.has(nodeKey)) next.delete(nodeKey);
      else next.add(nodeKey);
      return next;
    });
  };

  const handleExpandAll = () => {
    setExpandedNodes(new Set(allExpandableKeys));
    setPage(1);
  };

  const handleCollapseAll = () => {
    setExpandedNodes(new Set());
    setPage(1);
  };

  // Excel Template, Import & Export
  const handleDownloadTemplate = () => {
    const sample = allItems[0];
    void exportWorkbookXLSX('Template_Target_GM_Hierarki.xlsx', [
      {
        name: 'Target GM%',
        rows: [
          {
            Level: 'Dept',
            Target: sample?.dept || 'FOOD',
            'Target GM%': 28,
            Keterangan: 'Contoh Target GM% per Department',
          },
          {
            Level: 'Subdept',
            Target: sample?.subdept || 'DATES',
            'Target GM%': 30,
            Keterangan: 'Contoh Target GM% per Subdept',
          },
          {
            Level: 'Category',
            Target: sample?.category || 'KURMA',
            'Target GM%': 32,
            Keterangan: 'Contoh Target GM% per Category',
          },
          {
            Level: 'Subcategory',
            Target: sample?.subcategory || 'KURMA SUKARI',
            'Target GM%': 34,
            Keterangan: 'Contoh Target GM% per Subcategory',
          },
          {
            Level: 'Item',
            Target: sample?.itemCode || '1006178',
            'Target GM%': 35.5,
            Keterangan: sample?.itemName || 'Contoh Target GM% per Item Code',
          },
        ],
      },
      {
        name: 'Panduan',
        rows: [
          {
            Kolom: 'Level',
            Wajib: 'Ya (atau kosong jika langsung pakai kolom Item Code/SKU)',
            Keterangan: 'Isi salah satu: Dept, Subdept, Category, Subcategory, atau Item.',
          },
          {
            Kolom: 'Target',
            Wajib: 'Ya',
            Keterangan: 'Nama Dept / Subdept / Category / Subcategory atau Item Code / SKU.',
          },
          {
            Kolom: 'Target GM%',
            Wajib: 'Ya',
            Keterangan:
              'Target GM% (misal 32.5, 32,5%, atau format % Excel 0.325). Prioritas: Item > Subcategory > Category > Subdept > Dept > Product Role > Default.',
          },
        ],
      },
    ]);
  };

  const handleImportExcel = async (file: File) => {
    try {
      const rawRows = await parseExcelObjects(file);
      if (rawRows.length === 0) {
        pushToast('File Excel kosong.', 'warning');
        return;
      }

      const itemByCode = new Map<string, string>();
      allItems.forEach((it) => {
        const ex = normalizeItemCodeExact(it.itemCode);
        const ls = normalizeItemCodeLoose(it.itemCode);
        if (ex) itemByCode.set(ex, it.itemCode);
        if (ls && !itemByCode.has(ls)) itemByCode.set(ls, it.itemCode);
      });

      const importedRules: TargetGmRule[] = [];
      for (let i = 0; i < rawRows.length; i++) {
        const raw = rawRows[i];
        const gmPct = parseGmPctCell(
          pickExcelCell(raw, [
            'Target GM%',
            'Target GM %',
            'Target GM',
            'GM% Target',
            'GM Target',
            'Target Margin %',
            'Target Margin',
            'GM%',
          ])
        );
        if (gmPct === null) continue;

        const explicitLevel = parseImportLevel(
          pickExcelCell(raw, ['Level', 'Dimensi', 'Tipe', 'Scope'])
        );

        let resolvedLevel: HierarchyLevel | null = explicitLevel;
        let targetVal = String(
          pickExcelCell(raw, ['Target', 'Value', 'Nilai', 'Nama']) ?? ''
        ).trim();

        if (!resolvedLevel) {
          const itemCell = pickExcelCell(raw, ['Item Code', 'SKU', 'Kode Item', 'Kode']);
          const subcatCell = pickExcelCell(raw, ['Subcategory', 'Subcat']);
          const catCell = pickExcelCell(raw, ['Category', 'Cat']);
          const subdeptCell = pickExcelCell(raw, ['Subdept', 'Sub Dept']);
          const deptCell = pickExcelCell(raw, ['Dept', 'Department']);

          if (itemCell !== undefined) {
            resolvedLevel = 'itemCode';
            targetVal = targetVal || String(itemCell).trim();
          } else if (subcatCell !== undefined) {
            resolvedLevel = 'subcategory';
            targetVal = targetVal || String(subcatCell).trim();
          } else if (catCell !== undefined) {
            resolvedLevel = 'category';
            targetVal = targetVal || String(catCell).trim();
          } else if (subdeptCell !== undefined) {
            resolvedLevel = 'subdept';
            targetVal = targetVal || String(subdeptCell).trim();
          } else if (deptCell !== undefined) {
            resolvedLevel = 'dept';
            targetVal = targetVal || String(deptCell).trim();
          }
        }

        if (!resolvedLevel || !targetVal) continue;
        if (resolvedLevel === 'itemCode') {
          const canonical =
            itemByCode.get(normalizeItemCodeExact(targetVal)) ??
            itemByCode.get(normalizeItemCodeLoose(targetVal));
          if (canonical) targetVal = canonical;
        }

        importedRules.push({
          id: `tgm-imp-${Date.now()}-${i}`,
          level: resolvedLevel,
          value: targetVal,
          targetGmPct: gmPct,
        });
      }

      if (importedRules.length === 0) {
        pushToast(
          'Tidak ditemukan baris valid pada file Excel. Pastikan kolom Level/Target (atau Item Code) dan Target GM% terisi.',
          'warning'
        );
        return;
      }

      const importedKeys = new Set(
        importedRules.map((r) => `${r.level}::${normalizeRuleKey(r.level, r.value)}`)
      );
      const importedLooseItems = new Set(
        importedRules
          .filter((r) => r.level === 'itemCode')
          .map((r) => normalizeItemCodeLoose(extractRuleItemCode(r.value)))
          .filter(Boolean)
      );

      const mergedRules = [
        ...importedRules,
        ...rules.filter((r) => {
          const key = `${r.level}::${normalizeRuleKey(r.level, r.value)}`;
          if (importedKeys.has(key)) return false;
          if (r.level === 'itemCode') {
            const ls = normalizeItemCodeLoose(extractRuleItemCode(r.value));
            if (ls && importedLooseItems.has(ls)) return false;
          }
          return true;
        }),
      ];

      setRules(mergedRules);
      writeMasterTargetGmConfig({ targetGmTotalPct, rules: mergedRules });
      setIsDirty(false);
      pushToast(
        `Import Target GM% berhasil: ${importedRules.length} aturan diterapkan & langsung tersinkron ke Simulasi Harga.`,
        'success'
      );
    } catch (err) {
      pushToast(
        `Gagal membaca file Excel: ${err instanceof Error ? err.message : 'Format tidak valid'}`,
        'warning'
      );
    }
  };

  const handleExportExcel = () => {
    // 1. Subcategory sheet: setiap Subcategory otomatis terisi Target GM% dari aturan spesifik atau mengikuti tier di atasnya
    //    (Subcategory -> Category -> Subdept -> Dept -> Target Umum)
    const subcatBucket = new Map<
      string,
      {
        dept: string;
        subdept: string;
        category: string;
        subcategory: string;
        skuCount: number;
      }
    >();
    filteredItems.forEach((it) => {
      const key = `${it.dept}||${it.subdept}||${it.category}||${it.subcategory}`;
      const existing = subcatBucket.get(key);
      if (existing) {
        existing.skuCount += 1;
      } else {
        subcatBucket.set(key, {
          dept: it.dept,
          subdept: it.subdept,
          category: it.category,
          subcategory: it.subcategory,
          skuCount: 1,
        });
      }
    });

    const subcategoryRows = Array.from(subcatBucket.values())
      .sort(
        (a, b) =>
          a.dept.localeCompare(b.dept) ||
          a.subdept.localeCompare(b.subdept) ||
          a.category.localeCompare(b.category) ||
          a.subcategory.localeCompare(b.subcategory)
      )
      .map((sc) => {
        const directSubcat = getDirectRule('subcategory', sc.subcategory);
        const directCat = getDirectRule('category', sc.category);
        const directSubdept = getDirectRule('subdept', sc.subdept);
        const directDept = getDirectRule('dept', sc.dept);

        let effectiveGmPct = targetGmTotalPct;
        let sumber = 'Target Umum';
        let status = 'Ikut Tier Atas (Target Umum)';

        if (directSubcat) {
          effectiveGmPct = directSubcat.targetGmPct;
          sumber = `Subcategory: ${sc.subcategory}`;
          status = 'Spesifik Subcategory';
        } else if (directCat) {
          effectiveGmPct = directCat.targetGmPct;
          sumber = `Category: ${sc.category}`;
          status = 'Ikut Tier Atas (Category)';
        } else if (directSubdept) {
          effectiveGmPct = directSubdept.targetGmPct;
          sumber = `Subdept: ${sc.subdept}`;
          status = 'Ikut Tier Atas (Subdept)';
        } else if (directDept) {
          effectiveGmPct = directDept.targetGmPct;
          sumber = `Dept: ${sc.dept}`;
          status = 'Ikut Tier Atas (Dept)';
        }

        return {
          Level: 'Subcategory',
          Dept: sc.dept,
          Subdept: sc.subdept,
          Category: sc.category,
          Subcategory: sc.subcategory,
          'Jumlah SKU': sc.skuCount,
          'Target GM%': Number(effectiveGmPct.toFixed(2)),
          'Status Target': status,
          'Sumber Target': sumber,
        };
      });

    // 2. Detail Item sheet: setiap Item otomatis terisi Target GM% (Item -> Subcategory -> Category -> Subdept -> Dept -> Product Role -> Target Umum)
    const itemRows = filteredItems.map((it) => ({
      Dept: it.dept,
      Subdept: it.subdept,
      Category: it.category,
      Subcategory: it.subcategory,
      'Item Code': it.itemCode,
      'Item Name': it.itemName,
      Tag: it.tagProduct,
      'Product Role': it.productRole,
      HPP: Math.round(it.hpp),
      'H.Jual Act': Math.round(it.actualHargaJual),
      'GM% Act': Number(it.actualGmPct.toFixed(2)),
      'Target GM%': Number(it.targetGmPct.toFixed(2)),
      'Status Target': it.hasDirectItemRule
        ? 'Spesifik Item'
        : `Ikut Tier Atas (${it.sumberTarget})`,
      'Sumber Target': it.sumberTarget,
      'Est. HJ.Suggest': it.suggestedHarga,
    }));

    // 3. Explicit custom rules sheet (format import ulang)
    const customRulesRows = rules
      .filter((r) => ['dept', 'subdept', 'category', 'subcategory', 'itemCode'].includes(r.level))
      .map((r) => ({
        Level:
          r.level === 'itemCode'
            ? 'Item'
            : r.level === 'subcategory'
              ? 'Subcategory'
              : r.level === 'category'
                ? 'Category'
                : r.level === 'subdept'
                  ? 'Subdept'
                  : 'Dept',
        Target: r.value,
        'Target GM%': r.targetGmPct,
      }));

    void exportWorkbookXLSX('Master_Target_GM.xlsx', [
      { name: 'Target GM% Subcategory', rows: subcategoryRows },
      { name: 'Detail Item Target GM%', rows: itemRows },
      { name: 'Aturan Target GM%', rows: customRulesRows },
    ]);
  };

  const hasAnyFilter =
    selectedDepts.length > 0 ||
    selectedSubdepts.length > 0 ||
    selectedCategories.length > 0 ||
    selectedSubcategories.length > 0 ||
    selectedRuleStatuses.length > 0 ||
    selectedItems.length > 0 ||
    searchQuery.trim().length > 0;

  const resetAllFilters = () => {
    setSelectedDepts([]);
    setSelectedSubdepts([]);
    setSelectedCategories([]);
    setSelectedSubcategories([]);
    setSelectedRuleStatuses([]);
    setSelectedItems([]);
    setSearchQuery('');
    setPage(1);
  };

  const formatPillLabel = (
    label: string,
    shortLabel: string,
    selected: string[],
    formatSingle?: (v: string) => string
  ) => {
    if (selected.length === 0) return `${label}: Semua`;
    if (selected.length === 1) {
      const text = formatSingle ? formatSingle(selected[0]) : selected[0];
      return `${shortLabel}: ${text.length > 18 ? `${text.slice(0, 18)}…` : text}`;
    }
    return `${shortLabel} (${selected.length})`;
  };

  return (
    <div className="space-y-5 animate-fade-in">
      {/* Header Card */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-xs space-y-3">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h1 className="font-display text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight flex items-center gap-2">
                <Percent className="w-5 h-5 text-[#7A6A22] dark:text-[#F9A602]" />
                Target GM%
              </h1>
              <span className="px-2.5 py-0.5 rounded-full bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[11px] font-semibold text-[#5C4E0E] dark:text-indigo-300 font-mono-num">
                {filteredItems.length.toLocaleString('id-ID')} SKU Aktif
              </span>
              {isDirty && (
                <span className="text-[11px] font-semibold text-amber-700 dark:text-amber-400">
                  • Belum disimpan
                </span>
              )}
            </div>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
              Atur Target GM% berjenjang dari <strong>Dept › Subdept › Category › Subcategory › Item</strong>. Prioritas aturan paling spesifik (Item → Subcat → Cat → Subdept → Dept → Product Role → Default) otomatis dipakai di Simulasi Harga.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {/* Fallback Default GM% */}
            <div className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs">
              <span className="font-semibold text-[#7A6A22] dark:text-slate-300">Default GM%:</span>
              <input
                type="number"
                min={1}
                max={95}
                step={0.5}
                value={targetGmTotalPct}
                onChange={(e) => {
                  setTargetGmTotalPct(Math.max(1, Math.min(95, Number(e.target.value) || 30)));
                  setIsDirty(true);
                }}
                className="w-14 px-1.5 py-0.5 rounded border border-[#DDD5B8] dark:border-slate-600 bg-white dark:bg-slate-900 text-right font-mono-num font-bold text-[#5C4E0E] dark:text-white"
              />
              <span className="font-bold text-[#5C4E0E] dark:text-slate-300">%</span>
            </div>

            {canImport && (
              <>
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) void handleImportExcel(f);
                    e.target.value = '';
                  }}
                />
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl bg-[#5E5CE6] hover:bg-indigo-700 text-white text-xs font-bold shadow-xs transition-colors"
                >
                  <Upload className="w-3.5 h-3.5" />
                  Import Excel
                </button>
                <button
                  type="button"
                  onClick={handleDownloadTemplate}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors"
                >
                  <Download className="w-3.5 h-3.5" />
                  Template
                </button>
              </>
            )}

            {canExport && (
              <button
                type="button"
                onClick={handleExportExcel}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 text-xs font-medium text-[#7A6A22] dark:text-slate-300 transition-colors"
              >
                <Download className="w-3.5 h-3.5" />
                Export
              </button>
            )}

            <button
              type="button"
              onClick={handleSave}
              className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold shadow-xs transition-colors"
            >
              <Save className="w-3.5 h-3.5" />
              Simpan
            </button>
          </div>
        </div>

        {/* Rule Summary Chips */}
        <div className="flex flex-wrap items-center gap-2 pt-1 border-t border-[#E8E2CC]/70 dark:border-slate-800 text-[11px]">
          <span className="font-semibold text-[#7A6A22] dark:text-slate-400">Aturan Aktif:</span>
          {(
            [
              { label: 'Dept', count: ruleCounts.dept, cls: LEVEL_BADGE.dept.cls },
              { label: 'Subdept', count: ruleCounts.subdept, cls: LEVEL_BADGE.subdept.cls },
              { label: 'Category', count: ruleCounts.category, cls: LEVEL_BADGE.category.cls },
              { label: 'Subcategory', count: ruleCounts.subcategory, cls: LEVEL_BADGE.subcategory.cls },
              { label: 'Item', count: ruleCounts.itemCode, cls: LEVEL_BADGE.itemCode.cls },
            ] as const
          ).map((b) => (
            <span
              key={b.label}
              className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full border font-semibold font-mono-num ${b.cls}`}
            >
              {b.label}: {b.count}
            </span>
          ))}
        </div>
      </div>

      {/* Main Card: Filter Bar + Expandable Hierarchy Table */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 shadow-xs space-y-3">
        {/* Standardized Excel-Style Filter Bar (AGENTS.md mandatory standard) */}
        <div className="flex flex-wrap items-center justify-between gap-2 py-2 px-3 rounded-xl bg-[#FDF9EC]/80 dark:bg-slate-800/40 border border-[#E8E2CC] dark:border-slate-800">
          <div className="flex flex-wrap items-center gap-1.5 text-xs">
            <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-500 dark:text-slate-400 mr-1">
              <Filter className="w-3 h-3 text-[#5E5CE6]" />
              Filter:
            </span>

            {(
              [
                {
                  key: 'dept' as FilterDim,
                  label: 'Dept',
                  shortLabel: 'Dept',
                  selected: selectedDepts,
                  options: deptOptions,
                  onApply: (vals: string[], isAll: boolean) => {
                    setSelectedDepts(isAll ? [] : vals);
                    setSelectedSubdepts([]);
                    setSelectedCategories([]);
                    setSelectedSubcategories([]);
                    setSelectedItems([]);
                    setPage(1);
                  },
                },
                {
                  key: 'subdept' as FilterDim,
                  label: 'Subdept',
                  shortLabel: 'Subdept',
                  selected: selectedSubdepts,
                  options: subdeptOptions,
                  onApply: (vals: string[], isAll: boolean) => {
                    setSelectedSubdepts(isAll ? [] : vals);
                    setSelectedCategories([]);
                    setSelectedSubcategories([]);
                    setSelectedItems([]);
                    setPage(1);
                  },
                },
                {
                  key: 'category' as FilterDim,
                  label: 'Category',
                  shortLabel: 'Cat',
                  selected: selectedCategories,
                  options: categoryOptions,
                  onApply: (vals: string[], isAll: boolean) => {
                    setSelectedCategories(isAll ? [] : vals);
                    setSelectedSubcategories([]);
                    setSelectedItems([]);
                    setPage(1);
                  },
                },
                {
                  key: 'subcategory' as FilterDim,
                  label: 'Subcategory',
                  shortLabel: 'Subcat',
                  selected: selectedSubcategories,
                  options: subcategoryOptions,
                  onApply: (vals: string[], isAll: boolean) => {
                    setSelectedSubcategories(isAll ? [] : vals);
                    setSelectedItems([]);
                    setPage(1);
                  },
                },
                {
                  key: 'ruleStatus' as FilterDim,
                  label: 'Status',
                  shortLabel: 'Status',
                  selected: selectedRuleStatuses,
                  options: ruleStatusOptions,
                  formatSingle: (v: string) =>
                    v === 'custom' ? 'Custom Hierarki/Item' : 'Default / Role',
                  onApply: (vals: string[], isAll: boolean) => {
                    setSelectedRuleStatuses(isAll ? [] : vals);
                    setPage(1);
                  },
                },
                {
                  key: 'item' as FilterDim,
                  label: 'Item',
                  shortLabel: 'Item',
                  selected: selectedItems,
                  options: itemFilterOptions,
                  onApply: (vals: string[], isAll: boolean) => {
                    setSelectedItems(isAll ? [] : vals);
                    setPage(1);
                  },
                },
              ] as const
            ).map((f) => {
              const isActive = f.selected.length > 0 || openFilter === f.key;
              return (
                <div key={f.key} className="relative">
                  <button
                    ref={filterTriggerRefs[f.key]}
                    type="button"
                    onClick={() => setOpenFilter((prev) => (prev === f.key ? null : f.key))}
                    className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-xl border text-[11px] transition-colors whitespace-nowrap ${
                      isActive
                        ? 'border-[#5E5CE6] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300 font-semibold'
                        : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-600'
                    }`}
                  >
                    <span>
                      {formatPillLabel(
                        f.label,
                        f.shortLabel,
                        f.selected,
                        'formatSingle' in f ? f.formatSingle : undefined
                      )}
                    </span>
                    <ChevronDown className="w-3 h-3 opacity-70" />
                  </button>

                  {openFilter === f.key && (
                    <ExcelFilterPopover
                      options={f.options}
                      selectedValues={f.selected}
                      emptyMeansAll
                      onApply={(nextVals, isAll) => {
                        f.onApply(nextVals, isAll);
                        setOpenFilter(null);
                      }}
                      onCancel={() => setOpenFilter(null)}
                      searchPlaceholder={`Cari ${f.label}...`}
                      ignoreOutsideRef={filterTriggerRefs[f.key]}
                      widthClass={f.key === 'item' ? 'w-80' : 'w-72'}
                    />
                  )}
                </div>
              );
            })}

            {hasAnyFilter && (
              <button
                type="button"
                onClick={resetAllFilters}
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#5E5CE6] hover:underline"
              >
                <RotateCcw className="w-3 h-3" />
                Reset Filter
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              onClick={handleExpandAll}
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200"
            >
              <ChevronsUpDown className="w-3 h-3" />
              Expand All
            </button>
            <button
              type="button"
              onClick={handleCollapseAll}
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 text-[11px] font-semibold text-[#5C4E0E] dark:text-slate-200"
            >
              <ChevronsDownUp className="w-3 h-3" />
              Collapse All
            </button>

            <div className="relative">
              <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => {
                  setSearchQuery(e.target.value);
                  setPage(1);
                }}
                placeholder="Cari dept / subcat / item..."
                className="pl-8 pr-3 py-1 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs text-[#5C4E0E] dark:text-slate-100 w-48"
              />
            </div>
          </div>
        </div>

        {/* Expandable Hierarchy Table */}
        <div className="overflow-auto max-h-[65vh] rounded-xl border border-[#E8E2CC] dark:border-slate-800">
          <table className="w-full text-[11px] border-separate border-spacing-0">
            <thead>
              <tr className="bg-[#DDD5B8] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-bold">
                <th className="sticky top-0 left-0 z-30 min-w-[340px] bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-3 py-2.5 text-left whitespace-nowrap">
                  Dept › Subdept › Category › Subcategory › Item
                </th>
                <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2.5 text-left whitespace-nowrap">
                  Tag / Role
                </th>
                <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2.5 text-right whitespace-nowrap">
                  HPP
                </th>
                <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2.5 text-right whitespace-nowrap">
                  H.Jual Act
                </th>
                <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2.5 text-right whitespace-nowrap">
                  GM% Act
                </th>
                <th className="sticky top-0 z-20 bg-[#E8E2CC] dark:bg-slate-800/95 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2.5 text-right whitespace-nowrap">
                  Target GM%
                </th>
                <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2.5 text-left whitespace-nowrap">
                  Sumber Target
                </th>
                <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-r border-[#C9BE98] dark:border-slate-700 px-2.5 py-2.5 text-right whitespace-nowrap">
                  Est. HJ.Suggest
                </th>
                <th className="sticky top-0 z-20 bg-[#DDD5B8] dark:bg-slate-800 border-b border-[#C9BE98] dark:border-slate-700 px-2.5 py-2.5 text-right whitespace-nowrap">
                  Gap
                </th>
              </tr>
            </thead>
            <tbody>
              {pagedRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={9}
                    className="py-10 text-center text-[#7A6A22] dark:text-slate-400"
                  >
                    Tidak ada data produk aktif yang cocok dengan filter.
                  </td>
                </tr>
              ) : (
                pagedRows.map((node) => {
                  const badge = LEVEL_BADGE[node.level];
                  const isCustom = node.directRulePct !== null;
                  const gap = node.avgActualGmPct - node.effectiveTargetGmPct;
                  const rowBg =
                    node.depth === 0
                      ? 'bg-[#FAF5E4]/80 dark:bg-slate-800/75 font-bold'
                      : node.depth === 1
                        ? 'bg-[#FDF9EC]/80 dark:bg-slate-800/45 font-semibold'
                        : node.depth === 2
                          ? 'bg-white dark:bg-slate-900/95 font-medium'
                          : node.depth === 3
                            ? 'bg-white dark:bg-slate-900'
                            : 'bg-white dark:bg-slate-900/80';

                  return (
                    <tr
                      key={node.nodeKey}
                      className={`${rowBg} hover:bg-[#FDF9EC] dark:hover:bg-slate-800/70`}
                    >
                      <td
                        className={`sticky left-0 z-10 border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 ${
                          node.depth === 0
                            ? 'bg-[#FAF5E4] dark:bg-slate-800'
                            : node.depth === 1
                              ? 'bg-[#FDF9EC] dark:bg-slate-800/90'
                              : 'bg-white dark:bg-slate-900'
                        }`}
                      >
                        <div
                          className="flex items-center gap-1.5"
                          style={{ paddingLeft: `${node.depth * 18}px` }}
                        >
                          {node.hasChildren ? (
                            <button
                              type="button"
                              onClick={() => handleToggleNode(node.nodeKey)}
                              className="p-0.5 rounded hover:bg-[#DDD5B8]/70 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-300 shrink-0"
                            >
                              {node.isExpanded ? (
                                <ChevronDown className="w-3.5 h-3.5" />
                              ) : (
                                <ChevronRight className="w-3.5 h-3.5" />
                              )}
                            </button>
                          ) : (
                            <span className="w-4 shrink-0" />
                          )}

                          <span
                            className={`inline-flex items-center px-1.5 py-0 rounded border text-[9px] font-bold shrink-0 ${badge.cls}`}
                          >
                            {badge.label}
                          </span>

                          {node.hasChildren ? (
                            <button
                              type="button"
                              onClick={() => handleToggleNode(node.nodeKey)}
                              className="text-left text-[#5C4E0E] dark:text-white truncate hover:underline"
                              title={node.label}
                            >
                              {node.label}
                            </button>
                          ) : (
                            <div className="min-w-0 flex items-center gap-1.5">
                              <span className="font-mono-num font-bold text-[#5C4E0E] dark:text-amber-300 shrink-0">
                                {node.label}
                              </span>
                              <span
                                className="text-[#5C4E0E] dark:text-slate-200 truncate max-w-[260px]"
                                title={node.subLabel}
                              >
                                {node.subLabel}
                              </span>
                            </div>
                          )}

                          {node.level !== 'itemCode' && (
                            <span className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 shrink-0">
                              ({node.skuCount.toLocaleString('id-ID')} SKU)
                            </span>
                          )}
                        </div>
                      </td>

                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 whitespace-nowrap">
                        {node.level === 'itemCode' ? (
                          <div className="flex items-center gap-1">
                            <span className="px-1.5 py-0.5 rounded bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[10px] font-bold text-[#5C4E0E] dark:text-slate-200">
                              {node.tagProduct}
                            </span>
                            <span className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                              {node.productRole}
                            </span>
                          </div>
                        ) : (
                          <span className="text-slate-400 dark:text-slate-500 font-mono-num">
                            {node.skuCount.toLocaleString('id-ID')} item
                          </span>
                        )}
                      </td>

                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num whitespace-nowrap text-[#7A6A22] dark:text-slate-300">
                        {node.level === 'itemCode' ? formatIDR(node.hpp ?? 0) : '-'}
                      </td>

                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num whitespace-nowrap text-[#5C4E0E] dark:text-slate-200">
                        {node.level === 'itemCode' ? formatIDR(node.actualHargaJual ?? 0) : '-'}
                      </td>

                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num whitespace-nowrap">
                        {formatPercent(node.avgActualGmPct, false, 1)}
                      </td>

                      {/* Editable Target GM% on EVERY hierarchy level */}
                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2 py-1 text-right font-mono-num whitespace-nowrap bg-[#FAF5E4]/35 dark:bg-slate-800/30">
                        <div className="inline-flex items-center justify-end gap-1">
                          <input
                            type="number"
                            min={1}
                            max={95}
                            step={0.5}
                            value={isCustom ? node.directRulePct ?? '' : ''}
                            placeholder={node.effectiveTargetGmPct.toFixed(1)}
                            onChange={(e) => {
                              const raw = e.target.value;
                              if (raw === '') {
                                clearDirectRule(node.level, node.ruleValue);
                              } else {
                                const num = Number(raw);
                                if (Number.isFinite(num) && num > 0) {
                                  upsertDirectRule(node.level, node.ruleValue, num);
                                }
                              }
                            }}
                            title={
                              isCustom
                                ? `Aturan Custom aktif (${node.directRulePct}%). Kosongkan atau klik × untuk mengikuti induk.`
                                : `Mengikuti ${node.targetSourceLabel} (${node.effectiveTargetGmPct.toFixed(1)}%). Ketik angka untuk set aturan khusus level ini.`
                            }
                            className={`w-16 px-1.5 py-0.5 rounded text-right font-mono-num text-xs focus:outline-none focus:ring-1 ${
                              isCustom
                                ? 'border border-[#5E5CE6] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-200 font-bold focus:ring-[#5E5CE6]'
                                : 'border border-[#DDD5B8] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 placeholder:text-[#7A6A22]/75 dark:placeholder:text-slate-400 focus:ring-[#7A6A22]'
                            }`}
                          />
                          <span className="text-[10px] font-semibold text-[#7A6A22] dark:text-slate-400">
                            %
                          </span>
                          {isCustom ? (
                            <button
                              type="button"
                              onClick={() => clearDirectRule(node.level, node.ruleValue)}
                              title="Hapus aturan custom (kembali warisan induk)"
                              className="p-0.5 rounded text-rose-500 hover:bg-rose-50 dark:hover:bg-rose-950/40"
                            >
                              <X className="w-3 h-3" />
                            </button>
                          ) : (
                            <span className="w-4" />
                          )}
                        </div>
                      </td>

                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 whitespace-nowrap">
                        <span
                          className={`inline-block px-2 py-0.5 rounded-full text-[10px] font-semibold ${
                            isCustom
                              ? 'bg-indigo-50 text-[#5E5CE6] dark:bg-indigo-950/60 dark:text-indigo-300'
                              : 'bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-400'
                          }`}
                        >
                          {node.targetSourceLabel}
                        </span>
                      </td>

                      <td className="border-b border-r border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num font-bold whitespace-nowrap text-[#5C4E0E] dark:text-amber-300">
                        {node.level === 'itemCode' ? formatIDR(node.suggestedHarga ?? 0) : '-'}
                      </td>

                      <td
                        className={`border-b border-[#E8E2CC] dark:border-slate-800 px-2.5 py-1.5 text-right font-mono-num font-semibold whitespace-nowrap ${
                          gap >= -0.05
                            ? 'text-emerald-700 dark:text-emerald-400'
                            : 'text-rose-600 dark:text-rose-400'
                        }`}
                      >
                        {gap >= 0 ? '+' : ''}
                        {gap.toFixed(1)} pt
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>

        <ModuleTablePagination
          currentPage={page}
          totalItems={visibleRows.length}
          pageSize={pageSize}
          pageSizeOptions={[50, 100, 250, 500]}
          onPageChange={setPage}
          onPageSizeChange={(sz) => {
            setPageSize(sz);
            setPage(1);
          }}
          unitLabel="baris hierarki"
        />
      </div>
    </div>
  );
};
