import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Download,
  Edit3,
  Layers,
  Percent,
  Plus,
  Save,
  Search,
  SlidersHorizontal,
  Sparkles,
  Trash2,
  TrendingUp,
  Upload,
  X,
} from 'lucide-react';
import {
  exportWorkbookXLSX,
  parseExcelObjects,
  parseFlexibleNumber,
} from '../../utils/promoMerchEngine';
import { normalizeItemCodeExact, normalizeItemCodeLoose } from '../../utils/gmMetrics';
import { formatIDR } from '../../utils/formatters';
import {
  DEFAULT_WHOLESALE_STANDARD_DISCOUNTS,
  WHOLESALE_RULE_LEVEL_LABELS,
  WHOLESALE_RULE_PRIORITY,
  WHOLESALE_TIERS,
  WholesaleDiscounts,
  WholesaleItemInput,
  WholesalePricingConfig,
  WholesaleRuleLevel,
  WholesaleSpecialRule,
  WholesaleTierConfigMap,
  WholesaleTierKey,
  buildMasterWholesalePriceLookup,
  clampDiscountPct,
  clampMarkupPct,
  clampMinQty,
  computeUnitGmPct,
  createDefaultTierConfigMap,
  createHybridPresetUnder100Over100,
  detectTierConflict,
  getEffectiveTierConfigsForRule,
  inferRuleModeFromTierConfigs,
  lookupMasterWholesalePrice,
  roundToNearest500,
  saveWholesalePricingConfig,
  tierQualifiesForMinQty,
} from '../../utils/wholesalePricing';

export type WholesaleSchemeModalTab = 'hybrid' | 'range_discount' | 'above_wholesale';

export interface WholesaleSchemeModalProps {
  isOpen: boolean;
  initialTab?: WholesaleSchemeModalTab;
  config: WholesalePricingConfig;
  items: WholesaleItemInput[];
  masterWholesaleLookup: ReturnType<typeof buildMasterWholesalePriceLookup>;
  onClose: () => void;
  onSaved: (saved: WholesalePricingConfig) => void;
  pushToast: (msg: string, type?: 'success' | 'info' | 'warning') => void;
}

const LEVEL_BADGE_STYLES: Record<WholesaleRuleLevel, string> = {
  item: 'bg-indigo-100 text-indigo-800 dark:bg-indigo-950/70 dark:text-indigo-300 border-indigo-200 dark:border-indigo-800',
  subcategory:
    'bg-violet-100 text-violet-800 dark:bg-violet-950/70 dark:text-violet-300 border-violet-200 dark:border-violet-800',
  category:
    'bg-amber-100 text-amber-800 dark:bg-amber-950/70 dark:text-amber-300 border-amber-200 dark:border-amber-800',
  subdept:
    'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/70 dark:text-emerald-300 border-emerald-200 dark:border-emerald-800',
  dept: 'bg-sky-100 text-sky-800 dark:bg-sky-950/70 dark:text-sky-300 border-sky-200 dark:border-sky-800',
};

const RULE_LEVEL_ORDER: WholesaleRuleLevel[] = ['dept', 'subdept', 'category', 'subcategory', 'item'];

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

function parseRuleLevelText(raw: unknown): WholesaleRuleLevel | null {
  const txt = String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/[\s_-]+/g, '');
  if (!txt) return null;
  if (
    txt === 'item' ||
    txt === 'itemcode' ||
    txt === 'itemcodename' ||
    txt === 'sku' ||
    txt === 'produk'
  ) {
    return 'item';
  }
  if (txt === 'subcategory' || txt === 'subcat' || txt === 'subkategori') return 'subcategory';
  if (txt === 'category' || txt === 'cat' || txt === 'kategori') return 'category';
  if (txt === 'subdept' || txt === 'subdepartment') return 'subdept';
  if (txt === 'dept' || txt === 'department') return 'dept';
  return null;
}

export const WholesaleSchemeModal: React.FC<WholesaleSchemeModalProps> = ({
  isOpen,
  initialTab = 'range_discount',
  config,
  items,
  masterWholesaleLookup,
  onClose,
  onSaved,
  pushToast,
}) => {
  const [modalTab, setModalTab] = useState<WholesaleSchemeModalTab>(initialTab);
  const [draftConfig, setDraftConfig] = useState<WholesalePricingConfig>(config);
  const [isSavingConfig, setIsSavingConfig] = useState(false);

  const [editingRuleId, setEditingRuleId] = useState<string | null>(null);
  const [ruleLevel, setRuleLevel] = useState<WholesaleRuleLevel>('dept');
  const [ruleValue, setRuleValue] = useState('');
  const [ruleLabel, setRuleLabel] = useState('');
  const [ruleNote, setRuleNote] = useState('');
  const [ruleDiscounts, setRuleDiscounts] = useState<WholesaleDiscounts>(() => ({
    ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS,
  }));
  const [ruleMarkupPct, setRuleMarkupPct] = useState<number>(5);
  const [ruleMinQty, setRuleMinQty] = useState<number>(100);
  const [ruleTierConfigs, setRuleTierConfigs] = useState<WholesaleTierConfigMap>(() =>
    createHybridPresetUnder100Over100()
  );
  const [targetSearch, setTargetSearch] = useState('');
  const [showTargetDropdown, setShowTargetDropdown] = useState(false);

  const targetPickerRef = useRef<HTMLDivElement | null>(null);
  const rangeImportInputRef = useRef<HTMLInputElement | null>(null);
  const markupImportInputRef = useRef<HTMLInputElement | null>(null);

  const resetRuleForm = () => {
    setEditingRuleId(null);
    setRuleValue('');
    setRuleLabel('');
    setRuleNote('');
    setTargetSearch('');
    setShowTargetDropdown(false);
    setRuleDiscounts({ ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS });
    setRuleMarkupPct(5);
    setRuleMinQty(100);
    setRuleTierConfigs(createHybridPresetUnder100Over100());
  };

  // Re-initialize draft when modal opens
  useEffect(() => {
    if (!isOpen) return;
    setDraftConfig({
      standardDiscounts: { ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS },
      specialRules: config.specialRules.map((r) => ({
        ...r,
        discounts: { ...r.discounts },
        ...(r.tierConfigs ? { tierConfigs: { ...r.tierConfigs } } : {}),
      })),
      updatedAtISO: config.updatedAtISO,
    });
    setModalTab(initialTab);
    setRuleLevel('dept');
    resetRuleForm();
  }, [isOpen, initialTab, config]);

  useEffect(() => {
    if (!showTargetDropdown) return;
    const onDown = (e: MouseEvent) => {
      if (targetPickerRef.current && !targetPickerRef.current.contains(e.target as Node)) {
        setShowTargetDropdown(false);
      }
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, [showTargetDropdown]);

  const itemLookupByCode = useMemo(() => {
    const map = new Map<string, WholesaleItemInput>();
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      const exact = normalizeItemCodeExact(it.itemCode);
      const loose = normalizeItemCodeLoose(it.itemCode);
      if (exact) map.set(exact, it);
      if (loose && !map.has(loose)) map.set(loose, it);
    }
    return map;
  }, [items]);

  const specialTargetOptions = useMemo<
    Array<{ value: string; label: string; meta?: string; masterGrs?: number; sellPrice?: number }>
  >(() => {
    if (ruleLevel === 'item') {
      return items.map((it) => {
        const grs = lookupMasterWholesalePrice(it.itemCode, masterWholesaleLookup);
        return {
          value: it.itemCode,
          label: `${it.itemCode} — ${it.itemName}`,
          meta: grs > 0 ? `H.Grs ${formatIDR(grs)}` : `${it.dept} › ${it.subcategory}`,
          masterGrs: grs,
          sellPrice: it.sellPrice,
        };
      });
    }
    const unique = new Map<string, number>();
    items.forEach((it) => {
      const val = (it[ruleLevel] || '').trim();
      if (!val) return;
      unique.set(val, (unique.get(val) ?? 0) + 1);
    });
    return Array.from(unique.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([v, cnt]) => ({ value: v, label: v, meta: `${cnt} SKU` }));
  }, [items, ruleLevel, masterWholesaleLookup]);

  const filteredTargetOptions = useMemo(() => {
    const q = targetSearch.trim().toLowerCase();
    const list = q
      ? specialTargetOptions.filter(
          (o) =>
            o.value.toLowerCase().includes(q) ||
            o.label.toLowerCase().includes(q) ||
            (o.meta && o.meta.toLowerCase().includes(q))
        )
      : specialTargetOptions;
    return list.slice(0, 120);
  }, [specialTargetOptions, targetSearch]);

  const draftAllSortedRules = useMemo(() => {
    const prioIndex = (lvl: WholesaleRuleLevel) => WHOLESALE_RULE_PRIORITY.indexOf(lvl);
    return [...draftConfig.specialRules].sort((a, b) => {
      const diff = prioIndex(a.level) - prioIndex(b.level);
      if (diff !== 0) return diff;
      return a.label.localeCompare(b.label);
    });
  }, [draftConfig.specialRules]);

  const draftHybridCount = useMemo(
    () => draftConfig.specialRules.filter((r) => r.mode === 'hybrid').length,
    [draftConfig.specialRules]
  );

  const draftRangeDiscountRules = useMemo(
    () => draftAllSortedRules.filter((r) => r.mode !== 'markup_from_wholesale' && r.mode !== 'hybrid'),
    [draftAllSortedRules]
  );

  const draftMarkupRules = useMemo(
    () => draftAllSortedRules.filter((r) => r.mode === 'markup_from_wholesale'),
    [draftAllSortedRules]
  );

  // Build incoming tierConfigMap from whichever tab is currently active
  const currentIncomingTierConfigs = useMemo<WholesaleTierConfigMap>(() => {
    if (modalTab === 'hybrid') return ruleTierConfigs;
    const out = {} as WholesaleTierConfigMap;
    if (modalTab === 'above_wholesale') {
      const mPct = clampMarkupPct(ruleMarkupPct);
      const mQty = clampMinQty(ruleMinQty);
      for (let i = 0; i < WHOLESALE_TIERS.length; i++) {
        const t = WHOLESALE_TIERS[i];
        out[t.key] = tierQualifiesForMinQty(t, mQty)
          ? { method: 'markup_from_wholesale', value: mPct }
          : { method: 'discount_pct', value: 0 };
      }
      return out;
    }
    for (let i = 0; i < WHOLESALE_TIERS.length; i++) {
      const k = WHOLESALE_TIERS[i].key;
      out[k] = { method: 'discount_pct', value: clampDiscountPct(ruleDiscounts[k]) };
    }
    return out;
  }, [modalTab, ruleTierConfigs, ruleMarkupPct, ruleMinQty, ruleDiscounts]);

  // Anti-conflict detection when target (level, value) already has a saved rule
  const conflictAnalysis = useMemo(() => {
    const cleanVal = ruleValue.trim().toLowerCase();
    if (!cleanVal) return null;
    const existing = draftConfig.specialRules.find(
      (r) =>
        r.id !== editingRuleId &&
        r.level === ruleLevel &&
        r.value.trim().toLowerCase() === cleanVal
    );
    if (!existing) return null;
    const activeKeys: WholesaleTierKey[] =
      modalTab === 'hybrid'
        ? WHOLESALE_TIERS.map((t) => t.key)
        : modalTab === 'above_wholesale'
          ? WHOLESALE_TIERS.filter((t) => tierQualifiesForMinQty(t, ruleMinQty)).map((t) => t.key)
          : WHOLESALE_TIERS.filter((t) => clampDiscountPct(ruleDiscounts[t.key]) > 0).map(
              (t) => t.key
            );
    const analysis = detectTierConflict(existing, currentIncomingTierConfigs, activeKeys);
    return {
      existing,
      ...analysis,
    };
  }, [
    ruleValue,
    ruleLevel,
    editingRuleId,
    draftConfig.specialRules,
    modalTab,
    ruleMinQty,
    ruleDiscounts,
    currentIncomingTierConfigs,
  ]);

  // Real sample SKU for Live Simulation Preview (Item selected, or first matching SKU in Dept/Subdept/Cat/Subcat)
  const previewSample = useMemo(() => {
    const cleanVal = ruleValue.trim().toLowerCase();
    let sampleItem: WholesaleItemInput | undefined;
    if (cleanVal) {
      if (ruleLevel === 'item') {
        sampleItem =
          itemLookupByCode.get(normalizeItemCodeExact(ruleValue)) ??
          itemLookupByCode.get(normalizeItemCodeLoose(ruleValue));
      } else {
        sampleItem =
          items.find(
            (it) =>
              (it[ruleLevel] || '').trim().toLowerCase() === cleanVal &&
              lookupMasterWholesalePrice(it.itemCode, masterWholesaleLookup) > 0 &&
              it.sellPrice > 0
          ) ??
          items.find(
            (it) => (it[ruleLevel] || '').trim().toLowerCase() === cleanVal && it.sellPrice > 0
          );
      }
    }
    const masterGrs = sampleItem
      ? lookupMasterWholesalePrice(sampleItem.itemCode, masterWholesaleLookup)
      : 0;
    const sellPrice = sampleItem && sampleItem.sellPrice > 0 ? sampleItem.sellPrice : 100_000;
    const hpp = sampleItem && sampleItem.hpp > 0 ? sampleItem.hpp : 65_000;
    const effectiveGrs = masterGrs > 0 ? masterGrs : 80_000;
    const isRealData = Boolean(sampleItem && sampleItem.sellPrice > 0);
    return {
      label: sampleItem ? `${sampleItem.itemCode} — ${sampleItem.itemName}` : 'Contoh Simulasi',
      sellPrice,
      hpp,
      masterGrs: effectiveGrs,
      hasRealGrs: masterGrs > 0,
      isRealData,
    };
  }, [ruleLevel, ruleValue, itemLookupByCode, items, masterWholesaleLookup]);

  // Live 6-tier simulation preview (Price rounded to nearest Rp 500 + GM%)
  const liveTierPreview = useMemo(() => {
    const effectiveTiers = conflictAnalysis
      ? conflictAnalysis.mergedTiers
      : currentIncomingTierConfigs;
    return WHOLESALE_TIERS.map((tier) => {
      const cfg = effectiveTiers[tier.key];
      let price: number;
      if (cfg.method === 'markup_from_wholesale') {
        price = roundToNearest500(previewSample.masterGrs * (1 + clampMarkupPct(cfg.value) / 100));
      } else {
        const disc = clampDiscountPct(cfg.value);
        const raw = previewSample.sellPrice * (1 - disc / 100);
        price = disc > 0 ? roundToNearest500(raw) : Math.max(0, Math.round(raw));
      }
      const gmPct = computeUnitGmPct(price, previewSample.hpp);
      return {
        tier,
        cfg,
        price,
        gmPct,
      };
    });
  }, [conflictAnalysis, currentIncomingTierConfigs, previewSample]);

  if (!isOpen) return null;

  const switchModalTab = (nextTab: WholesaleSchemeModalTab) => {
    setModalTab(nextTab);
    if (!editingRuleId) {
      if (nextTab === 'hybrid') {
        setRuleTierConfigs(createHybridPresetUnder100Over100());
      }
    }
  };

  const handleSaveRuleToDraft = () => {
    const cleanVal = ruleValue.trim();
    if (!cleanVal) {
      pushToast(`Pilih target ${WHOLESALE_RULE_LEVEL_LABELS[ruleLevel]} terlebih dahulu.`, 'warning');
      return;
    }
    const cleanLabel = ruleLabel.trim() || cleanVal;

    // Smart Anti-Conflict Merge: if same target already exists (and not editing it directly),
    // merge non-overlapping tiers into a unified Hybrid rule and update overlapping tiers cleanly.
    const finalTiers: WholesaleTierConfigMap = conflictAnalysis
      ? conflictAnalysis.mergedTiers
      : currentIncomingTierConfigs;
    const finalMode = inferRuleModeFromTierConfigs(finalTiers);

    const syncedDiscounts: WholesaleDiscounts = {
      t1_5: finalTiers.t1_5.method === 'discount_pct' ? finalTiers.t1_5.value : 0,
      t6_20: finalTiers.t6_20.method === 'discount_pct' ? finalTiers.t6_20.value : 0,
      t21_50: finalTiers.t21_50.method === 'discount_pct' ? finalTiers.t21_50.value : 0,
      t51_99: finalTiers.t51_99.method === 'discount_pct' ? finalTiers.t51_99.value : 0,
      t100_299: finalTiers.t100_299.method === 'discount_pct' ? finalTiers.t100_299.value : 0,
      t300_plus: finalTiers.t300_plus.method === 'discount_pct' ? finalTiers.t300_plus.value : 0,
    };
    const firstMarkupTier = WHOLESALE_TIERS.find(
      (t) => finalTiers[t.key].method === 'markup_from_wholesale'
    );

    const nextRule: WholesaleSpecialRule = {
      id:
        editingRuleId ??
        conflictAnalysis?.existing.id ??
        `wrule-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      level: ruleLevel,
      value: cleanVal,
      label: cleanLabel,
      mode: finalMode,
      discounts: syncedDiscounts,
      tierConfigs: finalTiers,
      ...(firstMarkupTier
        ? {
            wholesaleMarkupPct: clampMarkupPct(finalTiers[firstMarkupTier.key].value),
            minQty: firstMarkupTier.minQty,
          }
        : {}),
      note: ruleNote.trim() || conflictAnalysis?.existing.note || undefined,
    };

    const hadConflictMerge = Boolean(conflictAnalysis);
    const hadOverlap = Boolean(conflictAnalysis && conflictAnalysis.overlappingTiers.length > 0);

    setDraftConfig((prev) => {
      const normKey = `${nextRule.level}::${nextRule.value.toLowerCase()}`;
      const filtered = prev.specialRules.filter(
        (r) =>
          r.id !== editingRuleId &&
          r.id !== nextRule.id &&
          `${r.level}::${r.value.toLowerCase()}` !== normKey
      );
      return {
        ...prev,
        specialRules: [nextRule, ...filtered],
      };
    });

    if (hadConflictMerge) {
      pushToast(
        hadOverlap
          ? `Aturan "${cleanLabel}" digabung & rentang beririsan diperbarui tanpa duplikasi.`
          : `Aturan "${cleanLabel}" berhasil digabung menjadi Skema Hybrid tanpa bentrok.`,
        'info'
      );
    }
    resetRuleForm();
  };

  const handleEditRule = (rule: WholesaleSpecialRule) => {
    const tiers = getEffectiveTierConfigsForRule(rule);
    const targetTab: WholesaleSchemeModalTab =
      rule.mode === 'hybrid'
        ? 'hybrid'
        : rule.mode === 'markup_from_wholesale'
          ? 'above_wholesale'
          : 'range_discount';
    setModalTab(targetTab);
    setEditingRuleId(rule.id);
    setRuleLevel(rule.level);
    setRuleValue(rule.value);
    setRuleLabel(rule.label);
    setRuleNote(rule.note ?? '');
    setTargetSearch(rule.label);
    setRuleDiscounts({ ...rule.discounts });
    setRuleTierConfigs(tiers);
    setRuleMarkupPct(clampMarkupPct(rule.wholesaleMarkupPct ?? 5));
    setRuleMinQty(clampMinQty(rule.minQty ?? 100));
    setShowTargetDropdown(false);
  };

  const handleDeleteRule = (ruleId: string) => {
    setDraftConfig((prev) => ({
      ...prev,
      specialRules: prev.specialRules.filter((r) => r.id !== ruleId),
    }));
    if (editingRuleId === ruleId) {
      resetRuleForm();
    }
  };

  const handleDownloadRangeDiscountTemplate = () => {
    const sampleItem = items[0];
    const sampleDept = items[0]?.dept || 'FOOD';
    const sampleSubcat = items[0]?.subcategory || 'KURMA';
    void exportWorkbookXLSX('Template_Skema_Potongan_Range_Grosir.xlsx', [
      {
        name: 'Skema Potongan Range',
        rows: [
          {
            Level: 'Dept',
            Target: sampleDept,
            '1-5 (%)': 0,
            '6-20 (%)': 2,
            '21-50 (%)': 4,
            '51-99 (%)': 6,
            '100-299 (%)': 8,
            '>300 (%)': 10,
            Catatan: 'Contoh skema per Dept',
          },
          {
            Level: 'Subcategory',
            Target: sampleSubcat,
            '1-5 (%)': 0,
            '6-20 (%)': 3,
            '21-50 (%)': 5,
            '51-99 (%)': 7,
            '100-299 (%)': 9,
            '>300 (%)': 12,
            Catatan: 'Contoh skema per Subcategory',
          },
          {
            Level: 'Item',
            Target: sampleItem?.itemCode || '1006178',
            '1-5 (%)': 0,
            '6-20 (%)': 2.5,
            '21-50 (%)': 5,
            '51-99 (%)': 7.5,
            '100-299 (%)': 10,
            '>300 (%)': 12.5,
            Catatan: sampleItem?.itemName || 'Contoh skema per Item Code',
          },
        ],
      },
      {
        name: 'Panduan',
        rows: [
          {
            Kolom: 'Level',
            Wajib: 'Ya (atau kosong jika pakai kolom Item Code/SKU)',
            Keterangan: 'Isi salah satu: Dept, Subdept, Category, Subcategory, atau Item.',
          },
          {
            Kolom: 'Target',
            Wajib: 'Ya',
            Keterangan: 'Nama Dept/Subdept/Category/Subcategory atau Item Code/SKU.',
          },
          {
            Kolom: '1-5 (%) s.d. >300 (%)',
            Wajib: 'Ya',
            Keterangan:
              'Persentase potongan harga dari H.Jual Retail (angka 0–99, misal 2.5 atau 5%).',
          },
          {
            Kolom: 'Catatan',
            Wajib: 'Opsional',
            Keterangan: 'Keterangan tambahan aturan potongan.',
          },
        ],
      },
    ]);
  };

  const handleImportRangeDiscountExcel = async (file: File) => {
    try {
      const rawRows = await parseExcelObjects(file);
      if (rawRows.length === 0) {
        pushToast('File Excel kosong.', 'warning');
        return;
      }

      const importedRules: WholesaleSpecialRule[] = [];
      for (let i = 0; i < rawRows.length; i++) {
        const r = rawRows[i];
        const explicitLevel = parseRuleLevelText(
          pickExcelCell(r, ['Level', 'Dimensi', 'Tipe', 'Scope'])
        );
        const targetRaw = pickExcelCell(r, [
          'Target',
          'Nilai',
          'Value',
          'Item Code',
          'SKU',
          'Kode Item',
          'Subcategory',
          'Category',
          'Subdept',
          'Dept',
        ]);
        const cleanTarget = String(targetRaw ?? '').trim();
        if (!cleanTarget) continue;

        let resolvedLevel: WholesaleRuleLevel = explicitLevel ?? 'item';
        if (!explicitLevel) {
          if (pickExcelCell(r, ['Item Code', 'SKU', 'Kode Item']) !== undefined) {
            resolvedLevel = 'item';
          } else if (pickExcelCell(r, ['Subcategory', 'Subcat']) !== undefined) {
            resolvedLevel = 'subcategory';
          } else if (pickExcelCell(r, ['Category', 'Cat']) !== undefined) {
            resolvedLevel = 'category';
          } else if (pickExcelCell(r, ['Subdept']) !== undefined) {
            resolvedLevel = 'subdept';
          } else if (pickExcelCell(r, ['Dept']) !== undefined) {
            resolvedLevel = 'dept';
          }
        }

        const matchedItem =
          resolvedLevel === 'item'
            ? (itemLookupByCode.get(normalizeItemCodeExact(cleanTarget)) ??
              itemLookupByCode.get(normalizeItemCodeLoose(cleanTarget)))
            : undefined;

        const discounts: WholesaleDiscounts = {
          t1_5: clampDiscountPct(
            parseFlexibleNumber(pickExcelCell(r, ['1-5 (%)', '1-5', '1 - 5', 't1_5']) ?? 0)
          ),
          t6_20: clampDiscountPct(
            parseFlexibleNumber(pickExcelCell(r, ['6-20 (%)', '6-20', '6 - 20', 't6_20']) ?? 0)
          ),
          t21_50: clampDiscountPct(
            parseFlexibleNumber(pickExcelCell(r, ['21-50 (%)', '21-50', '21 - 50', 't21_50']) ?? 0)
          ),
          t51_99: clampDiscountPct(
            parseFlexibleNumber(pickExcelCell(r, ['51-99 (%)', '51-99', '51 - 99', 't51_99']) ?? 0)
          ),
          t100_299: clampDiscountPct(
            parseFlexibleNumber(
              pickExcelCell(r, ['100-299 (%)', '100-299', '100 - 299', 't100_299']) ?? 0
            )
          ),
          t300_plus: clampDiscountPct(
            parseFlexibleNumber(
              pickExcelCell(r, ['>300 (%)', '>300', '> 300', '>=300', '300+', 't300_plus']) ?? 0
            )
          ),
        };

        const noteRaw = pickExcelCell(r, ['Catatan', 'Note', 'Keterangan']);
        const finalValue = matchedItem ? matchedItem.itemCode : cleanTarget;
        const finalLabel = matchedItem
          ? `${matchedItem.itemCode} — ${matchedItem.itemName}`
          : cleanTarget;

        importedRules.push({
          id: `wrule-imp-${Date.now()}-${i}`,
          level: resolvedLevel,
          value: finalValue,
          label: finalLabel,
          mode: 'discount_pct',
          discounts,
          note: noteRaw ? String(noteRaw).trim() : undefined,
        });
      }

      if (importedRules.length === 0) {
        pushToast(
          'Tidak ditemukan baris valid pada file Excel. Pastikan kolom Level, Target, dan 1-5 (%) s.d. >300 (%) tersedia.',
          'warning'
        );
        return;
      }

      setDraftConfig((prev) => {
        const importedKeys = new Set(
          importedRules.map((x) => `${x.level}::${x.value.toLowerCase()}`)
        );
        const kept = prev.specialRules.filter(
          (r) => !importedKeys.has(`${r.level}::${r.value.toLowerCase()}`)
        );
        return {
          ...prev,
          specialRules: [...importedRules, ...kept],
        };
      });

      pushToast(
        `${importedRules.length} aturan Skema Potongan per Range berhasil di-import. Klik "Simpan Skema Grosir" untuk menerapkan.`,
        'success'
      );
    } catch {
      pushToast('Gagal membaca file Excel skema potongan harga grosir.', 'warning');
    }
  };

  const handleDownloadMarkupTemplate = () => {
    const sampleItem = items[0];
    void exportWorkbookXLSX('Template_Skema_Harga_Diatas_HGrs.xlsx', [
      {
        name: 'Skema Di Atas H.Grs',
        rows: [
          {
            Level: 'Item',
            Target: sampleItem?.itemCode || '1006178',
            'Tambahan % di Atas H.Grs': 5,
            'Minimal Qty (pcs)': 6,
            Catatan: sampleItem?.itemName || 'Contoh +5% dari H.Grs min 6 pcs',
          },
          {
            Level: 'Subcategory',
            Target: sampleItem?.subcategory || 'KURMA',
            'Tambahan % di Atas H.Grs': 7.5,
            'Minimal Qty (pcs)': 21,
            Catatan: 'Contoh +7.5% dari H.Grs min 21 pcs',
          },
        ],
      },
    ]);
  };

  const handleImportMarkupExcel = async (file: File) => {
    try {
      const rawRows = await parseExcelObjects(file);
      if (rawRows.length === 0) {
        pushToast('File Excel kosong.', 'warning');
        return;
      }

      const importedRules: WholesaleSpecialRule[] = [];
      for (let i = 0; i < rawRows.length; i++) {
        const r = rawRows[i];
        const explicitLevel = parseRuleLevelText(
          pickExcelCell(r, ['Level', 'Dimensi', 'Tipe', 'Scope'])
        );
        const targetRaw = pickExcelCell(r, [
          'Target',
          'Nilai',
          'Value',
          'Item Code',
          'SKU',
          'Kode Item',
          'Subcategory',
          'Category',
          'Subdept',
          'Dept',
        ]);
        const cleanTarget = String(targetRaw ?? '').trim();
        if (!cleanTarget) continue;

        const resolvedLevel: WholesaleRuleLevel = explicitLevel ?? 'item';
        const matchedItem =
          resolvedLevel === 'item'
            ? (itemLookupByCode.get(normalizeItemCodeExact(cleanTarget)) ??
              itemLookupByCode.get(normalizeItemCodeLoose(cleanTarget)))
            : undefined;

        const markupRaw = pickExcelCell(r, [
          'Tambahan % di Atas H.Grs',
          'Tambahan %',
          'Markup %',
          'Selisih %',
          'Persen',
          '%',
        ]);
        const minQtyRaw = pickExcelCell(r, [
          'Minimal Qty (pcs)',
          'Minimal Qty',
          'Min Qty',
          'Min Pembelian',
          'Qty',
        ]);
        const noteRaw = pickExcelCell(r, ['Catatan', 'Note', 'Keterangan']);

        const finalValue = matchedItem ? matchedItem.itemCode : cleanTarget;
        const finalLabel = matchedItem
          ? `${matchedItem.itemCode} — ${matchedItem.itemName}`
          : cleanTarget;

        importedRules.push({
          id: `wrule-grs-imp-${Date.now()}-${i}`,
          level: resolvedLevel,
          value: finalValue,
          label: finalLabel,
          mode: 'markup_from_wholesale',
          discounts: { ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS },
          wholesaleMarkupPct: clampMarkupPct(parseFlexibleNumber(markupRaw ?? 0)),
          minQty: clampMinQty(parseFlexibleNumber(minQtyRaw ?? 1)),
          note: noteRaw ? String(noteRaw).trim() : undefined,
        });
      }

      if (importedRules.length === 0) {
        pushToast('Tidak ditemukan baris valid pada file Excel Skema Harga di Atas H.Grs.', 'warning');
        return;
      }

      setDraftConfig((prev) => {
        const importedKeys = new Set(
          importedRules.map((x) => `${x.level}::${x.value.toLowerCase()}`)
        );
        const kept = prev.specialRules.filter(
          (r) => !importedKeys.has(`${r.level}::${r.value.toLowerCase()}`)
        );
        return {
          ...prev,
          specialRules: [...importedRules, ...kept],
        };
      });

      pushToast(
        `${importedRules.length} aturan Skema Di Atas H.Grs berhasil di-import. Klik "Simpan Skema Grosir" untuk menerapkan.`,
        'success'
      );
    } catch {
      pushToast('Gagal membaca file Excel Skema Harga di Atas H.Grs.', 'warning');
    }
  };

  const handleCommitSchemeModal = async () => {
    setIsSavingConfig(true);
    try {
      const saved = await saveWholesalePricingConfig({
        ...draftConfig,
        standardDiscounts: { ...DEFAULT_WHOLESALE_STANDARD_DISCOUNTS },
      });
      onSaved(saved);
      onClose();
      pushToast(
        `Pengaturan Harga Grosir disimpan (${saved.specialRules.length} aturan aktif, default tanpa potongan 0%).`,
        'success'
      );
    } finally {
      setIsSavingConfig(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-black/55 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-4">
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 w-full max-w-4xl max-h-[90vh] flex flex-col shadow-2xl overflow-hidden">
        {/* Modal Header */}
        <div className="flex items-center justify-between px-5 py-4 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-900/90">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-xl bg-[#DDD5B8] dark:bg-[#F9A602]/20 flex items-center justify-center text-[#5C4E0E] dark:text-[#F9A602]">
              <SlidersHorizontal className="w-4 h-4" />
            </div>
            <h3 className="font-display font-bold text-sm sm:text-base text-[#5C4E0E] dark:text-white">
              Pengaturan Potongan Harga Grosir
            </h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg text-[#7A6A22] hover:bg-[#E8E2CC]/60 dark:text-slate-400 dark:hover:bg-slate-800"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* 2 Separated Scheme Tabs */}
        <div className="px-5 pt-3.5 pb-2 flex flex-wrap items-center gap-2 border-b border-[#E8E2CC]/70 dark:border-slate-800">
          <button
            type="button"
            onClick={() => switchModalTab('hybrid')}
            className={`inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-bold transition-colors cursor-pointer ${
              modalTab === 'hybrid'
                ? 'bg-[#5E5CE6] text-white shadow-xs'
                : 'bg-[#FAF5E4] text-[#5C4E0E] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:text-slate-300 dark:hover:bg-slate-700'
            }`}
          >
            <Layers className="w-3.5 h-3.5" />
            Skema Hybrid (Per Range Qty)
            <span
              className={`px-1.5 py-0.2 rounded-full text-[10px] font-mono-num ${
                modalTab === 'hybrid'
                  ? 'bg-white/25 text-white'
                  : 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-700 dark:text-slate-200'
              }`}
            >
              {draftHybridCount}
            </span>
          </button>

          <button
            type="button"
            onClick={() => switchModalTab('range_discount')}
            className={`inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-bold transition-colors cursor-pointer ${
              modalTab === 'range_discount'
                ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602] dark:text-slate-950 shadow-xs'
                : 'bg-[#FAF5E4] text-[#5C4E0E] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:text-slate-300 dark:hover:bg-slate-700'
            }`}
          >
            <Percent className="w-3.5 h-3.5" />
            Skema 1: Potongan Range (%)
            <span
              className={`px-1.5 py-0.2 rounded-full text-[10px] font-mono-num ${
                modalTab === 'range_discount'
                  ? 'bg-white/25 text-white dark:bg-slate-950/20 dark:text-slate-950'
                  : 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-700 dark:text-slate-200'
              }`}
            >
              {draftRangeDiscountRules.length}
            </span>
          </button>

          <button
            type="button"
            onClick={() => switchModalTab('above_wholesale')}
            className={`inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-bold transition-colors cursor-pointer ${
              modalTab === 'above_wholesale'
                ? 'bg-emerald-700 text-white dark:bg-emerald-500 dark:text-slate-950 shadow-xs'
                : 'bg-[#FAF5E4] text-[#5C4E0E] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:text-slate-300 dark:hover:bg-slate-700'
            }`}
          >
            <TrendingUp className="w-3.5 h-3.5" />
            Skema 2: Atas Grosir (+% H.Grs)
            <span
              className={`px-1.5 py-0.2 rounded-full text-[10px] font-mono-num ${
                modalTab === 'above_wholesale'
                  ? 'bg-white/25 text-white dark:bg-slate-950/20 dark:text-slate-950'
                  : 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-700 dark:text-slate-200'
              }`}
            >
              {draftMarkupRules.length}
            </span>
          </button>
        </div>

        {/* Modal Body */}
        <div className="p-5 overflow-y-auto flex-1 space-y-4">
          {/* Priority + Import Excel Toolbar */}
          <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-indigo-200/80 dark:border-indigo-900/60 bg-indigo-50/55 dark:bg-indigo-950/30 px-3.5 py-2.5 text-[11px]">
            <div className="text-indigo-900 dark:text-indigo-200 flex flex-wrap items-center gap-1">
              <span className="font-bold">Prioritas:</span>
              <span>Item Code/Name</span>
              <span>›</span>
              <span>Subcategory</span>
              <span>›</span>
              <span>Category</span>
              <span>›</span>
              <span>Subdept</span>
              <span>›</span>
              <span>Dept</span>
              <span>›</span>
              <span className="opacity-75">Default 0%</span>
            </div>

            {modalTab === 'range_discount' ? (
              <div className="flex flex-wrap items-center gap-1.5">
                <input
                  ref={rangeImportInputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) void handleImportRangeDiscountExcel(f);
                    e.target.value = '';
                  }}
                />
                <button
                  type="button"
                  onClick={handleDownloadRangeDiscountTemplate}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 font-semibold hover:bg-[#FAF5E4] dark:hover:bg-slate-800"
                >
                  <Download className="w-3 h-3" />
                  Template Excel
                </button>
                <button
                  type="button"
                  onClick={() => rangeImportInputRef.current?.click()}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#5E5CE6] hover:bg-indigo-700 text-white font-bold shadow-2xs"
                >
                  <Upload className="w-3 h-3" />
                  Import Excel
                </button>
              </div>
            ) : (
              <div className="flex flex-wrap items-center gap-1.5">
                <input
                  ref={markupImportInputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) void handleImportMarkupExcel(f);
                    e.target.value = '';
                  }}
                />
                <button
                  type="button"
                  onClick={handleDownloadMarkupTemplate}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200 font-semibold hover:bg-[#FAF5E4] dark:hover:bg-slate-800"
                >
                  <Download className="w-3 h-3" />
                  Template Excel
                </button>
                <button
                  type="button"
                  onClick={() => markupImportInputRef.current?.click()}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white font-bold shadow-2xs"
                >
                  <Upload className="w-3 h-3" />
                  Import Excel
                </button>
              </div>
            )}
          </div>

          {/* Form Tambah / Edit Aturan */}
          <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-800/50 p-4 space-y-3.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h4 className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                {editingRuleId
                  ? 'Edit Aturan Harga Grosir'
                  : modalTab === 'hybrid'
                    ? 'Tambah Aturan Hybrid (Skema 1 & Skema 2 Berdampingan per Range)'
                    : modalTab === 'range_discount'
                      ? 'Tambah Aturan Potongan Harga per Range Belanja'
                      : 'Tambah Aturan Harga di Atas Harga Grosir (+XX% H.Grs)'}
              </h4>
              <div className="flex flex-wrap items-center gap-2">
                {modalTab === 'hybrid' && (
                  <>
                    <button
                      type="button"
                      onClick={() => setRuleTierConfigs(createHybridPresetUnder100Over100())}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-[#DDD5B8] hover:bg-[#CFC49E] dark:bg-indigo-950/70 dark:hover:bg-indigo-900/70 border border-[#C9BE98] dark:border-indigo-700 text-[11px] font-bold text-[#5C4E0E] dark:text-indigo-200 transition-colors cursor-pointer"
                    >
                      <Sparkles className="w-3 h-3" />
                      Preset &lt;100 Potongan &amp; &gt;100 (+5% Grs)
                    </button>
                    <button
                      type="button"
                      onClick={() => setRuleTierConfigs(createDefaultTierConfigMap())}
                      className="px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[10px] font-semibold text-[#7A6A22] dark:text-slate-400 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 cursor-pointer"
                    >
                      Reset 0%
                    </button>
                  </>
                )}
                {editingRuleId && (
                  <button
                    type="button"
                    onClick={resetRuleForm}
                    className="text-[11px] font-semibold text-rose-600 hover:underline cursor-pointer"
                  >
                    Batal Edit
                  </button>
                )}
              </div>
            </div>

            {/* Level Selector Pills */}
            <div className="space-y-1.5">
              <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-300">
                Pilih Dimensi / Target
              </label>
              <div className="flex flex-wrap gap-1.5">
                {RULE_LEVEL_ORDER.map((lvl) => (
                  <button
                    key={lvl}
                    type="button"
                    onClick={() => {
                      setRuleLevel(lvl);
                      setRuleValue('');
                      setRuleLabel('');
                      setTargetSearch('');
                      setShowTargetDropdown(false);
                    }}
                    className={`px-2.5 py-1 rounded-lg border text-[11px] font-semibold transition-colors ${
                      ruleLevel === lvl
                        ? 'border-[#5E5CE6] bg-indigo-50 dark:bg-indigo-950/70 text-[#5E5CE6] dark:text-indigo-300'
                        : 'border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-300 hover:border-[#C9BE98]'
                    }`}
                  >
                    {WHOLESALE_RULE_LEVEL_LABELS[lvl]}
                  </button>
                ))}
              </div>
            </div>

            {/* Searchable Target Value & Optional Note */}
            <div className="grid grid-cols-1 sm:grid-cols-12 gap-2.5">
              <div ref={targetPickerRef} className="sm:col-span-8 relative">
                <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-300 mb-1">
                  {WHOLESALE_RULE_LEVEL_LABELS[ruleLevel]}
                </label>
                <div className="relative">
                  <Search className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={targetSearch}
                    onFocus={() => setShowTargetDropdown(true)}
                    onChange={(e) => {
                      setTargetSearch(e.target.value);
                      setShowTargetDropdown(true);
                      if (ruleLevel !== 'item') {
                        setRuleValue(e.target.value);
                        setRuleLabel(e.target.value);
                      } else {
                        setRuleValue('');
                        setRuleLabel('');
                      }
                    }}
                    placeholder={
                      ruleLevel === 'item'
                        ? 'Cari & pilih Item Code atau Item Name...'
                        : `Cari & pilih ${WHOLESALE_RULE_LEVEL_LABELS[ruleLevel]}...`
                    }
                    className="w-full pl-8 pr-8 py-1.5 rounded-lg border border-[#DDD5B8] dark:border-slate-600 bg-white dark:bg-slate-900 text-xs text-[#5C4E0E] dark:text-white"
                  />
                  {targetSearch && (
                    <button
                      type="button"
                      onClick={() => {
                        setTargetSearch('');
                        setRuleValue('');
                        setRuleLabel('');
                      }}
                      className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  )}
                </div>

                {showTargetDropdown && (
                  <div className="absolute left-0 right-0 top-full mt-1 z-50 max-h-56 overflow-y-auto rounded-xl border border-[#DDD5B8] dark:border-slate-700 bg-white dark:bg-slate-900 shadow-xl py-1">
                    {filteredTargetOptions.length === 0 ? (
                      <div className="px-3 py-2 text-[11px] text-[#7A6A22] dark:text-slate-400">
                        Tidak ada pilihan cocok.
                      </div>
                    ) : (
                      filteredTargetOptions.map((opt) => {
                        const isSel = opt.value.toLowerCase() === ruleValue.toLowerCase();
                        return (
                          <button
                            key={opt.value}
                            type="button"
                            onClick={() => {
                              setRuleValue(opt.value);
                              setRuleLabel(opt.label);
                              setTargetSearch(opt.label);
                              setShowTargetDropdown(false);
                            }}
                            className={`w-full px-3 py-1.5 text-left text-xs flex items-center justify-between gap-2 transition-colors ${
                              isSel
                                ? 'bg-indigo-50 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300 font-semibold'
                                : 'hover:bg-[#FDF9EC] dark:hover:bg-slate-800 text-[#5C4E0E] dark:text-slate-200'
                            }`}
                          >
                            <span className="truncate">{opt.label}</span>
                            {opt.meta && (
                              <span className="text-[10px] text-[#7A6A22] dark:text-slate-400 shrink-0 font-mono-num">
                                {opt.meta}
                              </span>
                            )}
                          </button>
                        );
                      })
                    )}
                  </div>
                )}
              </div>

              <div className="sm:col-span-4">
                <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-300 mb-1">
                  Catatan (Opsional)
                </label>
                <input
                  type="text"
                  value={ruleNote}
                  onChange={(e) => setRuleNote(e.target.value)}
                  placeholder={
                    modalTab === 'range_discount' ? 'Contoh: Grosir Kurma' : 'Contoh: Markup +5%'
                  }
                  className="w-full px-2.5 py-1.5 rounded-lg border border-[#DDD5B8] dark:border-slate-600 bg-white dark:bg-slate-900 text-xs text-[#5C4E0E] dark:text-white"
                />
              </div>
            </div>

            {/* Tab-Specific Parameter Inputs */}
            {modalTab === 'hybrid' ? (
              <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2">
                {WHOLESALE_TIERS.map((tier) => {
                  const cfg = ruleTierConfigs[tier.key];
                  const isGrs = cfg.method === 'markup_from_wholesale';
                  return (
                    <div
                      key={tier.key}
                      className={`rounded-xl border p-2 space-y-1.5 transition-colors ${
                        isGrs
                          ? 'border-emerald-300 dark:border-emerald-700 bg-emerald-50/50 dark:bg-emerald-950/25'
                          : 'border-[#DDD5B8] dark:border-slate-700 bg-white dark:bg-slate-900'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-1">
                        <span className="text-[11px] font-bold text-[#5C4E0E] dark:text-white">
                          Qty {tier.label}
                        </span>
                      </div>
                      <select
                        value={cfg.method}
                        onChange={(e) => {
                          const nextMethod = e.target.value as
                            | 'discount_pct'
                            | 'markup_from_wholesale';
                          setRuleTierConfigs((prev) => ({
                            ...prev,
                            [tier.key]: {
                              method: nextMethod,
                              value:
                                nextMethod === 'markup_from_wholesale'
                                  ? prev[tier.key].method === 'markup_from_wholesale'
                                    ? prev[tier.key].value
                                    : 5
                                  : prev[tier.key].method === 'discount_pct'
                                    ? prev[tier.key].value
                                    : 0,
                            },
                          }));
                        }}
                        className={`w-full px-1.5 py-1 rounded-lg border text-[10px] font-bold cursor-pointer ${
                          isGrs
                            ? 'border-emerald-300 dark:border-emerald-700 bg-white dark:bg-slate-900 text-emerald-800 dark:text-emerald-300'
                            : 'border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200'
                        }`}
                      >
                        <option value="discount_pct">Potongan (-%)</option>
                        <option value="markup_from_wholesale">Atas H.Grs (+%)</option>
                      </select>
                      <div className="relative">
                        <span
                          className={`absolute left-2 top-1/2 -translate-y-1/2 text-[11px] font-bold ${
                            isGrs
                              ? 'text-emerald-700 dark:text-emerald-400'
                              : 'text-[#5E5CE6] dark:text-indigo-400'
                          }`}
                        >
                          {isGrs ? '+' : '-'}
                        </span>
                        <input
                          type="number"
                          min={0}
                          max={isGrs ? 500 : 99}
                          step={0.5}
                          value={cfg.value}
                          onChange={(e) =>
                            setRuleTierConfigs((prev) => ({
                              ...prev,
                              [tier.key]: {
                                method: cfg.method,
                                value: isGrs
                                  ? clampMarkupPct(e.target.value)
                                  : clampDiscountPct(e.target.value),
                              },
                            }))
                          }
                          className="w-full pl-5 pr-5 py-1 rounded-lg border border-[#DDD5B8] dark:border-slate-600 bg-white dark:bg-slate-900 text-right font-mono-num text-xs font-bold text-[#5C4E0E] dark:text-white"
                        />
                        <span className="absolute right-1.5 top-1/2 -translate-y-1/2 text-[10px] text-[#7A6A22] dark:text-slate-400">
                          %
                        </span>
                      </div>
                    </div>
                  );
                })}
              </div>
            ) : modalTab === 'range_discount' ? (
              <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2">
                {WHOLESALE_TIERS.map((tier) => (
                  <div key={tier.key}>
                    <label className="block text-[10px] font-bold text-[#5C4E0E] dark:text-slate-300 mb-1">
                      Qty {tier.label} (%)
                    </label>
                    <div className="relative">
                      <input
                        type="number"
                        min={0}
                        max={99}
                        step={0.5}
                        value={ruleDiscounts[tier.key]}
                        onChange={(e) =>
                          setRuleDiscounts((prev) => ({
                            ...prev,
                            [tier.key]: clampDiscountPct(e.target.value),
                          }))
                        }
                        className="w-full pr-6 pl-2 py-1.5 rounded-lg border border-[#DDD5B8] dark:border-slate-600 bg-white dark:bg-slate-900 text-right font-mono-num text-xs font-bold text-[#5C4E0E] dark:text-white"
                      />
                      <span className="absolute right-2 top-1/2 -translate-y-1/2 text-[10px] text-[#7A6A22] dark:text-slate-400">
                        %
                      </span>
                    </div>
                  </div>
                ))}
              </div>
            ) : (
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div className="rounded-xl border border-emerald-200 dark:border-emerald-800/70 bg-white dark:bg-slate-900 p-3 space-y-1">
                  <label className="block text-[11px] font-bold text-emerald-800 dark:text-emerald-300">
                    Selisih / Tambahan di Atas H.Grs (%)
                  </label>
                  <div className="relative">
                    <span className="absolute left-2.5 top-1/2 -translate-y-1/2 text-xs font-bold text-emerald-700 dark:text-emerald-400">
                      +
                    </span>
                    <input
                      type="number"
                      min={0}
                      max={500}
                      step={0.5}
                      value={ruleMarkupPct}
                      onChange={(e) => setRuleMarkupPct(clampMarkupPct(e.target.value))}
                      className="w-full pl-6 pr-7 py-1.5 rounded-lg border border-emerald-300 dark:border-emerald-700 bg-[#FDF9EC]/50 dark:bg-slate-800 text-right font-mono-num text-sm font-bold text-[#5C4E0E] dark:text-white"
                    />
                    <span className="absolute right-2.5 top-1/2 -translate-y-1/2 text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
                      %
                    </span>
                  </div>
                  <p className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                    Rumus: <strong>H.Grs (UUB) × (1 + {ruleMarkupPct}%)</strong> (pembulatan kelipatan Rp 500 terdekat)
                  </p>
                </div>

                <div className="rounded-xl border border-emerald-200 dark:border-emerald-800/70 bg-white dark:bg-slate-900 p-3 space-y-1">
                  <label className="block text-[11px] font-bold text-emerald-800 dark:text-emerald-300">
                    Minimal Pembelian (Qty pcs)
                  </label>
                  <div className="relative">
                    <input
                      type="number"
                      min={1}
                      max={100000}
                      step={1}
                      value={ruleMinQty}
                      onChange={(e) => setRuleMinQty(clampMinQty(e.target.value))}
                      className="w-full pl-3 pr-10 py-1.5 rounded-lg border border-emerald-300 dark:border-emerald-700 bg-[#FDF9EC]/50 dark:bg-slate-800 text-right font-mono-num text-sm font-bold text-[#5C4E0E] dark:text-white"
                    />
                    <span className="absolute right-2.5 top-1/2 -translate-y-1/2 text-xs font-semibold text-[#7A6A22] dark:text-slate-400">
                      pcs
                    </span>
                  </div>
                  <p className="text-[10px] text-[#7A6A22] dark:text-slate-400">
                    Bila target sudah punya Skema 1 di bawah {ruleMinQty} pcs, keduanya otomatis digabung jadi Hybrid.
                  </p>
                </div>
              </div>
            )}

            {/* Anti-Conflict Warning / Merge Notice */}
            {conflictAnalysis && (
              <div
                className={`rounded-xl border px-3 py-2 text-[11px] flex items-start gap-2 ${
                  conflictAnalysis.overlappingTiers.length > 0
                    ? 'bg-amber-50 dark:bg-amber-950/40 border-amber-300 dark:border-amber-700 text-amber-900 dark:text-amber-200'
                    : 'bg-indigo-50/70 dark:bg-indigo-950/40 border-indigo-200 dark:border-indigo-800 text-indigo-900 dark:text-indigo-200'
                }`}
              >
                <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
                <div>
                  {conflictAnalysis.overlappingTiers.length > 0 ? (
                    <>
                      <strong>Peringatan Irisan Rentang Qty:</strong> Target{' '}
                      <strong>{conflictAnalysis.existing.label}</strong> sudah memiliki aturan pada
                      range{' '}
                      <strong className="font-mono-num">
                        {conflictAnalysis.overlappingTiers
                          .map((k) => WHOLESALE_TIERS.find((t) => t.key === k)?.label ?? k)
                          .join(', ')}
                      </strong>
                      . Menyimpan akan <strong>memperbarui</strong> range yang beririsan dan tetap
                      mempertahankan range lainnya (tanpa duplikasi).
                    </>
                  ) : (
                    <>
                      <strong>Gabung Otomatis ke Skema Hybrid:</strong> Target{' '}
                      <strong>{conflictAnalysis.existing.label}</strong> sudah memiliki aturan di
                      range lain. Menyimpan akan menggabungkan keduanya menjadi 1 aturan{' '}
                      <strong>Hybrid</strong> tanpa bentrok.
                    </>
                  )}
                </div>
              </div>
            )}

            {/* Live 6-Tier Simulation Preview (Price rounded Rp 500 + GM%) */}
            <div className="rounded-xl border border-[#DDD5B8] dark:border-slate-700 bg-white/90 dark:bg-slate-900/80 p-3 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-1.5 text-[10px]">
                <span className="font-bold text-[#5C4E0E] dark:text-white">
                  Pratinjau Simulasi per Tier ({previewSample.label})
                </span>
                <span className="font-mono-num text-[#7A6A22] dark:text-slate-400">
                  HPP {formatIDR(previewSample.hpp)} · H.Jual {formatIDR(previewSample.sellPrice)} ·
                  H.Grs {formatIDR(previewSample.masterGrs)}
                  {!previewSample.hasRealGrs ? ' (contoh)' : ''}
                </span>
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-1.5 text-[10px] font-mono-num">
                {liveTierPreview.map(({ tier, cfg, price, gmPct }) => {
                  const isGrs = cfg.method === 'markup_from_wholesale';
                  const isThin = gmPct < 10;
                  return (
                    <div
                      key={tier.key}
                      className={`rounded-lg px-2 py-1.5 border ${
                        isGrs
                          ? 'bg-emerald-50/80 dark:bg-emerald-950/40 border-emerald-300 dark:border-emerald-700'
                          : cfg.value > 0
                            ? 'bg-indigo-50/60 dark:bg-indigo-950/30 border-indigo-200 dark:border-indigo-800'
                            : 'bg-[#FDF9EC]/60 dark:bg-slate-800/60 border-[#E8E2CC] dark:border-slate-700'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-1">
                        <span className="font-bold text-[#5C4E0E] dark:text-slate-100">
                          {tier.label}
                        </span>
                        <span
                          className={`font-bold ${
                            isGrs
                              ? 'text-emerald-700 dark:text-emerald-300'
                              : cfg.value > 0
                                ? 'text-[#5E5CE6] dark:text-indigo-300'
                                : 'text-slate-400'
                          }`}
                        >
                          {isGrs ? `+${cfg.value}% Grs` : `-${cfg.value}%`}
                        </span>
                      </div>
                      <div className="mt-0.5 text-xs font-bold text-[#5C4E0E] dark:text-white">
                        {formatIDR(price)}
                      </div>
                      <div
                        className={`text-[9px] font-semibold ${
                          isThin
                            ? 'text-rose-600 dark:text-rose-400'
                            : 'text-emerald-700 dark:text-emerald-400'
                        }`}
                      >
                        GM {gmPct.toFixed(1)}%
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            <div className="flex justify-end">
              <button
                type="button"
                onClick={handleSaveRuleToDraft}
                className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl text-white dark:text-slate-950 text-xs font-bold transition-colors cursor-pointer ${
                  modalTab === 'above_wholesale'
                    ? 'bg-emerald-700 hover:bg-emerald-800 dark:bg-emerald-500 dark:hover:bg-emerald-400'
                    : modalTab === 'hybrid'
                      ? 'bg-[#5E5CE6] hover:bg-indigo-700 dark:text-white'
                      : 'bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500'
                }`}
              >
                <Plus className="w-3.5 h-3.5" />
                {editingRuleId
                  ? 'Simpan Perubahan Aturan'
                  : conflictAnalysis
                    ? 'Gabung / Perbarui Aturan'
                    : 'Tambah Aturan'}
              </button>
            </div>
          </div>

          {/* Unified Saved Rules Table (All Rules with Clear Per-Tier Badges: -% vs +% Grs) */}
          <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 overflow-x-auto">
            <table className="w-full text-[11px]">
              <thead className="bg-[#FAF5E4] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 font-bold">
                <tr>
                  <th className="px-3 py-2 text-left whitespace-nowrap">Level</th>
                  <th className="px-3 py-2 text-left">Target</th>
                  <th className="px-2 py-2 text-center whitespace-nowrap">Skema</th>
                  {WHOLESALE_TIERS.map((t) => (
                    <th key={t.key} className="px-2 py-2 text-right whitespace-nowrap">
                      {t.label}
                    </th>
                  ))}
                  <th className="px-2.5 py-2 text-center whitespace-nowrap">Aksi</th>
                </tr>
              </thead>
              <tbody>
                {draftAllSortedRules.length === 0 ? (
                  <tr>
                    <td
                      colSpan={10}
                      className="py-6 text-center text-[#7A6A22] dark:text-slate-400"
                    >
                      Belum ada aturan harga grosir tersimpan. Gunakan form di atas atau klik{' '}
                      <strong>Preset &lt;100 Potongan &amp; &gt;100 (+5% Grs)</strong>.
                    </td>
                  </tr>
                ) : (
                  draftAllSortedRules.map((rule) => {
                    const effTiers = getEffectiveTierConfigsForRule(rule);
                    const effMode = inferRuleModeFromTierConfigs(effTiers);
                    return (
                      <tr
                        key={rule.id}
                        className={`border-t border-[#E8E2CC] dark:border-slate-800 ${
                          editingRuleId === rule.id
                            ? 'bg-indigo-50/50 dark:bg-indigo-950/30'
                            : 'hover:bg-[#FDF9EC] dark:hover:bg-slate-800/50'
                        }`}
                      >
                        <td className="px-3 py-2 whitespace-nowrap">
                          <span
                            className={`inline-flex items-center px-2 py-0.5 rounded-full border text-[10px] font-bold ${LEVEL_BADGE_STYLES[rule.level]}`}
                          >
                            {WHOLESALE_RULE_LEVEL_LABELS[rule.level]}
                          </span>
                        </td>
                        <td className="px-3 py-2 max-w-[210px]">
                          <div
                            className="font-semibold text-[#5C4E0E] dark:text-white truncate"
                            title={rule.label}
                          >
                            {rule.label}
                          </div>
                          {rule.note && (
                            <div className="text-[10px] text-[#7A6A22] dark:text-slate-400 truncate">
                              {rule.note}
                            </div>
                          )}
                        </td>
                        <td className="px-2 py-2 text-center whitespace-nowrap">
                          <span
                            className={`inline-flex items-center px-2 py-0.5 rounded-full text-[9px] font-bold border ${
                              effMode === 'hybrid'
                                ? 'bg-indigo-50 text-indigo-700 border-indigo-200 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-800'
                                : effMode === 'markup_from_wholesale'
                                  ? 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800'
                                  : 'bg-[#FAF5E4] text-[#5C4E0E] border-[#DDD5B8] dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700'
                            }`}
                          >
                            {effMode === 'hybrid'
                              ? 'Hybrid'
                              : effMode === 'markup_from_wholesale'
                                ? 'Atas Grs'
                                : 'Pot. Range'}
                          </span>
                        </td>
                        {WHOLESALE_TIERS.map((t) => {
                          const tc = effTiers[t.key];
                          const isGrs = tc.method === 'markup_from_wholesale';
                          return (
                            <td
                              key={t.key}
                              className={`px-2 py-2 text-right font-mono-num whitespace-nowrap ${
                                isGrs
                                  ? 'font-bold text-emerald-700 dark:text-emerald-400 bg-emerald-50/35 dark:bg-emerald-950/20'
                                  : tc.value > 0
                                    ? 'font-semibold text-[#5E5CE6] dark:text-indigo-300'
                                    : 'text-slate-400 dark:text-slate-500'
                              }`}
                            >
                              {isGrs ? `+${tc.value}% Grs` : `-${tc.value}%`}
                            </td>
                          );
                        })}
                        <td className="px-2.5 py-2 text-center whitespace-nowrap">
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              title="Edit aturan"
                              onClick={() => handleEditRule(rule)}
                              className="p-1 rounded-md text-[#7A6A22] hover:bg-[#FAF5E4] dark:text-slate-300 dark:hover:bg-slate-800 cursor-pointer"
                            >
                              <Edit3 className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              title="Hapus aturan"
                              onClick={() => handleDeleteRule(rule.id)}
                              className="p-1 rounded-md text-rose-600 hover:bg-rose-50 dark:text-rose-400 dark:hover:bg-rose-950/40 cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </div>

        {/* Modal Footer */}
        <div className="flex items-center justify-end gap-2 px-5 py-3.5 border-t border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-900">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-700"
          >
            Batal
          </button>
          <button
            type="button"
            disabled={isSavingConfig}
            onClick={() => void handleCommitSchemeModal()}
            className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-amber-500 text-white dark:text-slate-950 text-xs font-bold transition-colors disabled:opacity-50"
          >
            <Save className="w-3.5 h-3.5" />
            {isSavingConfig ? 'Menyimpan...' : 'Simpan Skema Grosir'}
          </button>
        </div>
      </div>
    </div>
  );
};
