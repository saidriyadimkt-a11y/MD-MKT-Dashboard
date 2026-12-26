import React, { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  BookmarkCheck,
  CheckCircle2,
  Clock,
  Database,
  FileJson,
  HardDriveDownload,
  Info,
  Layers,
  Loader2,
  Lock,
  RefreshCw,
  RotateCcw,
  ShieldCheck,
  UploadCloud,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { formatDateID } from '../../utils/formatters';
import {
  ALL_BACKUP_DATASET_KEYS,
  BACKUP_DATASET_DESCRIPTORS,
  BackupDatasetKey,
  BackupExtrasPayload,
  LastBackupMeta,
  RetailBackupDatasets,
  RetailBackupFile,
  createBackupPayload,
  downloadCompressedBackupFile,
  fetchServerBackupExtras,
  formatBytes,
  getNextDefaultBackupNote,
  loadLastBackupMeta,
  parseAndValidateBackupFile,
  readBackupFileText,
  recordBackupDailySequence,
  restoreBackupExtras,
  saveLastBackupMeta,
} from '../../utils/backupRestore';

function formatDateTimeID(iso: string): string {
  const dt = new Date(iso);
  if (Number.isNaN(dt.getTime())) return iso;
  const datePart = formatDateID(dt.toISOString().slice(0, 10));
  const hh = String(dt.getHours()).padStart(2, '0');
  const mm = String(dt.getMinutes()).padStart(2, '0');
  return `${datePart} · ${hh}:${mm}`;
}

const DATASET_GROUPS: Array<'Operasional Harian' | 'Master & Target' | 'Histori & Log'> = [
  'Operasional Harian',
  'Master & Target',
  'Histori & Log',
];

const DAILY_ONLY_KEYS: BackupDatasetKey[] = [
  'transactions',
  'dailyPerfRecords',
  'dailyStockSnapshots',
  'uploadLogs',
];

type ExtraModuleGroupKey =
  | 'marketplace-dm'
  | 'budget-kpi'
  | 'marketing-member'
  | 'merch-ops'
  | 'master-submenus';

const EXTRA_MODULE_DESCRIPTORS: Array<{
  key: ExtraModuleGroupKey;
  label: string;
  description: string;
  unitLabel: string;
}> = [
  {
    key: 'marketplace-dm',
    label: 'Marketplace & Digital Marketing',
    description: 'Sales & Target Marketplace, Ads, serta data performa Meta, TikTok, dan Google.',
    unitLabel: 'modul',
  },
  {
    key: 'budget-kpi',
    label: 'Budget & Finance + KPI',
    description: 'Master Budget Tahunan, Pengajuan, LPJ, Realisasi Budget, dan Rencana Kinerja KPI.',
    unitLabel: 'modul',
  },
  {
    key: 'marketing-member',
    label: 'Marketing (KKP, Event, Program, Campaign & Member)',
    description: 'Simulasi Promo/KKP, Event, Program Activity, Campaign, dan data Membership.',
    unitLabel: 'modul',
  },
  {
    key: 'merch-ops',
    label: 'Merchandising & Operasional (PO, Flush Out, Return, Target GM%)',
    description: 'Purchase Order, Monitoring Flush Out & Return, Minor–MPKM, Target GM%, Price & Target Sim.',
    unitLabel: 'modul',
  },
  {
    key: 'master-submenus',
    label: 'Master Submenu Datasets',
    description: 'Dataset upload Master Sales, Product, Pricing, Stock, Member, Social Media, Event & Calendar.',
    unitLabel: 'dataset',
  },
];

const ALL_EXTRA_MODULE_KEYS: ExtraModuleGroupKey[] = EXTRA_MODULE_DESCRIPTORS.map((d) => d.key);

// ============================================================================
// 1. BACKUP DATA PANEL
// ============================================================================

export const BackupDataPanel: React.FC = () => {
  const {
    transactions,
    dailyPerfRecords,
    dailyStockSnapshots,
    products,
    branches,
    targets,
    itemTargets,
    histBaselines,
    hijriCalendar,
    uploadLogs,
    settings,
    currentUser,
    defaultSnapshotMeta,
    saveCurrentDataAsDefault,
    pushToast,
  } = useRetailStore();

  const canExport = currentUser?.permissions.canExport ?? false;
  const canEditMaster = currentUser?.permissions.canEditMaster ?? false;

  const [selectedKeys, setSelectedKeys] = useState<BackupDatasetKey[]>(ALL_BACKUP_DATASET_KEYS);
  const [selectedExtraGroups, setSelectedExtraGroups] =
    useState<ExtraModuleGroupKey[]>(ALL_EXTRA_MODULE_KEYS);
  const [previewExtras, setPreviewExtras] = useState<BackupExtrasPayload | undefined>(undefined);
  const [backupNote, setBackupNote] = useState<string>(() => getNextDefaultBackupNote());
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [isSavingDefault, setIsSavingDefault] = useState<boolean>(false);
  const [lastBackup, setLastBackup] = useState<LastBackupMeta | null>(() => loadLastBackupMeta());
  const [recentExportBanner, setRecentExportBanner] = useState<LastBackupMeta | null>(null);

  React.useEffect(() => {
    void fetchServerBackupExtras().then((ex) => {
      if (ex) setPreviewExtras(ex);
    });
    const onHydrated = () => {
      setLastBackup(loadLastBackupMeta());
      setBackupNote(getNextDefaultBackupNote());
      void fetchServerBackupExtras().then((ex) => {
        if (ex) setPreviewExtras(ex);
      });
    };
    window.addEventListener('mdmkt:data-hydrated', onHydrated);
    return () => window.removeEventListener('mdmkt:data-hydrated', onHydrated);
  }, []);

  const allDatasets: RetailBackupDatasets = useMemo(
    () => ({
      transactions,
      dailyPerfRecords,
      dailyStockSnapshots,
      products,
      branches,
      targets,
      itemTargets,
      histBaselines,
      hijriCalendar,
      uploadLogs,
    }),
    [
      transactions,
      dailyPerfRecords,
      dailyStockSnapshots,
      products,
      branches,
      targets,
      itemTargets,
      histBaselines,
      hijriCalendar,
      uploadLogs,
    ]
  );

  const countByKey = useMemo<Record<BackupDatasetKey, number>>(
    () => ({
      transactions: transactions.length,
      dailyPerfRecords: dailyPerfRecords.length,
      dailyStockSnapshots: dailyStockSnapshots.length,
      products: products.length,
      branches: branches.length,
      targets: targets.length,
      itemTargets: itemTargets.length,
      histBaselines: histBaselines.length,
      hijriCalendar: hijriCalendar.length,
      uploadLogs: uploadLogs.length,
    }),
    [
      transactions.length,
      dailyPerfRecords.length,
      dailyStockSnapshots.length,
      products.length,
      branches.length,
      targets.length,
      itemTargets.length,
      histBaselines.length,
      hijriCalendar.length,
      uploadLogs.length,
    ]
  );

  const selectedSet = useMemo(() => new Set(selectedKeys), [selectedKeys]);

  const totalSelectedRecords = useMemo(
    () => selectedKeys.reduce((acc, k) => acc + (countByKey[k] ?? 0), 0),
    [selectedKeys, countByKey]
  );

  const estimatedBytes = useMemo(() => {
    if (selectedKeys.length === 0) return 0;
    // Fast O(1) heuristic for large datasets so opening Backup tab never freezes the main thread
    if (totalSelectedRecords > 2000) {
      const avgBytesPerRow: Record<BackupDatasetKey, number> = {
        transactions: 540,
        dailyPerfRecords: 280,
        dailyStockSnapshots: 110,
        products: 320,
        branches: 220,
        targets: 140,
        itemTargets: 150,
        histBaselines: 200,
        hijriCalendar: 180,
        uploadLogs: 380,
      };
      return selectedKeys.reduce(
        (acc, k) => acc + (countByKey[k] ?? 0) * (avgBytesPerRow[k] ?? 200),
        1024
      );
    }
    try {
      const preview = createBackupPayload({
        allData: allDatasets,
        selectedKeys,
        brandName: settings.storeBrandName,
        createdBy: {
          username: currentUser?.username ?? 'admin',
          fullName: currentUser?.fullName ?? settings.ownerName,
        },
      });
      return new Blob([JSON.stringify(preview)]).size;
    } catch {
      return 0;
    }
  }, [
    allDatasets,
    countByKey,
    totalSelectedRecords,
    selectedKeys,
    settings.storeBrandName,
    settings.ownerName,
    currentUser,
  ]);

  const toggleKey = (key: BackupDatasetKey) => {
    setSelectedKeys((prev) =>
      prev.includes(key) ? prev.filter((k) => k !== key) : [...prev, key]
    );
  };

  const toggleExtraGroup = (key: ExtraModuleGroupKey) => {
    setSelectedExtraGroups((prev) =>
      prev.includes(key) ? prev.filter((k) => k !== key) : [...prev, key]
    );
  };

  const extraGroupCounts = useMemo<Record<ExtraModuleGroupKey, number>>(() => {
    const cfgs = previewExtras?.reportConfigs ?? {};
    const sims = previewExtras?.simulasiPeriods ?? {};
    const masters = previewExtras?.masterDatasets ?? {};
    const countKeys = (keys: string[]) => keys.filter((k) => cfgs[k] !== undefined).length;
    return {
      'marketplace-dm': countKeys([
        'marketplace_sales_report',
        'mp_target_sim_store',
        'master_target_budget_marketplace',
        'digital_marketing_meta',
        'digital_marketing_tiktok',
        'digital_marketing_google',
      ]),
      'budget-kpi': countKeys([
        'budget_finance_v2',
        'kpi_module_v1',
        'master_target_budget',
        'report_gm_group_budgets',
      ]),
      'marketing-member':
        countKeys([
          'event_management_v1',
          'program_activity_v1',
          'campaign_v1',
          'member_exec_overrides',
          'member_master_segments',
          'member_uploaded_customers',
          'member_uploaded_invoices',
        ]) + (sims.promo ? Object.keys(sims.promo).length : 0),
      'merch-ops':
        countKeys([
          'inv_po_jwp_data',
          'inv_po_orders_data',
          'inv_po_receive_data',
          'inv_po_kendala_notes',
          'flush_out_v2',
          'return_monitoring_v1',
          'inv_minor_mpkm_store',
          'inv_product_view_specs',
          'master_target_gm_config_v1',
          'target_sim_wholesale_pricing_v1',
          'master_wholesale_prices_v1',
          'master_tag_rules',
        ]) +
        (sims.harga ? Object.keys(sims.harga).length : 0) +
        (sims.target ? Object.keys(sims.target).length : 0),
      'master-submenus': Object.keys(masters).length,
    };
  }, [previewExtras]);

  const handleSelectAll = () => {
    setSelectedKeys(ALL_BACKUP_DATASET_KEYS);
    setSelectedExtraGroups(ALL_EXTRA_MODULE_KEYS);
  };
  const handleSelectDailyOnly = () => {
    setSelectedKeys(DAILY_ONLY_KEYS);
    setSelectedExtraGroups([]);
  };
  const handleSelectNonEmpty = () => {
    const nonEmpty = ALL_BACKUP_DATASET_KEYS.filter((k) => countByKey[k] > 0);
    setSelectedKeys(nonEmpty.length > 0 ? nonEmpty : ALL_BACKUP_DATASET_KEYS);
    const nonEmptyExtras = ALL_EXTRA_MODULE_KEYS.filter((k) => extraGroupCounts[k] > 0);
    setSelectedExtraGroups(nonEmptyExtras.length > 0 ? nonEmptyExtras : ALL_EXTRA_MODULE_KEYS);
  };

  const filterExtrasBySelection = (
    rawExtras: BackupExtrasPayload | undefined
  ): BackupExtrasPayload | undefined => {
    if (!rawExtras || selectedExtraGroups.length === 0) return undefined;
    if (selectedExtraGroups.length === ALL_EXTRA_MODULE_KEYS.length) return rawExtras;
    const sel = new Set(selectedExtraGroups);
    const pickCfg = (keys: string[], out: Record<string, unknown>) => {
      for (const k of keys) {
        if (rawExtras.reportConfigs && rawExtras.reportConfigs[k] !== undefined) {
          out[k] = rawExtras.reportConfigs[k];
        }
      }
    };
    const reportConfigs: Record<string, unknown> = {};
    const simulasiPeriods: Record<string, Record<string, unknown>> = {};
    let masterDatasets: Record<string, unknown> | undefined;

    if (sel.has('marketplace-dm')) {
      pickCfg(
        [
          'marketplace_sales_report',
          'mp_target_sim_store',
          'master_target_budget_marketplace',
          'digital_marketing_meta',
          'digital_marketing_tiktok',
          'digital_marketing_google',
        ],
        reportConfigs
      );
    }
    if (sel.has('budget-kpi')) {
      pickCfg(
        ['budget_finance_v2', 'kpi_module_v1', 'master_target_budget', 'report_gm_group_budgets'],
        reportConfigs
      );
    }
    if (sel.has('marketing-member')) {
      pickCfg(
        [
          'event_management_v1',
          'program_activity_v1',
          'campaign_v1',
          'member_exec_overrides',
          'member_master_segments',
          'member_uploaded_customers',
          'member_uploaded_invoices',
        ],
        reportConfigs
      );
      if (rawExtras.simulasiPeriods?.promo) simulasiPeriods.promo = rawExtras.simulasiPeriods.promo;
    }
    if (sel.has('merch-ops')) {
      pickCfg(
        [
          'inv_po_jwp_data',
          'inv_po_orders_data',
          'inv_po_receive_data',
          'inv_po_kendala_notes',
          'flush_out_v2',
          'return_monitoring_v1',
          'inv_minor_mpkm_store',
          'inv_product_view_specs',
          'master_target_gm_config_v1',
          'target_sim_wholesale_pricing_v1',
          'master_wholesale_prices_v1',
          'master_tag_rules',
        ],
        reportConfigs
      );
      if (rawExtras.simulasiPeriods?.harga) simulasiPeriods.harga = rawExtras.simulasiPeriods.harga;
      if (rawExtras.simulasiPeriods?.target) simulasiPeriods.target = rawExtras.simulasiPeriods.target;
    }
    if (sel.has('master-submenus') && rawExtras.masterDatasets) {
      masterDatasets = rawExtras.masterDatasets;
    }
    return {
      ...(Object.keys(reportConfigs).length > 0 ? { reportConfigs } : {}),
      ...(Object.keys(simulasiPeriods).length > 0 ? { simulasiPeriods } : {}),
      ...(masterDatasets ? { masterDatasets } : {}),
    };
  };

  const handleDownloadBackup = async () => {
    if (!canExport || selectedKeys.length === 0) return;
    setIsExporting(true);
    try {
      const fetchedExtras = (await fetchServerBackupExtras()) ?? previewExtras;
      const filteredExtras = filterExtrasBySelection(fetchedExtras);
      const payload = createBackupPayload({
        allData: allDatasets,
        selectedKeys,
        brandName: settings.storeBrandName,
        note: backupNote,
        createdBy: {
          username: currentUser?.username ?? 'admin',
          fullName: currentUser?.fullName ?? settings.ownerName,
        },
        extras: filteredExtras,
      });
      const { fileName, sizeBytes } = await downloadCompressedBackupFile(payload);
      const meta: LastBackupMeta = {
        createdAtISO: payload.createdAtISO,
        fileName,
        datasetCount: payload.includedKeys.length,
        totalRecords: totalSelectedRecords,
        sizeBytes,
        byName: payload.createdBy.fullName,
      };
      saveLastBackupMeta(meta);
      const nextDefaultNote = recordBackupDailySequence(new Date(payload.createdAtISO));
      setLastBackup(meta);
      setRecentExportBanner(meta);
      setBackupNote(nextDefaultNote);
      pushToast(`File backup "${fileName}" berhasil diunduh (${formatBytes(sizeBytes)})`, 'success');
    } catch {
      pushToast('Gagal membuat file backup. Coba kurangi dataset atau muat ulang halaman.', 'warning');
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="space-y-5">
      {!canExport && (
        <div className="flex items-start gap-3 p-4 rounded-2xl border border-amber-200 dark:border-amber-900/60 bg-amber-50/70 dark:bg-amber-950/30 text-amber-800 dark:text-amber-200">
          <Lock className="w-4 h-4 shrink-0 mt-0.5" />
          <div className="text-xs leading-relaxed">
            <span className="font-semibold">Akses Ekspor Dibatasi:</span> Akun Anda belum memiliki hak akses <span className="font-semibold">Ekspor Data</span> untuk mengunduh file backup. Hubungi Super Admin di menu Seting untuk mengaktifkannya.
          </div>
        </div>
      )}

      {recentExportBanner && (
        <div className="flex flex-wrap items-center justify-between gap-3 p-4 rounded-2xl border border-emerald-200 dark:border-emerald-900/60 bg-emerald-50/70 dark:bg-emerald-950/30">
          <div className="flex items-start gap-3">
            <CheckCircle2 className="w-5 h-5 text-emerald-600 dark:text-emerald-400 shrink-0 mt-0.5" />
            <div className="text-xs space-y-0.5">
              <div className="font-semibold text-emerald-900 dark:text-emerald-200">
                Backup berhasil dibuat &amp; diunduh
              </div>
              <div className="text-emerald-800/90 dark:text-emerald-300/90 font-mono-num">
                {recentExportBanner.fileName} · {recentExportBanner.datasetCount} dataset ·{' '}
                {recentExportBanner.totalRecords.toLocaleString('id-ID')} baris ·{' '}
                {formatBytes(recentExportBanner.sizeBytes)}
              </div>
            </div>
          </div>
          <button
            type="button"
            onClick={() => setRecentExportBanner(null)}
            aria-label="Tutup notifikasi backup"
            className="p-1.5 rounded-lg text-emerald-700 dark:text-emerald-300 hover:bg-emerald-100 dark:hover:bg-emerald-900/50 transition-colors"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      <div className="grid grid-cols-1 xl:grid-cols-12 gap-5 items-start">
        {/* Left: Dataset Checklist */}
        <div className="xl:col-span-8 bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 overflow-hidden">
          <div className="p-4 sm:p-5 border-b border-slate-200/80 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-2.5">
              <div className="w-9 h-9 rounded-xl bg-indigo-50 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-400 flex items-center justify-center shrink-0">
                <Database className="w-4.5 h-4.5" />
              </div>
              <h2 className="text-sm sm:text-base font-bold text-slate-900 dark:text-white">
                Pilih Data yang Akan Di-backup
              </h2>
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={handleSelectAll}
                className="px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0"
              >
                Pilih Semua
              </button>
              <button
                type="button"
                onClick={handleSelectDailyOnly}
                className="px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0"
              >
                Data Import Harian
              </button>
              <button
                type="button"
                onClick={handleSelectNonEmpty}
                className="px-2.5 py-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0"
              >
                Yang Terisi Saja
              </button>
            </div>
          </div>

          <div className="divide-y divide-slate-100 dark:divide-slate-800/80">
            {DATASET_GROUPS.map((groupName) => {
              const items = BACKUP_DATASET_DESCRIPTORS.filter((d) => d.group === groupName);
              return (
                <div key={groupName} className="p-4 sm:p-5 space-y-2.5">
                  <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400">
                    {groupName}
                  </div>
                  <div className="space-y-2">
                    {items.map((desc) => {
                      const checked = selectedSet.has(desc.key);
                      const count = countByKey[desc.key];
                      return (
                        <label
                          key={desc.key}
                          className={`flex items-start justify-between gap-3 p-3 rounded-xl border cursor-pointer transition-colors ${
                            checked
                              ? 'border-[#F9A602]/50 bg-indigo-50/40 dark:bg-indigo-950/20 dark:border-indigo-500/40'
                              : 'border-slate-200/80 dark:border-slate-800 hover:bg-slate-50/70 dark:hover:bg-slate-800/40'
                          }`}
                        >
                          <div className="flex items-start gap-3 min-w-0">
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() => toggleKey(desc.key)}
                              className="mt-0.5 h-4 w-4 rounded border-slate-300 dark:border-slate-600 text-[#F9A602] focus:ring-[#F9A602]"
                            />
                            <div className="min-w-0">
                              <div className="text-xs sm:text-sm font-semibold text-slate-900 dark:text-white">
                                {desc.label}
                              </div>
                              <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                                {desc.description}
                              </div>
                            </div>
                          </div>

                          <div className="text-right shrink-0">
                            <div
                              className={`text-xs sm:text-sm font-bold font-mono-num ${
                                count > 0
                                  ? 'text-slate-900 dark:text-white'
                                  : 'text-slate-400 dark:text-slate-500'
                              }`}
                            >
                              {count.toLocaleString('id-ID')}
                            </div>
                            <div className="text-[11px] text-slate-400 dark:text-slate-500">
                              {desc.unitLabel}
                            </div>
                          </div>
                        </label>
                      );
                    })}
                  </div>
                </div>
              );
            })}

            <div className="p-4 sm:p-5 space-y-2.5">
              <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400">
                Modul &amp; Konfigurasi Tambahan (Otomatis Terkompresi .json.gz)
              </div>
              <div className="space-y-2">
                {EXTRA_MODULE_DESCRIPTORS.map((desc) => {
                  const checked = selectedExtraGroups.includes(desc.key);
                  const count = extraGroupCounts[desc.key] ?? 0;
                  return (
                    <label
                      key={desc.key}
                      className={`flex items-start justify-between gap-3 p-3 rounded-xl border cursor-pointer transition-colors ${
                        checked
                          ? 'border-[#F9A602]/50 bg-indigo-50/40 dark:bg-indigo-950/20 dark:border-indigo-500/40'
                          : 'border-slate-200/80 dark:border-slate-800 hover:bg-slate-50/70 dark:hover:bg-slate-800/40'
                      }`}
                    >
                      <div className="flex items-start gap-3 min-w-0">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleExtraGroup(desc.key)}
                          className="mt-0.5 h-4 w-4 rounded border-slate-300 dark:border-slate-600 text-[#F9A602] focus:ring-[#F9A602]"
                        />
                        <div className="min-w-0">
                          <div className="text-xs sm:text-sm font-semibold text-slate-900 dark:text-white">
                            {desc.label}
                          </div>
                          <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                            {desc.description}
                          </div>
                        </div>
                      </div>
                      <div className="text-right shrink-0">
                        <div
                          className={`text-xs sm:text-sm font-bold font-mono-num ${
                            count > 0
                              ? 'text-slate-900 dark:text-white'
                              : 'text-slate-400 dark:text-slate-500'
                          }`}
                        >
                          {count.toLocaleString('id-ID')}
                        </div>
                        <div className="text-[11px] text-slate-400 dark:text-slate-500">
                          {desc.unitLabel}
                        </div>
                      </div>
                    </label>
                  );
                })}
              </div>
            </div>
          </div>
        </div>

        {/* Right: Summary & Download Action Card */}
        <div className="xl:col-span-4 space-y-4">
          {canEditMaster && (
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-3">
              <div className="flex items-center gap-2.5">
                <div className="w-9 h-9 rounded-xl bg-[#DDD5B8]/60 dark:bg-indigo-950/60 text-[#5C4E0E] dark:text-indigo-300 flex items-center justify-center shrink-0">
                  <BookmarkCheck className="w-4.5 h-4.5" />
                </div>
                <h3 className="text-sm font-bold text-[#5C4E0E] dark:text-white">
                  Data Default Aplikasi
                </h3>
              </div>

              {defaultSnapshotMeta && (
                <div className="rounded-xl bg-[#FDF9EC] dark:bg-slate-800/70 border border-[#E8E2CC] dark:border-slate-700 p-2.5 text-[11px] space-y-0.5">
                  <div className="font-semibold text-[#5C4E0E] dark:text-slate-200">
                    Tersimpan: {formatDateTimeID(defaultSnapshotMeta.savedAtISO)}
                  </div>
                  <div className="font-mono-num text-[#7A6A22] dark:text-slate-400">
                    {defaultSnapshotMeta.productCount.toLocaleString('id-ID')} produk ·{' '}
                    {defaultSnapshotMeta.txCount.toLocaleString('id-ID')} transaksi ·{' '}
                    {defaultSnapshotMeta.branchCount} toko/warehouse
                  </div>
                </div>
              )}

              <button
                type="button"
                disabled={isSavingDefault}
                onClick={async () => {
                  setIsSavingDefault(true);
                  try {
                    await saveCurrentDataAsDefault();
                  } finally {
                    setIsSavingDefault(false);
                  }
                }}
                className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 disabled:opacity-60 text-white text-xs sm:text-sm font-semibold transition-colors"
              >
                {isSavingDefault ? (
                  <Loader2 className="w-4 h-4 animate-spin shrink-0" />
                ) : (
                  <BookmarkCheck className="w-4 h-4 shrink-0" />
                )}
                <span>
                  {isSavingDefault
                    ? 'Menyimpan Snapshot Default...'
                    : 'Simpan Semua Data Saat Ini sebagai Default'}
                </span>
              </button>
            </div>
          )}

          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 space-y-4">
            <div className="flex items-center gap-2.5">
              <div className="w-9 h-9 rounded-xl bg-emerald-50 dark:bg-emerald-950/50 text-emerald-600 dark:text-emerald-400 flex items-center justify-center shrink-0">
                <HardDriveDownload className="w-4.5 h-4.5" />
              </div>
              <h3 className="text-sm font-bold text-slate-900 dark:text-white">
                Ringkasan Backup
              </h3>
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div className="rounded-xl bg-slate-50 dark:bg-slate-800/70 p-3">
                <div className="text-[11px] text-slate-500 dark:text-slate-400">Dataset Dipilih</div>
                <div className="mt-1 text-lg font-bold font-mono-num text-slate-900 dark:text-white">
                  {selectedKeys.length + selectedExtraGroups.length}
                  <span className="text-xs font-normal text-slate-400">
                    {' '}
                    / {ALL_BACKUP_DATASET_KEYS.length + ALL_EXTRA_MODULE_KEYS.length}
                  </span>
                </div>
              </div>
              <div className="rounded-xl bg-slate-50 dark:bg-slate-800/70 p-3">
                <div className="text-[11px] text-slate-500 dark:text-slate-400">Total Baris</div>
                <div className="mt-1 text-lg font-bold font-mono-num text-slate-900 dark:text-white">
                  {totalSelectedRecords.toLocaleString('id-ID')}
                </div>
              </div>
            </div>

            <div className="flex items-center justify-between text-xs py-2.5 border-y border-slate-100 dark:border-slate-800">
              <span className="text-slate-500 dark:text-slate-400">Perkiraan Ukuran File</span>
              <span className="font-mono-num font-semibold text-slate-800 dark:text-slate-100">
                {formatBytes(estimatedBytes)}
              </span>
            </div>

            <div className="space-y-1.5">
              <label
                htmlFor="backup-note-input"
                className="block text-xs font-semibold text-slate-700 dark:text-slate-300"
              >
                Catatan Backup <span className="font-normal text-slate-400">(otomatis · dapat diedit)</span>
              </label>
              <input
                id="backup-note-input"
                type="text"
                value={backupNote}
                onChange={(e) => setBackupNote(e.target.value)}
                placeholder={getNextDefaultBackupNote()}
                maxLength={140}
                className="w-full px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 text-xs text-slate-800 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-[#F9A602]/30 focus:border-[#F9A602]"
              />
            </div>

            <button
              type="button"
              disabled={!canExport || selectedKeys.length === 0 || isExporting}
              onClick={handleDownloadBackup}
              className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-[#F9A602] hover:bg-indigo-600 disabled:opacity-50 disabled:cursor-not-allowed text-white text-xs sm:text-sm font-semibold transition-colors whitespace-nowrap"
            >
              <HardDriveDownload className="w-4 h-4 shrink-0" />
              <span>{isExporting ? 'Mengompresi & Mengunduh...' : 'Unduh File Backup (.json.gz)'}</span>
            </button>

            <p className="text-[11px] text-slate-500 dark:text-slate-400 leading-relaxed">
              Simpan file hasil unduhan di komputer atau Google Drive Anda. File ini dapat di-import kembali kapan saja melalui tab <span className="font-semibold text-slate-700 dark:text-slate-200">Import Backup / Pemulihan</span>.
            </p>
          </div>

          {/* Last Backup Info Card */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4 space-y-2.5">
            <div className="flex items-center gap-2 text-xs font-semibold text-slate-800 dark:text-slate-100">
              <Clock className="w-3.5 h-3.5 text-[#F9A602]" />
              <span>Riwayat Backup Terakhir</span>
            </div>
            {lastBackup ? (
              <div className="space-y-1 text-xs">
                <div
                  className="font-semibold text-slate-800 dark:text-slate-100 truncate"
                  title={lastBackup.fileName}
                >
                  {lastBackup.fileName}
                </div>
                <div className="text-[11px] text-slate-500 dark:text-slate-400 font-mono-num">
                  {formatDateTimeID(lastBackup.createdAtISO)} · {formatBytes(lastBackup.sizeBytes)}
                </div>
                <div className="text-[11px] text-slate-500 dark:text-slate-400">
                  {lastBackup.datasetCount} dataset ({lastBackup.totalRecords.toLocaleString('id-ID')}{' '}
                  baris) · oleh {lastBackup.byName}
                </div>
              </div>
            ) : (
              <p className="text-[11px] text-slate-500 dark:text-slate-400">
                Belum pernah melakukan backup dari perangkat ini. Disarankan melakukan backup rutin setelah selesai meng-upload data harian.
              </p>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 2. RESTORE / IMPORT BACKUP PANEL
// ============================================================================

interface RestoreBackupPanelProps {
  onNavigateMonitoring: () => void;
}

export const RestoreBackupPanel: React.FC<RestoreBackupPanelProps> = ({
  onNavigateMonitoring,
}) => {
  const {
    transactions,
    dailyPerfRecords,
    dailyStockSnapshots,
    products,
    branches,
    targets,
    itemTargets,
    histBaselines,
    hijriCalendar,
    uploadLogs,
    currentUser,
    restoreBackupData,
  } = useRetailStore();

  const canImport = currentUser?.permissions.canImport ?? false;
  const canClearData = currentUser?.permissions.canClearData ?? false;

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [loadedFileName, setLoadedFileName] = useState<string>('');
  const [loadedFileSize, setLoadedFileSize] = useState<number>(0);
  const [parseError, setParseError] = useState<string | null>(null);
  const [parsedBackup, setParsedBackup] = useState<RetailBackupFile | null>(null);
  const [selectedKeys, setSelectedKeys] = useState<BackupDatasetKey[]>([]);
  const [restoreMode, setRestoreMode] = useState<'merge' | 'replace'>('merge');
  const [confirmingReplace, setConfirmingReplace] = useState(false);
  const [restoreResult, setRestoreResult] = useState<{
    fileName: string;
    mode: 'merge' | 'replace';
    restoredDatasets: number;
    totalRowsRestored: number;
    restoredAtISO: string;
  } | null>(null);

  const currentCountByKey = useMemo<Record<BackupDatasetKey, number>>(
    () => ({
      transactions: transactions.length,
      dailyPerfRecords: dailyPerfRecords.length,
      dailyStockSnapshots: dailyStockSnapshots.length,
      products: products.length,
      branches: branches.length,
      targets: targets.length,
      itemTargets: itemTargets.length,
      histBaselines: histBaselines.length,
      hijriCalendar: hijriCalendar.length,
      uploadLogs: uploadLogs.length,
    }),
    [
      transactions.length,
      dailyPerfRecords.length,
      dailyStockSnapshots.length,
      products.length,
      branches.length,
      targets.length,
      itemTargets.length,
      histBaselines.length,
      hijriCalendar.length,
      uploadLogs.length,
    ]
  );

  const handleReadFile = async (file: File) => {
    setParseError(null);
    setRestoreResult(null);
    setConfirmingReplace(false);

    const lowerName = file.name.toLowerCase();
    if (
      !lowerName.endsWith('.json') &&
      !lowerName.endsWith('.gz') &&
      file.type &&
      !file.type.includes('json') &&
      !file.type.includes('gzip')
    ) {
      setParseError('Format file harus berupa .json atau .json.gz hasil ekspor dari menu Backup Data.');
      setParsedBackup(null);
      return;
    }

    try {
      const text = await readBackupFileText(file);
      const result = parseAndValidateBackupFile(text);
      if (!result.ok) {
        setParseError(result.error);
        setParsedBackup(null);
        return;
      }

      setLoadedFileName(file.name);
      setLoadedFileSize(file.size);
      setParsedBackup(result.backup);
      setSelectedKeys(result.backup.includedKeys);
      setRestoreMode('merge');
    } catch {
      setParseError('Gagal membaca isi file backup. Pastikan file tidak rusak.');
      setParsedBackup(null);
    }
  };

  const handleFileInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      void handleReadFile(file);
    }
    e.target.value = '';
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    if (!canImport) return;
    const file = e.dataTransfer.files?.[0];
    if (file) {
      void handleReadFile(file);
    }
  };

  const handleResetLoadedFile = () => {
    setParsedBackup(null);
    setLoadedFileName('');
    setLoadedFileSize(0);
    setSelectedKeys([]);
    setParseError(null);
    setConfirmingReplace(false);
  };

  const toggleKey = (key: BackupDatasetKey) => {
    setConfirmingReplace(false);
    setSelectedKeys((prev) =>
      prev.includes(key) ? prev.filter((k) => k !== key) : [...prev, key]
    );
  };

  const selectedBackupRows = useMemo(() => {
    if (!parsedBackup) return 0;
    return selectedKeys.reduce((acc, k) => acc + (parsedBackup.counts[k] ?? 0), 0);
  }, [parsedBackup, selectedKeys]);

  const executeRestore = () => {
    if (!parsedBackup || selectedKeys.length === 0 || !canImport) return;
    if (restoreMode === 'replace' && !canClearData) return;

    const summary = restoreBackupData(parsedBackup.data, selectedKeys, restoreMode, {
      fileName: loadedFileName,
    });
    if (parsedBackup.extras) {
      void restoreBackupExtras(parsedBackup.extras);
    }

    setRestoreResult({
      fileName: loadedFileName,
      mode: restoreMode,
      restoredDatasets: summary.restoredDatasets,
      totalRowsRestored: summary.totalRowsRestored,
      restoredAtISO: new Date().toISOString(),
    });
    setConfirmingReplace(false);
  };

  const handlePrimaryRestoreClick = () => {
    if (restoreMode === 'replace' && !confirmingReplace) {
      setConfirmingReplace(true);
      return;
    }
    executeRestore();
  };

  return (
    <div className="space-y-5">
      {!canImport && (
        <div className="flex items-start gap-3 p-4 rounded-2xl border border-amber-200 dark:border-amber-900/60 bg-amber-50/70 dark:bg-amber-950/30 text-amber-800 dark:text-amber-200">
          <Lock className="w-4 h-4 shrink-0 mt-0.5" />
          <div className="text-xs leading-relaxed">
            <span className="font-semibold">Akses Import Dibatasi:</span> Akun Anda belum memiliki hak akses <span className="font-semibold">Import Data</span> untuk memulihkan data dari file backup. Hubungi Super Admin di menu Seting.
          </div>
        </div>
      )}

      {restoreResult && (
        <div className="flex flex-wrap items-center justify-between gap-3 p-4 rounded-2xl border border-emerald-200 dark:border-emerald-900/60 bg-emerald-50/70 dark:bg-emerald-950/30">
          <div className="flex items-start gap-3">
            <ShieldCheck className="w-5 h-5 text-emerald-600 dark:text-emerald-400 shrink-0 mt-0.5" />
            <div className="text-xs space-y-0.5">
              <div className="font-semibold text-emerald-900 dark:text-emerald-200">
                Pemulihan data selesai ({restoreResult.mode === 'replace' ? 'Timpa Data' : 'Gabung Data'})
              </div>
              <div className="text-emerald-800/90 dark:text-emerald-300/90 font-mono-num">
                {restoreResult.restoredDatasets} dataset ·{' '}
                {restoreResult.totalRowsRestored.toLocaleString('id-ID')} baris dipulihkan dari{' '}
                {restoreResult.fileName}
              </div>
            </div>
          </div>

          <button
            type="button"
            onClick={onNavigateMonitoring}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
          >
            <span>Lihat Status Monitoring</span>
            <ArrowRight className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Step 1: Upload Dropzone */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-xl bg-indigo-50 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-400 flex items-center justify-center shrink-0">
              <RotateCcw className="w-4.5 h-4.5" />
            </div>
            <h2 className="text-sm sm:text-base font-bold text-slate-900 dark:text-white">
              Import File Backup / Pemulihan Data
            </h2>
          </div>

          {parsedBackup && (
            <button
              type="button"
              onClick={handleResetLoadedFile}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 text-xs font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0"
            >
              <RefreshCw className="w-3.5 h-3.5" />
              <span>Ganti File Backup</span>
            </button>
          )}
        </div>

        <input
          ref={fileInputRef}
          type="file"
          accept=".json,.gz,.json.gz,application/json,application/gzip"
          onChange={handleFileInputChange}
          className="hidden"
          disabled={!canImport}
        />

        {!parsedBackup && (
          <div
            onDragOver={(e) => {
              e.preventDefault();
              if (canImport) setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDrop}
            onClick={() => canImport && fileInputRef.current?.click()}
            role="button"
            tabIndex={canImport ? 0 : -1}
            onKeyDown={(e) => {
              if ((e.key === 'Enter' || e.key === ' ') && canImport) {
                e.preventDefault();
                fileInputRef.current?.click();
              }
            }}
            className={`rounded-2xl border-2 border-dashed p-8 text-center transition-colors ${
              !canImport
                ? 'border-slate-200 dark:border-slate-800 bg-slate-50/50 dark:bg-slate-900/50 opacity-60 cursor-not-allowed'
                : isDragging
                  ? 'border-[#F9A602] bg-indigo-50/60 dark:bg-indigo-950/30 cursor-pointer'
                  : 'border-slate-200 dark:border-slate-700 hover:border-[#F9A602]/70 hover:bg-slate-50/80 dark:hover:bg-slate-800/40 cursor-pointer'
            }`}
          >
            <div className="w-12 h-12 rounded-2xl bg-indigo-50 dark:bg-indigo-950/60 text-[#F9A602] dark:text-indigo-400 flex items-center justify-center mx-auto">
              <FileJson className="w-6 h-6" />
            </div>
            <div className="mt-3 text-sm font-semibold text-slate-900 dark:text-white">
              Tarik &amp; letakkan file backup (.json) di sini, atau klik untuk memilih file
            </div>
            <p className="mt-1 text-xs text-slate-500 dark:text-slate-400 max-w-md mx-auto">
              File akan divalidasi dan ditampilkan pratinjaunya terlebih dahulu sebelum data benar-benar dipulihkan.
            </p>
            {canImport && (
              <div className="mt-4">
                <span className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#F9A602] text-white text-xs font-semibold">
                  <UploadCloud className="w-4 h-4" />
                  <span>Pilih File Backup (.json)</span>
                </span>
              </div>
            )}
          </div>
        )}

        {parseError && (
          <div className="flex items-start gap-2.5 p-3.5 rounded-xl border border-rose-200 dark:border-rose-900/60 bg-rose-50/70 dark:bg-rose-950/30 text-rose-700 dark:text-rose-300 text-xs">
            <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
            <span>{parseError}</span>
          </div>
        )}
      </div>

      {/* Step 2: Preview & Restore Configuration */}
      {parsedBackup && (
        <div className="grid grid-cols-1 xl:grid-cols-12 gap-5 items-start">
          {/* Left: Metadata & Dataset Comparison Table */}
          <div className="xl:col-span-8 bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 overflow-hidden">
            {/* Backup Metadata Header */}
            <div className="p-4 sm:p-5 border-b border-slate-200/80 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-800/40">
              <div className="flex flex-wrap items-start justify-between gap-3">
                <div className="flex items-start gap-3 min-w-0">
                  <div className="w-9 h-9 rounded-xl bg-emerald-50 dark:bg-emerald-950/50 text-emerald-600 dark:text-emerald-400 flex items-center justify-center shrink-0">
                    <FileJson className="w-4.5 h-4.5" />
                  </div>
                  <div className="min-w-0">
                    <div className="text-sm font-bold text-slate-900 dark:text-white truncate">
                      {loadedFileName}
                    </div>
                    <div className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5 font-mono-num">
                      Dibuat {formatDateTimeID(parsedBackup.createdAtISO)} ·{' '}
                      {formatBytes(loadedFileSize)} · oleh {parsedBackup.createdBy.fullName} (@
                      {parsedBackup.createdBy.username})
                    </div>
                    {parsedBackup.note && (
                      <div className="mt-1.5 text-xs text-slate-700 dark:text-slate-300">
                        Catatan: <span className="italic">{parsedBackup.note}</span>
                      </div>
                    )}
                  </div>
                </div>

                <div className="flex items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => {
                      setConfirmingReplace(false);
                      setSelectedKeys(parsedBackup.includedKeys);
                    }}
                    className="px-2.5 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px] font-semibold text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                  >
                    Pilih Semua
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setConfirmingReplace(false);
                      setSelectedKeys([]);
                    }}
                    className="px-2.5 py-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-[11px] font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
                  >
                    Batal Pilih
                  </button>
                </div>
              </div>
            </div>

            {/* Dataset Comparison Table */}
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse min-w-[560px]">
                <thead>
                  <tr className="border-b border-slate-200/80 dark:border-slate-800 bg-slate-50/80 dark:bg-slate-800/60 text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400">
                    <th className="py-3 px-4 w-10">Pilih</th>
                    <th className="py-3 px-4">Dataset di File Backup</th>
                    <th className="py-3 px-4 text-right">Isi File Backup</th>
                    <th className="py-3 px-4 text-right">Data Aktif Saat Ini</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80 text-xs">
                  {parsedBackup.includedKeys.map((key) => {
                    const desc = BACKUP_DATASET_DESCRIPTORS.find((d) => d.key === key);
                    const checked = selectedKeys.includes(key);
                    const backupCount = parsedBackup.counts[key] ?? 0;
                    const currentCount = currentCountByKey[key] ?? 0;

                    return (
                      <tr
                        key={key}
                        onClick={() => toggleKey(key)}
                        className={`cursor-pointer transition-colors ${
                          checked
                            ? 'bg-indigo-50/35 dark:bg-indigo-950/20'
                            : 'hover:bg-slate-50/70 dark:hover:bg-slate-800/30'
                        }`}
                      >
                        <td className="py-3 px-4" onClick={(e) => e.stopPropagation()}>
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleKey(key)}
                            aria-label={`Pulihkan ${desc?.label ?? key}`}
                            className="h-4 w-4 rounded border-slate-300 dark:border-slate-600 text-[#F9A602] focus:ring-[#F9A602]"
                          />
                        </td>
                        <td className="py-3 px-4">
                          <div className="font-semibold text-slate-900 dark:text-white">
                            {desc?.label ?? key}
                          </div>
                          <div className="text-[11px] text-slate-400">{desc?.group}</div>
                        </td>
                        <td className="py-3 px-4 text-right font-mono-num">
                          <span className="font-semibold text-slate-900 dark:text-white">
                            {backupCount.toLocaleString('id-ID')}
                          </span>{' '}
                          <span className="text-slate-400">{desc?.unitLabel}</span>
                        </td>
                        <td className="py-3 px-4 text-right font-mono-num text-slate-500 dark:text-slate-400">
                          {currentCount.toLocaleString('id-ID')} {desc?.unitLabel}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>

          {/* Right: Mode Selection & Execute */}
          <div className="xl:col-span-4 bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-5 space-y-4">
            <div className="flex items-center gap-2.5">
              <div className="w-9 h-9 rounded-xl bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200 flex items-center justify-center shrink-0">
                <Layers className="w-4.5 h-4.5" />
              </div>
              <h3 className="text-sm font-bold text-slate-900 dark:text-white">
                Mode Pemulihan Data
              </h3>
            </div>

            <div className="space-y-2.5">
              <label
                className={`block p-3.5 rounded-xl border cursor-pointer transition-colors ${
                  restoreMode === 'merge'
                    ? 'border-[#F9A602] bg-indigo-50/40 dark:bg-indigo-950/25'
                    : 'border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/40'
                }`}
              >
                <div className="flex items-start gap-2.5">
                  <input
                    type="radio"
                    name="restoreMode"
                    checked={restoreMode === 'merge'}
                    onChange={() => {
                      setRestoreMode('merge');
                      setConfirmingReplace(false);
                    }}
                    className="mt-0.5 text-[#F9A602] focus:ring-[#F9A602]"
                  />
                  <div>
                    <div className="text-xs font-bold text-slate-900 dark:text-white">
                      Gabungkan Data (Merge)
                    </div>
                    <p className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5 leading-relaxed">
                      Menambahkan data dari backup dan memperbarui data yang sama tanpa menghapus data lain yang sudah ada.
                    </p>
                  </div>
                </div>
              </label>

              <label
                className={`block p-3.5 rounded-xl border transition-colors ${
                  !canClearData
                    ? 'border-slate-200 dark:border-slate-800 opacity-55 cursor-not-allowed'
                    : restoreMode === 'replace'
                      ? 'border-rose-500 bg-rose-50/40 dark:bg-rose-950/25 cursor-pointer'
                      : 'border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/40 cursor-pointer'
                }`}
              >
                <div className="flex items-start gap-2.5">
                  <input
                    type="radio"
                    name="restoreMode"
                    disabled={!canClearData}
                    checked={restoreMode === 'replace'}
                    onChange={() => {
                      if (!canClearData) return;
                      setRestoreMode('replace');
                      setConfirmingReplace(false);
                    }}
                    className="mt-0.5 text-rose-600 focus:ring-rose-500"
                  />
                  <div>
                    <div className="text-xs font-bold text-slate-900 dark:text-white">
                      Timpa Data Saat Ini (Replace)
                    </div>
                    <p className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5 leading-relaxed">
                      Mengganti seluruh isi dataset yang dicentang persis sesuai isi file backup. Data aktif yang tidak ada di backup akan terhapus.
                    </p>
                    {!canClearData && (
                      <div className="mt-1 text-[11px] text-amber-600 dark:text-amber-400 font-medium">
                        Memerlukan izin Hapus/Bersihkan Data.
                      </div>
                    )}
                  </div>
                </div>
              </label>
            </div>

            <div className="rounded-xl bg-slate-50 dark:bg-slate-800/70 p-3 space-y-1 text-xs">
              <div className="flex items-center justify-between">
                <span className="text-slate-500 dark:text-slate-400">Dataset Dipulihkan</span>
                <span className="font-mono-num font-bold text-slate-900 dark:text-white">
                  {selectedKeys.length} dataset
                </span>
              </div>
              <div className="flex items-center justify-between">
                <span className="text-slate-500 dark:text-slate-400">Total Baris Diproses</span>
                <span className="font-mono-num font-bold text-slate-900 dark:text-white">
                  {selectedBackupRows.toLocaleString('id-ID')} baris
                </span>
              </div>
            </div>

            {restoreMode === 'replace' && confirmingReplace ? (
              <div className="p-3.5 rounded-xl border border-rose-200 dark:border-rose-900/70 bg-rose-50/70 dark:bg-rose-950/35 space-y-3">
                <div className="flex items-start gap-2 text-xs text-rose-800 dark:text-rose-200">
                  <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5 text-rose-600 dark:text-rose-400" />
                  <div>
                    <span className="font-bold">Konfirmasi Timpa Data:</span> Seluruh data aktif pada{' '}
                    <span className="font-semibold">{selectedKeys.length} dataset</span> yang dipilih akan diganti total dengan isi file backup. Lanjutkan?
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={executeRestore}
                    className="flex-1 px-3 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-semibold transition-colors whitespace-nowrap"
                  >
                    Ya, Timpa &amp; Pulihkan
                  </button>
                  <button
                    type="button"
                    onClick={() => setConfirmingReplace(false)}
                    className="px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-slate-700 dark:text-slate-200 whitespace-nowrap"
                  >
                    Batal
                  </button>
                </div>
              </div>
            ) : (
              <button
                type="button"
                disabled={!canImport || selectedKeys.length === 0}
                onClick={handlePrimaryRestoreClick}
                className={`w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl text-white text-xs sm:text-sm font-semibold transition-colors disabled:opacity-50 disabled:cursor-not-allowed whitespace-nowrap ${
                  restoreMode === 'replace'
                    ? 'bg-rose-600 hover:bg-rose-700'
                    : 'bg-[#F9A602] hover:bg-indigo-600'
                }`}
              >
                <RotateCcw className="w-4 h-4 shrink-0" />
                <span>
                  {restoreMode === 'replace'
                    ? 'Timpa & Pulihkan Data'
                    : 'Pulihkan & Gabungkan Data'}
                </span>
              </button>
            )}

            <div className="flex items-start gap-2 text-[11px] text-slate-500 dark:text-slate-400">
              <Info className="w-3.5 h-3.5 shrink-0 mt-0.5" />
              <span>
                Data yang tidak dicentang tidak akan berubah. Setelah selesai, seluruh laporan di dashboard langsung memperbarui otomatis.
              </span>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
