import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  CalendarClock,
  CheckCircle2,
  Clock,
  Database,
  Download,
  FolderCheck,
  FolderOpen,
  HardDrive,
  HardDriveDownload,
  Loader2,
  RefreshCw,
  RotateCcw,
  Save,
  ShieldCheck,
  Trash2,
  UploadCloud,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import {
  AutoBackupTrigger,
  IdbAutoBackupIndexItem,
  ServerBackupFileEntry,
  clearSavedBrowserDirectoryHandle,
  deleteIdbAutoBackupSnapshot,
  deleteServerLocalBackup,
  getBrowserDirectoryPermissionState,
  isBrowserDirectoryPickerSupported,
  listIdbAutoBackupSnapshots,
  listServerLocalBackups,
  pickBrowserBackupDirectory,
  readIdbAutoBackupSnapshot,
  readServerLocalBackup,
  requestBrowserDirectoryPermission,
} from '../../utils/autoBackup';
import {
  ALL_BACKUP_DATASET_KEYS,
  RetailBackupFile,
  downloadBackupJsonFile,
  formatBytes,
  parseAndValidateBackupFile,
} from '../../utils/backupRestore';
import { formatDateID } from '../../utils/formatters';

interface UnifiedBackupItem {
  id: string;
  source: 'server' | 'idb';
  fileName: string;
  createdAtISO: string;
  trigger: AutoBackupTrigger;
  sizeBytes: number;
  note?: string;
  totalRecords?: number;
  savedLocations?: string[];
}

function formatDateTimeShort(iso?: string): string {
  if (!iso) return '-';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  const datePart = formatDateID(iso.slice(0, 10));
  const hh = String(d.getHours()).padStart(2, '0');
  const mm = String(d.getMinutes()).padStart(2, '0');
  return `${datePart}, ${hh}:${mm}`;
}

function getTriggerLabel(trigger: AutoBackupTrigger): {
  label: string;
  className: string;
} {
  if (trigger === 'upload') {
    return {
      label: 'Pasca Upload',
      className:
        'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/40 dark:text-emerald-300 dark:border-emerald-800/60',
    };
  }
  if (trigger === 'scheduled') {
    return {
      label: 'Jadwal Harian',
      className:
        'bg-indigo-50 text-indigo-700 border-indigo-200 dark:bg-indigo-950/40 dark:text-indigo-300 dark:border-indigo-800/60',
    };
  }
  return {
    label: 'Manual Cepat',
    className:
      'bg-[#FAF5E4] text-[#5C4E0E] border-[#DDD5B8] dark:bg-slate-800 dark:text-slate-200 dark:border-slate-700',
  };
}

export const AutoBackupSettingsPanel: React.FC = () => {
  const {
    autoBackupConfig,
    autoBackupServerPath,
    isAutoBackingUp,
    updateAutoBackupConfig,
    triggerAutoBackup,
    restoreBackupData,
    currentUser,
    pushToast,
  } = useRetailStore();

  const canConfigure = Boolean(
    currentUser?.permissions.canExport ||
      currentUser?.permissions.canEditMaster ||
      currentUser?.permissions.canManageUsers
  );
  const canRestore = Boolean(currentUser?.permissions.canImport);
  const canReplaceRestore = Boolean(
    currentUser?.permissions.canImport && currentUser?.permissions.canClearData
  );
  const canDeleteFiles = Boolean(
    currentUser?.permissions.canClearData ||
      currentUser?.permissions.canEditMaster ||
      currentUser?.permissions.canManageUsers
  );

  // Local form state synced from store config
  const [enabledOnUpload, setEnabledOnUpload] = useState(autoBackupConfig.enabledOnUpload);
  const [dailyScheduleEnabled, setDailyScheduleEnabled] = useState(
    autoBackupConfig.dailyScheduleEnabled
  );
  const [scheduleTime, setScheduleTime] = useState(autoBackupConfig.scheduleTime);
  const [serverFolderSubpath, setServerFolderSubpath] = useState(
    autoBackupConfig.serverFolderSubpath
  );
  const [browserFolderName, setBrowserFolderName] = useState(autoBackupConfig.browserFolderName);
  const [maxRetention, setMaxRetention] = useState(autoBackupConfig.maxRetention);
  const [savingConfig, setSavingConfig] = useState(false);

  // Browser native folder picker state
  const pickerSupported = useMemo(() => isBrowserDirectoryPickerSupported(), []);
  const [dirPermission, setDirPermission] = useState<'none' | 'granted' | 'prompt' | 'denied'>(
    'none'
  );
  const [pickingFolder, setPickingFolder] = useState(false);

  // Saved backup list state
  const [serverFolderPath, setServerFolderPath] = useState(autoBackupServerPath);
  const [serverFiles, setServerFiles] = useState<ServerBackupFileEntry[]>([]);
  const [idbSnapshots, setIdbSnapshots] = useState<IdbAutoBackupIndexItem[]>([]);
  const [loadingList, setLoadingList] = useState(true);
  const [busyItemId, setBusyItemId] = useState<string | null>(null);

  // Restore confirmation modal state
  const [restoreTarget, setRestoreTarget] = useState<{
    item: UnifiedBackupItem;
    backup: RetailBackupFile;
  } | null>(null);
  const [restoreMode, setRestoreMode] = useState<'merge' | 'replace'>('replace');

  useEffect(() => {
    setEnabledOnUpload(autoBackupConfig.enabledOnUpload);
    setDailyScheduleEnabled(autoBackupConfig.dailyScheduleEnabled);
    setScheduleTime(autoBackupConfig.scheduleTime);
    setServerFolderSubpath(autoBackupConfig.serverFolderSubpath);
    setBrowserFolderName(autoBackupConfig.browserFolderName);
    setMaxRetention(autoBackupConfig.maxRetention);
  }, [autoBackupConfig]);

  useEffect(() => {
    if (autoBackupServerPath) {
      setServerFolderPath(autoBackupServerPath);
    }
  }, [autoBackupServerPath]);

  const refreshPermissionState = useCallback(async () => {
    const state = await getBrowserDirectoryPermissionState();
    setDirPermission(state);
  }, []);

  const refreshBackupLists = useCallback(async () => {
    setLoadingList(true);
    try {
      const [srv, idb] = await Promise.all([
        listServerLocalBackups(autoBackupConfig.serverFolderSubpath),
        listIdbAutoBackupSnapshots(),
      ]);
      if (srv.ok) {
        setServerFiles(srv.files);
        if (srv.folderPath) setServerFolderPath(srv.folderPath);
      } else {
        setServerFiles([]);
      }
      setIdbSnapshots(idb);
    } finally {
      setLoadingList(false);
    }
  }, [autoBackupConfig.serverFolderSubpath]);

  useEffect(() => {
    void refreshPermissionState();
    void refreshBackupLists();
  }, [refreshPermissionState, refreshBackupLists]);

  useEffect(() => {
    const handler = () => {
      void refreshBackupLists();
    };
    window.addEventListener('mdmkt:autobackup-updated', handler);
    return () => window.removeEventListener('mdmkt:autobackup-updated', handler);
  }, [refreshBackupLists]);

  const isDirty =
    enabledOnUpload !== autoBackupConfig.enabledOnUpload ||
    dailyScheduleEnabled !== autoBackupConfig.dailyScheduleEnabled ||
    scheduleTime !== autoBackupConfig.scheduleTime ||
    serverFolderSubpath.trim() !== autoBackupConfig.serverFolderSubpath.trim() ||
    browserFolderName.trim() !== autoBackupConfig.browserFolderName.trim() ||
    maxRetention !== autoBackupConfig.maxRetention;

  const handleSaveConfig = async () => {
    if (!canConfigure) {
      pushToast('Akun Anda tidak memiliki izin untuk mengubah pengaturan Auto Backup', 'warning');
      return;
    }
    setSavingConfig(true);
    try {
      const res = await updateAutoBackupConfig({
        enabledOnUpload,
        dailyScheduleEnabled,
        scheduleTime,
        serverFolderSubpath: serverFolderSubpath.trim(),
        browserFolderName: browserFolderName.trim(),
        maxRetention,
      });
      if (res.resolvedFolderPath) {
        setServerFolderPath(res.resolvedFolderPath);
      }
      if (res.ok) {
        pushToast('Pengaturan Auto Backup berhasil disimpan', 'success');
      } else {
        pushToast(
          res.error || 'Pengaturan disimpan di browser lokal (server tidak merespons)',
          'warning'
        );
      }
      await refreshBackupLists();
    } finally {
      setSavingConfig(false);
    }
  };

  const handlePickBrowserFolder = async () => {
    if (!canConfigure) return;
    setPickingFolder(true);
    try {
      const res = await pickBrowserBackupDirectory();
      if (res.cancelled) return;
      if (!res.ok || !res.folderName) {
        pushToast(res.error || 'Gagal memilih folder komputer', 'warning');
        return;
      }
      setBrowserFolderName(res.folderName);
      setDirPermission('granted');
      await updateAutoBackupConfig({ browserFolderName: res.folderName });
      pushToast(`Folder komputer "${res.folderName}" aktif untuk Auto Backup`, 'success');
    } finally {
      setPickingFolder(false);
    }
  };

  const handleRequestBrowserPermission = async () => {
    const granted = await requestBrowserDirectoryPermission();
    await refreshPermissionState();
    if (granted) {
      pushToast('Izin akses tulis folder komputer berhasil diaktifkan kembali', 'success');
    } else {
      pushToast('Izin akses tulis folder ditolak. Silakan pilih ulang folder komputer.', 'warning');
    }
  };

  const handleClearBrowserFolder = async () => {
    await clearSavedBrowserDirectoryHandle();
    setBrowserFolderName('');
    setDirPermission('none');
    await updateAutoBackupConfig({ browserFolderName: '' });
    pushToast('Pilihan folder komputer dihapus', 'info');
  };

  const handleRunBackupNow = async () => {
    if (!canConfigure) {
      pushToast('Akun Anda tidak memiliki izin membuat backup', 'warning');
      return;
    }
    // Save unsaved edits first so the test backup uses the latest folder & settings
    if (isDirty) {
      await updateAutoBackupConfig({
        enabledOnUpload,
        dailyScheduleEnabled,
        scheduleTime,
        serverFolderSubpath: serverFolderSubpath.trim(),
        browserFolderName: browserFolderName.trim(),
        maxRetention,
      });
    }
    const result = await triggerAutoBackup('manual', 'Uji Auto Backup Manual');
    if (result.ok) {
      const destinations: string[] = [];
      if (result.savedToServer) destinations.push('Folder Server Lokal');
      if (result.savedToBrowserFolder) {
        destinations.push(`Folder PC (${result.browserFolderName || browserFolderName})`);
      }
      if (result.savedToIdb) destinations.push('Pemulihan Cepat Browser');
      pushToast(
        `Auto Backup tersimpan (${formatBytes(result.sizeBytes)}) ke: ${destinations.join(', ')}`,
        'success'
      );
      await refreshBackupLists();
    } else {
      pushToast('Gagal membuat file Auto Backup. Periksa izin folder penyimpanan.', 'warning');
    }
  };

  // Merge server disk files & IndexedDB recovery snapshots (avoiding duplicate filenames when possible)
  const unifiedItems = useMemo<UnifiedBackupItem[]>(() => {
    const items: UnifiedBackupItem[] = [];
    const seenServerFiles = new Set<string>();

    for (const f of serverFiles) {
      seenServerFiles.add(f.fileName);
      const idbMatch = idbSnapshots.find((s) => s.fileName === f.fileName);
      items.push({
        id: `srv:${f.fileName}`,
        source: 'server',
        fileName: f.fileName,
        createdAtISO: f.modifiedAtISO,
        trigger: f.trigger,
        sizeBytes: f.sizeBytes,
        note: idbMatch?.note,
        totalRecords: idbMatch?.totalRecords,
        savedLocations: idbMatch?.savedLocations ?? ['Folder Server Lokal'],
      });
    }

    for (const snap of idbSnapshots) {
      if (seenServerFiles.has(snap.fileName)) continue;
      items.push({
        id: `idb:${snap.id}`,
        source: 'idb',
        fileName: snap.fileName,
        createdAtISO: snap.createdAtISO,
        trigger: snap.trigger,
        sizeBytes: snap.sizeBytes,
        note: snap.note,
        totalRecords: snap.totalRecords,
        savedLocations: snap.savedLocations,
      });
    }

    return items.sort(
      (a, b) => new Date(b.createdAtISO).getTime() - new Date(a.createdAtISO).getTime()
    );
  }, [serverFiles, idbSnapshots]);

  const loadPayloadForItem = async (item: UnifiedBackupItem): Promise<RetailBackupFile | null> => {
    if (item.source === 'server') {
      const res = await readServerLocalBackup(
        item.fileName,
        autoBackupConfig.serverFolderSubpath
      );
      if (!res.ok || !res.content) {
        pushToast(res.error || 'Gagal membaca file backup dari folder lokal', 'warning');
        return null;
      }
      const parsed = parseAndValidateBackupFile(res.content);
      if (!parsed.ok) {
        pushToast(parsed.error, 'warning');
        return null;
      }
      return parsed.backup;
    }

    const snapId = item.id.replace(/^idb:/, '');
    const snap = await readIdbAutoBackupSnapshot(snapId);
    if (!snap) {
      pushToast('Snapshot pemulihan browser tidak ditemukan atau sudah terhapus', 'warning');
      return null;
    }
    return snap;
  };

  const handleOpenRestore = async (item: UnifiedBackupItem) => {
    if (!canRestore) {
      pushToast('Akun Anda tidak memiliki izin untuk memulihkan (import) data backup', 'warning');
      return;
    }
    setBusyItemId(item.id);
    try {
      const backup = await loadPayloadForItem(item);
      if (!backup) return;
      setRestoreMode(canReplaceRestore ? 'replace' : 'merge');
      setRestoreTarget({ item, backup });
    } finally {
      setBusyItemId(null);
    }
  };

  const handleConfirmRestore = () => {
    if (!restoreTarget) return;
    const { item, backup } = restoreTarget;
    const keysToRestore =
      backup.includedKeys && backup.includedKeys.length > 0
        ? backup.includedKeys
        : ALL_BACKUP_DATASET_KEYS.filter((k) => Boolean(backup.data[k]));
    const modeToUse: 'merge' | 'replace' =
      restoreMode === 'replace' && canReplaceRestore ? 'replace' : 'merge';

    const result = restoreBackupData(backup.data, keysToRestore, modeToUse, {
      fileName: item.fileName,
    });
    pushToast(
      `Pemulihan selesai (${modeToUse === 'replace' ? 'Timpa Total' : 'Gabung'}): ${result.restoredDatasets} dataset, ${result.totalRowsRestored.toLocaleString('id-ID')} baris dipulihkan`,
      'success'
    );
    setRestoreTarget(null);
  };

  const handleDownloadItem = async (item: UnifiedBackupItem) => {
    setBusyItemId(item.id);
    try {
      const backup = await loadPayloadForItem(item);
      if (!backup) return;
      downloadBackupJsonFile(backup, item.fileName);
      pushToast(`File ${item.fileName} berhasil diunduh`, 'success');
    } finally {
      setBusyItemId(null);
    }
  };

  const handleDeleteItem = async (item: UnifiedBackupItem) => {
    if (!canDeleteFiles) {
      pushToast('Akun Anda tidak memiliki izin menghapus file backup', 'warning');
      return;
    }
    setBusyItemId(item.id);
    try {
      if (item.source === 'server') {
        const res = await deleteServerLocalBackup(
          item.fileName,
          autoBackupConfig.serverFolderSubpath
        );
        if (!res.ok) {
          pushToast(res.error || 'Gagal menghapus file backup dari folder lokal', 'warning');
          return;
        }
        // Also remove matching IDB snapshot if present
        const matched = idbSnapshots.find((s) => s.fileName === item.fileName);
        if (matched) {
          await deleteIdbAutoBackupSnapshot(matched.id);
        }
      } else {
        const snapId = item.id.replace(/^idb:/, '');
        await deleteIdbAutoBackupSnapshot(snapId);
      }
      pushToast(`File backup ${item.fileName} telah dihapus`, 'info');
      await refreshBackupLists();
    } finally {
      setBusyItemId(null);
    }
  };

  return (
    <div className="space-y-5">
      {/* Top Status Strip */}
      <div className="grid grid-cols-1 sm:grid-cols-3 gap-3.5">
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-medium text-[#7A6A22] dark:text-slate-400">
              Auto Backup Pasca Upload
            </span>
            <UploadCloud className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />
          </div>
          <div className="mt-1.5 flex items-center gap-2">
            <span
              className={`inline-flex items-center gap-1.5 text-sm font-bold ${
                autoBackupConfig.enabledOnUpload
                  ? 'text-emerald-700 dark:text-emerald-400'
                  : 'text-slate-500 dark:text-slate-400'
              }`}
            >
              <CheckCircle2 className="w-4 h-4" />
              {autoBackupConfig.enabledOnUpload ? 'Aktif Otomatis' : 'Nonaktif'}
            </span>
          </div>
          <p className="mt-1 text-[11px] text-[#7A6A22] dark:text-slate-400">
            Menyimpan cadangan otomatis setiap kali import Excel/CSV selesai
          </p>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-medium text-[#7A6A22] dark:text-slate-400">
              Jadwal Harian Otomatis
            </span>
            <CalendarClock className="w-4 h-4 text-[#5C4E0E] dark:text-[#F9A602]" />
          </div>
          <div className="mt-1.5 text-sm font-bold text-[#5C4E0E] dark:text-white font-mono-num">
            {autoBackupConfig.dailyScheduleEnabled
              ? `Setiap Hari · Pukul ${autoBackupConfig.scheduleTime}`
              : 'Tidak Dijadwalkan'}
          </div>
          <p className="mt-1 text-[11px] text-[#7A6A22] dark:text-slate-400">
            {autoBackupConfig.lastScheduledDateISO
              ? `Terjadwal terakhir: ${formatDateID(autoBackupConfig.lastScheduledDateISO)}`
              : 'Berjalan otomatis saat aplikasi terbuka sesuai jam target'}
          </p>
        </div>

        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-medium text-[#7A6A22] dark:text-slate-400">
              Auto Backup Terakhir
            </span>
            <ShieldCheck className="w-4 h-4 text-amber-600 dark:text-amber-400" />
          </div>
          <div className="mt-1.5 text-sm font-bold text-[#5C4E0E] dark:text-white truncate">
            {autoBackupConfig.lastAutoBackupAtISO
              ? formatDateTimeShort(autoBackupConfig.lastAutoBackupAtISO)
              : 'Belum Pernah'}
          </div>
          <p className="mt-1 text-[11px] text-[#7A6A22] dark:text-slate-400 truncate">
            {autoBackupConfig.lastAutoBackupFileName || 'Klik "Backup Sekarang" untuk uji coba'}
          </p>
        </div>
      </div>

      {/* Main Configuration Card */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 space-y-6">
        <div className="flex flex-wrap items-start justify-between gap-3 border-b border-[#E8E2CC] dark:border-slate-800 pb-4">
          <div>
            <h2 className="text-base font-bold text-[#5C4E0E] dark:text-white flex items-center gap-2">
              <HardDriveDownload className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
              <span>Pengaturan Auto Backup &amp; Folder Penyimpanan</span>
            </h2>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
              Lindungi seluruh data master, stok, dan transaksi dengan pencadangan otomatis setelah upload maupun terjadwal harian.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleRunBackupNow}
              disabled={isAutoBackingUp || !canConfigure}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-[#D4CCB0] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-100 text-xs font-semibold transition-colors disabled:opacity-50"
            >
              {isAutoBackingUp ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <HardDriveDownload className="w-3.5 h-3.5" />
              )}
              <span>{isAutoBackingUp ? 'Menyimpan Backup...' : 'Backup Sekarang (Uji)'}</span>
            </button>

            <button
              type="button"
              onClick={handleSaveConfig}
              disabled={savingConfig || !canConfigure || !isDirty}
              className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#5C4E0E] hover:bg-[#493D0A] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors disabled:opacity-45"
            >
              {savingConfig ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Save className="w-3.5 h-3.5" />
              )}
              <span>Simpan Pengaturan</span>
            </button>
          </div>
        </div>

        {/* Section 1: Triggers & Daily Schedule */}
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
          {/* Post-Upload Trigger */}
          <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-950/40 p-4 space-y-3">
            <div className="flex items-start justify-between gap-3">
              <div>
                <div className="text-sm font-bold text-[#5C4E0E] dark:text-white">
                  1. Auto Backup Setelah Selesai Upload Data
                </div>
                <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
                  Setiap kali upload Master Produk, Stok Harian, Sales Invoice, SPD/STD/APC, atau Target selesai, aplikasi langsung membuat cadangan otomatis.
                </p>
              </div>
              <button
                type="button"
                role="switch"
                aria-checked={enabledOnUpload}
                disabled={!canConfigure}
                onClick={() => setEnabledOnUpload((prev) => !prev)}
                className={`relative inline-flex h-6 w-11 shrink-0 cursor-pointer rounded-full border-2 border-transparent transition-colors focus:outline-none disabled:opacity-50 ${
                  enabledOnUpload
                    ? 'bg-emerald-600 dark:bg-emerald-500'
                    : 'bg-slate-300 dark:bg-slate-700'
                }`}
              >
                <span
                  className={`pointer-events-none inline-block h-5 w-5 transform rounded-full bg-white shadow transition ${
                    enabledOnUpload ? 'translate-x-5' : 'translate-x-0'
                  }`}
                />
              </button>
            </div>
            <div className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400 pt-1 border-t border-[#E8E2CC]/70 dark:border-slate-800">
              Status:{' '}
              <span className="font-bold text-[#5C4E0E] dark:text-slate-200">
                {enabledOnUpload
                  ? 'Aktif — cadangan dibuat otomatis sesaat setelah upload berhasil'
                  : 'Nonaktif — hanya berjalan sesuai jadwal atau klik manual'}
              </span>
            </div>
          </div>

          {/* Daily Schedule & Time */}
          <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-950/40 p-4 space-y-3.5">
            <div className="flex items-start justify-between gap-3">
              <div>
                <div className="text-sm font-bold text-[#5C4E0E] dark:text-white">
                  2. Jadwal Auto Backup Harian
                </div>
                <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
                  Tentukan apakah auto backup dilakukan setiap hari dan pada pukul berapa.
                </p>
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              {/* Every Day: Yes / No */}
              <div>
                <label className="block text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400 mb-1.5">
                  Jalankan Setiap Hari?
                </label>
                <div className="grid grid-cols-2 gap-1.5 p-1 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700">
                  <button
                    type="button"
                    disabled={!canConfigure}
                    onClick={() => setDailyScheduleEnabled(true)}
                    className={`py-1.5 px-2.5 rounded-lg text-xs font-semibold transition-colors ${
                      dailyScheduleEnabled
                        ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white shadow-xs'
                        : 'text-[#7A6A22] dark:text-slate-400 hover:bg-[#FAF5E4] dark:hover:bg-slate-800'
                    }`}
                  >
                    Ya, Setiap Hari
                  </button>
                  <button
                    type="button"
                    disabled={!canConfigure}
                    onClick={() => setDailyScheduleEnabled(false)}
                    className={`py-1.5 px-2.5 rounded-lg text-xs font-semibold transition-colors ${
                      !dailyScheduleEnabled
                        ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-700 dark:text-white shadow-xs'
                        : 'text-[#7A6A22] dark:text-slate-400 hover:bg-[#FAF5E4] dark:hover:bg-slate-800'
                    }`}
                  >
                    Tidak
                  </button>
                </div>
              </div>

              {/* Time Input */}
              <div>
                <label
                  htmlFor="auto-backup-time"
                  className="block text-[11px] font-semibold uppercase tracking-wide text-[#7A6A22] dark:text-slate-400 mb-1.5"
                >
                  Jam Auto Backup (WIB/Lokal)
                </label>
                <div className="relative">
                  <Clock className="w-4 h-4 text-[#7A6A22] dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    id="auto-backup-time"
                    type="time"
                    value={scheduleTime}
                    disabled={!canConfigure || !dailyScheduleEnabled}
                    onChange={(e) => setScheduleTime(e.target.value || '18:00')}
                    className="w-full pl-9 pr-3 py-2 text-xs sm:text-sm font-semibold font-mono-num rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40 disabled:opacity-50"
                  />
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Section 2: Folder Selection & Retention */}
        <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/60 dark:bg-slate-950/40 p-4 sm:p-5 space-y-4">
          <div>
            <div className="text-sm font-bold text-[#5C4E0E] dark:text-white flex items-center gap-2">
              <FolderOpen className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
              <span>3. Folder Penyimpanan File Auto Backup</span>
            </div>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
              Anda dapat memilih folder langsung di komputer (PC/Laptop) dan/atau mengatur subfolder penyimpanan lokal server aplikasi.
            </p>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            {/* A. Browser Native Computer Folder Picker */}
            <div className="bg-white dark:bg-slate-900 rounded-xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-3">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                  A. Pilih Folder di Komputer (PC / Drive Lokal)
                </span>
                {browserFolderName ? (
                  dirPermission === 'granted' ? (
                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200 dark:bg-emerald-950/40 dark:text-emerald-300 dark:border-emerald-800/60">
                      <FolderCheck className="w-3 h-3" />
                      Siap Menulis
                    </span>
                  ) : (
                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-semibold bg-amber-50 text-amber-700 border border-amber-200 dark:bg-amber-950/40 dark:text-amber-300 dark:border-amber-800/60">
                      <AlertCircle className="w-3 h-3" />
                      Perlu Izin Ulang
                    </span>
                  )
                ) : (
                  <span className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                    Opsional (Chrome / Edge)
                  </span>
                )}
              </div>

              <div className="px-3 py-2.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-950 border border-[#E8E2CC] dark:border-slate-800 text-xs flex items-center justify-between gap-2">
                <div className="flex items-center gap-2 min-w-0">
                  <FolderOpen className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
                  <span className="font-semibold text-[#5C4E0E] dark:text-slate-200 truncate">
                    {browserFolderName
                      ? `Folder terpilih: ${browserFolderName}`
                      : 'Belum memilih folder di komputer'}
                  </span>
                </div>
                {browserFolderName && canConfigure && (
                  <button
                    type="button"
                    onClick={handleClearBrowserFolder}
                    title="Hapus pilihan folder"
                    className="p-1 rounded-lg text-slate-400 hover:text-rose-600 dark:hover:text-rose-400 transition-colors"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  disabled={!canConfigure || pickingFolder || !pickerSupported}
                  onClick={handlePickBrowserFolder}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-indigo-950/50 dark:hover:bg-indigo-950 border border-[#D4CCB0] dark:border-indigo-700/70 text-[#5C4E0E] dark:text-indigo-200 text-xs font-semibold transition-colors disabled:opacity-50"
                >
                  {pickingFolder ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <FolderOpen className="w-3.5 h-3.5" />
                  )}
                  <span>{browserFolderName ? 'Ganti Folder Komputer' : 'Pilih Folder Komputer'}</span>
                </button>

                {browserFolderName && dirPermission !== 'granted' && (
                  <button
                    type="button"
                    onClick={handleRequestBrowserPermission}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl bg-amber-50 hover:bg-amber-100 dark:bg-amber-950/40 dark:hover:bg-amber-950/70 border border-amber-200 dark:border-amber-800 text-amber-800 dark:text-amber-300 text-xs font-semibold transition-colors"
                  >
                    <CheckCircle2 className="w-3.5 h-3.5" />
                    <span>Aktifkan Izin Tulis</span>
                  </button>
                )}
              </div>

              <p className="text-[11px] text-[#7A6A22] dark:text-slate-400 leading-relaxed">
                {pickerSupported
                  ? 'Saat membuka aplikasi langsung di localhost (Chrome/Edge), file .json akan otomatis ditulis langsung ke folder PC pilihan Anda.'
                  : 'Browser ini tidak mendukung pemilihan folder PC langsung. File Auto Backup tetap otomatis tersimpan aman di Folder Server Lokal (bagian B).'}
              </p>
            </div>

            {/* B. Local Server Folder + Retention */}
            <div className="bg-white dark:bg-slate-900 rounded-xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-3">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                  B. Folder Penyimpanan Server Lokal (Otomatis Aktif)
                </span>
                <HardDrive className="w-4 h-4 text-emerald-600 dark:text-emerald-400" />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
                <div className="sm:col-span-2">
                  <label
                    htmlFor="auto-backup-subpath"
                    className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1"
                  >
                    Subfolder Penyimpanan (Opsional)
                  </label>
                  <input
                    id="auto-backup-subpath"
                    type="text"
                    value={serverFolderSubpath}
                    disabled={!canConfigure}
                    onChange={(e) => setServerFolderSubpath(e.target.value)}
                    placeholder="Contoh: harian atau 2026/toko"
                    className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-950 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40 disabled:opacity-50"
                  />
                </div>

                <div>
                  <label
                    htmlFor="auto-backup-retention"
                    className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1"
                  >
                    Maksimal File
                  </label>
                  <select
                    id="auto-backup-retention"
                    value={maxRetention}
                    disabled={!canConfigure}
                    onChange={(e) => setMaxRetention(Number(e.target.value) || 15)}
                    className="w-full px-3 py-2 text-xs font-semibold rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-950 text-[#5C4E0E] dark:text-white focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40 disabled:opacity-50"
                  >
                    <option value={5}>5 file terakhir</option>
                    <option value={10}>10 file terakhir</option>
                    <option value={15}>15 file terakhir</option>
                    <option value={30}>30 file terakhir</option>
                    <option value={50}>50 file terakhir</option>
                  </select>
                </div>
              </div>

              <div className="px-3 py-2 rounded-xl bg-[#FDF9EC] dark:bg-slate-950 border border-[#E8E2CC] dark:border-slate-800 text-[11px] text-[#7A6A22] dark:text-slate-400 break-all">
                <span className="font-semibold text-[#5C4E0E] dark:text-slate-300">
                  Lokasi folder aktif:{' '}
                </span>
                <span className="font-mono">{serverFolderPath || 'backups/'}</span>
              </div>

              <p className="text-[11px] text-[#7A6A22] dark:text-slate-400 leading-relaxed">
                File lama otomatis dibersihkan sesuai batas maksimal file agar kapasitas penyimpanan tetap ringan.
              </p>
            </div>
          </div>
        </div>
      </div>

      {/* Saved Auto Backups History & 1-Click Restore */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 sm:p-6 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h3 className="text-base font-bold text-[#5C4E0E] dark:text-white flex items-center gap-2">
              <Database className="w-4 h-4 text-[#7A6A22] dark:text-[#F9A602]" />
              <span>Daftar File Auto Backup &amp; Pemulihan Cepat (1-Klik)</span>
            </h3>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-0.5">
              Jika terjadi kesalahan upload atau error data, pilih titik backup di bawah lalu klik{' '}
              <span className="font-semibold text-[#5C4E0E] dark:text-slate-200">Pulihkan</span>{' '}
              untuk mengembalikan seluruh data.
            </p>
          </div>

          <button
            type="button"
            onClick={() => void refreshBackupLists()}
            disabled={loadingList}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-xs font-semibold transition-colors"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${loadingList ? 'animate-spin' : ''}`} />
            <span>Muat Ulang Daftar</span>
          </button>
        </div>

        {loadingList ? (
          <div className="py-10 flex items-center justify-center gap-2 text-xs text-[#7A6A22] dark:text-slate-400">
            <Loader2 className="w-4 h-4 animate-spin" />
            <span>Memuat daftar file auto backup...</span>
          </div>
        ) : unifiedItems.length === 0 ? (
          <div className="rounded-xl border border-dashed border-[#D4CCB0] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-950/40 p-8 text-center space-y-2">
            <HardDriveDownload className="w-7 h-7 mx-auto text-[#7A6A22]/70 dark:text-slate-500" />
            <div className="text-sm font-semibold text-[#5C4E0E] dark:text-slate-200">
              Belum ada file Auto Backup tersimpan
            </div>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400 max-w-md mx-auto">
              File akan otomatis terbentuk setelah Anda meng-upload data Excel/CSV, sesuai jadwal harian, atau dengan menekan tombol &quot;Backup Sekarang (Uji)&quot;.
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto rounded-xl border border-[#E8E2CC] dark:border-slate-800">
            <table className="w-full text-xs text-left border-collapse">
              <thead>
                <tr className="bg-[#FAF5E4] dark:bg-slate-800/80 text-[#5C4E0E] dark:text-slate-200 border-b border-[#E8E2CC] dark:border-slate-800">
                  <th className="py-2.5 px-3 font-bold whitespace-nowrap">Waktu Backup</th>
                  <th className="py-2.5 px-3 font-bold whitespace-nowrap">Nama File</th>
                  <th className="py-2.5 px-3 font-bold whitespace-nowrap">Pemicu</th>
                  <th className="py-2.5 px-3 font-bold whitespace-nowrap">Lokasi</th>
                  <th className="py-2.5 px-3 font-bold text-right whitespace-nowrap">Ukuran</th>
                  <th className="py-2.5 px-3 font-bold text-right whitespace-nowrap">Aksi</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#E8E2CC]/70 dark:divide-slate-800">
                {unifiedItems.map((item) => {
                  const triggerInfo = getTriggerLabel(item.trigger);
                  const isBusy = busyItemId === item.id;
                  return (
                    <tr
                      key={item.id}
                      className="hover:bg-[#FDF9EC]/70 dark:hover:bg-slate-800/40 transition-colors"
                    >
                      <td className="py-2.5 px-3 whitespace-nowrap font-mono-num text-[#5C4E0E] dark:text-slate-200">
                        {formatDateTimeShort(item.createdAtISO)}
                      </td>
                      <td className="py-2.5 px-3">
                        <div className="font-mono text-[11px] font-semibold text-[#5C4E0E] dark:text-white break-all">
                          {item.fileName}
                        </div>
                        {item.note && (
                          <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 mt-0.5 truncate max-w-xs">
                            {item.note}
                          </div>
                        )}
                      </td>
                      <td className="py-2.5 px-3 whitespace-nowrap">
                        <span
                          className={`inline-flex items-center px-2 py-0.5 rounded-md border text-[11px] font-semibold ${triggerInfo.className}`}
                        >
                          {triggerInfo.label}
                        </span>
                      </td>
                      <td className="py-2.5 px-3 whitespace-nowrap text-[11px] text-[#7A6A22] dark:text-slate-400">
                        {item.source === 'server' ? 'Folder Server Lokal' : 'Pemulihan Browser'}
                      </td>
                      <td className="py-2.5 px-3 text-right whitespace-nowrap font-mono-num text-[#5C4E0E] dark:text-slate-300">
                        {formatBytes(item.sizeBytes)}
                      </td>
                      <td className="py-2.5 px-3 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-1.5">
                          {canRestore && (
                            <button
                              type="button"
                              disabled={isBusy}
                              onClick={() => void handleOpenRestore(item)}
                              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-amber-50 hover:bg-amber-100 dark:bg-amber-950/50 dark:hover:bg-amber-950 border border-amber-200 dark:border-amber-800 text-amber-800 dark:text-amber-300 text-[11px] font-semibold transition-colors disabled:opacity-50"
                            >
                              {isBusy ? (
                                <Loader2 className="w-3 h-3 animate-spin" />
                              ) : (
                                <RotateCcw className="w-3 h-3" />
                              )}
                              <span>Pulihkan</span>
                            </button>
                          )}
                          <button
                            type="button"
                            disabled={isBusy}
                            onClick={() => void handleDownloadItem(item)}
                            title="Unduh file JSON"
                            className="inline-flex items-center gap-1 px-2 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-200 text-[11px] font-semibold transition-colors disabled:opacity-50"
                          >
                            <Download className="w-3 h-3" />
                            <span>Unduh</span>
                          </button>
                          {canDeleteFiles && (
                            <button
                              type="button"
                              disabled={isBusy}
                              onClick={() => void handleDeleteItem(item)}
                              title="Hapus file backup"
                              className="p-1.5 rounded-lg border border-rose-200/80 dark:border-rose-900/60 bg-rose-50/70 hover:bg-rose-100 dark:bg-rose-950/30 dark:hover:bg-rose-950/60 text-rose-600 dark:text-rose-400 transition-colors disabled:opacity-50"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Restore Confirmation Modal */}
      {restoreTarget && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="w-full max-w-lg rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 shadow-2xl p-5 sm:p-6 space-y-4">
            <div className="flex items-start justify-between gap-3">
              <div>
                <h4 className="text-base font-bold text-[#5C4E0E] dark:text-white flex items-center gap-2">
                  <RotateCcw className="w-4 h-4 text-amber-600 dark:text-amber-400" />
                  <span>Konfirmasi Pemulihan Data Backup</span>
                </h4>
                <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1 font-mono break-all">
                  {restoreTarget.item.fileName}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setRestoreTarget(null)}
                className="p-1.5 rounded-lg text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="rounded-xl bg-[#FDF9EC] dark:bg-slate-950 border border-[#E8E2CC] dark:border-slate-800 p-3.5 text-xs space-y-1.5">
              <div className="flex justify-between">
                <span className="text-[#7A6A22] dark:text-slate-400">Waktu Dibuat</span>
                <span className="font-semibold text-[#5C4E0E] dark:text-slate-200">
                  {formatDateTimeShort(restoreTarget.backup.createdAtISO)}
                </span>
              </div>
              <div className="flex justify-between">
                <span className="text-[#7A6A22] dark:text-slate-400">Jumlah Dataset</span>
                <span className="font-semibold text-[#5C4E0E] dark:text-slate-200">
                  {restoreTarget.backup.includedKeys.length} dataset
                </span>
              </div>
              <div className="flex justify-between">
                <span className="text-[#7A6A22] dark:text-slate-400">Total Rekaman</span>
                <span className="font-semibold font-mono-num text-[#5C4E0E] dark:text-slate-200">
                  {Object.values(restoreTarget.backup.counts)
                    .reduce((s, n) => s + (Number(n) || 0), 0)
                    .toLocaleString('id-ID')}{' '}
                  baris
                </span>
              </div>
            </div>

            <div className="space-y-2">
              <div className="text-xs font-bold text-[#5C4E0E] dark:text-slate-200">
                Pilih Metode Pemulihan:
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                {canReplaceRestore && (
                  <button
                    type="button"
                    onClick={() => setRestoreMode('replace')}
                    className={`p-3 rounded-xl border text-left transition-colors ${
                      restoreMode === 'replace'
                        ? 'border-amber-500 bg-amber-50/80 dark:bg-amber-950/40 dark:border-amber-500'
                        : 'border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FDF9EC] dark:hover:bg-slate-800/60'
                    }`}
                  >
                    <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                      Timpa Total (Disarankan)
                    </div>
                    <p className="text-[11px] text-[#7A6A22] dark:text-slate-400 mt-1">
                      Mengembalikan seluruh data persis seperti kondisi saat backup dibuat.
                    </p>
                  </button>
                )}

                <button
                  type="button"
                  onClick={() => setRestoreMode('merge')}
                  className={`p-3 rounded-xl border text-left transition-colors ${
                    restoreMode === 'merge'
                      ? 'border-indigo-500 bg-indigo-50/70 dark:bg-indigo-950/40 dark:border-indigo-500'
                      : 'border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FDF9EC] dark:hover:bg-slate-800/60'
                  }`}
                >
                  <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                    Gabung Data (Merge)
                  </div>
                  <p className="text-[11px] text-[#7A6A22] dark:text-slate-400 mt-1">
                    Menggabungkan data backup dengan data saat ini tanpa menghapus data baru.
                  </p>
                </button>
              </div>
            </div>

            <div className="flex items-center justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
              <button
                type="button"
                onClick={() => setRestoreTarget(null)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-800"
              >
                Batal
              </button>
              <button
                type="button"
                onClick={handleConfirmRestore}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-amber-600 hover:bg-amber-700 text-white text-xs font-semibold"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                <span>Ya, Pulihkan Data Sekarang</span>
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
