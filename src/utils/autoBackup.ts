import { apiFetch } from '../lib/apiClient';
import {
  ALL_BACKUP_DATASET_KEYS,
  RetailBackupDatasets,
  RetailBackupFile,
  compressBackupJsonToGzipBlob,
  createBackupPayload,
  fetchServerBackupExtras,
  saveLastBackupMeta,
} from './backupRestore';
import { idbDelete, idbGet, idbSet } from './indexedDb';

export type AutoBackupTrigger = 'upload' | 'scheduled' | 'manual';

export interface AutoBackupConfig {
  enabledOnUpload: boolean;
  dailyScheduleEnabled: boolean;
  scheduleTime: string; // HH:mm (24h local time)
  serverFolderSubpath: string; // optional subfolder inside <app>/backups
  browserFolderName: string; // chosen folder display name via File System Access API
  maxRetention: number;
  lastAutoBackupAtISO?: string;
  lastAutoBackupFileName?: string;
  lastAutoBackupTrigger?: AutoBackupTrigger;
  lastScheduledDateISO?: string; // YYYY-MM-DD local date
}

export interface ServerBackupFileEntry {
  fileName: string;
  sizeBytes: number;
  modifiedAtISO: string;
  trigger: AutoBackupTrigger;
}

export interface IdbAutoBackupIndexItem {
  id: string;
  fileName: string;
  createdAtISO: string;
  trigger: AutoBackupTrigger;
  note: string;
  sizeBytes: number;
  totalRecords: number;
  datasetCount: number;
  savedLocations: string[];
}

export interface AutoBackupExecutionResult {
  ok: boolean;
  fileName: string;
  sizeBytes: number;
  savedToServer: boolean;
  savedToBrowserFolder: boolean;
  savedToIdb: boolean;
  serverFolderPath?: string;
  browserFolderName?: string;
  error?: string;
}

const LOCAL_CONFIG_KEY = 'retailpulse_auto_backup_config_v1';
const IDB_DIR_HANDLE_KEY = 'auto_backup_dir_handle_v1';
const IDB_SNAPSHOT_INDEX_KEY = 'auto_backup_idb_index_v1';
const IDB_SNAPSHOT_PREFIX = 'auto_backup_idb_payload_';
const MAX_IDB_SNAPSHOTS = 6;

export const DEFAULT_AUTO_BACKUP_CONFIG: AutoBackupConfig = {
  enabledOnUpload: true,
  dailyScheduleEnabled: true,
  scheduleTime: '18:00',
  serverFolderSubpath: '',
  browserFolderName: '',
  maxRetention: 15,
};

// Minimal TypeScript declarations for the File System Access API (Chrome / Edge desktop)
interface WritableFileStreamLike {
  write: (data: string | Blob) => Promise<void>;
  close: () => Promise<void>;
}

interface FileHandleLike {
  createWritable: () => Promise<WritableFileStreamLike>;
}

export interface DirectoryHandleLike {
  name: string;
  getFileHandle: (name: string, options?: { create?: boolean }) => Promise<FileHandleLike>;
  queryPermission?: (descriptor?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
  requestPermission?: (descriptor?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
}

interface WindowWithDirectoryPicker extends Window {
  showDirectoryPicker?: (options?: {
    id?: string;
    mode?: 'read' | 'readwrite';
    startIn?: 'desktop' | 'documents' | 'downloads';
  }) => Promise<DirectoryHandleLike>;
}

export function normalizeAutoBackupConfig(raw: unknown): AutoBackupConfig {
  const obj = (raw && typeof raw === 'object' ? raw : {}) as Partial<AutoBackupConfig>;
  const scheduleTime =
    typeof obj.scheduleTime === 'string' && /^\d{2}:\d{2}$/.test(obj.scheduleTime)
      ? obj.scheduleTime
      : DEFAULT_AUTO_BACKUP_CONFIG.scheduleTime;
  const maxRetention = Math.min(50, Math.max(3, Math.round(Number(obj.maxRetention) || 15)));
  const trigger: AutoBackupTrigger | undefined =
    obj.lastAutoBackupTrigger === 'upload' ||
    obj.lastAutoBackupTrigger === 'scheduled' ||
    obj.lastAutoBackupTrigger === 'manual'
      ? obj.lastAutoBackupTrigger
      : undefined;

  return {
    enabledOnUpload:
      typeof obj.enabledOnUpload === 'boolean'
        ? obj.enabledOnUpload
        : DEFAULT_AUTO_BACKUP_CONFIG.enabledOnUpload,
    dailyScheduleEnabled:
      typeof obj.dailyScheduleEnabled === 'boolean'
        ? obj.dailyScheduleEnabled
        : DEFAULT_AUTO_BACKUP_CONFIG.dailyScheduleEnabled,
    scheduleTime,
    serverFolderSubpath:
      typeof obj.serverFolderSubpath === 'string' ? obj.serverFolderSubpath.trim() : '',
    browserFolderName:
      typeof obj.browserFolderName === 'string' ? obj.browserFolderName.trim() : '',
    maxRetention,
    ...(typeof obj.lastAutoBackupAtISO === 'string'
      ? { lastAutoBackupAtISO: obj.lastAutoBackupAtISO }
      : {}),
    ...(typeof obj.lastAutoBackupFileName === 'string'
      ? { lastAutoBackupFileName: obj.lastAutoBackupFileName }
      : {}),
    ...(trigger ? { lastAutoBackupTrigger: trigger } : {}),
    ...(typeof obj.lastScheduledDateISO === 'string'
      ? { lastScheduledDateISO: obj.lastScheduledDateISO }
      : {}),
  };
}

export function loadLocalAutoBackupConfig(): AutoBackupConfig {
  try {
    const raw = localStorage.getItem(LOCAL_CONFIG_KEY);
    if (!raw) return { ...DEFAULT_AUTO_BACKUP_CONFIG };
    return normalizeAutoBackupConfig(JSON.parse(raw));
  } catch {
    return { ...DEFAULT_AUTO_BACKUP_CONFIG };
  }
}

export function saveLocalAutoBackupConfig(config: AutoBackupConfig): void {
  try {
    localStorage.setItem(LOCAL_CONFIG_KEY, JSON.stringify(config));
  } catch {
    // Ignore localStorage quota
  }
}

export async function fetchServerAutoBackupConfig(): Promise<{
  config: AutoBackupConfig;
  resolvedFolderPath: string;
  baseDir: string;
} | null> {
  const res = await apiFetch<{
    config?: AutoBackupConfig;
    resolvedFolderPath?: string;
    baseDir?: string;
  }>('/api/backup/auto-config', { silent: true });
  if (!res.ok || !res.data?.config) return null;
  const normalized = normalizeAutoBackupConfig(res.data.config);
  saveLocalAutoBackupConfig(normalized);
  return {
    config: normalized,
    resolvedFolderPath: res.data.resolvedFolderPath || '',
    baseDir: res.data.baseDir || '',
  };
}

export async function persistAutoBackupConfig(
  config: AutoBackupConfig,
  options?: { silent?: boolean }
): Promise<{
  ok: boolean;
  config: AutoBackupConfig;
  resolvedFolderPath?: string;
  error?: string;
}> {
  const normalized = normalizeAutoBackupConfig(config);
  saveLocalAutoBackupConfig(normalized);
  const res = await apiFetch<{
    ok?: boolean;
    config?: AutoBackupConfig;
    resolvedFolderPath?: string;
  }>('/api/backup/auto-config', {
    method: 'PUT',
    body: JSON.stringify({ config: normalized }),
    silent: options?.silent ?? false,
  });
  if (res.ok && res.data?.config) {
    const serverNorm = normalizeAutoBackupConfig(res.data.config);
    saveLocalAutoBackupConfig(serverNorm);
    return {
      ok: true,
      config: serverNorm,
      resolvedFolderPath: res.data.resolvedFolderPath,
    };
  }
  return {
    ok: false,
    config: normalized,
    error: res.error,
  };
}

// ============================================================================
// Browser Native Folder Picker (File System Access API)
// ============================================================================

export function isBrowserDirectoryPickerSupported(): boolean {
  if (typeof window === 'undefined') return false;
  return typeof (window as WindowWithDirectoryPicker).showDirectoryPicker === 'function';
}

export async function getSavedBrowserDirectoryHandle(): Promise<DirectoryHandleLike | null> {
  try {
    const handle = await idbGet<DirectoryHandleLike>(IDB_DIR_HANDLE_KEY);
    if (handle && typeof handle.getFileHandle === 'function') {
      return handle;
    }
    return null;
  } catch {
    return null;
  }
}

export async function clearSavedBrowserDirectoryHandle(): Promise<void> {
  await idbDelete(IDB_DIR_HANDLE_KEY);
}

export async function pickBrowserBackupDirectory(): Promise<{
  ok: boolean;
  folderName?: string;
  cancelled?: boolean;
  error?: string;
}> {
  if (!isBrowserDirectoryPickerSupported()) {
    return {
      ok: false,
      error:
        'Browser ini tidak mendukung pemilihan folder langsung. Gunakan Chrome/Edge atau atur Folder Penyimpanan Server Lokal.',
    };
  }
  try {
    const picker = (window as WindowWithDirectoryPicker).showDirectoryPicker!;
    const handle = await picker({
      id: 'mdmkt-auto-backup',
      mode: 'readwrite',
      startIn: 'documents',
    });
    await idbSet(IDB_DIR_HANDLE_KEY, handle);
    return { ok: true, folderName: handle.name };
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      return { ok: false, cancelled: true };
    }
    return {
      ok: false,
      error:
        'Folder tidak dapat dipilih (mungkin sedang dibuka dalam iframe terbatas). Gunakan Folder Penyimpanan Server Lokal di bawah.',
    };
  }
}

export async function getBrowserDirectoryPermissionState(): Promise<
  'none' | 'granted' | 'prompt' | 'denied'
> {
  const handle = await getSavedBrowserDirectoryHandle();
  if (!handle) return 'none';
  try {
    if (typeof handle.queryPermission === 'function') {
      return await handle.queryPermission({ mode: 'readwrite' });
    }
    return 'granted';
  } catch {
    return 'prompt';
  }
}

export async function requestBrowserDirectoryPermission(): Promise<boolean> {
  const handle = await getSavedBrowserDirectoryHandle();
  if (!handle) return false;
  try {
    if (typeof handle.queryPermission === 'function') {
      const current = await handle.queryPermission({ mode: 'readwrite' });
      if (current === 'granted') return true;
    }
    if (typeof handle.requestPermission === 'function') {
      const granted = await handle.requestPermission({ mode: 'readwrite' });
      return granted === 'granted';
    }
    return true;
  } catch {
    return false;
  }
}

async function writeToSavedBrowserDirectory(
  fileName: string,
  content: string | Blob
): Promise<{ ok: boolean; folderName?: string }> {
  const handle = await getSavedBrowserDirectoryHandle();
  if (!handle) return { ok: false };
  try {
    if (typeof handle.queryPermission === 'function') {
      const state = await handle.queryPermission({ mode: 'readwrite' });
      if (state !== 'granted') {
        return { ok: false, folderName: handle.name };
      }
    }
    const fileHandle = await handle.getFileHandle(fileName, { create: true });
    const writable = await fileHandle.createWritable();
    await writable.write(content);
    await writable.close();
    return { ok: true, folderName: handle.name };
  } catch {
    return { ok: false, folderName: handle.name };
  }
}

// ============================================================================
// Server Local Disk Backup Helpers
// ============================================================================

export async function listServerLocalBackups(subpath?: string): Promise<{
  ok: boolean;
  folderPath: string;
  files: ServerBackupFileEntry[];
}> {
  const qs = subpath !== undefined ? `?subpath=${encodeURIComponent(subpath)}` : '';
  const res = await apiFetch<{ folderPath?: string; files?: ServerBackupFileEntry[] }>(
    `/api/backup/list-local${qs}`
  );
  if (!res.ok || !res.data) {
    return { ok: false, folderPath: '', files: [] };
  }
  return {
    ok: true,
    folderPath: res.data.folderPath || '',
    files: Array.isArray(res.data.files) ? res.data.files : [],
  };
}

export async function readServerLocalBackup(
  fileName: string,
  subpath?: string
): Promise<{ ok: boolean; content?: string; error?: string }> {
  const qs = subpath !== undefined ? `?subpath=${encodeURIComponent(subpath)}` : '';
  const res = await apiFetch<{ fileName?: string; content?: string }>(
    `/api/backup/read-local/${encodeURIComponent(fileName)}${qs}`
  );
  if (!res.ok || typeof res.data?.content !== 'string') {
    return { ok: false, error: res.error || 'Gagal membaca file backup dari server lokal.' };
  }
  return { ok: true, content: res.data.content };
}

export async function deleteServerLocalBackup(
  fileName: string,
  subpath?: string
): Promise<{ ok: boolean; error?: string }> {
  const qs = subpath !== undefined ? `?subpath=${encodeURIComponent(subpath)}` : '';
  const res = await apiFetch<{ ok?: boolean }>(
    `/api/backup/local/${encodeURIComponent(fileName)}${qs}`,
    { method: 'DELETE' }
  );
  return { ok: res.ok, error: res.error };
}

// ============================================================================
// IndexedDB Instant Recovery Snapshots (Offline Safety Net)
// ============================================================================

export async function listIdbAutoBackupSnapshots(): Promise<IdbAutoBackupIndexItem[]> {
  const list = await idbGet<IdbAutoBackupIndexItem[]>(IDB_SNAPSHOT_INDEX_KEY);
  return Array.isArray(list) ? list : [];
}

export async function readIdbAutoBackupSnapshot(id: string): Promise<RetailBackupFile | null> {
  const data = await idbGet<RetailBackupFile>(`${IDB_SNAPSHOT_PREFIX}${id}`);
  return data ?? null;
}

export async function deleteIdbAutoBackupSnapshot(id: string): Promise<void> {
  await idbDelete(`${IDB_SNAPSHOT_PREFIX}${id}`);
  const list = await listIdbAutoBackupSnapshots();
  const next = list.filter((item) => item.id !== id);
  await idbSet(IDB_SNAPSHOT_INDEX_KEY, next);
}

async function saveIdbAutoBackupSnapshot(
  item: IdbAutoBackupIndexItem,
  payload: RetailBackupFile
): Promise<boolean> {
  try {
    await idbSet(`${IDB_SNAPSHOT_PREFIX}${item.id}`, payload);
    const existing = await listIdbAutoBackupSnapshots();
    const next = [item, ...existing.filter((x) => x.id !== item.id)];
    const keep = next.slice(0, MAX_IDB_SNAPSHOTS);
    const drop = next.slice(MAX_IDB_SNAPSHOTS);
    await idbSet(IDB_SNAPSHOT_INDEX_KEY, keep);
    await Promise.all(drop.map((d) => idbDelete(`${IDB_SNAPSHOT_PREFIX}${d.id}`)));
    return true;
  } catch {
    return false;
  }
}

// ============================================================================
// Main Auto-Backup Execution Orchestrator
// ============================================================================

export function buildAutoBackupFileName(trigger: AutoBackupTrigger, now = new Date()): string {
  const yyyy = now.getFullYear();
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const dd = String(now.getDate()).padStart(2, '0');
  const hh = String(now.getHours()).padStart(2, '0');
  const min = String(now.getMinutes()).padStart(2, '0');
  const ss = String(now.getSeconds()).padStart(2, '0');
  return `autobackup-${trigger}-${yyyy}-${mm}-${dd}_${hh}-${min}-${ss}.json.gz`;
}

export function getLocalDateISO(now = new Date()): string {
  const yyyy = now.getFullYear();
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const dd = String(now.getDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`;
}

export function getLocalTimeHHMM(now = new Date()): string {
  const hh = String(now.getHours()).padStart(2, '0');
  const min = String(now.getMinutes()).padStart(2, '0');
  return `${hh}:${min}`;
}

export async function executeAutoBackup(params: {
  allData: RetailBackupDatasets;
  brandName: string;
  createdBy: { username: string; fullName: string };
  trigger: AutoBackupTrigger;
  note?: string;
  config: AutoBackupConfig;
}): Promise<AutoBackupExecutionResult> {
  const now = new Date();
  const fileName = buildAutoBackupFileName(params.trigger, now);
  const triggerLabel =
    params.trigger === 'upload'
      ? 'Auto Backup Pasca Upload'
      : params.trigger === 'scheduled'
        ? 'Auto Backup Terjadwal Harian'
        : 'Backup Manual Cepat';
  const note = params.note ? `${triggerLabel} · ${params.note}` : triggerLabel;
  const isSilent = params.trigger !== 'manual';

  let savedToServer = false;
  let serverFolderPath: string | undefined;
  let savedToBrowserFolder = false;
  let browserFolderName: string | undefined;
  let savedToIdb = false;
  let sizeBytes = 0;
  let totalRecords = 0;
  let datasetCount = ALL_BACKUP_DATASET_KEYS.length;
  let createdAtISO = now.toISOString();
  const savedLocations: string[] = [];

  // 1. Fast server-side backup directly from PostgreSQL (zero giant JSON serialization or upload from browser!)
  try {
    const srvRes = await apiFetch<{
      ok?: boolean;
      savedFolderPath?: string;
      sizeBytes?: number;
      totalRecords?: number;
      datasetCount?: number;
      savedAtISO?: string;
    }>('/api/backup/save-from-db', {
      method: 'POST',
      silent: isSilent,
      body: JSON.stringify({
        fileName,
        brandName: params.brandName,
        note,
        createdBy: params.createdBy,
        subpath: params.config.serverFolderSubpath,
        maxRetention: params.config.maxRetention,
      }),
    });
    if (srvRes.ok && srvRes.data?.ok) {
      savedToServer = true;
      serverFolderPath = srvRes.data.savedFolderPath;
      sizeBytes = Number(srvRes.data.sizeBytes) || 0;
      totalRecords = Number(srvRes.data.totalRecords) || 0;
      datasetCount = Number(srvRes.data.datasetCount) || ALL_BACKUP_DATASET_KEYS.length;
      if (typeof srvRes.data.savedAtISO === 'string') {
        createdAtISO = srvRes.data.savedAtISO;
      }
      savedLocations.push('Folder Server Lokal');
    }
  } catch {
    // Fallback below if server-side DB backup is unavailable
  }

  // Check if user configured a granted local PC folder (File System Access API)
  const dirPerm = await getBrowserDirectoryPermissionState();
  const needsBrowserPayload = !savedToServer || dirPerm === 'granted' || params.trigger === 'manual';

  if (needsBrowserPayload) {
    const extras = await fetchServerBackupExtras();
    const payload = createBackupPayload({
      allData: params.allData,
      selectedKeys: ALL_BACKUP_DATASET_KEYS,
      brandName: params.brandName,
      note,
      createdBy: params.createdBy,
      extras,
    });
    createdAtISO = payload.createdAtISO;
    totalRecords = Object.values(payload.counts).reduce((s, n) => s + (Number(n) || 0), 0);
    datasetCount = payload.includedKeys.length;

    let cachedJsonText: string | null = null;
    const getJsonText = () => {
      if (cachedJsonText === null) {
        cachedJsonText = JSON.stringify(payload);
        if (!sizeBytes) {
          sizeBytes = new Blob([cachedJsonText]).size;
        }
      }
      return cachedJsonText;
    };

    // Fallback: if /api/backup/save-from-db failed, try /api/backup/save-local with single serialization
    if (!savedToServer) {
      try {
        const srvRes = await apiFetch<{
          ok?: boolean;
          savedFolderPath?: string;
          sizeBytes?: number;
        }>('/api/backup/save-local', {
          method: 'POST',
          silent: isSilent,
          body: JSON.stringify({
            fileName,
            jsonText: getJsonText(),
            subpath: params.config.serverFolderSubpath,
            maxRetention: params.config.maxRetention,
          }),
        });
        if (srvRes.ok && srvRes.data?.ok) {
          savedToServer = true;
          serverFolderPath = srvRes.data.savedFolderPath;
          if (srvRes.data.sizeBytes) sizeBytes = Number(srvRes.data.sizeBytes);
          savedLocations.push('Folder Server Lokal');
        }
      } catch {
        // Server disk save failed; continue with browser folder & IDB snapshot
      }
    }

    // 2. Save to Chosen Computer Folder via File System Access API (only when granted)
    if (dirPerm === 'granted') {
      const { blob, isGzip } = await compressBackupJsonToGzipBlob(getJsonText());
      const targetName =
        !isGzip && fileName.endsWith('.gz') ? fileName.slice(0, -3) : fileName;
      const browserRes = await writeToSavedBrowserDirectory(targetName, blob);
      if (browserRes.ok) {
        savedToBrowserFolder = true;
        browserFolderName = browserRes.folderName;
        if (!sizeBytes) sizeBytes = blob.size;
        savedLocations.push(`Folder PC (${browserRes.folderName})`);
      }
    }

    // 3. Save rolling recovery snapshot to IndexedDB only when offline/server failed or manual backup
    // (Avoids bloating IndexedDB with multi-megabyte full snapshots on every automatic post-upload backup)
    if (!savedToServer || params.trigger === 'manual') {
      if (!sizeBytes) {
        sizeBytes = new Blob([getJsonText()]).size;
      }
      const idbItem: IdbAutoBackupIndexItem = {
        id: `abk-${now.getTime().toString(36)}`,
        fileName,
        createdAtISO,
        trigger: params.trigger,
        note,
        sizeBytes,
        totalRecords,
        datasetCount,
        savedLocations: savedLocations.length > 0 ? savedLocations : ['Penyimpanan Pemulihan Browser'],
      };
      savedToIdb = await saveIdbAutoBackupSnapshot(idbItem, payload);
    }
  }

  // 4. Update LastBackupMeta so Backup Data tab reflects latest auto backup
  saveLastBackupMeta({
    createdAtISO,
    fileName,
    datasetCount,
    totalRecords,
    sizeBytes,
    byName: `${params.createdBy.fullName} (Auto)`,
  });

  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent('mdmkt:autobackup-updated'));
  }

  return {
    ok: savedToServer || savedToBrowserFolder || savedToIdb,
    fileName,
    sizeBytes,
    savedToServer,
    savedToBrowserFolder,
    savedToIdb,
    serverFolderPath,
    browserFolderName,
  };
}
