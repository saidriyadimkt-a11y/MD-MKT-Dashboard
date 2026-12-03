import fs from 'fs/promises';
import path from 'path';

const LOCAL_DB_DIR = path.resolve(process.cwd(), 'data', 'local-db');

const SAFE_SEGMENT_RE = /^[a-zA-Z0-9_-]{1,80}$/;

const writeLocks = new Map<string, Promise<void>>();

function assertSafeSegment(segment: string, label: string): string {
  const clean = String(segment || '').trim();
  if (!SAFE_SEGMENT_RE.test(clean)) {
    throw new Error(`Invalid ${label} identifier.`);
  }
  return clean;
}

function resolveConfinedPath(...segments: string[]): string {
  const safeSegments = segments.map((s, idx) =>
    idx === segments.length - 1 ? s : assertSafeSegment(s, 'directory')
  );
  const resolved = path.resolve(LOCAL_DB_DIR, ...safeSegments);
  if (!resolved.startsWith(LOCAL_DB_DIR + path.sep)) {
    throw new Error('Resolved storage path escaped local database directory.');
  }
  return resolved;
}

async function withWriteLock<T>(lockKey: string, task: () => Promise<T>): Promise<T> {
  const prev = writeLocks.get(lockKey) ?? Promise.resolve();
  let release!: () => void;
  const current = new Promise<void>((resolve) => {
    release = resolve;
  });
  const chained = prev.then(() => current);
  writeLocks.set(lockKey, chained);
  await prev;
  try {
    return await task();
  } finally {
    release();
    if (writeLocks.get(lockKey) === chained) {
      writeLocks.delete(lockKey);
    }
  }
}

async function readJsonFile<T>(filePath: string, fallback: T): Promise<T> {
  try {
    const raw = await fs.readFile(filePath, 'utf-8');
    return JSON.parse(raw) as T;
  } catch (err: unknown) {
    const code = (err as { code?: string })?.code;
    if (code === 'ENOENT') return fallback;
    console.warn(`[LocalStore] Failed reading ${path.basename(filePath)}:`, err);
    return fallback;
  }
}

async function writeJsonFileAtomic(filePath: string, data: unknown): Promise<void> {
  const dir = path.dirname(filePath);
  if (!dir.startsWith(LOCAL_DB_DIR) && dir !== LOCAL_DB_DIR) {
    throw new Error('Target directory escaped local database root.');
  }
  await fs.mkdir(dir, { recursive: true });
  const tempPath = `${filePath}.${process.pid}.${Date.now()}.${Math.random().toString(36).slice(2, 8)}.tmp`;
  if (!tempPath.startsWith(LOCAL_DB_DIR + path.sep)) {
    throw new Error('Temp file path escaped local database root.');
  }
  const serialized = JSON.stringify(data);
  await fs.writeFile(tempPath, serialized, 'utf-8');
  await fs.rename(tempPath, filePath);
}

const WORKSPACE_DATASET_KEYS = [
  'settings',
  'calendarComparisonMode',
  'branches',
  'products',
  'targets',
  'itemTargets',
  'transactions',
  'dailyStockSnapshots',
  'dailyPerfRecords',
  'histBaselines',
  'hijriCalendar',
  'uploadLogs',
] as const;

export type LocalWorkspaceDatasetKey = (typeof WORKSPACE_DATASET_KEYS)[number];

interface LocalWorkspaceMeta {
  seeded: boolean;
  updatedAtISO: string;
}

function getWorkspaceMetaPath(): string {
  return resolveConfinedPath('workspace', '_meta.json');
}

function getWorkspaceDatasetPath(key: string): string {
  const safeKey = assertSafeSegment(key, 'dataset key');
  return resolveConfinedPath('workspace', `${safeKey}.json`);
}

export async function readLocalWorkspace(): Promise<{
  seeded: boolean;
  settings: unknown;
  calendarComparisonMode: 'masehi' | 'hijriyah';
  branches: unknown[];
  products: unknown[];
  targets: unknown[];
  itemTargets: unknown[];
  transactions: unknown[];
  dailyStockSnapshots: unknown[];
  dailyPerfRecords: unknown[];
  histBaselines: unknown[];
  hijriCalendar: unknown[];
  uploadLogs: unknown[];
}> {
  const meta = await readJsonFile<LocalWorkspaceMeta>(getWorkspaceMetaPath(), {
    seeded: false,
    updatedAtISO: '',
  });

  const [
    settings,
    calendarComparisonMode,
    branches,
    products,
    targets,
    itemTargets,
    transactions,
    dailyStockSnapshots,
    dailyPerfRecords,
    histBaselines,
    hijriCalendar,
    uploadLogs,
  ] = await Promise.all([
    readJsonFile<unknown>(getWorkspaceDatasetPath('settings'), null),
    readJsonFile<unknown>(getWorkspaceDatasetPath('calendarComparisonMode'), 'masehi'),
    readJsonFile<unknown[]>(getWorkspaceDatasetPath('branches'), []),
    readJsonFile<unknown[]>(getWorkspaceDatasetPath('products'), []),
    readJsonFile<unknown[]>(getWorkspaceDatasetPath('targets'), []),
    readJsonFile<unknown[]>(getWorkspaceDatasetPath('itemTargets'), []),
    readJsonFile<unknown[]>(getWorkspaceDatasetPath('transactions'), []),
    readJsonFile<unknown[]>(getWorkspaceDatasetPath('dailyStockSnapshots'), []),
    readJsonFile<unknown[]>(getWorkspaceDatasetPath('dailyPerfRecords'), []),
    readJsonFile<unknown[]>(getWorkspaceDatasetPath('histBaselines'), []),
    readJsonFile<unknown[]>(getWorkspaceDatasetPath('hijriCalendar'), []),
    readJsonFile<unknown[]>(getWorkspaceDatasetPath('uploadLogs'), []),
  ]);

  // If any dataset file already exists with user data, treat workspace as seeded
  const inferredSeeded =
    meta.seeded ||
    (Array.isArray(products) && products.length > 0) ||
    (Array.isArray(transactions) && transactions.length > 0) ||
    (Array.isArray(dailyStockSnapshots) && dailyStockSnapshots.length > 0);

  return {
    seeded: inferredSeeded,
    settings,
    calendarComparisonMode: calendarComparisonMode === 'hijriyah' ? 'hijriyah' : 'masehi',
    branches: Array.isArray(branches) ? branches : [],
    products: Array.isArray(products) ? products : [],
    targets: Array.isArray(targets) ? targets : [],
    itemTargets: Array.isArray(itemTargets) ? itemTargets : [],
    transactions: Array.isArray(transactions) ? transactions : [],
    dailyStockSnapshots: Array.isArray(dailyStockSnapshots) ? dailyStockSnapshots : [],
    dailyPerfRecords: Array.isArray(dailyPerfRecords) ? dailyPerfRecords : [],
    histBaselines: Array.isArray(histBaselines) ? histBaselines : [],
    hijriCalendar: Array.isArray(hijriCalendar) ? hijriCalendar : [],
    uploadLogs: Array.isArray(uploadLogs) ? uploadLogs : [],
  };
}

const PROTECTED_NON_EMPTY_KEYS = new Set<string>([
  'branches',
  'products',
  'targets',
  'itemTargets',
  'transactions',
  'dailyStockSnapshots',
  'dailyPerfRecords',
  'hijriCalendar',
]);

export async function writeLocalWorkspaceDataset(
  key: string,
  value: unknown,
  options?: { allowEmpty?: boolean }
): Promise<{ skippedEmptyOverwrite?: boolean }> {
  const safeKey = assertSafeSegment(key, 'dataset key');
  const filePath = getWorkspaceDatasetPath(safeKey);
  return withWriteLock(`ws:${safeKey}`, async () => {
    if (
      PROTECTED_NON_EMPTY_KEYS.has(safeKey) &&
      Array.isArray(value) &&
      value.length === 0 &&
      !options?.allowEmpty
    ) {
      const existing = await readJsonFile<unknown[]>(filePath, []);
      if (Array.isArray(existing) && existing.length > 0) {
        console.warn(
          `[LocalStore] Blocked accidental empty overwrite for "${safeKey}" (${existing.length} existing rows preserved).`
        );
        return { skippedEmptyOverwrite: true };
      }
    }

    if (safeKey === 'settings' && value && typeof value === 'object') {
      const existing = await readJsonFile<Record<string, unknown>>(filePath, {});
      await writeJsonFileAtomic(filePath, { ...existing, ...(value as Record<string, unknown>) });
    } else {
      await writeJsonFileAtomic(filePath, value);
    }
    await writeJsonFileAtomic(getWorkspaceMetaPath(), {
      seeded: true,
      updatedAtISO: new Date().toISOString(),
    });
    return {};
  });
}

export async function bootstrapLocalWorkspace(
  payload: Record<string, unknown>,
  forceOverwrite = false
): Promise<void> {
  await withWriteLock('ws:bootstrap', async () => {
    if (!forceOverwrite) {
      const meta = await readJsonFile<LocalWorkspaceMeta>(getWorkspaceMetaPath(), {
        seeded: false,
        updatedAtISO: '',
      });
      if (meta.seeded) return;
    }
    for (const key of WORKSPACE_DATASET_KEYS) {
      if (payload[key] !== undefined) {
        await writeJsonFileAtomic(getWorkspaceDatasetPath(key), payload[key]);
      }
    }
    await writeJsonFileAtomic(getWorkspaceMetaPath(), {
      seeded: true,
      updatedAtISO: new Date().toISOString(),
    });
  });
}

export async function clearLocalWorkspaceData(): Promise<void> {
  await withWriteLock('ws:bootstrap', async () => {
    const emptyKeys = [
      'products',
      'itemTargets',
      'transactions',
      'dailyStockSnapshots',
      'dailyPerfRecords',
      'histBaselines',
      'uploadLogs',
    ];
    for (const k of emptyKeys) {
      await writeJsonFileAtomic(getWorkspaceDatasetPath(k), []);
    }
    await writeJsonFileAtomic(getWorkspaceMetaPath(), {
      seeded: true,
      updatedAtISO: new Date().toISOString(),
    });
  });
}

/* ---------------- Master Submenu Datasets ---------------- */

export interface LocalMasterSubmenuDataset {
  headers: string[];
  rows: Array<Record<string, string>>;
  updatedAtISO: string;
}

const VALID_MASTER_SUBMENU_KINDS = [
  'master-member',
  'master-social-media',
  'master-event-cs',
  'master-tag-product',
] as const;

function getMasterDatasetPath(kind: string): string {
  const safeKind = assertSafeSegment(kind, 'master dataset kind');
  return resolveConfinedPath('master-datasets', `${safeKind}.json`);
}

export async function readAllLocalMasterDatasets(): Promise<
  Record<string, LocalMasterSubmenuDataset>
> {
  const out: Record<string, LocalMasterSubmenuDataset> = {};
  await Promise.all(
    VALID_MASTER_SUBMENU_KINDS.map(async (kind) => {
      const ds = await readJsonFile<LocalMasterSubmenuDataset | null>(
        getMasterDatasetPath(kind),
        null
      );
      if (ds) {
        out[kind] = {
          headers: Array.isArray(ds.headers) ? ds.headers : [],
          rows: Array.isArray(ds.rows) ? ds.rows : [],
          updatedAtISO: typeof ds.updatedAtISO === 'string' ? ds.updatedAtISO : '',
        };
      }
    })
  );
  return out;
}

export async function readLocalMasterDataset(
  kind: string
): Promise<LocalMasterSubmenuDataset> {
  const ds = await readJsonFile<LocalMasterSubmenuDataset | null>(
    getMasterDatasetPath(kind),
    null
  );
  if (!ds) return { headers: [], rows: [], updatedAtISO: '' };
  return {
    headers: Array.isArray(ds.headers) ? ds.headers : [],
    rows: Array.isArray(ds.rows) ? ds.rows : [],
    updatedAtISO: typeof ds.updatedAtISO === 'string' ? ds.updatedAtISO : '',
  };
}

export async function writeLocalMasterDataset(
  kind: string,
  dataset: LocalMasterSubmenuDataset
): Promise<void> {
  const filePath = getMasterDatasetPath(kind);
  await withWriteLock(`master:${kind}`, async () => {
    await writeJsonFileAtomic(filePath, dataset);
  });
}

export async function deleteLocalMasterDataset(kind: string): Promise<void> {
  const filePath = getMasterDatasetPath(kind);
  await withWriteLock(`master:${kind}`, async () => {
    try {
      await fs.unlink(filePath);
    } catch (err: unknown) {
      if ((err as { code?: string })?.code !== 'ENOENT') throw err;
    }
  });
}

/* ---------------- Report Configs ---------------- */

function getReportConfigPath(key: string): string {
  const safeKey = assertSafeSegment(key, 'report config key');
  return resolveConfinedPath('report-configs', `${safeKey}.json`);
}

export async function readLocalReportConfig(key: string): Promise<unknown> {
  return readJsonFile<unknown>(getReportConfigPath(key), null);
}

export async function writeLocalReportConfig(key: string, data: unknown): Promise<void> {
  const filePath = getReportConfigPath(key);
  await withWriteLock(`rc:${key}`, async () => {
    await writeJsonFileAtomic(filePath, data);
  });
}

export async function deleteLocalReportConfig(key: string): Promise<void> {
  const filePath = getReportConfigPath(key);
  await withWriteLock(`rc:${key}`, async () => {
    try {
      await fs.unlink(filePath);
    } catch (err: unknown) {
      if ((err as { code?: string })?.code !== 'ENOENT') throw err;
    }
  });
}

/* ---------------- Simulasi Periods ---------------- */

interface LocalSimPeriodEntry {
  periodKey: string;
  status?: 'DRAFT' | 'POSTED';
  savedAtISO: string;
  itemCount: number;
  data: Record<string, unknown>;
}

function getSimPeriodPath(type: string, periodKey: string): string {
  const safeType = assertSafeSegment(type, 'simulasi type');
  const safePeriod = assertSafeSegment(periodKey, 'period key');
  return resolveConfinedPath('simulasi', safeType, `${safePeriod}.json`);
}

export async function listLocalSimPeriods(
  type: string
): Promise<
  Array<{ periodKey: string; savedAtISO: string; status?: 'DRAFT' | 'POSTED'; itemCount: number }>
> {
  const safeType = assertSafeSegment(type, 'simulasi type');
  const dir = resolveConfinedPath('simulasi', safeType);
  try {
    const files = await fs.readdir(dir);
    const items = await Promise.all(
      files
        .filter((f) => f.endsWith('.json'))
        .map(async (f) => {
          const entry = await readJsonFile<LocalSimPeriodEntry | null>(
            path.resolve(dir, f),
            null
          );
          if (!entry) return null;
          return {
            periodKey: entry.periodKey,
            savedAtISO: entry.savedAtISO,
            ...(entry.status ? { status: entry.status } : {}),
            itemCount: Number(entry.itemCount) || 0,
          };
        })
    );
    return items
      .filter((x): x is NonNullable<typeof x> => x !== null)
      .sort((a, b) => b.savedAtISO.localeCompare(a.savedAtISO))
      .slice(0, 36);
  } catch (err: unknown) {
    if ((err as { code?: string })?.code === 'ENOENT') return [];
    throw err;
  }
}

export async function readLocalSimPeriod(
  type: string,
  periodKey: string
): Promise<unknown> {
  const entry = await readJsonFile<LocalSimPeriodEntry | null>(
    getSimPeriodPath(type, periodKey),
    null
  );
  return entry?.data ?? null;
}

export async function writeLocalSimPeriod(
  type: string,
  periodKey: string,
  entry: LocalSimPeriodEntry
): Promise<void> {
  const filePath = getSimPeriodPath(type, periodKey);
  await withWriteLock(`sim:${type}:${periodKey}`, async () => {
    await writeJsonFileAtomic(filePath, entry);
  });
}
