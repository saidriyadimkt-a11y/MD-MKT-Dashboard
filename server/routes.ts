import type { Express, Response } from 'express';
import { createWriteStream } from 'fs';
import fs from 'fs/promises';
import path from 'path';
import { promisify } from 'util';
import { createGzip, gunzip, gzip } from 'zlib';
import type { PoolClient } from 'pg';
import {
  DEFAULT_GDRIVE_BACKUP_CONFIG,
  type GdriveBackupConfig,
  normalizeGdriveBackupConfig,
  uploadBackupFileToGdrive,
} from './gdriveBackup';

const gzipAsync = promisify(gzip);
const gunzipAsync = promisify(gunzip);

async function sendJsonMaybeGzip(
  req: { headers?: Record<string, string | string[] | undefined> },
  res: Response,
  payload: unknown
): Promise<Response | void> {
  const jsonStr = JSON.stringify(payload);
  const acceptEncoding = String(req.headers?.['accept-encoding'] || '');
  if (jsonStr.length >= 65_536 && /\bgzip\b/i.test(acceptEncoding)) {
    const compressed = await gzipAsync(Buffer.from(jsonStr, 'utf8'), { level: 4 });
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.setHeader('Content-Encoding', 'gzip');
    res.setHeader('Vary', 'Accept-Encoding');
    res.send(compressed);
    return;
  }
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.send(jsonStr);
}
import {
  type AuthenticatedRequest,
  type PublicAuthUser,
  checkLoginRateLimit,
  clearLoginFailures,
  clearSessionCookie,
  createAuthMiddleware,
  extractAuthToken,
  getFallbackRoleTemplates,
  getFallbackUsers,
  hashPassword,
  needsPasswordRehash,
  normalizeIdentifier,
  recordLoginFailure,
  requireManageUsers,
  requireWriteAccess,
  setSessionCookie,
  signSessionToken,
  toPublicUser,
  verifyPassword,
  verifySessionToken,
} from './auth.ts';
import { getPgWarning, getPool, isPgAvailable, isTransientPgError, withTransaction } from './db.ts';
import { SERVER_ROLE_PRESETS } from './seedDefaults.ts';
import { recomputeDailyPerfInPg } from './rebuildDailyPerf.ts';
import {
  normalizeItemCodeExact,
  normalizeItemCodeLoose,
  normalizeProductNameKey,
  resolveLineNsAndGp,
  resolveProductDailyCost,
} from '../src/utils/gmMetrics.ts';
import { runServerTargetSimulation, validateTargetSimRequest } from './targetSimEngine.ts';
import {
  computeServerQtyRangeChildren,
  computeServerQtyRangePivot,
  computeServerReportGmDetail,
  computeServerReportGmModel,
  invalidateGmReportCache,
} from './gmReportEngine.ts';
import {
  bootstrapLocalWorkspace,
  clearLocalWorkspaceData,
  deleteLocalMasterDataset,
  deleteLocalReportConfig,
  listLocalSimPeriods,
  readAllLocalMasterDatasets,
  readLocalMasterDataset,
  readLocalReportConfig,
  readLocalSimPeriod,
  readLocalWorkspace,
  writeLocalMasterDataset,
  writeLocalReportConfig,
  writeLocalSimPeriod,
  writeLocalWorkspaceDataset,
} from './localStore.ts';
import type {
  AppSettings,
  Branch,
  CalendarComparisonMode,
  DailySalesPerfRecord,
  DailyStockSnapshot,
  HijriCalendarEntry,
  HistoricalStoreBaseline,
  ItemTarget,
  Product,
  RoleTemplate,
  SalesTarget,
  Transaction,
  UploadLogEntry,
  UserPermissions,
} from '../src/types/retail.ts';

interface DbUserRow {
  id: string;
  email: string;
  username: string;
  full_name: string;
  role: string;
  job_title: string | null;
  password_hash: string;
  is_active: boolean;
  permissions: UserPermissions;
  created_at_iso: string;
  last_login_iso: string | null;
}

function normalizeDbPermissions(role: string, raw: unknown): UserPermissions {
  const sanitized = sanitizePermissionsInput(raw);
  const rawObj = (raw && typeof raw === 'object' ? raw : {}) as Partial<UserPermissions>;
  const hasExplicitSelection =
    (Array.isArray(rawObj.allowedNavIds) && rawObj.allowedNavIds.length > 0) ||
    (Array.isArray(rawObj.allowedMenus) && rawObj.allowedMenus.length > 0);
  if (role === 'super_admin' && !hasExplicitSelection) {
    const preset = SERVER_ROLE_PRESETS.super_admin.permissions;
    return {
      ...preset,
      allowedMenus: [...preset.allowedMenus],
      allowedNavIds: [...(preset.allowedNavIds ?? [])],
      allowedBranchIds: Array.isArray(rawObj.allowedBranchIds) ? rawObj.allowedBranchIds : [],
    };
  }
  return (
    sanitized ?? {
      allowedMenus: ['sales-perform'],
      allowedBranchIds: [],
      canExport: false,
      canImport: false,
      canEditMaster: false,
      canClearData: false,
      canManageUsers: false,
    }
  );
}

function mapDbUserToPublic(row: DbUserRow): PublicAuthUser {
  return {
    id: row.id,
    email: row.email,
    username: row.username,
    fullName: row.full_name,
    role: row.role,
    ...(row.job_title ? { jobTitle: row.job_title } : {}),
    isActive: row.is_active,
    permissions: normalizeDbPermissions(row.role, row.permissions),
    createdAtISO: row.created_at_iso,
    ...(row.last_login_iso ? { lastLoginISO: row.last_login_iso } : {}),
  };
}

async function lookupUserById(userId: string): Promise<PublicAuthUser | null> {
  if (!isPgAvailable()) {
    const found = getFallbackUsers().find((u) => u.id === userId);
    return found ? toPublicUser(found) : null;
  }
  const res = await getPool().query<DbUserRow>(
    'SELECT id, email, username, full_name, role, job_title, password_hash, is_active, permissions, created_at_iso, last_login_iso FROM users WHERE id = $1 LIMIT 1',
    [userId]
  );
  if (res.rows.length === 0) return null;
  return mapDbUserToPublic(res.rows[0]);
}

function requirePgOrFallback(res: Response): boolean {
  if (!isPgAvailable()) {
    res.status(503).json({
      error: 'PostgreSQL lokal belum terhubung.',
      dbConnected: false,
      fallback: true,
    });
    return false;
  }
  return true;
}

function sanitizePermissionsInput(raw: unknown): UserPermissions | null {
  if (!raw || typeof raw !== 'object') return null;
  const p = raw as Partial<UserPermissions>;
  const hasNavIds = Array.isArray(p.allowedNavIds);

  // Sanitize granular per-menu CRUD permissions (menuActions)
  let sanitizedMenuActions: UserPermissions['menuActions'] | undefined;
  let hasMenuWrite = false;
  if (p.menuActions && typeof p.menuActions === 'object' && !Array.isArray(p.menuActions)) {
    const cleaned: NonNullable<UserPermissions['menuActions']> = {};
    for (const [navId, rawAct] of Object.entries(p.menuActions)) {
      if (!navId || !rawAct || typeof rawAct !== 'object') continue;
      const act = rawAct as { view?: unknown; edit?: unknown; delete?: unknown };
      const edit = Boolean(act.edit);
      const del = Boolean(act.delete);
      const view = Boolean(act.view) || edit || del;
      cleaned[navId] = { view, edit: view && edit, delete: view && del };
      if (cleaned[navId].edit || cleaned[navId].delete) {
        hasMenuWrite = true;
      }
    }
    if (Object.keys(cleaned).length > 0) {
      sanitizedMenuActions = cleaned;
    }
  }

  const explicitViewOnly = p.accessMode === 'view_only' && !hasMenuWrite;
  const canImport = explicitViewOnly ? false : Boolean(p.canImport);
  const canEditMaster = explicitViewOnly ? false : Boolean(p.canEditMaster);
  const canClearData = explicitViewOnly ? false : Boolean(p.canClearData);
  const canManageUsers = explicitViewOnly ? false : Boolean(p.canManageUsers);
  const canProductViewPriceSim =
    typeof p.canProductViewPriceSim === 'boolean'
      ? p.canProductViewPriceSim
      : canManageUsers || canEditMaster;
  const canManageChatbotApi =
    typeof p.canManageChatbotApi === 'boolean' ? p.canManageChatbotApi : canManageUsers;
  const canUnlockKpiPeriod =
    typeof p.canUnlockKpiPeriod === 'boolean' ? p.canUnlockKpiPeriod : canManageUsers;
  const budgetReportScope =
    p.budgetReportScope === 'full' || p.budgetReportScope === 'weekly_only'
      ? p.budgetReportScope
      : undefined;
  const hasAnyWrite =
    canImport || canEditMaster || canClearData || canManageUsers || hasMenuWrite;
  const accessMode = explicitViewOnly || !hasAnyWrite ? 'view_only' : 'edit';
  return {
    allowedMenus: Array.isArray(p.allowedMenus)
      ? p.allowedMenus
      : hasNavIds
        ? []
        : ['sales-perform'],
    ...(hasNavIds ? { allowedNavIds: Array.from(new Set(p.allowedNavIds)) } : {}),
    ...(sanitizedMenuActions ? { menuActions: sanitizedMenuActions } : {}),
    allowedBranchIds: Array.isArray(p.allowedBranchIds) ? p.allowedBranchIds : [],
    accessMode,
    canExport: Boolean(p.canExport),
    canImport,
    canEditMaster,
    canClearData,
    canManageUsers,
    canProductViewPriceSim,
    canManageChatbotApi,
    canUnlockKpiPeriod,
    ...(budgetReportScope ? { budgetReportScope } : {}),
  };
}

function safeNum(v: unknown, fallback = 0): number {
  const n = Number(v);
  return Number.isFinite(n) ? n : fallback;
}

function safeNullableNum(v: unknown): number | null {
  if (v === null || v === undefined || v === '') return null;
  const n = Number(v);
  return Number.isFinite(n) ? n : null;
}

function safeInt32(v: unknown, fallback = 0): number {
  const n = Math.round(safeNum(v, fallback));
  if (n > 2147483647) return 2147483647;
  if (n < -2147483648) return -2147483648;
  return n;
}

function dedupeByKey<T>(rows: T[], getKey: (row: T) => string): T[] {
  const map = new Map<string, T>();
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (!row) continue;
    const key = getKey(row);
    if (!key) continue;
    map.set(key, row);
  }
  return Array.from(map.values());
}

interface DatasetDeleteScope {
  dates?: string[];
  branchIds?: string[];
  oosOnly?: boolean;
}

function sanitizeDeleteScope(raw: unknown): DatasetDeleteScope | undefined {
  if (!raw || typeof raw !== 'object') return undefined;
  const obj = raw as { dates?: unknown; branchIds?: unknown; oosOnly?: unknown };
  const dates = Array.isArray(obj.dates)
    ? Array.from(
        new Set(
          obj.dates
            .map((d) => (typeof d === 'string' ? d.trim() : ''))
            .filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d))
        )
      )
    : [];
  const branchIds = Array.isArray(obj.branchIds)
    ? Array.from(
        new Set(
          obj.branchIds
            .map((b) => (typeof b === 'string' ? b.trim() : ''))
            .filter((b) => b.length > 0)
        )
      )
    : [];
  if (dates.length === 0 && branchIds.length === 0) return undefined;
  return {
    ...(dates.length > 0 ? { dates } : {}),
    ...(branchIds.length > 0 ? { branchIds } : {}),
    ...(obj.oosOnly === true ? { oosOnly: true } : {}),
  };
}

async function writeDatasetInTx(
  client: PoolClient,
  key: string,
  value: unknown,
  options?: { replaceAll?: boolean; deleteScope?: DatasetDeleteScope }
): Promise<void> {
  const replaceAll = options?.replaceAll !== false;
  const deleteScope = options?.deleteScope;

  if (
    key === 'transactions' ||
    key === 'products' ||
    key === 'branches' ||
    key === 'hijriCalendar'
  ) {
    invalidateGmReportCache();
  }

  switch (key) {
    case 'settings': {
      const incoming = (value && typeof value === 'object' ? value : {}) as Partial<AppSettings>;
      const existingRes = await client.query<{ data: Record<string, unknown> }>(
        `SELECT data FROM app_settings WHERE id = 'default' LIMIT 1`
      );
      const merged = { ...(existingRes.rows[0]?.data || {}), ...incoming };
      await client.query(
        `INSERT INTO app_settings (id, data, updated_at)
         VALUES ('default', $1::jsonb, NOW())
         ON CONFLICT (id) DO UPDATE SET data = EXCLUDED.data, updated_at = NOW()`,
        [JSON.stringify(merged)]
      );
      break;
    }

    case 'calendarComparisonMode': {
      const mode: CalendarComparisonMode = value === 'hijriyah' ? 'hijriyah' : 'masehi';
      await client.query(
        `INSERT INTO system_meta (key, value, updated_at)
         VALUES ('calendar_comparison_mode', $1::jsonb, NOW())
         ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_at = NOW()`,
        [JSON.stringify(mode)]
      );
      break;
    }

    case 'branches': {
      const rawRows = Array.isArray(value) ? (value as Branch[]) : [];
      const rows = dedupeByKey(rawRows, (b) => String(b.id || '').trim());
      if (replaceAll) {
        await client.query('TRUNCATE TABLE branches');
      }
      for (let i = 0; i < rows.length; i += 300) {
        const chunk = rows.slice(i, i + 300);
        const vals: unknown[] = [];
        const placeholders = chunk
          .map((b, idx) => {
            const base = idx * 8;
            vals.push(
              String(b.id),
              String(b.code || ''),
              String(b.name || ''),
              String(b.city || ''),
              String(b.manager || ''),
              b.category === 'Warehouse' ? 'Warehouse' : 'Toko',
              String(b.storeType || 'Same Store'),
              String(b.status || 'aktif')
            );
            return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7}, $${base + 8})`;
          })
          .join(', ');
        await client.query(
          `INSERT INTO branches (id, code, name, city, manager, category, store_type, status) VALUES ${placeholders}
           ON CONFLICT (id) DO UPDATE SET
             code = EXCLUDED.code,
             name = EXCLUDED.name,
             city = EXCLUDED.city,
             manager = EXCLUDED.manager,
             category = EXCLUDED.category,
             store_type = EXCLUDED.store_type,
             status = EXCLUDED.status`,
          vals
        );
      }
      break;
    }

    case 'products': {
      const rawRows = Array.isArray(value) ? (value as Product[]) : [];
      const rows = dedupeByKey(rawRows, (p) => String(p.id || p.sku || p.itemCode || '').trim());
      if (replaceAll) {
        await client.query('TRUNCATE TABLE products');
      }
      for (let i = 0; i < rows.length; i += 1000) {
        const chunk = rows.slice(i, i + 1000);
        const vals: unknown[] = [];
        const placeholders = chunk
          .map((p, idx) => {
            const base = idx * 19;
            const resolvedId = String(p.id || p.sku || p.itemCode || `prod-${i + idx}`);
            vals.push(
              resolvedId,
              String(p.itemCode || p.sku || ''),
              String(p.sku || p.itemCode || ''),
              String(p.name || ''),
              String(p.dept || ''),
              String(p.subdept || ''),
              String(p.category || ''),
              String(p.subcategory || ''),
              p.brand ? String(p.brand) : null,
              String(p.baseUom || 'PC'),
              safeNum(p.costPrice, 0),
              safeNum(p.sellPrice, 0),
              safeInt32(p.minStock, 0),
              String(p.tag || '').trim().toUpperCase(),
              p.status === 'Inactive' ? 'Inactive' : 'Active',
              p.imageUrl ? String(p.imageUrl) : null,
              JSON.stringify(p.stockByBranch || {}),
              JSON.stringify(p.dailyCostByDate || {}),
              JSON.stringify(p.dailySellPriceByDate || {})
            );
            return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7}, $${base + 8}, $${base + 9}, $${base + 10}, $${base + 11}, $${base + 12}, $${base + 13}, $${base + 14}, $${base + 15}, $${base + 16}, $${base + 17}::jsonb, $${base + 18}::jsonb, $${base + 19}::jsonb)`;
          })
          .join(', ');
        const dailyCostUpdateExpr = replaceAll
          ? 'EXCLUDED.daily_cost_by_date'
          : "COALESCE(products.daily_cost_by_date, '{}'::jsonb) || COALESCE(EXCLUDED.daily_cost_by_date, '{}'::jsonb)";
        const dailySellUpdateExpr = replaceAll
          ? 'EXCLUDED.daily_sell_price_by_date'
          : "COALESCE(products.daily_sell_price_by_date, '{}'::jsonb) || COALESCE(EXCLUDED.daily_sell_price_by_date, '{}'::jsonb)";
        await client.query(
          `INSERT INTO products (id, item_code, sku, name, dept, subdept, category, subcategory, brand, base_uom, cost_price, sell_price, min_stock, tag, status, image_url, stock_by_branch, daily_cost_by_date, daily_sell_price_by_date) VALUES ${placeholders}
           ON CONFLICT (id) DO UPDATE SET
             item_code = EXCLUDED.item_code,
             sku = EXCLUDED.sku,
             name = EXCLUDED.name,
             dept = EXCLUDED.dept,
             subdept = EXCLUDED.subdept,
             category = EXCLUDED.category,
             subcategory = EXCLUDED.subcategory,
             brand = EXCLUDED.brand,
             base_uom = EXCLUDED.base_uom,
             cost_price = EXCLUDED.cost_price,
             sell_price = EXCLUDED.sell_price,
             min_stock = EXCLUDED.min_stock,
             tag = EXCLUDED.tag,
             status = EXCLUDED.status,
             image_url = EXCLUDED.image_url,
             stock_by_branch = EXCLUDED.stock_by_branch,
             daily_cost_by_date = ${dailyCostUpdateExpr},
             daily_sell_price_by_date = ${dailySellUpdateExpr}`,
          vals
        );
      }
      break;
    }

    case 'targets': {
      const rawRows = Array.isArray(value) ? (value as SalesTarget[]) : [];
      const rows = dedupeByKey(rawRows, (t) => String(t.branchId || '').trim());
      if (replaceAll) {
        await client.query('TRUNCATE TABLE sales_targets');
      }
      for (let i = 0; i < rows.length; i += 300) {
        const chunk = rows.slice(i, i + 300);
        const vals: unknown[] = [];
        const placeholders = chunk
          .map((t, idx) => {
            const base = idx * 5;
            vals.push(
              String(t.branchId),
              safeNum(t.dailySpdTarget, 0),
              safeNum(t.dailyStdTarget, 0),
              safeNum(t.apcTarget, 0),
              JSON.stringify(t.monthlyTargets && typeof t.monthlyTargets === 'object' ? t.monthlyTargets : {})
            );
            return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}::jsonb)`;
          })
          .join(', ');
        await client.query(
          `INSERT INTO sales_targets (branch_id, daily_spd_target, daily_std_target, apc_target, monthly_targets) VALUES ${placeholders}
           ON CONFLICT (branch_id) DO UPDATE SET
             daily_spd_target = EXCLUDED.daily_spd_target,
             daily_std_target = EXCLUDED.daily_std_target,
             apc_target = EXCLUDED.apc_target,
             monthly_targets = EXCLUDED.monthly_targets`,
          vals
        );
      }
      break;
    }

    case 'itemTargets': {
      const rawRows = Array.isArray(value) ? (value as ItemTarget[]) : [];
      const rows = dedupeByKey(rawRows, (t) => String(t.id || '').trim());
      if (replaceAll) {
        await client.query('TRUNCATE TABLE item_targets');
      }
      for (let i = 0; i < rows.length; i += 400) {
        const chunk = rows.slice(i, i + 400);
        const vals: unknown[] = [];
        const placeholders = chunk
          .map((t, idx) => {
            const base = idx * 6;
            vals.push(
              String(t.id),
              String(t.itemCode || ''),
              String(t.branchId || 'all'),
              safeNum(t.targetNs, 0),
              safeNum(t.targetGp, 0),
              safeNum(t.targetGmPct, 0)
            );
            return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6})`;
          })
          .join(', ');
        await client.query(
          `INSERT INTO item_targets (id, item_code, branch_id, target_ns, target_gp, target_gm_pct) VALUES ${placeholders}
           ON CONFLICT (id) DO UPDATE SET
             item_code = EXCLUDED.item_code,
             branch_id = EXCLUDED.branch_id,
             target_ns = EXCLUDED.target_ns,
             target_gp = EXCLUDED.target_gp,
             target_gm_pct = EXCLUDED.target_gm_pct`,
          vals
        );
      }
      break;
    }

    case 'transactions': {
      const rawRows = Array.isArray(value) ? (value as Transaction[]) : [];
      const rows = dedupeByKey(rawRows, (tx) => String(tx.id || '').trim());
      if (replaceAll) {
        await client.query('TRUNCATE TABLE transactions');
      } else if (deleteScope?.dates && deleteScope.dates.length > 0) {
        if (deleteScope.branchIds && deleteScope.branchIds.length > 0) {
          await client.query(
            'DELETE FROM transactions WHERE date_iso = ANY($1::text[]) AND branch_id = ANY($2::text[])',
            [deleteScope.dates, deleteScope.branchIds]
          );
        } else {
          await client.query('DELETE FROM transactions WHERE date_iso = ANY($1::text[])', [
            deleteScope.dates,
          ]);
        }
      }
      for (let i = 0; i < rows.length; i += 3000) {
        const chunk = rows.slice(i, i + 3000);
        const ids: string[] = [];
        const receipts: string[] = [];
        const dates: string[] = [];
        const times: string[] = [];
        const hours: number[] = [];
        const branchIds: string[] = [];
        const custIds: string[] = [];
        const custNames: string[] = [];
        const cashiers: string[] = [];
        const payments: string[] = [];
        const statuses: string[] = [];
        const itemsJsons: string[] = [];
        const amounts: number[] = [];
        const dpps: number[] = [];

        for (let idx = 0; idx < chunk.length; idx++) {
          const tx = chunk[idx];
          ids.push(String(tx.id));
          receipts.push(String(tx.receiptNo || ''));
          dates.push(String(tx.dateISO || ''));
          times.push(String(tx.timeStr || ''));
          hours.push(safeInt32(tx.hour, 0));
          branchIds.push(String(tx.branchId || ''));
          custIds.push(String(tx.customerId || 'NONMEMBER'));
          custNames.push(String(tx.customerName || 'Nonmember'));
          cashiers.push(String(tx.cashierName || ''));
          payments.push(String(tx.paymentMethod || 'Tunai'));
          statuses.push(String(tx.status || 'Selesai'));
          itemsJsons.push(JSON.stringify(Array.isArray(tx.items) ? tx.items : []));
          amounts.push(safeNum(tx.totalAmount, 0));
          dpps.push(safeNum(tx.totalDpp, 0));
        }

        await client.query(
          `INSERT INTO transactions (
             id, receipt_no, date_iso, time_str, hour, branch_id,
             customer_id, customer_name, cashier_name, payment_method, status,
             items, total_amount, total_dpp
           )
           SELECT * FROM UNNEST(
             $1::text[], $2::text[], $3::text[], $4::text[], $5::int[], $6::text[],
             $7::text[], $8::text[], $9::text[], $10::text[], $11::text[],
             $12::jsonb[], $13::numeric[], $14::numeric[]
           )
           ON CONFLICT (id) DO UPDATE SET
             receipt_no = EXCLUDED.receipt_no,
             date_iso = EXCLUDED.date_iso,
             time_str = EXCLUDED.time_str,
             hour = EXCLUDED.hour,
             branch_id = EXCLUDED.branch_id,
             customer_id = EXCLUDED.customer_id,
             customer_name = EXCLUDED.customer_name,
             cashier_name = EXCLUDED.cashier_name,
             payment_method = EXCLUDED.payment_method,
             status = EXCLUDED.status,
             items = EXCLUDED.items,
             total_amount = EXCLUDED.total_amount,
             total_dpp = EXCLUDED.total_dpp`,
          [
            ids,
            receipts,
            dates,
            times,
            hours,
            branchIds,
            custIds,
            custNames,
            cashiers,
            payments,
            statuses,
            itemsJsons,
            amounts,
            dpps,
          ]
        );
      }
      break;
    }

    case 'dailyStockSnapshots': {
      const rawRows = Array.isArray(value) ? (value as DailyStockSnapshot[]) : [];
      const rows = dedupeByKey(
        rawRows,
        (s) => `${String(s.dateISO || '')}::${String(s.branchId || '')}::${String(s.itemCode || '')}`
      );
      if (replaceAll) {
        await client.query('TRUNCATE TABLE daily_stock_snapshots');
      } else if (deleteScope?.dates && deleteScope.dates.length > 0) {
        const oosClause = deleteScope.oosOnly ? ' AND (is_oos_report = TRUE OR qty = 0)' : '';
        if (deleteScope.branchIds && deleteScope.branchIds.length > 0) {
          await client.query(
            `DELETE FROM daily_stock_snapshots WHERE date_iso = ANY($1::text[]) AND branch_id = ANY($2::text[])${oosClause}`,
            [deleteScope.dates, deleteScope.branchIds]
          );
        } else {
          await client.query(
            `DELETE FROM daily_stock_snapshots WHERE date_iso = ANY($1::text[])${oosClause}`,
            [deleteScope.dates]
          );
        }
      }
      for (let i = 0; i < rows.length; i += 2000) {
        const chunk = rows.slice(i, i + 2000);
        const vals: unknown[] = [];
        const placeholders = chunk
          .map((s, idx) => {
            const base = idx * 9;
            vals.push(
              String(s.dateISO || ''),
              String(s.branchId || ''),
              String(s.itemCode || ''),
              safeNum(s.qty, 0),
              s.itemName ? String(s.itemName) : null,
              s.tag ? String(s.tag) : null,
              s.tagValue ? String(s.tagValue) : null,
              s.status ? String(s.status) : null,
              Boolean(s.isOosReport)
            );
            return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7}, $${base + 8}, $${base + 9})`;
          })
          .join(', ');
        await client.query(
          `INSERT INTO daily_stock_snapshots (date_iso, branch_id, item_code, qty, item_name, tag, tag_value, item_status, is_oos_report) VALUES ${placeholders}
           ON CONFLICT (date_iso, branch_id, item_code) DO UPDATE SET
             qty = EXCLUDED.qty,
             item_name = COALESCE(EXCLUDED.item_name, daily_stock_snapshots.item_name),
             tag = COALESCE(EXCLUDED.tag, daily_stock_snapshots.tag),
             tag_value = COALESCE(EXCLUDED.tag_value, daily_stock_snapshots.tag_value),
             item_status = COALESCE(EXCLUDED.item_status, daily_stock_snapshots.item_status),
             is_oos_report = EXCLUDED.is_oos_report`,
          vals
        );
      }
      break;
    }

    case 'dailyPerfRecords': {
      const rawRows = Array.isArray(value) ? (value as DailySalesPerfRecord[]) : [];
      const rows = dedupeByKey(rawRows, (r) => String(r.id || '').trim());
      if (replaceAll) {
        // Guard against partial-hydrated browser accidentally truncating multi-year daily_perf_records
        let allowTruncate = true;
        if (rows.length > 0) {
          const incomingMonthSet = new Set(
            rows
              .map((r) => String(r.dateISO || '').slice(0, 7))
              .filter((ym) => /^\d{4}-\d{2}$/.test(ym))
          );
          const guardRes = await client.query<{ tx_cnt: string; perf_months: string }>(
            `SELECT
               (SELECT COUNT(*)::text FROM transactions) AS tx_cnt,
               (SELECT COUNT(DISTINCT left(date_iso, 7))::text FROM daily_perf_records WHERE date_iso ~ '^[0-9]{4}-[0-9]{2}') AS perf_months`
          );
          const totalTx = Number(guardRes.rows[0]?.tx_cnt || '0');
          const existingPerfMonths = Number(guardRes.rows[0]?.perf_months || '0');
          if (totalTx > 35_000 && existingPerfMonths > incomingMonthSet.size) {
            allowTruncate = false;
            console.warn(
              `[PostgreSQL Guard] Prevented partial dailyPerfRecords TRUNCATE (incoming ${incomingMonthSet.size} months < existing ${existingPerfMonths} months, tx=${totalTx}); switching to safe UPSERT.`
            );
          }
        }
        if (allowTruncate) {
          await client.query('TRUNCATE TABLE daily_perf_records');
        }
      } else if (deleteScope?.dates && deleteScope.dates.length > 0) {
        if (deleteScope.branchIds && deleteScope.branchIds.length > 0) {
          await client.query(
            'DELETE FROM daily_perf_records WHERE date_iso = ANY($1::text[]) AND branch_id = ANY($2::text[])',
            [deleteScope.dates, deleteScope.branchIds]
          );
        } else {
          await client.query('DELETE FROM daily_perf_records WHERE date_iso = ANY($1::text[])', [
            deleteScope.dates,
          ]);
        }
      }
      for (let i = 0; i < rows.length; i += 600) {
        const chunk = rows.slice(i, i + 600);
        const vals: unknown[] = [];
        const placeholders = chunk
          .map((r, idx) => {
            const base = idx * 22;
            vals.push(
              String(r.id),
              String(r.dateISO || ''),
              String(r.dayLabel || ''),
              String(r.branchId || ''),
              String(r.siteName || ''),
              safeNum(
                typeof r.netSalesDpp === 'number' && Number.isFinite(r.netSalesDpp) && r.netSalesDpp > 0
                  ? r.netSalesDpp
                  : r.spdActual,
                0
              ),
              safeNum(r.spdLm, 0),
              safeNum(r.spdLy, 0),
              safeNullableNum(r.spdGrowthLmPct),
              safeNullableNum(r.spdGrowthLyPct),
              safeNum(r.stdActual, 0),
              safeNum(r.stdLm, 0),
              safeNum(r.stdLy, 0),
              safeNullableNum(r.stdGrowthLmPct),
              safeNullableNum(r.stdGrowthLyPct),
              safeNum(r.apcActual, 0),
              safeNum(r.apcLm, 0),
              safeNum(r.apcLy, 0),
              safeNullableNum(r.apcGrowthLmPct),
              safeNullableNum(r.apcGrowthLyPct),
              r.source ? String(r.source) : null,
              safeNullableNum(r.grossProfitActual)
            );
            return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7}, $${base + 8}, $${base + 9}, $${base + 10}, $${base + 11}, $${base + 12}, $${base + 13}, $${base + 14}, $${base + 15}, $${base + 16}, $${base + 17}, $${base + 18}, $${base + 19}, $${base + 20}, $${base + 21}, $${base + 22})`;
          })
          .join(', ');
        await client.query(
          `INSERT INTO daily_perf_records (
            id, date_iso, day_label, branch_id, site_name,
            spd_actual, spd_lm, spd_ly, spd_growth_lm_pct, spd_growth_ly_pct,
            std_actual, std_lm, std_ly, std_growth_lm_pct, std_growth_ly_pct,
            apc_actual, apc_lm, apc_ly, apc_growth_lm_pct, apc_growth_ly_pct,
            source, gross_profit_actual
          ) VALUES ${placeholders}
          ON CONFLICT (id) DO UPDATE SET
            date_iso = EXCLUDED.date_iso,
            day_label = EXCLUDED.day_label,
            branch_id = EXCLUDED.branch_id,
            site_name = EXCLUDED.site_name,
            spd_actual = EXCLUDED.spd_actual,
            spd_lm = EXCLUDED.spd_lm,
            spd_ly = EXCLUDED.spd_ly,
            spd_growth_lm_pct = EXCLUDED.spd_growth_lm_pct,
            spd_growth_ly_pct = EXCLUDED.spd_growth_ly_pct,
            std_actual = EXCLUDED.std_actual,
            std_lm = EXCLUDED.std_lm,
            std_ly = EXCLUDED.std_ly,
            std_growth_lm_pct = EXCLUDED.std_growth_lm_pct,
            std_growth_ly_pct = EXCLUDED.std_growth_ly_pct,
            apc_actual = EXCLUDED.apc_actual,
            apc_lm = EXCLUDED.apc_lm,
            apc_ly = EXCLUDED.apc_ly,
            apc_growth_lm_pct = EXCLUDED.apc_growth_lm_pct,
            apc_growth_ly_pct = EXCLUDED.apc_growth_ly_pct,
            source = EXCLUDED.source,
            gross_profit_actual = EXCLUDED.gross_profit_actual`,
          vals
        );
      }
      break;
    }

    case 'histBaselines': {
      const rawRows = Array.isArray(value) ? (value as HistoricalStoreBaseline[]) : [];
      const rows = dedupeByKey(rawRows, (h) => `${String(h.branchId || '')}::${String(h.subdept || '')}`);
      if (replaceAll) {
        await client.query('TRUNCATE TABLE hist_baselines');
      }
      for (let i = 0; i < rows.length; i += 400) {
        const chunk = rows.slice(i, i + 400);
        const vals: unknown[] = [];
        const placeholders = chunk
          .map((h, idx) => {
            const base = idx * 3;
            vals.push(String(h.branchId), String(h.subdept), JSON.stringify(h));
            return `($${base + 1}, $${base + 2}, $${base + 3}::jsonb)`;
          })
          .join(', ');
        await client.query(
          `INSERT INTO hist_baselines (branch_id, subdept, data) VALUES ${placeholders}
           ON CONFLICT (branch_id, subdept) DO UPDATE SET data = EXCLUDED.data`,
          vals
        );
      }
      break;
    }

    case 'hijriCalendar': {
      const rawRows = Array.isArray(value) ? (value as HijriCalendarEntry[]) : [];
      const rows = dedupeByKey(rawRows, (e) => String(e.masehiISO || '').trim());
      if (replaceAll) {
        await client.query('TRUNCATE TABLE hijri_calendar');
      }
      for (let i = 0; i < rows.length; i += 600) {
        const chunk = rows.slice(i, i + 600);
        const vals: unknown[] = [];
        const placeholders = chunk
          .map((e, idx) => {
            const base = idx * 2;
            vals.push(String(e.masehiISO), JSON.stringify(e));
            return `($${base + 1}, $${base + 2}::jsonb)`;
          })
          .join(', ');
        await client.query(
          `INSERT INTO hijri_calendar (masehi_iso, data) VALUES ${placeholders}
           ON CONFLICT (masehi_iso) DO UPDATE SET data = EXCLUDED.data`,
          vals
        );
      }
      break;
    }

    case 'uploadLogs': {
      const rawRows = Array.isArray(value) ? (value as UploadLogEntry[]) : [];
      const rows = dedupeByKey(rawRows, (l) => String(l.id || '').trim());
      if (replaceAll) {
        await client.query('TRUNCATE TABLE upload_logs');
      }
      for (let i = 0; i < rows.length; i += 300) {
        const chunk = rows.slice(i, i + 300);
        const vals: unknown[] = [];
        const placeholders = chunk
          .map((l, idx) => {
            const base = idx * 3;
            vals.push(String(l.id), JSON.stringify(l), String(l.uploadedAtISO || ''));
            return `($${base + 1}, $${base + 2}::jsonb, $${base + 3})`;
          })
          .join(', ');
        await client.query(
          `INSERT INTO upload_logs (id, data, uploaded_at_iso) VALUES ${placeholders}
           ON CONFLICT (id) DO UPDATE SET data = EXCLUDED.data, uploaded_at_iso = EXCLUDED.uploaded_at_iso`,
          vals
        );
      }
      break;
    }

    default:
      throw new Error(`Dataset key tidak dikenal: ${key}`);
  }
}

export function registerApiRoutes(app: Express): void {
  const requireAuth = createAuthMiddleware(lookupUserById);

  // 1. Health & Database Status (public, without exposing internal DB host/error details in production)
  app.get('/api/health', (_req, res) => {
    const pgReady = isPgAvailable();
    const isProd = process.env.NODE_ENV === 'production';
    return res.json({
      ok: true,
      dbConnected: true,
      mode: pgReady ? 'postgres' : 'local-disk',
      ...(!pgReady && !isProd && getPgWarning() ? { warning: getPgWarning() } : {}),
    });
  });

  // 2. Local Authentication (rate-limited, bcrypt verification + seamless legacy hash upgrade)
  app.post('/api/auth/login', async (req, res) => {
    try {
      const body = (req.body || {}) as {
        identifier?: unknown;
        email?: unknown;
        username?: unknown;
        password?: unknown;
        rememberMe?: unknown;
      };
      const rawIdentifier =
        typeof body.identifier === 'string'
          ? body.identifier
          : typeof body.email === 'string'
            ? body.email
            : typeof body.username === 'string'
              ? body.username
              : '';
      const identifier = normalizeIdentifier(rawIdentifier);
      const password = typeof body.password === 'string' ? body.password : '';
      const rememberMe = body.rememberMe !== false;

      if (!identifier) {
        return res.status(400).json({ error: 'Masukkan email atau username terlebih dahulu.' });
      }
      if (!password) {
        return res.status(400).json({ error: 'Masukkan password Anda.' });
      }

      const clientIp =
        (typeof req.ip === 'string' && req.ip) ||
        (typeof req.headers['x-forwarded-for'] === 'string'
          ? req.headers['x-forwarded-for'].split(',')[0].trim()
          : 'unknown');
      const rateKey = `${clientIp}::${identifier}`;
      const rateCheck = checkLoginRateLimit(rateKey);
      if (!rateCheck.allowed) {
        res.setHeader('Retry-After', String(rateCheck.retryAfterSec));
        return res.status(429).json({
          error: `Terlalu banyak percobaan login gagal. Coba lagi dalam ${Math.ceil(rateCheck.retryAfterSec / 60)} menit.`,
        });
      }

      if (!isPgAvailable()) {
        // Fallback preview auth against env-configured admin (never weak hardcoded password)
        const fallbackMatch = getFallbackUsers().find(
          (u) =>
            normalizeIdentifier(u.email) === identifier ||
            normalizeIdentifier(u.username) === identifier
        );
        if (!fallbackMatch) {
          recordLoginFailure(rateKey);
          return res.status(401).json({ error: 'Email atau username tidak ditemukan.' });
        }
        if (!fallbackMatch.isActive) {
          return res.status(403).json({ error: 'Akun ini sedang dinonaktifkan.' });
        }
        if (!verifyPassword(password, fallbackMatch.passwordHash)) {
          recordLoginFailure(rateKey);
          return res.status(401).json({ error: 'Password salah. Periksa kembali kredensial Anda.' });
        }
        clearLoginFailures(rateKey);
        const nowISO = new Date().toISOString();
        fallbackMatch.lastLoginISO = nowISO;
        const pubUser = toPublicUser(fallbackMatch);
        const token = signSessionToken({ id: pubUser.id, username: pubUser.username, email: pubUser.email });
        if (rememberMe) {
          setSessionCookie(req, res, token);
        }
        return res.json({ ok: true, token, user: pubUser, dbConnected: true });
      }

      const result = await getPool().query<DbUserRow>(
        `SELECT id, email, username, full_name, role, job_title, password_hash, is_active, permissions, created_at_iso, last_login_iso
         FROM users
         WHERE LOWER(email) = $1 OR LOWER(username) = $1
         LIMIT 1`,
        [identifier]
      );

      if (result.rows.length === 0) {
        recordLoginFailure(rateKey);
        return res.status(401).json({
          error: 'Email atau username tidak ditemukan. Pastikan akun terdaftar di sistem.',
        });
      }

      const row = result.rows[0];
      if (!row.is_active) {
        return res.status(403).json({ error: 'Akun ini sedang dinonaktifkan oleh administrator.' });
      }

      if (!verifyPassword(password, row.password_hash)) {
        recordLoginFailure(rateKey);
        return res.status(401).json({
          error: 'Password salah. Periksa kembali email/username & password Anda.',
        });
      }

      clearLoginFailures(rateKey);
      const nowISO = new Date().toISOString();
      // Auto-upgrade legacy non-bcrypt hashes to bcrypt on successful login
      if (needsPasswordRehash(row.password_hash)) {
        await getPool().query(
          'UPDATE users SET last_login_iso = $1, password_hash = $2 WHERE id = $3',
          [nowISO, hashPassword(password), row.id]
        );
      } else {
        await getPool().query('UPDATE users SET last_login_iso = $1 WHERE id = $2', [nowISO, row.id]);
      }
      row.last_login_iso = nowISO;

      const pubUser = mapDbUserToPublic(row);
      const token = signSessionToken({ id: pubUser.id, username: pubUser.username, email: pubUser.email });
      if (rememberMe) {
        setSessionCookie(req, res, token);
      }
      return res.json({ ok: true, token, user: pubUser, dbConnected: true });
    } catch (err) {
      console.error('Error in /api/auth/login:', err);
      return res.status(500).json({ error: 'Gagal memproses login.' });
    }
  });

  app.get('/api/auth/me', async (req, res) => {
    try {
      const { token } = extractAuthToken(req);
      if (!token) {
        return res.status(401).json({ error: 'Belum masuk.', dbConnected: true });
      }
      const claims = verifySessionToken(token);
      if (!claims) {
        return res.status(401).json({ error: 'Sesi berakhir.', dbConnected: true });
      }
      const user = await lookupUserById(claims.userId);
      if (!user || !user.isActive) {
        return res.status(401).json({ error: 'Akun tidak aktif.', dbConnected: true });
      }
      const freshToken = signSessionToken({ id: user.id, username: user.username, email: user.email });
      return res.json({ ok: true, user, token: freshToken, dbConnected: true });
    } catch (err) {
      console.error('Error in /api/auth/me:', err);
      return res.status(500).json({ error: 'Gagal memeriksa sesi.' });
    }
  });

  app.post('/api/auth/logout', (req, res) => {
    clearSessionCookie(req, res);
    return res.json({ ok: true });
  });

  app.post('/api/auth/change-password', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      const authUser = req.authUser!;
      const body = (req.body || {}) as { currentPassword?: unknown; newPassword?: unknown };
      const currentPassword = typeof body.currentPassword === 'string' ? body.currentPassword : '';
      const newPassword = typeof body.newPassword === 'string' ? body.newPassword : '';

      if (newPassword.length < 8) {
        return res.status(400).json({ error: 'Password baru minimal 8 karakter.' });
      }
      if (newPassword.trim().toLowerCase() === 'admin123') {
        return res.status(400).json({ error: 'Password terlalu lemah. Gunakan kombinasi huruf besar, kecil, dan angka.' });
      }

      if (!isPgAvailable()) {
        const fb = getFallbackUsers().find((u) => u.id === authUser.id);
        if (!fb || !verifyPassword(currentPassword, fb.passwordHash)) {
          return res.status(400).json({ error: 'Password saat ini salah.' });
        }
        fb.passwordHash = hashPassword(newPassword);
        return res.json({ ok: true });
      }

      const userRes = await getPool().query<{ password_hash: string }>(
        'SELECT password_hash FROM users WHERE id = $1 LIMIT 1',
        [authUser.id]
      );
      if (userRes.rows.length === 0 || !verifyPassword(currentPassword, userRes.rows[0].password_hash)) {
        return res.status(400).json({ error: 'Password saat ini salah.' });
      }

      await getPool().query('UPDATE users SET password_hash = $1 WHERE id = $2', [
        hashPassword(newPassword),
        authUser.id,
      ]);
      return res.json({ ok: true });
    } catch (err) {
      console.error('Error in /api/auth/change-password:', err);
      return res.status(500).json({ error: 'Gagal memperbarui password.' });
    }
  });

  // 3. Users & Role Templates Management
  app.get('/api/users', requireAuth, async (_req: AuthenticatedRequest, res) => {
    try {
      if (!isPgAvailable()) {
        return res.json({ users: getFallbackUsers().map(toPublicUser), dbConnected: false });
      }
      const result = await getPool().query<DbUserRow>(
        'SELECT id, email, username, full_name, role, job_title, is_active, permissions, created_at_iso, last_login_iso FROM users ORDER BY created_at_iso ASC'
      );
      return res.json({ users: result.rows.map(mapDbUserToPublic), dbConnected: true });
    } catch (err) {
      console.error('Error in GET /api/users:', err);
      return res.status(500).json({ error: 'Gagal mengambil daftar user.' });
    }
  });

  app.post('/api/users', requireAuth, requireManageUsers, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const body = (req.body || {}) as {
        username?: unknown;
        email?: unknown;
        fullName?: unknown;
        role?: unknown;
        jobTitle?: unknown;
        password?: unknown;
        isActive?: unknown;
        permissions?: unknown;
      };
      const cleanUsername = normalizeIdentifier(typeof body.username === 'string' ? body.username : '');
      if (!/^[a-z0-9._-]{3,32}$/.test(cleanUsername)) {
        return res.status(400).json({
          error: 'Username harus 3–32 karakter (huruf kecil, angka, titik, _ atau -).',
        });
      }
      const rawEmail = typeof body.email === 'string' ? normalizeIdentifier(body.email) : '';
      const cleanEmail = rawEmail || `${cleanUsername}@local.com`;
      const password = typeof body.password === 'string' ? body.password : '';
      if (password.length < 4) {
        return res.status(400).json({ error: 'Password minimal 4 karakter.' });
      }
      const permissions = sanitizePermissionsInput(body.permissions);
      if (
        !permissions ||
        ((permissions.allowedNavIds?.length ?? 0) === 0 && permissions.allowedMenus.length === 0)
      ) {
        return res
          .status(400)
          .json({ error: 'Pilih minimal 1 hak akses menu atau sub-menu untuk user.' });
      }

      const dup = await getPool().query<{ id: string }>(
        'SELECT id FROM users WHERE LOWER(username) = $1 OR LOWER(email) = $2 LIMIT 1',
        [cleanUsername, cleanEmail]
      );
      if (dup.rows.length > 0) {
        return res.status(409).json({ error: `Username "@${cleanUsername}" atau email sudah digunakan.` });
      }

      const id = `usr-${Date.now().toString(36)}`;
      const fullName = (typeof body.fullName === 'string' ? body.fullName.trim() : '') || cleanUsername;
      const role = typeof body.role === 'string' && body.role.trim() ? body.role.trim() : 'store_supervisor';
      const jobTitle = typeof body.jobTitle === 'string' && body.jobTitle.trim() ? body.jobTitle.trim() : null;
      const isActive = body.isActive !== false;
      const createdAtISO = new Date().toISOString();

      await getPool().query(
        `INSERT INTO users (id, email, username, full_name, role, job_title, password_hash, is_active, permissions, created_at_iso)
         VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9::jsonb, $10)`,
        [
          id,
          cleanEmail,
          cleanUsername,
          fullName,
          role,
          jobTitle,
          hashPassword(password),
          isActive,
          JSON.stringify(permissions),
          createdAtISO,
        ]
      );

      const created = await lookupUserById(id);
      return res.status(201).json({ ok: true, user: created });
    } catch (err) {
      console.error('Error in POST /api/users:', err);
      return res.status(500).json({ error: 'Gagal menambahkan user.' });
    }
  });

  app.put('/api/users/:id', requireAuth, requireManageUsers, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const userId = String(req.params.id || '');
      const existingRes = await getPool().query<DbUserRow>(
        'SELECT * FROM users WHERE id = $1 LIMIT 1',
        [userId]
      );
      if (existingRes.rows.length === 0) {
        return res.status(404).json({ error: 'Akun user tidak ditemukan.' });
      }
      const target = existingRes.rows[0];
      const body = (req.body || {}) as {
        username?: unknown;
        email?: unknown;
        fullName?: unknown;
        role?: unknown;
        jobTitle?: unknown;
        newPassword?: unknown;
        isActive?: unknown;
        permissions?: unknown;
      };

      const nextUsername =
        typeof body.username === 'string' ? normalizeIdentifier(body.username) : target.username;
      if (!/^[a-z0-9._-]{3,32}$/.test(nextUsername)) {
        return res.status(400).json({
          error: 'Username harus 3–32 karakter (huruf kecil, angka, titik, _ atau -).',
        });
      }

      const nextEmail =
        typeof body.email === 'string' && body.email.trim()
          ? normalizeIdentifier(body.email)
          : target.email;

      const dup = await getPool().query<{ id: string }>(
        'SELECT id FROM users WHERE id <> $1 AND (LOWER(username) = $2 OR LOWER(email) = $3) LIMIT 1',
        [userId, nextUsername, nextEmail]
      );
      if (dup.rows.length > 0) {
        return res.status(409).json({ error: `Username "@${nextUsername}" sudah digunakan user lain.` });
      }

      const nextActive = body.isActive !== undefined ? Boolean(body.isActive) : target.is_active;
      if (req.authUser?.id === userId && !nextActive) {
        return res
          .status(400)
          .json({ error: 'Tidak dapat menonaktifkan akun yang sedang Anda gunakan.' });
      }

      const nextPermissions = body.permissions
        ? sanitizePermissionsInput(body.permissions)
        : target.permissions;
      if (
        !nextPermissions ||
        ((nextPermissions.allowedNavIds?.length ?? 0) === 0 &&
          nextPermissions.allowedMenus.length === 0)
      ) {
        return res.status(400).json({
          error: 'User harus memiliki minimal 1 menu atau sub-menu yang dapat diakses.',
        });
      }

      const allUsersRes = await getPool().query<DbUserRow>('SELECT id, is_active, permissions FROM users');
      const remainingAdmins = allUsersRes.rows.filter((u) => {
        const effActive = u.id === userId ? nextActive : u.is_active;
        const effPerms = u.id === userId ? nextPermissions : u.permissions;
        return (
          effActive &&
          effPerms.canManageUsers &&
          (effPerms.allowedMenus.includes('seting') ||
            Boolean(effPerms.allowedNavIds?.includes('seting')))
        );
      });
      if (remainingAdmins.length === 0) {
        return res.status(400).json({
          error:
            'Minimal harus ada 1 user aktif yang memiliki akses menu Seting & Kelola User agar sistem tidak terkunci.',
        });
      }

      const newPassword = typeof body.newPassword === 'string' ? body.newPassword : '';
      if (newPassword && newPassword.length < 4) {
        return res.status(400).json({ error: 'Password baru minimal 4 karakter.' });
      }

      const nextPasswordHash = newPassword ? hashPassword(newPassword) : target.password_hash;
      const nextFullName =
        typeof body.fullName === 'string' ? body.fullName.trim() || nextUsername : target.full_name;
      const nextRole =
        typeof body.role === 'string' && body.role.trim() ? body.role.trim() : target.role;
      const nextJobTitle =
        body.jobTitle !== undefined
          ? typeof body.jobTitle === 'string'
            ? body.jobTitle.trim() || null
            : null
          : target.job_title;

      await getPool().query(
        `UPDATE users
         SET email = $1, username = $2, full_name = $3, role = $4, job_title = $5,
             password_hash = $6, is_active = $7, permissions = $8::jsonb
         WHERE id = $9`,
        [
          nextEmail,
          nextUsername,
          nextFullName,
          nextRole,
          nextJobTitle,
          nextPasswordHash,
          nextActive,
          JSON.stringify(nextPermissions),
          userId,
        ]
      );

      const updated = await lookupUserById(userId);
      return res.json({ ok: true, user: updated });
    } catch (err) {
      console.error('Error in PUT /api/users/:id:', err);
      return res.status(500).json({ error: 'Gagal memperbarui user.' });
    }
  });

  app.delete('/api/users/:id', requireAuth, requireManageUsers, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const userId = String(req.params.id || '');
      if (req.authUser?.id === userId) {
        return res.status(400).json({ error: 'Tidak dapat menghapus akun yang sedang login.' });
      }
      const allUsersRes = await getPool().query<DbUserRow>('SELECT id, is_active, permissions FROM users');
      if (!allUsersRes.rows.some((u) => u.id === userId)) {
        return res.status(404).json({ error: 'User tidak ditemukan.' });
      }
      const remainingAdmins = allUsersRes.rows.filter(
        (u) =>
          u.id !== userId &&
          u.is_active &&
          u.permissions.canManageUsers &&
          (u.permissions.allowedMenus.includes('seting') ||
            Boolean(u.permissions.allowedNavIds?.includes('seting')))
      );
      if (remainingAdmins.length === 0) {
        return res.status(400).json({
          error: 'Minimal harus tersisa 1 admin aktif yang dapat mengelola user.',
        });
      }
      await getPool().query('DELETE FROM users WHERE id = $1', [userId]);
      return res.json({ ok: true });
    } catch (err) {
      console.error('Error in DELETE /api/users/:id:', err);
      return res.status(500).json({ error: 'Gagal menghapus user.' });
    }
  });

  // 4. Role Templates
  app.get('/api/roles', requireAuth, async (_req: AuthenticatedRequest, res) => {
    try {
      if (!isPgAvailable()) {
        return res.json({ roles: getFallbackRoleTemplates(), dbConnected: false });
      }
      const result = await getPool().query<{
        id: string;
        name: string;
        description: string | null;
        permissions: UserPermissions;
        is_system: boolean;
        created_at_iso: string;
        updated_at_iso: string | null;
      }>('SELECT * FROM role_templates ORDER BY created_at_iso ASC');

      const roles: RoleTemplate[] = result.rows.map((r) => ({
        id: r.id,
        name: r.name,
        description: r.description || '',
        permissions: r.permissions,
        isSystem: r.is_system,
        createdAtISO: r.created_at_iso,
        ...(r.updated_at_iso ? { updatedAtISO: r.updated_at_iso } : {}),
      }));
      return res.json({ roles, dbConnected: true });
    } catch (err) {
      console.error('Error in GET /api/roles:', err);
      return res.status(500).json({ error: 'Gagal mengambil daftar role.' });
    }
  });

  app.post('/api/roles', requireAuth, requireManageUsers, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const body = (req.body || {}) as {
        name?: unknown;
        description?: unknown;
        permissions?: unknown;
      };
      const cleanName = typeof body.name === 'string' ? body.name.trim() : '';
      if (!cleanName) {
        return res.status(400).json({ error: 'Nama Template Role wajib diisi.' });
      }
      const permissions = sanitizePermissionsInput(body.permissions);
      if (
        !permissions ||
        ((permissions.allowedNavIds?.length ?? 0) === 0 && permissions.allowedMenus.length === 0)
      ) {
        return res
          .status(400)
          .json({ error: 'Pilih minimal 1 hak akses menu atau sub-menu pada template role.' });
      }

      const dup = await getPool().query<{ id: string }>(
        'SELECT id FROM role_templates WHERE LOWER(name) = LOWER($1) LIMIT 1',
        [cleanName]
      );
      if (dup.rows.length > 0) {
        return res.status(409).json({ error: `Template Role "${cleanName}" sudah ada.` });
      }

      const slug = cleanName
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '')
        .slice(0, 24);
      const role: RoleTemplate = {
        id: `role-${slug || 'custom'}-${Date.now().toString(36)}`,
        name: cleanName,
        description: typeof body.description === 'string' ? body.description.trim() : '',
        permissions,
        isSystem: false,
        createdAtISO: new Date().toISOString(),
      };

      await getPool().query(
        `INSERT INTO role_templates (id, name, description, permissions, is_system, created_at_iso)
         VALUES ($1, $2, $3, $4::jsonb, false, $5)`,
        [role.id, role.name, role.description, JSON.stringify(role.permissions), role.createdAtISO]
      );
      return res.status(201).json({ ok: true, role });
    } catch (err) {
      console.error('Error in POST /api/roles:', err);
      return res.status(500).json({ error: 'Gagal menambahkan template role.' });
    }
  });

  app.put('/api/roles/:id', requireAuth, requireManageUsers, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const roleId = String(req.params.id || '');
      const existingRes = await getPool().query<{
        id: string;
        name: string;
        description: string | null;
        permissions: UserPermissions;
        is_system: boolean;
        created_at_iso: string;
      }>('SELECT * FROM role_templates WHERE id = $1 LIMIT 1', [roleId]);

      if (existingRes.rows.length === 0) {
        return res.status(404).json({ error: 'Template Role tidak ditemukan.' });
      }
      const target = existingRes.rows[0];
      const body = (req.body || {}) as {
        name?: unknown;
        description?: unknown;
        permissions?: unknown;
        syncAssignedUsers?: unknown;
      };

      const nextName = typeof body.name === 'string' ? body.name.trim() : target.name;
      if (!nextName) {
        return res.status(400).json({ error: 'Nama Template Role tidak boleh kosong.' });
      }
      const dup = await getPool().query<{ id: string }>(
        'SELECT id FROM role_templates WHERE id <> $1 AND LOWER(name) = LOWER($2) LIMIT 1',
        [roleId, nextName]
      );
      if (dup.rows.length > 0) {
        return res.status(409).json({ error: `Template Role "${nextName}" sudah digunakan.` });
      }

      const nextPermissions = body.permissions
        ? sanitizePermissionsInput(body.permissions)
        : target.permissions;
      if (
        !nextPermissions ||
        ((nextPermissions.allowedNavIds?.length ?? 0) === 0 &&
          nextPermissions.allowedMenus.length === 0)
      ) {
        return res.status(400).json({
          error: 'Template Role wajib memiliki minimal 1 akses menu atau sub-menu.',
        });
      }

      const syncAssignedUsers = Boolean(body.syncAssignedUsers && body.permissions);
      if (syncAssignedUsers) {
        const usersRes = await getPool().query<DbUserRow>(
          'SELECT id, role, is_active, permissions FROM users'
        );
        const remainingAdmins = usersRes.rows.filter((u) => {
          const effPerms = u.role === roleId ? nextPermissions : u.permissions;
          return (
            u.is_active &&
            effPerms.canManageUsers &&
            (effPerms.allowedMenus.includes('seting') ||
              Boolean(effPerms.allowedNavIds?.includes('seting')))
          );
        });
        if (remainingAdmins.length === 0) {
          return res.status(400).json({
            error:
              'Sinkronisasi dibatalkan: minimal harus ada 1 admin aktif yang tetap memiliki akses Seting & Kelola User.',
          });
        }
      }

      const nextDescription =
        typeof body.description === 'string' ? body.description.trim() : target.description || '';
      const updatedAtISO = new Date().toISOString();

      await withTransaction(async (client) => {
        await client.query(
          `UPDATE role_templates SET name = $1, description = $2, permissions = $3::jsonb, updated_at_iso = $4 WHERE id = $5`,
          [nextName, nextDescription, JSON.stringify(nextPermissions), updatedAtISO, roleId]
        );
        if (syncAssignedUsers) {
          await client.query(
            `UPDATE users SET permissions = $1::jsonb WHERE role = $2`,
            [JSON.stringify(nextPermissions), roleId]
          );
        }
      });

      return res.json({ ok: true });
    } catch (err) {
      console.error('Error in PUT /api/roles/:id:', err);
      return res.status(500).json({ error: 'Gagal memperbarui template role.' });
    }
  });

  app.delete('/api/roles/:id', requireAuth, requireManageUsers, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const roleId = String(req.params.id || '');
      const countRes = await getPool().query<{ cnt: string }>('SELECT COUNT(*)::text AS cnt FROM role_templates');
      if (Number(countRes.rows[0]?.cnt || '0') <= 1) {
        return res.status(400).json({ error: 'Minimal harus tersisa 1 Template Role di master.' });
      }
      const assignedRes = await getPool().query<{ cnt: string }>(
        'SELECT COUNT(*)::text AS cnt FROM users WHERE role = $1',
        [roleId]
      );
      const assignedCount = Number(assignedRes.rows[0]?.cnt || '0');
      if (assignedCount > 0) {
        return res.status(400).json({
          error: `Template sedang digunakan oleh ${assignedCount} user. Ubah role user tersebut terlebih dahulu.`,
        });
      }
      await getPool().query('DELETE FROM role_templates WHERE id = $1', [roleId]);
      return res.json({ ok: true });
    } catch (err) {
      console.error('Error in DELETE /api/roles/:id:', err);
      return res.status(500).json({ error: 'Gagal menghapus template role.' });
    }
  });

  const mapPgTransactionRow = (r: Record<string, unknown>): Transaction => ({
    id: String(r.id),
    receiptNo: String(r.receipt_no || ''),
    dateISO: String(r.date_iso || ''),
    timeStr: String(r.time_str || ''),
    hour: Number(r.hour) || 0,
    branchId: String(r.branch_id || ''),
    customerId: String(r.customer_id || 'NONMEMBER'),
    customerName: String(r.customer_name || 'Nonmember'),
    cashierName: String(r.cashier_name || ''),
    paymentMethod: String(r.payment_method || 'Tunai') as Transaction['paymentMethod'],
    status: String(r.status || 'Selesai') as Transaction['status'],
    items: Array.isArray(r.items) ? (r.items as Transaction['items']) : [],
    totalAmount: Number(r.total_amount) || 0,
    totalDpp: Number(r.total_dpp) || 0,
  });

  const shiftIsoDateDays = (isoDate: string, deltaDays: number): string => {
    const [y, m, d] = isoDate.split('-').map(Number);
    if (!y || !m || !d) return isoDate;
    const dt = new Date(Date.UTC(y, m - 1, d + deltaDays));
    return dt.toISOString().slice(0, 10);
  };

  const fetchNormalizedWorkspaceFromPg = async (options?: {
    txRecentDays?: number;
    includeAllTransactions?: boolean;
    includeAllProductDailyPrices?: boolean;
  }) => {
    const txRecentDays = options?.txRecentDays ?? 65;
    const includeAllTransactions = Boolean(options?.includeAllTransactions);
    const includeAllProductDailyPrices = Boolean(options?.includeAllProductDailyPrices);

    const queryWorkspacePg = async () => {
      const pool = getPool();
      const txStatsPromise = pool.query<{
        total_count: string;
        min_date: string | null;
        max_date: string | null;
      }>('SELECT COUNT(*)::text AS total_count, MIN(date_iso) AS min_date, MAX(date_iso) AS max_date FROM transactions');

      const [
        metaRes,
        settingsRes,
        branchesRes,
        productsRes,
        targetsRes,
        itemTargetsRes,
        txStatsRes,
        snapRes,
        perfRes,
        histRes,
        hijriRes,
        logsRes,
      ] = await Promise.all([
        pool.query<{ key: string; value: unknown }>('SELECT key, value FROM system_meta'),
        pool.query<{ data: AppSettings }>(`SELECT data FROM app_settings WHERE id = 'default' LIMIT 1`),
        pool.query('SELECT * FROM branches ORDER BY id ASC'),
        pool.query('SELECT * FROM products ORDER BY id ASC'),
        pool.query('SELECT * FROM sales_targets ORDER BY branch_id ASC'),
        pool.query('SELECT * FROM item_targets ORDER BY id ASC'),
        txStatsPromise,
        pool.query('SELECT * FROM daily_stock_snapshots ORDER BY date_iso ASC, branch_id ASC, item_code ASC'),
        pool.query('SELECT * FROM daily_perf_records ORDER BY date_iso ASC, branch_id ASC'),
        pool.query<{ data: HistoricalStoreBaseline }>('SELECT data FROM hist_baselines'),
        pool.query<{ data: HijriCalendarEntry }>('SELECT data FROM hijri_calendar ORDER BY masehi_iso ASC'),
        pool.query<{ data: UploadLogEntry }>('SELECT data FROM upload_logs ORDER BY uploaded_at_iso DESC'),
      ]);

      const txStats = txStatsRes.rows[0];
      const totalTxCount = Number(txStats?.total_count || '0');
      const minTxDate = txStats?.min_date || '';
      const maxTxDate = txStats?.max_date || '';

      // Avoid loading hundreds of MB of raw transactions on initial workspace load (> 35k rows)
      const shouldSliceTx = !includeAllTransactions && totalTxCount > 35_000 && Boolean(maxTxDate);
      const loadedFromDateISO = shouldSliceTx
        ? shiftIsoDateDays(maxTxDate, -Math.max(30, txRecentDays))
        : minTxDate;

      const txRes = shouldSliceTx
        ? await pool.query(
            'SELECT * FROM transactions WHERE date_iso >= $1 ORDER BY date_iso DESC, id ASC',
            [loadedFromDateISO]
          )
        : await pool.query('SELECT * FROM transactions ORDER BY date_iso DESC, id ASC');

      return {
        metaRes,
        settingsRes,
        branchesRes,
        productsRes,
        targetsRes,
        itemTargetsRes,
        txRes,
        snapRes,
        perfRes,
        histRes,
        hijriRes,
        logsRes,
        transactionsMeta: {
          totalCount: totalTxCount,
          loadedCount: txRes.rows.length,
          minDateISO: minTxDate,
          maxDateISO: maxTxDate,
          loadedFromDateISO,
          isPartial: shouldSliceTx && txRes.rows.length < totalTxCount,
        },
      };
    };

    let workspaceRows: Awaited<ReturnType<typeof queryWorkspacePg>>;
    try {
      workspaceRows = await queryWorkspacePg();
    } catch (pgErr) {
      if (!isTransientPgError(pgErr)) throw pgErr;
      await new Promise((r) => setTimeout(r, 400));
      workspaceRows = await queryWorkspacePg();
    }

    const {
      metaRes,
      settingsRes,
      branchesRes,
      productsRes,
      targetsRes,
      itemTargetsRes,
      txRes,
      snapRes,
      perfRes,
      histRes,
      hijriRes,
      logsRes,
      transactionsMeta,
    } = workspaceRows;

    const metaMap = new Map<string, unknown>(metaRes.rows.map((r) => [r.key, r.value]));
    const seeded = Boolean(metaMap.get('workspace_seeded'));
    const calendarComparisonMode: CalendarComparisonMode =
      metaMap.get('calendar_comparison_mode') === 'hijriyah' ? 'hijriyah' : 'masehi';

    const dailyPriceCutoffISO =
      !includeAllProductDailyPrices && transactionsMeta.loadedFromDateISO
        ? transactionsMeta.loadedFromDateISO
        : '';

    const sliceDailyPriceMap = (
      raw: unknown
    ): Record<string, number> | undefined => {
      if (!raw || typeof raw !== 'object') return undefined;
      const obj = raw as Record<string, number>;
      const keys = Object.keys(obj);
      if (keys.length === 0) return undefined;
      if (!dailyPriceCutoffISO) return obj;

      const sliced: Record<string, number> = {};
      let latestKey = '';
      let latestVal = 0;
      let count = 0;
      for (let i = 0; i < keys.length; i++) {
        const k = keys[i];
        const v = obj[k];
        if (k >= dailyPriceCutoffISO) {
          sliced[k] = v;
          count++;
        }
        if (typeof v === 'number' && v > 0 && k > latestKey) {
          latestKey = k;
          latestVal = v;
        }
      }
      if (count === 0 && latestKey) {
        sliced[latestKey] = latestVal;
        count = 1;
      }
      return count > 0 ? sliced : undefined;
    };

    return {
      seeded,
      transactionsMeta,
      productsMeta: {
        totalCount: productsRes.rows.length,
        dailyPricesPartial: Boolean(dailyPriceCutoffISO),
        dailyPricesFromDateISO: dailyPriceCutoffISO,
      },
      settings: settingsRes.rows[0]?.data || null,
      calendarComparisonMode,
      branches: branchesRes.rows.map((r) => ({
        id: r.id,
        code: r.code,
        name: r.name,
        city: r.city,
        manager: r.manager,
        category: r.category === 'Warehouse' ? 'Warehouse' : 'Toko',
        storeType: r.store_type,
        status: r.status,
      })),
      products: productsRes.rows.map((r) => {
        const dailyCostByDate = sliceDailyPriceMap(r.daily_cost_by_date);
        const dailySellPriceByDate = sliceDailyPriceMap(r.daily_sell_price_by_date);
        return {
          id: r.id,
          itemCode: r.item_code,
          sku: r.sku,
          name: r.name,
          dept: r.dept,
          subdept: r.subdept,
          category: r.category,
          subcategory: r.subcategory,
          ...(r.brand ? { brand: r.brand } : {}),
          baseUom: r.base_uom,
          costPrice: Number(r.cost_price),
          sellPrice: Number(r.sell_price),
          ...(dailyCostByDate ? { dailyCostByDate } : {}),
          ...(dailySellPriceByDate ? { dailySellPriceByDate } : {}),
          minStock: Number(r.min_stock),
          tag: typeof r.tag === 'string' ? r.tag : '',
          status: r.status === 'Inactive' ? 'Inactive' : 'Active',
          ...(r.image_url ? { imageUrl: r.image_url } : {}),
          stockByBranch: r.stock_by_branch || {},
        };
      }),
      targets: targetsRes.rows.map((r) => ({
        branchId: r.branch_id,
        dailySpdTarget: Number(r.daily_spd_target),
        dailyStdTarget: Number(r.daily_std_target),
        apcTarget: Number(r.apc_target),
        ...(r.monthly_targets &&
        typeof r.monthly_targets === 'object' &&
        Object.keys(r.monthly_targets).length > 0
          ? { monthlyTargets: r.monthly_targets }
          : {}),
      })),
      itemTargets: itemTargetsRes.rows.map((r) => ({
        id: r.id,
        itemCode: r.item_code,
        branchId: r.branch_id,
        targetNs: Number(r.target_ns),
        targetGp: Number(r.target_gp),
        targetGmPct: Number(r.target_gm_pct),
      })),
      transactions: txRes.rows.map((r) => mapPgTransactionRow(r as Record<string, unknown>)),
      dailyStockSnapshots: snapRes.rows.map((r) => ({
        dateISO: r.date_iso,
        branchId: r.branch_id,
        itemCode: r.item_code,
        qty: Number(r.qty),
        ...(r.item_name ? { itemName: String(r.item_name) } : {}),
        ...(r.tag ? { tag: String(r.tag) } : {}),
        ...(r.tag_value ? { tagValue: String(r.tag_value) } : {}),
        ...(r.item_status ? { status: String(r.item_status) } : {}),
        ...(r.is_oos_report ? { isOosReport: true } : {}),
      })),
      dailyPerfRecords: perfRes.rows.map((r) => ({
        id: r.id,
        dateISO: r.date_iso,
        dayLabel: r.day_label,
        branchId: r.branch_id,
        siteName: r.site_name,
        spdActual: Number(r.spd_actual),
        spdLm: Number(r.spd_lm),
        spdLy: Number(r.spd_ly),
        spdGrowthLmPct: r.spd_growth_lm_pct === null ? null : Number(r.spd_growth_lm_pct),
        spdGrowthLyPct: r.spd_growth_ly_pct === null ? null : Number(r.spd_growth_ly_pct),
        stdActual: Number(r.std_actual),
        stdLm: Number(r.std_lm),
        stdLy: Number(r.std_ly),
        stdGrowthLmPct: r.std_growth_lm_pct === null ? null : Number(r.std_growth_lm_pct),
        stdGrowthLyPct: r.std_growth_ly_pct === null ? null : Number(r.std_growth_ly_pct),
        apcActual: Number(r.apc_actual),
        apcLm: Number(r.apc_lm),
        apcLy: Number(r.apc_ly),
        apcGrowthLmPct: r.apc_growth_lm_pct === null ? null : Number(r.apc_growth_lm_pct),
        apcGrowthLyPct: r.apc_growth_ly_pct === null ? null : Number(r.apc_growth_ly_pct),
        ...(r.source ? { source: r.source } : {}),
        ...(r.gross_profit_actual !== null && r.gross_profit_actual !== undefined
          ? { grossProfitActual: Number(r.gross_profit_actual) }
          : {}),
      })),
      histBaselines: histRes.rows.map((r) => r.data),
      hijriCalendar: hijriRes.rows.map((r) => r.data),
      uploadLogs: logsRes.rows.map((r) => r.data),
    };
  };

  // 5. Retail Workspace Core Datasets (PostgreSQL or Local Persistent Disk Store)
  app.get('/api/workspace', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      if (!isPgAvailable()) {
        const localWs = await readLocalWorkspace();
        return res.json({
          ...localWs,
          dbConnected: true,
        });
      }
      const txDaysParam = Number(req.query.txDays);
      const txRecentDays =
        Number.isFinite(txDaysParam) && txDaysParam >= 7 && txDaysParam <= 365
          ? Math.round(txDaysParam)
          : 65;
      const includeAllTransactions = req.query.includeAllTransactions === '1';
      const includeAllProductDailyPrices = req.query.includeAllProductDailyPrices === '1';
      const wsData = await fetchNormalizedWorkspaceFromPg({
        txRecentDays,
        includeAllTransactions,
        includeAllProductDailyPrices,
      });
      await sendJsonMaybeGzip(req, res, {
        ...wsData,
        dbConnected: true,
      });
      return;
    } catch (err) {
      console.error('Error in GET /api/workspace:', err);
      return res.status(500).json({ error: 'Gagal memuat workspace dari PostgreSQL.' });
    }
  });

  // 5a. On-demand full product daily HPP & Sell Price history (called only when user opens Master > Harga)
  app.get('/api/workspace/product-daily-prices', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      if (!isPgAvailable()) {
        return res.json({ ok: true, pricesByProductId: {} });
      }
      const rowsRes = await getPool().query<{
        id: string;
        daily_cost_by_date: Record<string, number> | null;
        daily_sell_price_by_date: Record<string, number> | null;
      }>(
        `SELECT id, daily_cost_by_date, daily_sell_price_by_date
         FROM products
         WHERE (daily_cost_by_date IS NOT NULL AND daily_cost_by_date <> '{}'::jsonb)
            OR (daily_sell_price_by_date IS NOT NULL AND daily_sell_price_by_date <> '{}'::jsonb)`
      );
      const pricesByProductId: Record<
        string,
        { c?: Record<string, number>; s?: Record<string, number> }
      > = {};
      for (const r of rowsRes.rows) {
        const entry: { c?: Record<string, number>; s?: Record<string, number> } = {};
        if (r.daily_cost_by_date && Object.keys(r.daily_cost_by_date).length > 0) {
          entry.c = r.daily_cost_by_date;
        }
        if (r.daily_sell_price_by_date && Object.keys(r.daily_sell_price_by_date).length > 0) {
          entry.s = r.daily_sell_price_by_date;
        }
        if (entry.c || entry.s) {
          pricesByProductId[r.id] = entry;
        }
      }
      await sendJsonMaybeGzip(req, res, { ok: true, pricesByProductId });
      return;
    } catch (err) {
      console.error('Error in GET /api/workspace/product-daily-prices:', err);
      return res.status(500).json({ error: 'Gagal memuat riwayat harga harian produk.' });
    }
  });

  // 5b. On-demand Date-Range Transaction Loader (fast indexed query for historical ranges)
  app.get('/api/workspace/transactions', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      const start = typeof req.query.start === 'string' ? req.query.start.trim() : '';
      const end = typeof req.query.end === 'string' ? req.query.end.trim() : '';
      if (!/^\d{4}-\d{2}-\d{2}$/.test(start) || !/^\d{4}-\d{2}-\d{2}$/.test(end)) {
        return res.status(400).json({ error: 'Parameter start dan end harus berformat YYYY-MM-DD.' });
      }
      if (!isPgAvailable()) {
        const localWs = await readLocalWorkspace();
        const localTxs = Array.isArray(localWs.transactions)
          ? (localWs.transactions as Transaction[])
          : [];
        const filtered = localTxs.filter(
          (t) => typeof t?.dateISO === 'string' && t.dateISO >= start && t.dateISO <= end
        );
        return res.json({ transactions: filtered, count: filtered.length, start, end });
      }
      const result = await getPool().query(
        'SELECT * FROM transactions WHERE date_iso >= $1 AND date_iso <= $2 ORDER BY date_iso DESC, id ASC',
        [start, end]
      );
      const transactions = result.rows.map((r) => mapPgTransactionRow(r as Record<string, unknown>));
      return res.json({ transactions, count: transactions.length, start, end });
    } catch (err) {
      console.error('Error in GET /api/workspace/transactions:', err);
      return res.status(500).json({ error: 'Gagal memuat transaksi untuk rentang tanggal tersebut.' });
    }
  });

  // 5c. Targeted Period Deletion directly in PostgreSQL (safe even when frontend only holds partial window)
  app.post('/api/workspace/transactions/delete-period', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    if (!req.authUser?.permissions?.canClearData && !req.authUser?.permissions?.canEditMaster) {
      return res.status(403).json({ error: 'Anda tidak memiliki hak akses menghapus data periode.' });
    }
    try {
      const body = (req.body || {}) as { year?: unknown; month?: unknown };
      const year = typeof body.year === 'string' ? body.year.trim() : 'ALL';
      const month = typeof body.month === 'string' ? body.month.trim() : 'ALL';
      if (!isPgAvailable()) {
        return res.json({ ok: true, deletedCount: 0, deletedPerfCount: 0, fallback: true });
      }
      const counts = await withTransaction(async (client) => {
        invalidateGmReportCache();
        if (year === 'ALL' && month === 'ALL') {
          const txCntRes = await client.query<{ cnt: string }>('SELECT COUNT(*)::text AS cnt FROM transactions');
          const perfCntRes = await client.query<{ cnt: string }>('SELECT COUNT(*)::text AS cnt FROM daily_perf_records');
          await client.query('TRUNCATE TABLE transactions, daily_perf_records');
          return {
            deletedCount: Number(txCntRes.rows[0]?.cnt || '0'),
            deletedPerfCount: Number(perfCntRes.rows[0]?.cnt || '0'),
          };
        }
        let pattern: string;
        if (year !== 'ALL' && month !== 'ALL') {
          pattern = `${year}-${month.padStart(2, '0')}-%`;
        } else if (year !== 'ALL') {
          pattern = `${year}-%`;
        } else {
          pattern = `%-${month.padStart(2, '0')}-%`;
        }
        const txRes = await client.query('DELETE FROM transactions WHERE date_iso LIKE $1', [pattern]);
        const perfRes = await client.query('DELETE FROM daily_perf_records WHERE date_iso LIKE $1', [pattern]);
        return {
          deletedCount: txRes.rowCount ?? 0,
          deletedPerfCount: perfRes.rowCount ?? 0,
        };
      });
      return res.json({ ok: true, ...counts });
    } catch (err) {
      console.error('Error in POST /api/workspace/transactions/delete-period:', err);
      return res.status(500).json({ error: 'Gagal menghapus transaksi periode di PostgreSQL.' });
    }
  });

  app.post('/api/workspace/bootstrap', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as Record<string, unknown>;
      if (!isPgAvailable()) {
        await bootstrapLocalWorkspace(body, false);
        return res.json({ ok: true });
      }
      await withTransaction(async (client) => {
        const check = await client.query<{ value: unknown }>(
          `SELECT value FROM system_meta WHERE key = 'workspace_seeded' LIMIT 1`
        );
        if (check.rows.length > 0 && check.rows[0].value === true) {
          return;
        }
        const keys = [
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
        ];
        for (const k of keys) {
          if (body[k] !== undefined) {
            await writeDatasetInTx(client, k, body[k]);
          }
        }
        await client.query(
          `INSERT INTO system_meta (key, value, updated_at)
           VALUES ('workspace_seeded', 'true'::jsonb, NOW())
           ON CONFLICT (key) DO UPDATE SET value = 'true'::jsonb, updated_at = NOW()`
        );
      });
      return res.json({ ok: true });
    } catch (err) {
      console.error('Error in POST /api/workspace/bootstrap:', err);
      return res.status(500).json({ error: 'Gagal melakukan inisialisasi awal workspace.' });
    }
  });

  // Server-side recomputation of daily_perf_records directly from PostgreSQL transactions + products
  // Essential when transactions are partially hydrated on the client and user uploads Master Harga (daily HPP) or Sales
  app.post('/api/workspace/recompute-daily-perf', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      if (!isPgAvailable()) {
        return res.json({ ok: true, skipped: true });
      }
      const body = (req.body || {}) as { months?: unknown; dates?: unknown; cleanOrphans?: unknown };
      const rawMonths = Array.isArray(body.months)
        ? body.months
            .filter((m): m is string => typeof m === 'string' && /^\d{4}-\d{2}$/.test(m.trim()))
            .map((m) => m.trim())
        : [];
      const rawDates = Array.isArray(body.dates)
        ? body.dates
            .filter((d): d is string => typeof d === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(d.trim()))
            .map((d) => d.trim().slice(0, 7))
        : [];
      const targetMonths = Array.from(new Set<string>([...rawMonths, ...rawDates]));

      const result = await recomputeDailyPerfInPg({
        months: targetMonths.length > 0 ? targetMonths : undefined,
        cleanOrphans: body.cleanOrphans === true || targetMonths.length === 0,
      });

      invalidateGmReportCache();

      return res.json({
        ok: true,
        updatedCount: result.updatedCount,
        totalPerfRows: result.totalPerfRows,
        monthsProcessed: result.monthsProcessed,
        orphansRemoved: result.orphansRemoved,
        dailyPerfRecords: result.dailyPerfRecords,
      });
    } catch (err) {
      console.error('Error in POST /api/workspace/recompute-daily-perf:', err);
      return res.status(500).json({ error: 'Gagal menghitung ulang performa harian & GP dari database.' });
    }
  });

  // Full-year server-side Report GM% model & detail endpoints directly backed by PostgreSQL Master Sales
  // Guarantees ALL columns (Jan-Des, Q1-Q4, Tahun, Tanggal, LY 2024/2025 & TY 2026) are populated automatically
  // without loading hundreds of MB of raw transactions into browser memory.
  app.post('/api/reports/gm-model', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      if (!isPgAvailable()) {
        return res.status(503).json({ error: 'PostgreSQL tidak tersedia untuk Report GM%.' });
      }
      const body = (req.body || {}) as {
        filters?: {
          dateStart?: string;
          dateEnd?: string;
          branchId?: string;
          group?: string;
          dept?: string;
          subdept?: string;
          category?: string;
          subcategory?: string;
          itemSearch?: string;
          statusFilter?: 'ALL' | 'OK' | 'UNDER TARGET';
        };
        calendarComparisonMode?: CalendarComparisonMode;
        accessibleBranchIds?: string[];
        tagRules?: unknown[];
        groupBudgets?: Record<string, number>;
      };
      if (!body.filters?.dateStart || !body.filters?.dateEnd) {
        return res.status(400).json({ error: 'Parameter filters.dateStart dan filters.dateEnd wajib diisi.' });
      }
      const model = await computeServerReportGmModel(getPool(), {
        filters: {
          dateStart: body.filters.dateStart,
          dateEnd: body.filters.dateEnd,
          branchId: body.filters.branchId || 'all',
          group: body.filters.group || 'ALL',
          dept: body.filters.dept || 'ALL',
          subdept: body.filters.subdept || 'ALL',
          category: body.filters.category || 'ALL',
          subcategory: body.filters.subcategory || 'ALL',
          itemSearch: body.filters.itemSearch || '',
          statusFilter: body.filters.statusFilter || 'ALL',
        },
        calendarComparisonMode: body.calendarComparisonMode === 'hijriyah' ? 'hijriyah' : 'masehi',
        accessibleBranchIds: Array.isArray(body.accessibleBranchIds)
          ? body.accessibleBranchIds.map(String)
          : undefined,
        tagRules: Array.isArray(body.tagRules) ? (body.tagRules as never[]) : undefined,
        groupBudgets:
          body.groupBudgets && typeof body.groupBudgets === 'object'
            ? (body.groupBudgets as never)
            : undefined,
      });
      return res.json({ ok: true, model });
    } catch (err) {
      console.error('Error in POST /api/reports/gm-model:', err);
      return res.status(500).json({ error: 'Gagal menghitung model Report GM% di server.' });
    }
  });

  app.post('/api/reports/gm-detail', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      if (!isPgAvailable()) {
        return res.status(503).json({ error: 'PostgreSQL tidak tersedia untuk Detail Report GM%.' });
      }
      const body = (req.body || {}) as {
        branchId?: string;
        year?: number;
        month?: string;
        months?: string[];
        activeStartISO?: string;
        activeEndISO?: string;
        calendarComparisonMode?: CalendarComparisonMode;
        accessibleBranchIds?: string[];
        tagRules?: unknown[];
        groupBudgets?: Record<string, number>;
      };
      const result = await computeServerReportGmDetail(getPool(), {
        branchId: body.branchId || 'all',
        year: Number(body.year) || 2026,
        month: typeof body.month === 'string' && body.month ? body.month : undefined,
        months: Array.isArray(body.months) ? body.months.map(String) : undefined,
        activeStartISO: typeof body.activeStartISO === 'string' ? body.activeStartISO : undefined,
        activeEndISO: typeof body.activeEndISO === 'string' ? body.activeEndISO : undefined,
        calendarComparisonMode: body.calendarComparisonMode === 'hijriyah' ? 'hijriyah' : 'masehi',
        accessibleBranchIds: Array.isArray(body.accessibleBranchIds)
          ? body.accessibleBranchIds.map(String)
          : undefined,
        tagRules: Array.isArray(body.tagRules) ? (body.tagRules as never[]) : undefined,
        groupBudgets:
          body.groupBudgets && typeof body.groupBudgets === 'object'
            ? (body.groupBudgets as never)
            : undefined,
      });
      return res.json({ ok: true, ...result });
    } catch (err) {
      console.error('Error in POST /api/reports/gm-detail:', err);
      return res.status(500).json({ error: 'Gagal menghitung detail item Report GM% di server.' });
    }
  });

  app.post('/api/reports/qty-range', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      if (!isPgAvailable()) {
        return res.status(503).json({ error: 'PostgreSQL belum terhubung.' });
      }
      const body = (req.body || {}) as Record<string, unknown>;
      const pivot = await computeServerQtyRangePivot(getPool(), {
        selectedYear: Number(body.selectedYear) || 2026,
        selectedBranchId:
          typeof body.selectedBranchId === 'string' && body.selectedBranchId
            ? body.selectedBranchId
            : 'all',
        activeMonthKey:
          typeof body.activeMonthKey === 'string' && body.activeMonthKey
            ? body.activeMonthKey
            : undefined,
        mtdStartISO:
          typeof body.mtdStartISO === 'string' && body.mtdStartISO ? body.mtdStartISO : undefined,
        mtdEndISO:
          typeof body.mtdEndISO === 'string' && body.mtdEndISO ? body.mtdEndISO : undefined,
        accessibleBranchIds: Array.isArray(body.accessibleBranchIds)
          ? body.accessibleBranchIds.map(String)
          : undefined,
      });
      await sendJsonMaybeGzip(req, res, { ok: true, pivot });
      return;
    } catch (err) {
      console.error('Error in POST /api/reports/qty-range:', err);
      return res.status(500).json({ error: 'Gagal menghitung Analisis Range QTY di server.' });
    }
  });

  app.post('/api/reports/qty-range-children', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      if (!isPgAvailable()) {
        return res.status(503).json({ error: 'PostgreSQL belum terhubung.' });
      }
      const body = (req.body || {}) as Record<string, unknown>;
      const group = body.group === 'KURMA' ? 'KURMA' : body.group === 'NON KURMA' ? 'NON KURMA' : null;
      const validBrackets = ['1 - 5', '6 - 20', '21 - 50', '51 - 100', '101 - 300', '> 300'] as const;
      const bracket = validBrackets.find((b) => b === body.bracket) ?? null;
      if (!group || !bracket) {
        return res.status(400).json({ error: 'Parameter group dan bracket wajib valid.' });
      }
      const rows = await computeServerQtyRangeChildren(getPool(), {
        selectedYear: Number(body.selectedYear) || 2026,
        selectedBranchId:
          typeof body.selectedBranchId === 'string' && body.selectedBranchId
            ? body.selectedBranchId
            : 'all',
        activeMonthKey:
          typeof body.activeMonthKey === 'string' && body.activeMonthKey
            ? body.activeMonthKey
            : undefined,
        mtdStartISO:
          typeof body.mtdStartISO === 'string' && body.mtdStartISO ? body.mtdStartISO : undefined,
        mtdEndISO:
          typeof body.mtdEndISO === 'string' && body.mtdEndISO ? body.mtdEndISO : undefined,
        accessibleBranchIds: Array.isArray(body.accessibleBranchIds)
          ? body.accessibleBranchIds.map(String)
          : undefined,
        group,
        bracket,
        dept: typeof body.dept === 'string' ? body.dept : undefined,
        subdept: typeof body.subdept === 'string' ? body.subdept : undefined,
        category: typeof body.category === 'string' ? body.category : undefined,
        subcategory: typeof body.subcategory === 'string' ? body.subcategory : undefined,
      });
      await sendJsonMaybeGzip(req, res, { ok: true, rows });
      return;
    } catch (err) {
      console.error('Error in POST /api/reports/qty-range-children:', err);
      return res.status(500).json({ error: 'Gagal memuat rincian hierarki Range QTY.' });
    }
  });

  app.post('/api/workspace/reset', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    if (!req.authUser?.permissions?.canClearData) {
      return res.status(403).json({ error: 'Anda tidak memiliki hak akses untuk mereset data.' });
    }
    try {
      const body = (req.body || {}) as Record<string, unknown>;
      if (!isPgAvailable()) {
        await bootstrapLocalWorkspace(body, true);
        return res.json({ ok: true });
      }
      await withTransaction(async (client) => {
        const keys = [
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
        ];
        for (const k of keys) {
          if (body[k] !== undefined) {
            await writeDatasetInTx(client, k, body[k]);
          }
        }
        await client.query(
          `INSERT INTO system_meta (key, value, updated_at)
           VALUES ('workspace_seeded', 'true'::jsonb, NOW())
           ON CONFLICT (key) DO UPDATE SET value = 'true'::jsonb, updated_at = NOW()`
        );
      });
      return res.json({ ok: true });
    } catch (err) {
      console.error('Error in POST /api/workspace/reset:', err);
      return res.status(500).json({ error: 'Gagal mereset workspace.' });
    }
  });

  app.post('/api/workspace/clear', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    if (!req.authUser?.permissions?.canClearData) {
      return res.status(403).json({ error: 'Anda tidak memiliki hak akses untuk mengosongkan data.' });
    }
    try {
      if (!isPgAvailable()) {
        await clearLocalWorkspaceData();
        return res.json({ ok: true });
      }
      await withTransaction(async (client) => {
        await client.query(`
          DELETE FROM products;
          DELETE FROM item_targets;
          DELETE FROM transactions;
          DELETE FROM daily_stock_snapshots;
          DELETE FROM daily_perf_records;
          DELETE FROM hist_baselines;
          DELETE FROM upload_logs;
        `);
        await client.query(
          `INSERT INTO system_meta (key, value, updated_at)
           VALUES ('workspace_seeded', 'true'::jsonb, NOW())
           ON CONFLICT (key) DO UPDATE SET value = 'true'::jsonb, updated_at = NOW()`
        );
      });
      return res.json({ ok: true });
    } catch (err) {
      console.error('Error in POST /api/workspace/clear:', err);
      return res.status(500).json({ error: 'Gagal mengosongkan data.' });
    }
  });

  const ALLOWED_WORKSPACE_DATASET_KEYS = new Set([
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
  ]);

  const PG_PROTECTED_TABLE_BY_KEY: Record<string, string> = {
    branches: 'branches',
    products: 'products',
    targets: 'sales_targets',
    itemTargets: 'item_targets',
    transactions: 'transactions',
    dailyStockSnapshots: 'daily_stock_snapshots',
    dailyPerfRecords: 'daily_perf_records',
    hijriCalendar: 'hijri_calendar',
  };

  const mergeDeltaIntoLocalArray = (
    key: string,
    existingArr: unknown[],
    incomingArr: unknown[],
    deleteScope?: DatasetDeleteScope
  ): unknown[] => {
    const dateSet = deleteScope?.dates?.length ? new Set(deleteScope.dates) : null;
    const branchSet = deleteScope?.branchIds?.length ? new Set(deleteScope.branchIds) : null;

    const filteredExisting = dateSet
      ? existingArr.filter((row) => {
          if (!row || typeof row !== 'object') return false;
          const r = row as { dateISO?: unknown; branchId?: unknown };
          const d = typeof r.dateISO === 'string' ? r.dateISO : '';
          const b = typeof r.branchId === 'string' ? r.branchId : '';
          if (!dateSet.has(d)) return true;
          if (branchSet && !branchSet.has(b)) return true;
          return false;
        })
      : existingArr;

    const getKey = (row: unknown): string => {
      if (!row || typeof row !== 'object') return '';
      const r = row as Record<string, unknown>;
      switch (key) {
        case 'products':
          return String(r.id || r.sku || r.itemCode || '').trim();
        case 'dailyStockSnapshots':
          return `${String(r.dateISO || '')}::${String(r.branchId || '')}::${String(r.itemCode || '')}`;
        case 'targets':
          return String(r.branchId || '').trim();
        case 'histBaselines':
          return `${String(r.branchId || '')}::${String(r.subdept || '')}`;
        case 'hijriCalendar':
          return String(r.masehiISO || '').trim();
        default:
          return String(r.id || '').trim();
      }
    };

    const mergedMap = new Map<string, unknown>();
    for (let i = 0; i < filteredExisting.length; i++) {
      const k = getKey(filteredExisting[i]);
      if (k) mergedMap.set(k, filteredExisting[i]);
    }
    for (let i = 0; i < incomingArr.length; i++) {
      const k = getKey(incomingArr[i]);
      if (k) mergedMap.set(k, incomingArr[i]);
    }
    return Array.from(mergedMap.values());
  };

  const persistWorkspaceDataset = async (
    key: string,
    value: unknown,
    allowEmpty: boolean,
    options?: { mode?: 'replace' | 'delta'; deleteScope?: DatasetDeleteScope; explicitReplace?: boolean }
  ): Promise<{ skippedEmptyOverwrite?: boolean; skippedPartialOverwrite?: boolean }> => {
    const isDelta = options?.mode === 'delta';
    const deleteScope = options?.deleteScope;
    const explicitReplace = Boolean(options?.explicitReplace);

    if (!isPgAvailable()) {
      if (isDelta && Array.isArray(value)) {
        const currentWs = (await readLocalWorkspace()) as unknown as Record<string, unknown>;
        const existingArr = Array.isArray(currentWs[key]) ? (currentWs[key] as unknown[]) : [];
        const merged = mergeDeltaIntoLocalArray(key, existingArr, value, deleteScope);
        return writeLocalWorkspaceDataset(key, merged, { allowEmpty: true });
      }
      return writeLocalWorkspaceDataset(key, value, { allowEmpty });
    }

    const protectedTable = PG_PROTECTED_TABLE_BY_KEY[key];
    let skippedEmptyOverwrite = false;
    let skippedPartialOverwrite = false;

    await withTransaction(async (client) => {
      if (!isDelta && protectedTable && Array.isArray(value) && value.length === 0 && !allowEmpty) {
        const existsRes = await client.query<{ has_rows: boolean }>(
          `SELECT EXISTS(SELECT 1 FROM ${protectedTable} LIMIT 1) AS has_rows`
        );
        if (existsRes.rows[0]?.has_rows) {
          console.warn(
            `[PostgreSQL] Blocked accidental empty overwrite for "${key}" to protect persisted records.`
          );
          skippedEmptyOverwrite = true;
          return;
        }
      }
      // Server-side safety net: block accidental partial-slice full replace of large transactions table
      if (
        !isDelta &&
        key === 'transactions' &&
        Array.isArray(value) &&
        !explicitReplace &&
        !allowEmpty
      ) {
        const cntRes = await client.query<{ cnt: string }>(
          'SELECT COUNT(*)::text AS cnt FROM transactions'
        );
        const existingCount = Number(cntRes.rows[0]?.cnt || '0');
        if (existingCount > 20_000 && value.length < existingCount * 0.5) {
          console.warn(
            `[PostgreSQL] Blocked accidental partial replace on "transactions" (existing=${existingCount}, incoming=${value.length}). Use mode="delta" or explicitReplace=true.`
          );
          skippedPartialOverwrite = true;
          return;
        }
      }
      await writeDatasetInTx(client, key, value, {
        replaceAll: !isDelta,
        deleteScope: isDelta ? deleteScope : undefined,
      });
    });

    if (skippedEmptyOverwrite) return { skippedEmptyOverwrite: true };
    if (skippedPartialOverwrite) return { skippedPartialOverwrite: true };
    return {};
  };

  interface ChunkUploadSession {
    userId: string;
    key: string;
    totalChunks: number;
    chunks: Array<unknown[] | undefined>;
    received: number;
    allowEmpty: boolean;
    explicitReplace: boolean;
    mode: 'replace' | 'delta';
    deleteScope?: DatasetDeleteScope;
    updatedAt: number;
  }

  const chunkUploadSessions = new Map<string, ChunkUploadSession>();
  const CHUNK_SESSION_TTL_MS = 5 * 60 * 1000;
  const MAX_CHUNK_SESSIONS_PER_USER = 8;

  const pruneChunkSessions = (now: number) => {
    for (const [sid, session] of chunkUploadSessions.entries()) {
      if (now - session.updatedAt > CHUNK_SESSION_TTL_MS) {
        chunkUploadSessions.delete(sid);
      }
    }
  };

  app.put('/api/workspace/dataset/:key/chunk', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    try {
      const key = String(req.params.key || '');
      if (!ALLOWED_WORKSPACE_DATASET_KEYS.has(key)) {
        return res.status(400).json({ error: `Dataset "${key}" tidak valid.` });
      }

      const body = (req.body || {}) as {
        uploadId?: unknown;
        chunkIndex?: unknown;
        totalChunks?: unknown;
        items?: unknown;
        allowEmpty?: unknown;
        explicitReplace?: unknown;
        mode?: unknown;
        deleteScope?: unknown;
      };

      const uploadId = typeof body.uploadId === 'string' ? body.uploadId.trim() : '';
      if (!/^[a-zA-Z0-9_-]{8,64}$/.test(uploadId)) {
        return res.status(400).json({ error: 'ID sesi upload chunk tidak valid.' });
      }

      const totalChunks = Number(body.totalChunks);
      const chunkIndex = Number(body.chunkIndex);
      if (
        !Number.isInteger(totalChunks) ||
        totalChunks < 1 ||
        totalChunks > 500 ||
        !Number.isInteger(chunkIndex) ||
        chunkIndex < 0 ||
        chunkIndex >= totalChunks
      ) {
        return res.status(400).json({ error: 'Indeks atau jumlah chunk tidak valid.' });
      }

      if (!Array.isArray(body.items)) {
        return res.status(400).json({ error: 'Payload chunk harus berupa array.' });
      }

      const userId = req.authUser?.id || 'anonymous';
      const now = Date.now();
      pruneChunkSessions(now);

      const sessionKey = `${userId}:${key}:${uploadId}`;
      let session = chunkUploadSessions.get(sessionKey);

      if (!session) {
        let userSessionCount = 0;
        for (const s of chunkUploadSessions.values()) {
          if (s.userId === userId) userSessionCount += 1;
        }
        if (userSessionCount >= MAX_CHUNK_SESSIONS_PER_USER) {
          // Evict oldest session for this user so active uploads are never blocked
          let oldestKey: string | null = null;
          let oldestTs = Infinity;
          for (const [sid, s] of chunkUploadSessions.entries()) {
            if (s.userId === userId && s.updatedAt < oldestTs) {
              oldestTs = s.updatedAt;
              oldestKey = sid;
            }
          }
          if (oldestKey) chunkUploadSessions.delete(oldestKey);
        }

        const allowEmpty =
          Boolean(body.allowEmpty) && Boolean(req.authUser?.permissions?.canClearData);
        const explicitReplace = Boolean(body.explicitReplace);
        const mode: 'replace' | 'delta' = body.mode === 'delta' ? 'delta' : 'replace';
        const deleteScope = mode === 'delta' ? sanitizeDeleteScope(body.deleteScope) : undefined;
        session = {
          userId,
          key,
          totalChunks,
          chunks: new Array<unknown[] | undefined>(totalChunks),
          received: 0,
          allowEmpty,
          explicitReplace,
          mode,
          deleteScope,
          updatedAt: now,
        };
        chunkUploadSessions.set(sessionKey, session);
      } else if (session.totalChunks !== totalChunks) {
        chunkUploadSessions.delete(sessionKey);
        return res.status(400).json({ error: 'Jumlah chunk tidak konsisten dengan sesi upload.' });
      } else if (session.mode === 'delta' && !session.deleteScope && body.deleteScope) {
        session.deleteScope = sanitizeDeleteScope(body.deleteScope);
      }

      if (session.chunks[chunkIndex] === undefined) {
        session.received += 1;
      }
      session.chunks[chunkIndex] = body.items;
      session.updatedAt = now;

      if (session.received < session.totalChunks) {
        return res.json({
          ok: true,
          committed: false,
          received: session.received,
          totalChunks: session.totalChunks,
        });
      }

      // Assemble all chunks safely without spread stack overflow
      chunkUploadSessions.delete(sessionKey);
      const combined: unknown[] = [];
      for (let i = 0; i < session.totalChunks; i++) {
        const part = session.chunks[i];
        if (part) {
          for (let j = 0; j < part.length; j++) {
            combined.push(part[j]);
          }
        }
      }

      const result = await persistWorkspaceDataset(key, combined, session.allowEmpty, {
        mode: session.mode,
        deleteScope: session.deleteScope,
        explicitReplace: session.explicitReplace,
      });
      return res.json({
        ok: true,
        committed: true,
        mode: session.mode,
        count: combined.length,
        ...result,
      });
    } catch (err) {
      console.error(`Error in PUT /api/workspace/dataset/${req.params.key}/chunk:`, err);
      return res.status(500).json({ error: 'Gagal menyimpan chunk dataset.' });
    }
  });

  app.put('/api/workspace/dataset/:key', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    try {
      const key = String(req.params.key || '');
      if (!ALLOWED_WORKSPACE_DATASET_KEYS.has(key)) {
        return res.status(400).json({ error: `Dataset "${key}" tidak valid.` });
      }
      const reqBody = (req.body || {}) as {
        data?: unknown;
        allowEmpty?: boolean;
        explicitReplace?: boolean;
        mode?: unknown;
        deleteScope?: unknown;
      };
      const value = reqBody.data;
      const allowEmpty =
        Boolean(reqBody.allowEmpty) && Boolean(req.authUser?.permissions?.canClearData);
      const explicitReplace = Boolean(reqBody.explicitReplace);
      const mode: 'replace' | 'delta' = reqBody.mode === 'delta' ? 'delta' : 'replace';
      const deleteScope = mode === 'delta' ? sanitizeDeleteScope(reqBody.deleteScope) : undefined;

      const result = await persistWorkspaceDataset(key, value, allowEmpty, {
        mode,
        deleteScope,
        explicitReplace,
      });
      return res.json({ ok: true, mode, ...result });
    } catch (err) {
      console.error(`Error in PUT /api/workspace/dataset/${req.params.key}:`, err);
      return res.status(500).json({ error: 'Gagal menyimpan perubahan dataset.' });
    }
  });

  // 6. Master Submenu Datasets (member, social-media, event-cs, tag-product)
  const VALID_MASTER_KINDS = new Set([
    'master-member',
    'master-social-media',
    'master-event-cs',
    'master-tag-product',
  ]);

  app.get('/api/master-datasets', requireAuth, async (_req: AuthenticatedRequest, res) => {
    try {
      if (!isPgAvailable()) {
        const datasets = await readAllLocalMasterDatasets();
        return res.json({ datasets });
      }
      const result = await getPool().query<{
        kind: string;
        headers: string[];
        rows: Array<Record<string, string>>;
        updated_at_iso: string;
      }>('SELECT kind, headers, rows, updated_at_iso FROM master_submenu_datasets');

      const datasets: Record<string, { headers: string[]; rows: Array<Record<string, string>>; updatedAtISO: string }> = {};
      for (const row of result.rows) {
        datasets[row.kind] = {
          headers: Array.isArray(row.headers) ? row.headers : [],
          rows: Array.isArray(row.rows) ? row.rows : [],
          updatedAtISO: row.updated_at_iso || '',
        };
      }
      return res.json({ datasets });
    } catch (err) {
      console.error('Error in GET /api/master-datasets:', err);
      return res.status(500).json({ error: 'Gagal memuat master submenu datasets.' });
    }
  });

  app.get('/api/master-datasets/:kind', requireAuth, async (req: AuthenticatedRequest, res) => {
    const kind = String(req.params.kind || '');
    if (!VALID_MASTER_KINDS.has(kind)) {
      return res.status(400).json({ error: 'Jenis master dataset tidak valid.' });
    }
    try {
      if (!isPgAvailable()) {
        const ds = await readLocalMasterDataset(kind);
        return res.json(ds);
      }
      const result = await getPool().query<{
        headers: string[];
        rows: Array<Record<string, string>>;
        updated_at_iso: string;
      }>('SELECT headers, rows, updated_at_iso FROM master_submenu_datasets WHERE kind = $1 LIMIT 1', [kind]);
      if (result.rows.length === 0) {
        return res.json({ headers: [], rows: [], updatedAtISO: '' });
      }
      const row = result.rows[0];
      return res.json({
        headers: Array.isArray(row.headers) ? row.headers : [],
        rows: Array.isArray(row.rows) ? row.rows : [],
        updatedAtISO: row.updated_at_iso || '',
      });
    } catch (err) {
      console.error(`Error in GET /api/master-datasets/${kind}:`, err);
      return res.status(500).json({ error: 'Gagal membaca master dataset.' });
    }
  });

  app.put('/api/master-datasets/:kind', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    const kind = String(req.params.kind || '');
    if (!VALID_MASTER_KINDS.has(kind)) {
      return res.status(400).json({ error: 'Jenis master dataset tidak valid.' });
    }
    try {
      const body = (req.body || {}) as {
        headers?: unknown;
        rows?: unknown;
        updatedAtISO?: unknown;
      };
      const headers = Array.isArray(body.headers) ? (body.headers as string[]) : [];
      const rows = Array.isArray(body.rows) ? (body.rows as Array<Record<string, string>>) : [];
      const updatedAtISO =
        typeof body.updatedAtISO === 'string' ? body.updatedAtISO : new Date().toISOString();

      if (!isPgAvailable()) {
        await writeLocalMasterDataset(kind, { headers, rows, updatedAtISO });
        return res.json({ ok: true });
      }

      await getPool().query(
        `INSERT INTO master_submenu_datasets (kind, headers, rows, updated_at_iso)
         VALUES ($1, $2::jsonb, $3::jsonb, $4)
         ON CONFLICT (kind) DO UPDATE SET
           headers = EXCLUDED.headers,
           rows = EXCLUDED.rows,
           updated_at_iso = EXCLUDED.updated_at_iso`,
        [kind, JSON.stringify(headers), JSON.stringify(rows), updatedAtISO]
      );
      if (kind === 'mst-tag-product') {
        invalidateGmReportCache();
      }
      return res.json({ ok: true });
    } catch (err) {
      console.error(`Error in PUT /api/master-datasets/${kind}:`, err);
      return res.status(500).json({ error: 'Gagal menyimpan master dataset.' });
    }
  });

  app.delete('/api/master-datasets/:kind', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    const kind = String(req.params.kind || '');
    if (!VALID_MASTER_KINDS.has(kind)) {
      return res.status(400).json({ error: 'Jenis master dataset tidak valid.' });
    }
    try {
      if (!isPgAvailable()) {
        await deleteLocalMasterDataset(kind);
        return res.json({ ok: true });
      }
      await getPool().query('DELETE FROM master_submenu_datasets WHERE kind = $1', [kind]);
      return res.json({ ok: true });
    } catch (err) {
      console.error(`Error in DELETE /api/master-datasets/${kind}:`, err);
      return res.status(500).json({ error: 'Gagal menghapus master dataset.' });
    }
  });

  // 7. Simulasi Promo, Simulasi Harga & Target Planning Periods
  const SIM_TABLE_MAP: Record<string, string> = {
    promo: 'simulasi_promo_periods',
    harga: 'simulasi_harga_periods',
    target: 'target_planning_periods',
  };

  app.get('/api/simulasi/:type/periods', requireAuth, async (req: AuthenticatedRequest, res) => {
    const type = String(req.params.type || '');
    const table = SIM_TABLE_MAP[type];
    if (!table) {
      return res.status(400).json({ error: 'Tipe simulasi tidak valid.' });
    }
    try {
      if (!isPgAvailable()) {
        const periods = await listLocalSimPeriods(type);
        return res.json({ periods });
      }
      const querySql =
        type === 'promo'
          ? `SELECT period_key, status, saved_at_iso, item_count FROM ${table} ORDER BY saved_at_iso DESC LIMIT 36`
          : `SELECT period_key, saved_at_iso, item_count FROM ${table} ORDER BY saved_at_iso DESC LIMIT 36`;
      const result = await getPool().query<{
        period_key: string;
        status?: 'DRAFT' | 'POSTED';
        saved_at_iso: string;
        item_count: number;
      }>(querySql);
      return res.json({
        periods: result.rows.map((r) => ({
          periodKey: r.period_key,
          savedAtISO: r.saved_at_iso,
          ...(r.status ? { status: r.status } : {}),
          itemCount: Number(r.item_count) || 0,
        })),
      });
    } catch (err) {
      console.error(`Error in GET /api/simulasi/${type}/periods:`, err);
      return res.status(500).json({ error: 'Gagal memuat daftar periode simulasi.' });
    }
  });

  app.get('/api/simulasi/:type/periods/:periodKey', requireAuth, async (req: AuthenticatedRequest, res) => {
    const type = String(req.params.type || '');
    const periodKey = String(req.params.periodKey || '');
    const table = SIM_TABLE_MAP[type];
    if (!table) {
      return res.status(400).json({ error: 'Tipe simulasi tidak valid.' });
    }
    try {
      if (!isPgAvailable()) {
        const data = await readLocalSimPeriod(type, periodKey);
        return res.json({ data });
      }
      const result = await getPool().query<{ data: unknown }>(
        `SELECT data FROM ${table} WHERE period_key = $1 LIMIT 1`,
        [periodKey]
      );
      return res.json({ data: result.rows[0]?.data ?? null });
    } catch (err) {
      console.error(`Error in GET /api/simulasi/${type}/periods/${periodKey}:`, err);
      return res.status(500).json({ error: 'Gagal membaca data periode simulasi.' });
    }
  });

  app.put('/api/simulasi/:type/periods/:periodKey', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    const type = String(req.params.type || '');
    const periodKey = String(req.params.periodKey || '');
    const table = SIM_TABLE_MAP[type];
    if (!table) {
      return res.status(400).json({ error: 'Tipe simulasi tidak valid.' });
    }
    try {
      const payload = (req.body as { data?: Record<string, unknown> })?.data;
      if (!payload || typeof payload !== 'object') {
        return res.status(400).json({ error: 'Payload simulasi tidak valid.' });
      }
      const savedAtISO =
        typeof payload.savedAtISO === 'string' ? payload.savedAtISO : new Date().toISOString();

      if (!isPgAvailable()) {
        let itemCount = 0;
        let status: 'DRAFT' | 'POSTED' | undefined;
        if (type === 'promo') {
          status = payload.status === 'POSTED' ? 'POSTED' : 'DRAFT';
          const programItems = Array.isArray(payload.programItems) ? payload.programItems : [];
          const kkpRows = Array.isArray(payload.kkpRows) ? payload.kkpRows : [];
          itemCount = programItems.length || kkpRows.length;
        } else if (type === 'harga') {
          const rows = Array.isArray(payload.rows) ? payload.rows : [];
          itemCount = rows.length;
        } else {
          const sameStore = payload.sameStore as { items?: unknown[] } | undefined;
          itemCount = Array.isArray(sameStore?.items) ? sameStore.items.length : 0;
        }
        await writeLocalSimPeriod(type, periodKey, {
          periodKey,
          ...(status ? { status } : {}),
          savedAtISO,
          itemCount,
          data: payload,
        });
        return res.json({ ok: true });
      }

      if (type === 'promo') {
        const status = payload.status === 'POSTED' ? 'POSTED' : 'DRAFT';
        const programItems = Array.isArray(payload.programItems) ? payload.programItems : [];
        const kkpRows = Array.isArray(payload.kkpRows) ? payload.kkpRows : [];
        const itemCount = programItems.length || kkpRows.length;
        await getPool().query(
          `INSERT INTO simulasi_promo_periods (period_key, status, saved_at_iso, item_count, data)
           VALUES ($1, $2, $3, $4, $5::jsonb)
           ON CONFLICT (period_key) DO UPDATE SET
             status = EXCLUDED.status,
             saved_at_iso = EXCLUDED.saved_at_iso,
             item_count = EXCLUDED.item_count,
             data = EXCLUDED.data`,
          [periodKey, status, savedAtISO, itemCount, JSON.stringify(payload)]
        );
      } else if (type === 'harga') {
        const rows = Array.isArray(payload.rows) ? payload.rows : [];
        await getPool().query(
          `INSERT INTO simulasi_harga_periods (period_key, saved_at_iso, item_count, data)
           VALUES ($1, $2, $3, $4::jsonb)
           ON CONFLICT (period_key) DO UPDATE SET
             saved_at_iso = EXCLUDED.saved_at_iso,
             item_count = EXCLUDED.item_count,
             data = EXCLUDED.data`,
          [periodKey, savedAtISO, rows.length, JSON.stringify(payload)]
        );
      } else {
        const sameStore = payload.sameStore as { items?: unknown[] } | undefined;
        const itemCount = Array.isArray(sameStore?.items) ? sameStore.items.length : 0;
        await getPool().query(
          `INSERT INTO target_planning_periods (period_key, saved_at_iso, item_count, data)
           VALUES ($1, $2, $3, $4::jsonb)
           ON CONFLICT (period_key) DO UPDATE SET
             saved_at_iso = EXCLUDED.saved_at_iso,
             item_count = EXCLUDED.item_count,
             data = EXCLUDED.data`,
          [periodKey, savedAtISO, itemCount, JSON.stringify(payload)]
        );
      }
      return res.json({ ok: true });
    } catch (err) {
      console.error(`Error in PUT /api/simulasi/${type}/periods/${periodKey}:`, err);
      return res.status(500).json({ error: 'Gagal menyimpan data simulasi.' });
    }
  });

  // 7b. Server-side PostgreSQL Target Simulation Engine (prevents client freeze on 30k+ rows)
  app.post('/api/simulasi/target/generate', requireAuth, async (req: AuthenticatedRequest, res) => {
    const validated = validateTargetSimRequest(req.body);
    if (!validated.valid || !validated.parsed) {
      return res.status(400).json({ error: validated.error || 'Parameter simulasi target tidak valid.' });
    }
    try {
      if (!isPgAvailable()) {
        return res.json({ available: false });
      }
      const result = await runServerTargetSimulation(validated.parsed);
      return res.json(result);
    } catch (err) {
      console.error('Error in POST /api/simulasi/target/generate:', err);
      return res.status(500).json({ error: 'Gagal menjalankan simulasi target di server.' });
    }
  });

  // 8. Report Member Overrides, Member Uploaded Dataset, Tag Rules, Default Templates & Backup Meta
  const ALLOWED_REPORT_CONFIG_KEYS = new Set([
    'member_exec_overrides',
    'member_master_segments',
    'member_uploaded_customers',
    'member_uploaded_invoices',
    'last_backup_meta',
    'backup_daily_seq',
    'master_tag_rules',
    'master_target_budget',
    'master_target_budget_marketplace',
    'mp_target_sim_store',
    'report_gm_group_budgets',
    'default_branches_template',
    'app_default_snapshot',
    'app_default_snapshot_meta',
    'auto_backup_config',
    'gdrive_backup_config',
    'digital_marketing_meta',
    'digital_marketing_tiktok',
    'digital_marketing_google',
    'marketplace_sales_report',
    'inv_po_jwp_data',
    'inv_po_orders_data',
    'inv_po_receive_data',
    'inv_po_kendala_notes',
    'target_sim_wholesale_pricing_v1',
    'master_wholesale_prices_v1',
    'master_target_gm_config_v1',
    'budget_finance_v2',
    'campaign_v1',
    'event_management_v1',
    'design_management_v1',
    'flush_out_v2',
    'kpi_module_v1',
    'inv_minor_mpkm_store',
    'inv_product_view_specs',
    'program_activity_v1',
    'return_monitoring_v1',
  ]);

  app.get('/api/reports/config/:key', requireAuth, async (req: AuthenticatedRequest, res) => {
    const key = String(req.params.key || '');
    if (!ALLOWED_REPORT_CONFIG_KEYS.has(key)) {
      return res.status(400).json({ error: 'Kunci konfigurasi report tidak valid.' });
    }
    try {
      if (!isPgAvailable()) {
        const data = await readLocalReportConfig(key);
        return res.json({ data });
      }
      const result = await getPool().query<{ data: unknown }>(
        'SELECT data FROM report_configs WHERE key = $1 LIMIT 1',
        [key]
      );
      return res.json({ data: result.rows[0]?.data ?? null });
    } catch (err) {
      console.error(`Error in GET /api/reports/config/${key}:`, err);
      return res.status(500).json({ error: 'Gagal memuat konfigurasi report.' });
    }
  });

  const canWriteReportConfigKey = (user: PublicAuthUser | undefined, key: string): boolean => {
    const p = user?.permissions;
    if (!p) return false;
    const hasMenuWrite =
      Boolean(p.menuActions) &&
      Object.values(p.menuActions!).some((a) => Boolean(a && (a.edit || a.delete)));
    const hasLegacyWrite = Boolean(
      p.canEditMaster || p.canImport || p.canClearData || p.canManageUsers
    );
    if (hasMenuWrite || (p.accessMode !== 'view_only' && hasLegacyWrite)) {
      return true;
    }
    // Budget & Finance operational workflow (Pengajuan, Monitoring, LPJ):
    // allow users granted access to those submenus unless explicitly marked view-only in menuActions
    if (key === 'budget_finance_v2') {
      const bfNavIds = ['bf-weekly', 'bf-lpj', 'bf-disbursement', 'bf-master'];
      if (p.menuActions && bfNavIds.some((id) => Boolean(p.menuActions?.[id]))) {
        return bfNavIds.some((id) => Boolean(p.menuActions?.[id]?.edit || p.menuActions?.[id]?.delete));
      }
      if (Array.isArray(p.allowedNavIds)) {
        return bfNavIds.some((id) => p.allowedNavIds!.includes(id));
      }
    }
    return false;
  };

  app.put('/api/reports/config/:key', requireAuth, async (req: AuthenticatedRequest, res) => {
    const key = String(req.params.key || '');
    if (!ALLOWED_REPORT_CONFIG_KEYS.has(key)) {
      return res.status(400).json({ error: 'Kunci konfigurasi report tidak valid.' });
    }
    if (!canWriteReportConfigKey(req.authUser, key)) {
      return res.status(403).json({
        error:
          'Akun Anda memiliki hak akses Hanya Lihat (View Only). Perubahan atau pengajuan data tidak diizinkan.',
      });
    }
    try {
      const data = (req.body as { data?: unknown })?.data ?? null;
      if (!isPgAvailable()) {
        await writeLocalReportConfig(key, data);
        return res.json({ ok: true });
      }
      await getPool().query(
        `INSERT INTO report_configs (key, data, updated_at)
         VALUES ($1, $2::jsonb, NOW())
         ON CONFLICT (key) DO UPDATE SET data = EXCLUDED.data, updated_at = NOW()`,
        [key, JSON.stringify(data)]
      );
      if (key === 'tag_product_rules' || key === 'group_gm_budgets') {
        invalidateGmReportCache();
      }
      return res.json({ ok: true });
    } catch (err) {
      console.error(`Error in PUT /api/reports/config/${key}:`, err);
      return res.status(500).json({ error: 'Gagal menyimpan konfigurasi report.' });
    }
  });

  app.delete('/api/reports/config/:key', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    const key = String(req.params.key || '');
    if (!ALLOWED_REPORT_CONFIG_KEYS.has(key)) {
      return res.status(400).json({ error: 'Kunci konfigurasi report tidak valid.' });
    }
    try {
      if (!isPgAvailable()) {
        await deleteLocalReportConfig(key);
        return res.json({ ok: true });
      }
      await getPool().query('DELETE FROM report_configs WHERE key = $1', [key]);
      return res.json({ ok: true });
    } catch (err) {
      console.error(`Error in DELETE /api/reports/config/${key}:`, err);
      return res.status(500).json({ error: 'Gagal menghapus konfigurasi report.' });
    }
  });

  // 9. AI Analisa Chat Sessions & Messages
  app.get('/api/ai/sessions', requireAuth, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const result = await getPool().query<{
        id: string;
        title: string;
        model_mode: string;
        message_count: number;
        updated_at: Date;
      }>(
        'SELECT id, title, model_mode, message_count, updated_at FROM ai_sessions WHERE user_id = $1 ORDER BY updated_at DESC',
        [req.authUser!.id]
      );
      return res.json({
        sessions: result.rows.map((r) => ({
          id: r.id,
          title: r.title,
          modelMode: r.model_mode === 'fast' ? 'fast' : 'standard',
          messageCount: Number(r.message_count) || 0,
          updatedAtISO: r.updated_at instanceof Date ? r.updated_at.toISOString() : String(r.updated_at),
        })),
      });
    } catch (err) {
      console.error('Error in GET /api/ai/sessions:', err);
      return res.status(500).json({ error: 'Gagal memuat riwayat sesi AI.' });
    }
  });

  app.post('/api/ai/sessions', requireAuth, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const body = (req.body || {}) as {
        id?: unknown;
        title?: unknown;
        modelMode?: unknown;
        messageCount?: unknown;
      };
      const id = typeof body.id === 'string' && body.id.trim() ? body.id.trim() : `ses-${Date.now().toString(36)}`;
      const title = typeof body.title === 'string' && body.title.trim() ? body.title.trim().slice(0, 140) : 'Analisa Retail';
      const rawMode = typeof body.modelMode === 'string' ? body.modelMode : 'standard';
      const modelMode =
        rawMode === 'fast' || rawMode === 'deep' || rawMode === 'agentic' ? rawMode : 'standard';
      const messageCount = Math.max(0, Number(body.messageCount) || 0);

      await getPool().query(
        `INSERT INTO ai_sessions (id, user_id, title, model_mode, message_count, created_at, updated_at)
         VALUES ($1, $2, $3, $4, $5, NOW(), NOW())
         ON CONFLICT (id) DO UPDATE SET
           model_mode = EXCLUDED.model_mode,
           message_count = EXCLUDED.message_count,
           updated_at = NOW()`,
        [id, req.authUser!.id, title, modelMode, messageCount]
      );
      return res.status(201).json({ ok: true, id });
    } catch (err) {
      console.error('Error in POST /api/ai/sessions:', err);
      return res.status(500).json({ error: 'Gagal menyimpan sesi AI.' });
    }
  });

  app.put('/api/ai/sessions/:id', requireAuth, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const id = String(req.params.id || '');
      const body = (req.body || {}) as { modelMode?: unknown; messageCount?: unknown };
      const rawMode = typeof body.modelMode === 'string' ? body.modelMode : 'standard';
      const modelMode =
        rawMode === 'fast' || rawMode === 'deep' || rawMode === 'agentic' ? rawMode : 'standard';
      const messageCount = Math.max(0, Number(body.messageCount) || 0);

      await getPool().query(
        'UPDATE ai_sessions SET model_mode = $1, message_count = $2, updated_at = NOW() WHERE id = $3 AND user_id = $4',
        [modelMode, messageCount, id, req.authUser!.id]
      );
      return res.json({ ok: true });
    } catch (err) {
      console.error('Error in PUT /api/ai/sessions/:id:', err);
      return res.status(500).json({ error: 'Gagal memperbarui sesi AI.' });
    }
  });

  app.delete('/api/ai/sessions/:id', requireAuth, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const id = String(req.params.id || '');
      await getPool().query('DELETE FROM ai_sessions WHERE id = $1 AND user_id = $2', [
        id,
        req.authUser!.id,
      ]);
      return res.json({ ok: true });
    } catch (err) {
      console.error('Error in DELETE /api/ai/sessions/:id:', err);
      return res.status(500).json({ error: 'Gagal menghapus sesi AI.' });
    }
  });

  app.get('/api/ai/sessions/:id/messages', requireAuth, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const sessionId = String(req.params.id || '');
      const result = await getPool().query<{
        id: string;
        role: string;
        content: string;
        model_used: string;
        grounding_sources: unknown;
        meta: unknown;
        created_at: Date;
      }>(
        'SELECT id, role, content, model_used, grounding_sources, meta, created_at FROM ai_messages WHERE session_id = $1 AND user_id = $2 ORDER BY created_at ASC',
        [sessionId, req.authUser!.id]
      );
      return res.json({
        messages: result.rows.map((r) => {
          const metaObj =
            r.meta && typeof r.meta === 'object' ? (r.meta as Record<string, unknown>) : {};
          return {
            id: r.id,
            role: r.role === 'assistant' ? 'assistant' : 'user',
            content: r.content,
            modelUsed: r.model_used,
            groundingSources: Array.isArray(r.grounding_sources) ? r.grounding_sources : [],
            ...(typeof metaObj.tier === 'string' ? { tier: metaObj.tier } : {}),
            ...(metaObj.tokenUsage && typeof metaObj.tokenUsage === 'object'
              ? { tokenUsage: metaObj.tokenUsage }
              : {}),
            ...(Array.isArray(metaObj.toolsUsed) ? { toolsUsed: metaObj.toolsUsed } : {}),
            createdAtISO: r.created_at instanceof Date ? r.created_at.toISOString() : String(r.created_at),
          };
        }),
      });
    } catch (err) {
      console.error('Error in GET /api/ai/sessions/:id/messages:', err);
      return res.status(500).json({ error: 'Gagal memuat pesan analisa AI.' });
    }
  });

  app.post('/api/ai/sessions/:id/messages', requireAuth, async (req: AuthenticatedRequest, res) => {
    if (!requirePgOrFallback(res)) return;
    try {
      const sessionId = String(req.params.id || '');
      const ownerCheck = await getPool().query<{ id: string }>(
        'SELECT id FROM ai_sessions WHERE id = $1 AND user_id = $2 LIMIT 1',
        [sessionId, req.authUser!.id]
      );
      if (ownerCheck.rows.length === 0) {
        return res.status(404).json({ error: 'Sesi analisa tidak ditemukan.' });
      }
      const body = (req.body || {}) as {
        id?: unknown;
        role?: unknown;
        content?: unknown;
        modelUsed?: unknown;
        groundingSources?: unknown;
        tier?: unknown;
        tokenUsage?: unknown;
        toolsUsed?: unknown;
      };
      const id = typeof body.id === 'string' && body.id.trim() ? body.id.trim() : `msg-${Date.now().toString(36)}`;
      const role = body.role === 'assistant' ? 'assistant' : 'user';
      const content = typeof body.content === 'string' ? body.content.slice(0, 40000) : '';
      const modelUsed = typeof body.modelUsed === 'string' ? body.modelUsed : 'gemini-4-hydrogen';
      const groundingSources = Array.isArray(body.groundingSources) ? body.groundingSources : [];
      const meta: Record<string, unknown> = {};
      if (typeof body.tier === 'string') meta.tier = body.tier;
      if (body.tokenUsage && typeof body.tokenUsage === 'object') meta.tokenUsage = body.tokenUsage;
      if (Array.isArray(body.toolsUsed)) meta.toolsUsed = body.toolsUsed;

      await getPool().query(
        `INSERT INTO ai_messages (id, session_id, user_id, role, content, model_used, grounding_sources, meta, created_at)
         VALUES ($1, $2, $3, $4, $5, $6, $7::jsonb, $8::jsonb, NOW())
         ON CONFLICT (id) DO NOTHING`,
        [id, sessionId, req.authUser!.id, role, content, modelUsed, JSON.stringify(groundingSources), JSON.stringify(meta)]
      );
      return res.status(201).json({ ok: true, id });
    } catch (err) {
      console.error('Error in POST /api/ai/sessions/:id/messages:', err);
      return res.status(500).json({ error: 'Gagal menyimpan pesan analisa AI.' });
    }
  });

  // 10. Local Auto-Backup Settings & Disk Storage (works in both PostgreSQL & local fallback modes)
  const BACKUP_BASE_DIR = path.resolve(process.cwd(), 'backups');
  const BACKUP_CONFIG_FILE = path.join(BACKUP_BASE_DIR, '.auto-backup-config.json');

  interface ServerAutoBackupConfig {
    enabledOnUpload: boolean;
    dailyScheduleEnabled: boolean;
    scheduleTime: string;
    serverFolderSubpath: string;
    browserFolderName: string;
    maxRetention: number;
    lastAutoBackupAtISO?: string;
    lastAutoBackupFileName?: string;
    lastAutoBackupTrigger?: 'upload' | 'scheduled' | 'manual';
    lastScheduledDateISO?: string;
  }

  const DEFAULT_SERVER_AUTO_BACKUP_CONFIG: ServerAutoBackupConfig = {
    enabledOnUpload: true,
    dailyScheduleEnabled: true,
    scheduleTime: '18:00',
    serverFolderSubpath: '',
    browserFolderName: '',
    maxRetention: 15,
  };

  const sanitizeSubpath = (raw: unknown): string => {
    if (typeof raw !== 'string') return '';
    const cleaned = raw
      .replace(/\0/g, '')
      .replace(/\\/g, '/')
      .replace(/^[a-zA-Z]:/, '')
      .replace(/^\/+/, '')
      .trim();
    if (!cleaned) return '';
    const segments = cleaned
      .split('/')
      .map((s) => s.trim())
      .filter((s) => s.length > 0 && s !== '.' && s !== '..' && /^[a-zA-Z0-9._ -]+$/.test(s));
    return segments.slice(0, 4).join('/');
  };

  const resolveSafeBackupDir = (subpathInput: unknown): { dir: string; subpath: string } => {
    const subpath = sanitizeSubpath(subpathInput);
    const resolved = subpath ? path.resolve(BACKUP_BASE_DIR, subpath) : BACKUP_BASE_DIR;
    const isConfined =
      resolved === BACKUP_BASE_DIR || resolved.startsWith(BACKUP_BASE_DIR + path.sep);
    if (!isConfined) {
      return { dir: BACKUP_BASE_DIR, subpath: '' };
    }
    return { dir: resolved, subpath };
  };

  const sanitizeBackupFileName = (raw: unknown): string | null => {
    if (typeof raw !== 'string') return null;
    const trimmed = raw.trim();
    if (!trimmed || trimmed.length > 160) return null;
    if (path.basename(trimmed) !== trimmed) return null;
    if (!/^[a-zA-Z0-9._-]+\.json(?:\.gz)?$/.test(trimmed)) return null;
    if (trimmed.startsWith('.')) return null;
    return trimmed;
  };

  const normalizeAutoBackupConfig = (raw: unknown): ServerAutoBackupConfig => {
    const obj = (raw && typeof raw === 'object' ? raw : {}) as Partial<ServerAutoBackupConfig>;
    const timeStr =
      typeof obj.scheduleTime === 'string' && /^\d{2}:\d{2}$/.test(obj.scheduleTime)
        ? obj.scheduleTime
        : DEFAULT_SERVER_AUTO_BACKUP_CONFIG.scheduleTime;
    const retention = Math.min(50, Math.max(3, Math.round(Number(obj.maxRetention) || 15)));
    const trigger =
      obj.lastAutoBackupTrigger === 'upload' ||
      obj.lastAutoBackupTrigger === 'scheduled' ||
      obj.lastAutoBackupTrigger === 'manual'
        ? obj.lastAutoBackupTrigger
        : undefined;
    return {
      enabledOnUpload:
        typeof obj.enabledOnUpload === 'boolean'
          ? obj.enabledOnUpload
          : DEFAULT_SERVER_AUTO_BACKUP_CONFIG.enabledOnUpload,
      dailyScheduleEnabled:
        typeof obj.dailyScheduleEnabled === 'boolean'
          ? obj.dailyScheduleEnabled
          : DEFAULT_SERVER_AUTO_BACKUP_CONFIG.dailyScheduleEnabled,
      scheduleTime: timeStr,
      serverFolderSubpath: sanitizeSubpath(obj.serverFolderSubpath),
      browserFolderName:
        typeof obj.browserFolderName === 'string' ? obj.browserFolderName.slice(0, 120) : '',
      maxRetention: retention,
      ...(typeof obj.lastAutoBackupAtISO === 'string'
        ? { lastAutoBackupAtISO: obj.lastAutoBackupAtISO }
        : {}),
      ...(typeof obj.lastAutoBackupFileName === 'string'
        ? { lastAutoBackupFileName: obj.lastAutoBackupFileName.slice(0, 160) }
        : {}),
      ...(trigger ? { lastAutoBackupTrigger: trigger } : {}),
      ...(typeof obj.lastScheduledDateISO === 'string' &&
      /^\d{4}-\d{2}-\d{2}$/.test(obj.lastScheduledDateISO)
        ? { lastScheduledDateISO: obj.lastScheduledDateISO }
        : {}),
    };
  };

  const readServerAutoBackupConfig = async (): Promise<ServerAutoBackupConfig> => {
    if (isPgAvailable()) {
      try {
        const res = await getPool().query<{ data: unknown }>(
          `SELECT data FROM report_configs WHERE key = 'auto_backup_config' LIMIT 1`
        );
        if (res.rows[0]?.data) {
          return normalizeAutoBackupConfig(res.rows[0].data);
        }
      } catch {
        // fall through to disk file
      }
    }
    try {
      const raw = await fs.readFile(BACKUP_CONFIG_FILE, 'utf8');
      return normalizeAutoBackupConfig(JSON.parse(raw));
    } catch {
      return { ...DEFAULT_SERVER_AUTO_BACKUP_CONFIG };
    }
  };

  const writeServerAutoBackupConfig = async (cfg: ServerAutoBackupConfig): Promise<void> => {
    await fs.mkdir(BACKUP_BASE_DIR, { recursive: true });
    const tmpFile = `${BACKUP_CONFIG_FILE}.tmp`;
    await fs.writeFile(tmpFile, JSON.stringify(cfg, null, 2), 'utf8');
    await fs.rename(tmpFile, BACKUP_CONFIG_FILE);

    if (isPgAvailable()) {
      try {
        await getPool().query(
          `INSERT INTO report_configs (key, data, updated_at)
           VALUES ('auto_backup_config', $1::jsonb, NOW())
           ON CONFLICT (key) DO UPDATE SET data = EXCLUDED.data, updated_at = NOW()`,
          [JSON.stringify(cfg)]
        );
      } catch (err) {
        console.warn('[AutoBackup] Gagal sinkron config ke PostgreSQL:', err);
      }
    }
  };

  app.get('/api/backup/auto-config', requireAuth, async (_req: AuthenticatedRequest, res) => {
    try {
      const config = await readServerAutoBackupConfig();
      const { dir } = resolveSafeBackupDir(config.serverFolderSubpath);
      return res.json({
        config,
        baseDir: BACKUP_BASE_DIR,
        resolvedFolderPath: dir,
      });
    } catch (err) {
      console.error('Error in GET /api/backup/auto-config:', err);
      return res.status(500).json({ error: 'Gagal memuat pengaturan auto backup.' });
    }
  });

  app.put('/api/backup/auto-config', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    const perms = req.authUser?.permissions;
    if (!perms?.canExport && !perms?.canEditMaster && !perms?.canManageUsers) {
      return res.status(403).json({
        error: 'Anda tidak memiliki hak akses untuk mengubah pengaturan auto backup.',
      });
    }
    try {
      const incoming = (req.body as { config?: unknown })?.config ?? req.body;
      const normalized = normalizeAutoBackupConfig(incoming);
      await writeServerAutoBackupConfig(normalized);
      const { dir } = resolveSafeBackupDir(normalized.serverFolderSubpath);
      await fs.mkdir(dir, { recursive: true });
      return res.json({
        ok: true,
        config: normalized,
        baseDir: BACKUP_BASE_DIR,
        resolvedFolderPath: dir,
      });
    } catch (err) {
      console.error('Error in PUT /api/backup/auto-config:', err);
      return res.status(500).json({ error: 'Gagal menyimpan pengaturan auto backup.' });
    }
  });

  const writeBackupFileAndPrune = async (params: {
    dir: string;
    fileName: string;
    jsonText: string;
    maxRetention: number;
  }): Promise<{ sizeBytes: number }> => {
    await fs.mkdir(params.dir, { recursive: true });
    const targetFile = path.resolve(params.dir, params.fileName);
    if (!targetFile.startsWith(params.dir + path.sep)) {
      throw new Error('Path file backup tidak diizinkan.');
    }

    const tmpPath = `${targetFile}.${Date.now()}.tmp`;
    if (params.fileName.toLowerCase().endsWith('.gz')) {
      const compressed = await gzipAsync(Buffer.from(params.jsonText, 'utf8'), { level: 6 });
      await fs.writeFile(tmpPath, compressed);
    } else {
      await fs.writeFile(tmpPath, params.jsonText, 'utf8');
    }
    await fs.rename(tmpPath, targetFile);
    const stat = await fs.stat(targetFile);

    try {
      const entries = await fs.readdir(params.dir);
      const autoFiles: Array<{ name: string; mtimeMs: number }> = [];
      for (const name of entries) {
        if (!name.startsWith('autobackup-') || (!name.endsWith('.json') && !name.endsWith('.json.gz'))) {
          continue;
        }
        const full = path.join(params.dir, name);
        const st = await fs.stat(full).catch(() => null);
        if (st && st.isFile()) {
          autoFiles.push({ name, mtimeMs: st.mtimeMs });
        }
      }
      autoFiles.sort((a, b) => b.mtimeMs - a.mtimeMs);
      if (autoFiles.length > params.maxRetention) {
        const toDelete = autoFiles.slice(params.maxRetention);
        await Promise.all(
          toDelete.map((f) => fs.unlink(path.join(params.dir, f.name)).catch(() => undefined))
        );
      }
    } catch {
      // Ignore cleanup errors
    }

    return { sizeBytes: stat.size };
  };

  const collectServerExtrasForBackup = async (): Promise<{
    reportConfigs: Record<string, unknown>;
    simulasiPeriods: Record<string, Record<string, unknown>>;
    masterDatasets: Record<string, unknown>;
  }> => {
    const reportConfigs: Record<string, unknown> = {};
    const simulasiPeriods: Record<string, Record<string, unknown>> = {
      promo: {},
      harga: {},
      target: {},
    };
    const masterDatasets: Record<string, unknown> = {};

    const EXCLUDE_CONFIG_KEYS = new Set([
      'last_backup_meta',
      'backup_daily_seq',
      'auto_backup_config',
      'gdrive_backup_config',
    ]);

    if (!isPgAvailable()) {
      for (const key of ALLOWED_REPORT_CONFIG_KEYS) {
        if (EXCLUDE_CONFIG_KEYS.has(key)) continue;
        const val = await readLocalReportConfig(key).catch(() => null);
        if (val !== null && val !== undefined) reportConfigs[key] = val;
      }
      for (const type of Object.keys(SIM_TABLE_MAP)) {
        const list = await listLocalSimPeriods(type).catch(() => []);
        for (const p of list) {
          const d = await readLocalSimPeriod(type, p.periodKey).catch(() => null);
          if (d !== null && d !== undefined) simulasiPeriods[type][p.periodKey] = d;
        }
      }
      for (const kind of VALID_MASTER_KINDS) {
        const ds = await readLocalMasterDataset(kind).catch(() => null);
        if (ds && Array.isArray(ds.rows) && ds.rows.length > 0) {
          masterDatasets[kind] = ds;
        }
      }
      return { reportConfigs, simulasiPeriods, masterDatasets };
    }

    const pool = getPool();
    const cfgRes = await pool
      .query<{ key: string; data: unknown }>('SELECT key, data FROM report_configs')
      .catch(() => ({ rows: [] as Array<{ key: string; data: unknown }> }));
    for (const r of cfgRes.rows) {
      if (r.key && !EXCLUDE_CONFIG_KEYS.has(r.key) && r.data !== null && r.data !== undefined) {
        reportConfigs[r.key] = r.data;
      }
    }

    for (const [type, table] of Object.entries(SIM_TABLE_MAP)) {
      const simRes = await pool
        .query<{ period_key: string; data: unknown }>(`SELECT period_key, data FROM ${table}`)
        .catch(() => ({ rows: [] as Array<{ period_key: string; data: unknown }> }));
      for (const r of simRes.rows) {
        if (r.period_key && r.data !== null && r.data !== undefined) {
          simulasiPeriods[type][r.period_key] = r.data;
        }
      }
    }

    const mstRes = await pool
      .query<{ kind: string; headers: unknown; rows: unknown; updated_at_iso: string }>(
        'SELECT kind, headers, rows, updated_at_iso FROM master_submenu_datasets'
      )
      .catch(() => ({
        rows: [] as Array<{ kind: string; headers: unknown; rows: unknown; updated_at_iso: string }>,
      }));
    for (const r of mstRes.rows) {
      if (r.kind && Array.isArray(r.rows) && r.rows.length > 0) {
        masterDatasets[r.kind] = {
          headers: Array.isArray(r.headers) ? r.headers : [],
          rows: r.rows,
          updatedAtISO: r.updated_at_iso || '',
        };
      }
    }

    return { reportConfigs, simulasiPeriods, masterDatasets };
  };

  app.get('/api/backup/export-extras', requireAuth, async (_req: AuthenticatedRequest, res) => {
    try {
      const extras = await collectServerExtrasForBackup();
      return res.json({ extras });
    } catch (err) {
      console.error('Error in GET /api/backup/export-extras:', err);
      return res.status(500).json({ error: 'Gagal mengekspor data modul tambahan.' });
    }
  });

  app.post('/api/backup/restore-extras', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as {
        extras?: {
          reportConfigs?: Record<string, unknown>;
          simulasiPeriods?: Record<string, Record<string, unknown>>;
          masterDatasets?: Record<string, { headers?: string[]; rows?: Array<Record<string, string>>; updatedAtISO?: string }>;
        };
      };
      const extras = body.extras;
      if (!extras || typeof extras !== 'object') {
        return res.json({ ok: true, restoredConfigs: 0, restoredSims: 0, restoredMasters: 0 });
      }

      let restoredConfigs = 0;
      let restoredSims = 0;
      let restoredMasters = 0;

      if (extras.reportConfigs && typeof extras.reportConfigs === 'object') {
        for (const [key, val] of Object.entries(extras.reportConfigs)) {
          if (!ALLOWED_REPORT_CONFIG_KEYS.has(key) || val === undefined) continue;
          if (!isPgAvailable()) {
            await writeLocalReportConfig(key, val);
          } else {
            await getPool().query(
              `INSERT INTO report_configs (key, data, updated_at)
               VALUES ($1, $2::jsonb, NOW())
               ON CONFLICT (key) DO UPDATE SET data = EXCLUDED.data, updated_at = NOW()`,
              [key, JSON.stringify(val)]
            );
          }
          restoredConfigs++;
        }
      }

      if (extras.simulasiPeriods && typeof extras.simulasiPeriods === 'object') {
        for (const [type, periodsObj] of Object.entries(extras.simulasiPeriods)) {
          const table = SIM_TABLE_MAP[type];
          if (!table || !periodsObj || typeof periodsObj !== 'object') continue;
          for (const [periodKey, payload] of Object.entries(periodsObj)) {
            if (!payload || typeof payload !== 'object') continue;
            const pObj = payload as Record<string, unknown>;
            const savedAtISO =
              typeof pObj.savedAtISO === 'string' ? pObj.savedAtISO : new Date().toISOString();
            const itemCount =
              type === 'promo'
                ? (Array.isArray(pObj.programItems) ? pObj.programItems.length : 0) ||
                  (Array.isArray(pObj.kkpRows) ? pObj.kkpRows.length : 0)
                : Array.isArray(pObj.rows)
                  ? pObj.rows.length
                  : Array.isArray((pObj.sameStore as Record<string, unknown> | undefined)?.items)
                    ? ((pObj.sameStore as Record<string, unknown>).items as unknown[]).length
                    : 0;
            const status =
              type === 'promo' ? (pObj.status === 'POSTED' ? 'POSTED' : 'DRAFT') : undefined;
            if (!isPgAvailable()) {
              await writeLocalSimPeriod(type, periodKey, {
                periodKey,
                savedAtISO,
                itemCount,
                ...(status ? { status } : {}),
                data: pObj,
              });
            } else if (type === 'promo') {
              await getPool().query(
                `INSERT INTO ${table} (period_key, status, saved_at_iso, item_count, data)
                 VALUES ($1, $2, $3, $4, $5::jsonb)
                 ON CONFLICT (period_key) DO UPDATE SET
                   status = EXCLUDED.status, saved_at_iso = EXCLUDED.saved_at_iso,
                   item_count = EXCLUDED.item_count, data = EXCLUDED.data`,
                [periodKey, status, savedAtISO, itemCount, JSON.stringify(pObj)]
              );
            } else {
              await getPool().query(
                `INSERT INTO ${table} (period_key, saved_at_iso, item_count, data)
                 VALUES ($1, $2, $3, $4::jsonb)
                 ON CONFLICT (period_key) DO UPDATE SET
                   saved_at_iso = EXCLUDED.saved_at_iso, item_count = EXCLUDED.item_count, data = EXCLUDED.data`,
                [periodKey, savedAtISO, itemCount, JSON.stringify(pObj)]
              );
            }
            restoredSims++;
          }
        }
      }

      if (extras.masterDatasets && typeof extras.masterDatasets === 'object') {
        for (const [kind, ds] of Object.entries(extras.masterDatasets)) {
          if (!VALID_MASTER_KINDS.has(kind) || !ds || typeof ds !== 'object') continue;
          const headers = Array.isArray(ds.headers) ? ds.headers : [];
          const rows = Array.isArray(ds.rows) ? ds.rows : [];
          const updatedAtISO =
            typeof ds.updatedAtISO === 'string' ? ds.updatedAtISO : new Date().toISOString();
          if (!isPgAvailable()) {
            await writeLocalMasterDataset(kind, { headers, rows, updatedAtISO });
          } else {
            await getPool().query(
              `INSERT INTO master_submenu_datasets (kind, headers, rows, updated_at_iso)
               VALUES ($1, $2::jsonb, $3::jsonb, $4)
               ON CONFLICT (kind) DO UPDATE SET
                 headers = EXCLUDED.headers, rows = EXCLUDED.rows, updated_at_iso = EXCLUDED.updated_at_iso`,
              [kind, JSON.stringify(headers), JSON.stringify(rows), updatedAtISO]
            );
          }
          restoredMasters++;
        }
      }

      return res.json({ ok: true, restoredConfigs, restoredSims, restoredMasters });
    } catch (err) {
      console.error('Error in POST /api/backup/restore-extras:', err);
      return res.status(500).json({ error: 'Gagal memulihkan data modul tambahan.' });
    }
  });

  // Streaming server-side Auto-Backup directly from PostgreSQL (handles 500k+ rows / 500MB+ without hitting V8 string limit)
  app.post('/api/backup/save-from-db', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as {
        fileName?: unknown;
        brandName?: unknown;
        note?: unknown;
        createdBy?: { username?: unknown; fullName?: unknown };
        subpath?: unknown;
        maxRetention?: unknown;
      };
      const fileName = sanitizeBackupFileName(body.fileName);
      if (!fileName) {
        return res.status(400).json({ error: 'Nama file backup tidak valid.' });
      }

      const currentCfg = await readServerAutoBackupConfig();
      const { dir } = resolveSafeBackupDir(
        typeof body.subpath === 'string' ? body.subpath : currentCfg.serverFolderSubpath
      );
      const maxRetention = Math.min(
        50,
        Math.max(3, Math.round(Number(body.maxRetention) || currentCfg.maxRetention || 15))
      );

      await fs.mkdir(dir, { recursive: true });
      const targetFile = path.resolve(dir, fileName);
      if (!targetFile.startsWith(dir + path.sep)) {
        return res.status(400).json({ error: 'Path file backup tidak diizinkan.' });
      }

      const includedKeys = [
        'transactions',
        'dailyPerfRecords',
        'dailyStockSnapshots',
        'products',
        'branches',
        'targets',
        'itemTargets',
        'hijriCalendar',
        'histBaselines',
        'uploadLogs',
      ] as const;

      const createdAtISO = new Date().toISOString();
      const brandName =
        typeof body.brandName === 'string' && body.brandName.trim()
          ? body.brandName.trim()
          : 'MD & MKT Dashboard';
      const note = typeof body.note === 'string' && body.note.trim() ? body.note.trim() : undefined;
      const createdBy = {
        username:
          typeof body.createdBy?.username === 'string' && body.createdBy.username.trim()
            ? body.createdBy.username.trim()
            : req.authUser?.username || 'admin',
        fullName:
          typeof body.createdBy?.fullName === 'string' && body.createdBy.fullName.trim()
            ? body.createdBy.fullName.trim()
            : req.authUser?.fullName || 'Administrator',
      };

      if (!isPgAvailable()) {
        const ws = await readLocalWorkspace();
        const data: Record<string, unknown[]> = {
          transactions: Array.isArray(ws.transactions) ? ws.transactions : [],
          dailyPerfRecords: Array.isArray(ws.dailyPerfRecords) ? ws.dailyPerfRecords : [],
          dailyStockSnapshots: Array.isArray(ws.dailyStockSnapshots) ? ws.dailyStockSnapshots : [],
          products: Array.isArray(ws.products) ? ws.products : [],
          branches: Array.isArray(ws.branches) ? ws.branches : [],
          targets: Array.isArray(ws.targets) ? ws.targets : [],
          itemTargets: Array.isArray(ws.itemTargets) ? ws.itemTargets : [],
          hijriCalendar: Array.isArray(ws.hijriCalendar) ? ws.hijriCalendar : [],
          histBaselines: Array.isArray(ws.histBaselines) ? ws.histBaselines : [],
          uploadLogs: Array.isArray(ws.uploadLogs) ? ws.uploadLogs : [],
        };
        const counts: Record<string, number> = {};
        let totalRecords = 0;
        for (const k of includedKeys) {
          counts[k] = data[k].length;
          totalRecords += data[k].length;
        }
        const extras = await collectServerExtrasForBackup();
        const jsonText = JSON.stringify({
          format: 'retailpulse-backup',
          version: 1,
          createdAtISO,
          brandName,
          ...(note ? { note } : {}),
          createdBy,
          includedKeys,
          counts,
          data,
          extras,
        });
        const { sizeBytes } = await writeBackupFileAndPrune({
          dir,
          fileName,
          jsonText,
          maxRetention,
        });
        return res.json({
          ok: true,
          fileName,
          sizeBytes,
          totalRecords,
          datasetCount: includedKeys.length,
          savedFolderPath: dir,
          savedAtISO: createdAtISO,
        });
      }

      // PostgreSQL streaming path: fetch non-transaction tables + count transactions, then stream transactions in batches
      const nonTxWs = await fetchNormalizedWorkspaceFromPg({
        txRecentDays: 1,
        includeAllTransactions: false,
        includeAllProductDailyPrices: true,
      });
      const totalTxCount = nonTxWs.transactionsMeta.totalCount;
      const smallDatasets: Record<string, unknown[]> = {
        dailyPerfRecords: nonTxWs.dailyPerfRecords,
        dailyStockSnapshots: nonTxWs.dailyStockSnapshots,
        products: nonTxWs.products,
        branches: nonTxWs.branches,
        targets: nonTxWs.targets,
        itemTargets: nonTxWs.itemTargets,
        hijriCalendar: nonTxWs.hijriCalendar,
        histBaselines: nonTxWs.histBaselines,
        uploadLogs: nonTxWs.uploadLogs,
      };
      const counts: Record<string, number> = {
        transactions: totalTxCount,
        dailyPerfRecords: smallDatasets.dailyPerfRecords.length,
        dailyStockSnapshots: smallDatasets.dailyStockSnapshots.length,
        products: smallDatasets.products.length,
        branches: smallDatasets.branches.length,
        targets: smallDatasets.targets.length,
        itemTargets: smallDatasets.itemTargets.length,
        hijriCalendar: smallDatasets.hijriCalendar.length,
        histBaselines: smallDatasets.histBaselines.length,
        uploadLogs: smallDatasets.uploadLogs.length,
      };
      const totalRecords = Object.values(counts).reduce((s, n) => s + n, 0);

      const extras = await collectServerExtrasForBackup();
      const tmpPath = `${targetFile}.${Date.now()}.tmp`;
      const isGzip = fileName.toLowerCase().endsWith('.gz');
      const fileStream = createWriteStream(tmpPath);
      const gzipStream = isGzip ? createGzip({ level: 6 }) : null;
      const stream: NodeJS.WritableStream = gzipStream ?? fileStream;
      let streamError: Error | null = null;
      fileStream.on('error', (err) => {
        streamError = err;
      });
      if (gzipStream) {
        gzipStream.on('error', (err) => {
          streamError = err;
        });
        gzipStream.pipe(fileStream);
      }
      const writeChunk = async (chunk: string) => {
        if (streamError) throw streamError;
        if (!stream.write(chunk)) {
          await new Promise<void>((resolve, reject) => {
            const onDrain = () => {
              stream.off('error', onErr);
              resolve();
            };
            const onErr = (err: Error) => {
              stream.off('drain', onDrain);
              reject(err);
            };
            stream.once('drain', onDrain);
            stream.once('error', onErr);
          });
        }
      };

      try {
        const headerObj = {
          format: 'retailpulse-backup',
          version: 1,
          createdAtISO,
          brandName,
          ...(note ? { note } : {}),
          createdBy,
          includedKeys,
          counts,
        };
        const headerJson = JSON.stringify(headerObj);
        await writeChunk(`${headerJson.slice(0, -1)},"data":{"transactions":[`);

        // Stream transactions in keyset-paginated batches of 8,000 rows so RAM stays low
        const pool = getPool();
        const BATCH_SIZE = 8000;
        let lastDateISO: string | null = null;
        let lastId: string | null = null;
        let firstTx = true;
        while (true) {
          const batchRes =
            lastDateISO === null
              ? await pool.query(
                  'SELECT * FROM transactions ORDER BY date_iso ASC, id ASC LIMIT $1',
                  [BATCH_SIZE]
                )
              : await pool.query(
                  'SELECT * FROM transactions WHERE (date_iso, id) > ($1, $2) ORDER BY date_iso ASC, id ASC LIMIT $3',
                  [lastDateISO, lastId, BATCH_SIZE]
                );
          if (batchRes.rows.length === 0) break;
          const parts: string[] = [];
          for (let i = 0; i < batchRes.rows.length; i++) {
            const raw = batchRes.rows[i] as Record<string, unknown>;
            parts.push(JSON.stringify(mapPgTransactionRow(raw)));
          }
          await writeChunk((firstTx ? '' : ',') + parts.join(','));
          firstTx = false;
          const tail = batchRes.rows[batchRes.rows.length - 1] as Record<string, unknown>;
          lastDateISO = String(tail.date_iso || '');
          lastId = String(tail.id || '');
          if (batchRes.rows.length < BATCH_SIZE) break;
        }

        await writeChunk(']');
        for (const [k, arr] of Object.entries(smallDatasets)) {
          await writeChunk(`,${JSON.stringify(k)}:${JSON.stringify(arr)}`);
        }
        await writeChunk(`},"extras":${JSON.stringify(extras)}}`);
        await new Promise<void>((resolve, reject) => {
          fileStream.once('finish', () => resolve());
          fileStream.once('error', reject);
          if (gzipStream) {
            gzipStream.end();
          } else {
            fileStream.end();
          }
        });
      } catch (streamErr) {
        if (gzipStream) gzipStream.destroy();
        fileStream.destroy();
        await fs.unlink(tmpPath).catch(() => undefined);
        throw streamErr;
      }

      await fs.rename(tmpPath, targetFile);
      const stat = await fs.stat(targetFile);

      // Prune old autobackup-*.json / autobackup-*.json.gz files beyond maxRetention
      try {
        const entries = await fs.readdir(dir);
        const autoFiles: Array<{ name: string; mtimeMs: number }> = [];
        for (const name of entries) {
          if (!name.startsWith('autobackup-') || (!name.endsWith('.json') && !name.endsWith('.json.gz'))) {
            continue;
          }
          const full = path.join(dir, name);
          const st = await fs.stat(full).catch(() => null);
          if (st && st.isFile()) {
            autoFiles.push({ name, mtimeMs: st.mtimeMs });
          }
        }
        autoFiles.sort((a, b) => b.mtimeMs - a.mtimeMs);
        if (autoFiles.length > maxRetention) {
          const toDelete = autoFiles.slice(maxRetention);
          await Promise.all(
            toDelete.map((f) => fs.unlink(path.join(dir, f.name)).catch(() => undefined))
          );
        }
      } catch {
        // Ignore cleanup errors
      }

      return res.json({
        ok: true,
        fileName,
        sizeBytes: stat.size,
        totalRecords,
        datasetCount: includedKeys.length,
        savedFolderPath: dir,
        savedAtISO: createdAtISO,
      });
    } catch (err) {
      console.error('Error in POST /api/backup/save-from-db:', err);
      return res.status(500).json({ error: 'Gagal membuat file auto backup di server lokal.' });
    }
  });

  app.post('/api/backup/save-local', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      const body = (req.body || {}) as {
        fileName?: unknown;
        payload?: unknown;
        jsonText?: unknown;
        subpath?: unknown;
        maxRetention?: unknown;
      };
      const fileName = sanitizeBackupFileName(body.fileName);
      if (!fileName) {
        return res.status(400).json({ error: 'Nama file backup tidak valid.' });
      }
      const hasJsonText = typeof body.jsonText === 'string' && body.jsonText.length > 0;
      if (!hasJsonText && (!body.payload || typeof body.payload !== 'object')) {
        return res.status(400).json({ error: 'Isi payload backup tidak valid.' });
      }

      const currentCfg = await readServerAutoBackupConfig();
      const { dir } = resolveSafeBackupDir(
        typeof body.subpath === 'string' ? body.subpath : currentCfg.serverFolderSubpath
      );
      const maxRetention = Math.min(
        50,
        Math.max(3, Math.round(Number(body.maxRetention) || currentCfg.maxRetention || 15))
      );

      const jsonText = hasJsonText ? (body.jsonText as string) : JSON.stringify(body.payload);
      const { sizeBytes } = await writeBackupFileAndPrune({
        dir,
        fileName,
        jsonText,
        maxRetention,
      });

      return res.json({
        ok: true,
        fileName,
        sizeBytes,
        savedFolderPath: dir,
        savedAtISO: new Date().toISOString(),
      });
    } catch (err) {
      console.error('Error in POST /api/backup/save-local:', err);
      return res.status(500).json({ error: 'Gagal menyimpan file auto backup ke folder lokal.' });
    }
  });

  app.get('/api/backup/list-local', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      const currentCfg = await readServerAutoBackupConfig();
      const querySubpath =
        typeof req.query.subpath === 'string' ? req.query.subpath : currentCfg.serverFolderSubpath;
      const { dir } = resolveSafeBackupDir(querySubpath);

      await fs.mkdir(dir, { recursive: true });
      const entries = await fs.readdir(dir);
      const files: Array<{
        fileName: string;
        sizeBytes: number;
        modifiedAtISO: string;
        trigger: 'upload' | 'scheduled' | 'manual';
      }> = [];

      for (const name of entries) {
        if ((!name.endsWith('.json') && !name.endsWith('.json.gz')) || name.startsWith('.')) continue;
        const full = path.join(dir, name);
        const st = await fs.stat(full).catch(() => null);
        if (!st || !st.isFile()) continue;
        const trigger: 'upload' | 'scheduled' | 'manual' = name.includes('-upload-')
          ? 'upload'
          : name.includes('-scheduled-')
            ? 'scheduled'
            : 'manual';
        files.push({
          fileName: name,
          sizeBytes: st.size,
          modifiedAtISO: st.mtime.toISOString(),
          trigger,
        });
      }

      files.sort((a, b) => b.modifiedAtISO.localeCompare(a.modifiedAtISO));
      return res.json({
        folderPath: dir,
        files: files.slice(0, 60),
      });
    } catch (err) {
      console.error('Error in GET /api/backup/list-local:', err);
      return res.status(500).json({ error: 'Gagal membaca daftar file backup lokal.' });
    }
  });

  app.get('/api/backup/read-local/:fileName', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      const fileName = sanitizeBackupFileName(req.params.fileName);
      if (!fileName) {
        return res.status(400).json({ error: 'Nama file backup tidak valid.' });
      }
      const currentCfg = await readServerAutoBackupConfig();
      const querySubpath =
        typeof req.query.subpath === 'string' ? req.query.subpath : currentCfg.serverFolderSubpath;
      const { dir } = resolveSafeBackupDir(querySubpath);
      const targetFile = path.resolve(dir, fileName);
      if (!targetFile.startsWith(dir + path.sep)) {
        return res.status(400).json({ error: 'Path file backup tidak diizinkan.' });
      }
      const text = fileName.toLowerCase().endsWith('.gz')
        ? (await gunzipAsync(await fs.readFile(targetFile))).toString('utf8')
        : await fs.readFile(targetFile, 'utf8');
      return res.json({ fileName, content: text });
    } catch (err) {
      console.error('Error in GET /api/backup/read-local/:fileName:', err);
      return res.status(404).json({ error: 'File backup tidak ditemukan di folder lokal.' });
    }
  });

  app.delete('/api/backup/local/:fileName', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    const perms = req.authUser?.permissions;
    if (!perms?.canClearData && !perms?.canEditMaster && !perms?.canManageUsers) {
      return res.status(403).json({ error: 'Anda tidak memiliki hak akses menghapus file backup.' });
    }
    try {
      const fileName = sanitizeBackupFileName(req.params.fileName);
      if (!fileName) {
        return res.status(400).json({ error: 'Nama file backup tidak valid.' });
      }
      const currentCfg = await readServerAutoBackupConfig();
      const querySubpath =
        typeof req.query.subpath === 'string' ? req.query.subpath : currentCfg.serverFolderSubpath;
      const { dir } = resolveSafeBackupDir(querySubpath);
      const targetFile = path.resolve(dir, fileName);
      if (!targetFile.startsWith(dir + path.sep)) {
        return res.status(400).json({ error: 'Path file backup tidak diizinkan.' });
      }
      await fs.unlink(targetFile);
      return res.json({ ok: true });
    } catch (err) {
      console.error('Error in DELETE /api/backup/local/:fileName:', err);
      return res.status(404).json({ error: 'Gagal menghapus file backup lokal.' });
    }
  });

  // 11. Google Drive VPS Auto-Backup Config, Immediate Upload & Server-Side 18:00 WIB Scheduler
  const GDRIVE_CONFIG_FILE = path.join(BACKUP_BASE_DIR, '.gdrive-backup-config.json');

  const readGdriveBackupConfig = async (): Promise<GdriveBackupConfig> => {
    if (isPgAvailable()) {
      try {
        const res = await getPool().query<{ data: unknown }>(
          `SELECT data FROM report_configs WHERE key = 'gdrive_backup_config' LIMIT 1`
        );
        if (res.rows[0]?.data) {
          return normalizeGdriveBackupConfig(res.rows[0].data);
        }
      } catch {
        // fall through
      }
    }
    try {
      const raw = await fs.readFile(GDRIVE_CONFIG_FILE, 'utf8');
      return normalizeGdriveBackupConfig(JSON.parse(raw));
    } catch {
      return { ...DEFAULT_GDRIVE_BACKUP_CONFIG };
    }
  };

  const writeGdriveBackupConfig = async (cfg: GdriveBackupConfig): Promise<void> => {
    await fs.mkdir(BACKUP_BASE_DIR, { recursive: true });
    const tmp = `${GDRIVE_CONFIG_FILE}.tmp`;
    await fs.writeFile(tmp, JSON.stringify(cfg, null, 2), 'utf8');
    await fs.rename(tmp, GDRIVE_CONFIG_FILE);

    if (isPgAvailable()) {
      try {
        await getPool().query(
          `INSERT INTO report_configs (key, data, updated_at)
           VALUES ('gdrive_backup_config', $1::jsonb, NOW())
           ON CONFLICT (key) DO UPDATE SET data = EXCLUDED.data, updated_at = NOW()`,
          [JSON.stringify(cfg)]
        );
      } catch (err) {
        console.warn('[GDriveBackup] Gagal sinkron config ke PostgreSQL:', err);
      }
    }
  };

  const runServerBackupAndGdriveSync = async (params: {
    trigger: 'scheduled' | 'manual';
    brandName?: string;
    note?: string;
    createdBy?: { username: string; fullName: string };
  }): Promise<{
    ok: boolean;
    fileName: string;
    filePath: string;
    sizeBytes: number;
    gdriveOk: boolean;
    gdriveFileId?: string;
    gdriveError?: string;
  }> => {
    const now = new Date();
    const pad = (n: number) => String(n).padStart(2, '0');
    const wib = new Date(now.getTime() + 7 * 60 * 60 * 1000);
    const fileName = `autobackup-${params.trigger}-${wib.getUTCFullYear()}-${pad(wib.getUTCMonth() + 1)}-${pad(wib.getUTCDate())}_${pad(wib.getUTCHours())}-${pad(wib.getUTCMinutes())}-${pad(wib.getUTCSeconds())}.json.gz`;

    const currentCfg = await readServerAutoBackupConfig();
    const { dir } = resolveSafeBackupDir(currentCfg.serverFolderSubpath);
    const maxRetention = Math.min(50, Math.max(3, Math.round(currentCfg.maxRetention || 15)));
    await fs.mkdir(dir, { recursive: true });
    const targetFile = path.resolve(dir, fileName);

    const includedKeys = [
      'transactions',
      'dailyPerfRecords',
      'dailyStockSnapshots',
      'products',
      'branches',
      'targets',
      'itemTargets',
      'hijriCalendar',
      'histBaselines',
      'uploadLogs',
    ] as const;
    const createdAtISO = now.toISOString();
    const brandName = params.brandName || 'MD & MKT Dashboard';
    const note =
      params.note ||
      (params.trigger === 'scheduled'
        ? 'Auto Backup VPS Terjadwal 18:00 WIB'
        : 'Manual Backup VPS ke Google Drive');
    const createdBy = params.createdBy || { username: 'system', fullName: 'VPS Scheduler' };
    const extras = await collectServerExtrasForBackup();

    let sizeBytes = 0;
    if (!isPgAvailable()) {
      const ws = await readLocalWorkspace();
      const data: Record<string, unknown[]> = {
        transactions: Array.isArray(ws.transactions) ? ws.transactions : [],
        dailyPerfRecords: Array.isArray(ws.dailyPerfRecords) ? ws.dailyPerfRecords : [],
        dailyStockSnapshots: Array.isArray(ws.dailyStockSnapshots) ? ws.dailyStockSnapshots : [],
        products: Array.isArray(ws.products) ? ws.products : [],
        branches: Array.isArray(ws.branches) ? ws.branches : [],
        targets: Array.isArray(ws.targets) ? ws.targets : [],
        itemTargets: Array.isArray(ws.itemTargets) ? ws.itemTargets : [],
        hijriCalendar: Array.isArray(ws.hijriCalendar) ? ws.hijriCalendar : [],
        histBaselines: Array.isArray(ws.histBaselines) ? ws.histBaselines : [],
        uploadLogs: Array.isArray(ws.uploadLogs) ? ws.uploadLogs : [],
      };
      const counts: Record<string, number> = {};
      for (const k of includedKeys) counts[k] = data[k].length;
      const jsonText = JSON.stringify({
        format: 'retailpulse-backup',
        version: 1,
        createdAtISO,
        brandName,
        note,
        createdBy,
        includedKeys,
        counts,
        data,
        extras,
      });
      const resWrite = await writeBackupFileAndPrune({
        dir,
        fileName,
        jsonText,
        maxRetention,
      });
      sizeBytes = resWrite.sizeBytes;
    } else {
      const nonTxWs = await fetchNormalizedWorkspaceFromPg({
        txRecentDays: 1,
        includeAllTransactions: false,
        includeAllProductDailyPrices: true,
      });
      const smallDatasets: Record<string, unknown[]> = {
        dailyPerfRecords: nonTxWs.dailyPerfRecords,
        dailyStockSnapshots: nonTxWs.dailyStockSnapshots,
        products: nonTxWs.products,
        branches: nonTxWs.branches,
        targets: nonTxWs.targets,
        itemTargets: nonTxWs.itemTargets,
        hijriCalendar: nonTxWs.hijriCalendar,
        histBaselines: nonTxWs.histBaselines,
        uploadLogs: nonTxWs.uploadLogs,
      };
      const counts: Record<string, number> = {
        transactions: nonTxWs.transactionsMeta.totalCount,
        dailyPerfRecords: smallDatasets.dailyPerfRecords.length,
        dailyStockSnapshots: smallDatasets.dailyStockSnapshots.length,
        products: smallDatasets.products.length,
        branches: smallDatasets.branches.length,
        targets: smallDatasets.targets.length,
        itemTargets: smallDatasets.itemTargets.length,
        hijriCalendar: smallDatasets.hijriCalendar.length,
        histBaselines: smallDatasets.histBaselines.length,
        uploadLogs: smallDatasets.uploadLogs.length,
      };
      const tmpPath = `${targetFile}.${Date.now()}.tmp`;
      const fileStream = createWriteStream(tmpPath);
      const gzipStream = createGzip({ level: 6 });
      gzipStream.pipe(fileStream);
      const writeChunk = async (chunk: string) => {
        if (!gzipStream.write(chunk)) {
          await new Promise<void>((resolve, reject) => {
            gzipStream.once('drain', resolve);
            gzipStream.once('error', reject);
          });
        }
      };
      try {
        const headerJson = JSON.stringify({
          format: 'retailpulse-backup',
          version: 1,
          createdAtISO,
          brandName,
          note,
          createdBy,
          includedKeys,
          counts,
        });
        await writeChunk(`${headerJson.slice(0, -1)},"data":{"transactions":[`);
        const pool = getPool();
        const BATCH_SIZE = 8000;
        let lastDateISO: string | null = null;
        let lastId: string | null = null;
        let firstTx = true;
        while (true) {
          const batchRes =
            lastDateISO === null
              ? await pool.query(
                  'SELECT * FROM transactions ORDER BY date_iso ASC, id ASC LIMIT $1',
                  [BATCH_SIZE]
                )
              : await pool.query(
                  'SELECT * FROM transactions WHERE (date_iso, id) > ($1, $2) ORDER BY date_iso ASC, id ASC LIMIT $3',
                  [lastDateISO, lastId, BATCH_SIZE]
                );
          if (batchRes.rows.length === 0) break;
          const parts: string[] = [];
          for (let i = 0; i < batchRes.rows.length; i++) {
            parts.push(JSON.stringify(mapPgTransactionRow(batchRes.rows[i] as Record<string, unknown>)));
          }
          await writeChunk((firstTx ? '' : ',') + parts.join(','));
          firstTx = false;
          const tail = batchRes.rows[batchRes.rows.length - 1] as Record<string, unknown>;
          lastDateISO = String(tail.date_iso || '');
          lastId = String(tail.id || '');
          if (batchRes.rows.length < BATCH_SIZE) break;
        }
        await writeChunk(']');
        for (const [k, arr] of Object.entries(smallDatasets)) {
          await writeChunk(`,${JSON.stringify(k)}:${JSON.stringify(arr)}`);
        }
        await writeChunk(`},"extras":${JSON.stringify(extras)}}`);
        await new Promise<void>((resolve, reject) => {
          fileStream.once('finish', resolve);
          fileStream.once('error', reject);
          gzipStream.end();
        });
        await fs.rename(tmpPath, targetFile);
        sizeBytes = (await fs.stat(targetFile)).size;
      } catch (err) {
        gzipStream.destroy();
        fileStream.destroy();
        await fs.unlink(tmpPath).catch(() => undefined);
        throw err;
      }
    }

    const gdriveCfg = await readGdriveBackupConfig();
    let gdriveOk = false;
    let gdriveFileId: string | undefined;
    let gdriveError: string | undefined;
    if (gdriveCfg.enabled) {
      const up = await uploadBackupFileToGdrive({
        filePath: targetFile,
        fileName,
        config: gdriveCfg,
      });
      gdriveOk = up.ok;
      gdriveFileId = up.fileId;
      gdriveError = up.error;
      await writeGdriveBackupConfig({
        ...gdriveCfg,
        lastUploadAtISO: up.ok ? new Date().toISOString() : gdriveCfg.lastUploadAtISO,
        lastUploadFileName: up.ok ? fileName : gdriveCfg.lastUploadFileName,
        lastUploadFileId: up.ok ? up.fileId : gdriveCfg.lastUploadFileId,
        lastError: up.ok ? '' : up.error || 'Gagal upload Google Drive',
      });
    }

    return {
      ok: true,
      fileName,
      filePath: targetFile,
      sizeBytes,
      gdriveOk,
      gdriveFileId,
      gdriveError,
    };
  };

  app.get('/api/backup/gdrive-config', requireAuth, async (_req: AuthenticatedRequest, res) => {
    try {
      const cfg = await readGdriveBackupConfig();
      return res.json({
        config: {
          ...cfg,
          serviceAccountJson: '',
          hasServiceAccountJson: Boolean(cfg.serviceAccountJson),
        },
      });
    } catch (err) {
      console.error('Error in GET /api/backup/gdrive-config:', err);
      return res.status(500).json({ error: 'Gagal memuat konfigurasi Google Drive.' });
    }
  });

  app.put('/api/backup/gdrive-config', requireAuth, requireWriteAccess, async (req: AuthenticatedRequest, res) => {
    try {
      const existing = await readGdriveBackupConfig();
      const body = (req.body as { config?: Partial<GdriveBackupConfig> })?.config || {};
      const next = normalizeGdriveBackupConfig({
        ...existing,
        ...body,
        serviceAccountJson:
          typeof body.serviceAccountJson === 'string' && body.serviceAccountJson.trim()
            ? body.serviceAccountJson.trim()
            : existing.serviceAccountJson,
      });
      await writeGdriveBackupConfig(next);
      return res.json({
        ok: true,
        config: {
          ...next,
          serviceAccountJson: '',
          hasServiceAccountJson: Boolean(next.serviceAccountJson),
        },
      });
    } catch (err) {
      console.error('Error in PUT /api/backup/gdrive-config:', err);
      return res.status(500).json({ error: 'Gagal menyimpan konfigurasi Google Drive.' });
    }
  });

  app.post('/api/backup/gdrive-now', requireAuth, async (req: AuthenticatedRequest, res) => {
    try {
      const cfg = await readGdriveBackupConfig();
      if (!cfg.enabled) {
        return res.status(400).json({ error: 'Aktifkan Upload Google Drive terlebih dahulu.' });
      }
      const result = await runServerBackupAndGdriveSync({
        trigger: 'manual',
        createdBy: {
          username: req.authUser?.username || 'admin',
          fullName: req.authUser?.fullName || 'Administrator',
        },
      });
      return res.json(result);
    } catch (err) {
      console.error('Error in POST /api/backup/gdrive-now:', err);
      return res.status(500).json({ error: 'Gagal menjalankan backup ke Google Drive.' });
    }
  });

  // Server-side daily 18:00 WIB scheduler (runs on VPS even when no browser is open)
  let serverScheduledBackupRunning = false;
  const checkServerDailyBackupSchedule = async () => {
    if (serverScheduledBackupRunning) return;
    try {
      const cfg = await readServerAutoBackupConfig();
      if (!cfg.dailyScheduleEnabled) return;
      const now = new Date();
      const wib = new Date(now.getTime() + 7 * 60 * 60 * 1000);
      const pad = (n: number) => String(n).padStart(2, '0');
      const todayWIB = `${wib.getUTCFullYear()}-${pad(wib.getUTCMonth() + 1)}-${pad(wib.getUTCDate())}`;
      const hhmmWIB = `${pad(wib.getUTCHours())}:${pad(wib.getUTCMinutes())}`;
      if (cfg.lastScheduledDateISO === todayWIB || hhmmWIB < (cfg.scheduleTime || '18:00')) {
        return;
      }
      serverScheduledBackupRunning = true;
      const resBackup = await runServerBackupAndGdriveSync({ trigger: 'scheduled' });
      await writeServerAutoBackupConfig({
        ...cfg,
        lastAutoBackupAtISO: new Date().toISOString(),
        lastAutoBackupFileName: resBackup.fileName,
        lastAutoBackupTrigger: 'scheduled',
        lastScheduledDateISO: todayWIB,
      });
      console.log(
        `[AutoBackup VPS] Backup terjadwal ${resBackup.fileName} selesai (${resBackup.sizeBytes} bytes)${resBackup.gdriveOk ? ` · Google Drive OK (${resBackup.gdriveFileId})` : resBackup.gdriveError ? ` · GDrive: ${resBackup.gdriveError}` : ''}`
      );
    } catch (err) {
      console.error('[AutoBackup VPS] Gagal menjalankan jadwal harian:', err);
    } finally {
      serverScheduledBackupRunning = false;
    }
  };
  setInterval(() => {
    void checkServerDailyBackupSchedule();
  }, 60_000);
}
