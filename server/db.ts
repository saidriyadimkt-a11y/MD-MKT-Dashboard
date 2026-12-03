import { Pool, type PoolClient } from 'pg';
import {
  generateStrongPassword,
  hashPassword,
  isKnownWeakPasswordHash,
  validateStrongPassword,
} from './auth.ts';
import { SERVER_DEFAULT_ADMIN_SPEC, SERVER_INITIAL_ROLE_TEMPLATES } from './seedDefaults.ts';

let pool: Pool | null = null;
let pgAvailable = false;
let pgWarningMessage = '';

export function isPgAvailable(): boolean {
  return pgAvailable;
}

export function getPgWarning(): string {
  return pgWarningMessage;
}

export function getPool(): Pool {
  if (!pool) {
    throw new Error('PostgreSQL pool belum diinisialisasi.');
  }
  return pool;
}

export async function closeDatabasePool(): Promise<void> {
  if (!pool) return;
  const activePool = pool;
  pool = null;
  pgAvailable = false;
  try {
    await activePool.end();
  } catch {
    // ignore errors during graceful shutdown
  }
}

export function isTransientPgError(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false;
  const e = err as { code?: string; message?: string };
  const code = String(e.code || '');
  const msg = String(e.message || '').toLowerCase();
  if (
    code === 'ECONNRESET' ||
    code === 'EPIPE' ||
    code === 'ETIMEDOUT' ||
    code === 'ECONNREFUSED' ||
    code === '57P01' ||
    code === '57P02' ||
    code === '57P03' ||
    code === '08000' ||
    code === '08003' ||
    code === '08006'
  ) {
    return true;
  }
  return (
    msg.includes('connection terminated') ||
    msg.includes('client has encountered a connection error') ||
    msg.includes('socket hang up') ||
    msg.includes('timeout expired')
  );
}

export async function withTransaction<T>(fn: (client: PoolClient) => Promise<T>): Promise<T> {
  let attempt = 0;
  while (true) {
    attempt++;
    let client: PoolClient | null = null;
    try {
      client = await getPool().connect();
      await client.query('BEGIN');
      const result = await fn(client);
      await client.query('COMMIT');
      return result;
    } catch (err) {
      if (client) {
        try {
          await client.query('ROLLBACK');
        } catch {
          // ignore rollback errors on broken sockets
        }
      }
      if (attempt < 2 && isTransientPgError(err)) {
        await new Promise((r) => setTimeout(r, 400));
        continue;
      }
      throw err;
    } finally {
      if (client) {
        client.release();
      }
    }
  }
}

export async function initDatabase(): Promise<boolean> {
  const host = (process.env.DB_HOST || 'localhost').trim();
  const port = Number(process.env.DB_PORT || 5432);
  const user = (process.env.DB_USER || 'postgres').trim();
  const password = process.env.DB_PASSWORD ?? '';
  const database = (process.env.DB_NAME || 'retailpulse').trim();

  const poolMaxRaw = Number(process.env.DB_POOL_MAX || 20);
  const poolMax = Number.isFinite(poolMaxRaw) && poolMaxRaw >= 5 ? Math.min(50, Math.floor(poolMaxRaw)) : 20;
  const idleTimeoutRaw = Number(process.env.DB_IDLE_TIMEOUT_MS || 30000);
  const idleTimeoutMillis =
    Number.isFinite(idleTimeoutRaw) && idleTimeoutRaw >= 5000 ? Math.floor(idleTimeoutRaw) : 30000;
  const connTimeoutRaw = Number(process.env.DB_CONNECT_TIMEOUT_MS || 10000);
  const connectionTimeoutMillis =
    Number.isFinite(connTimeoutRaw) && connTimeoutRaw >= 2000 ? Math.floor(connTimeoutRaw) : 10000;

  const candidatePool = new Pool({
    host,
    port: Number.isFinite(port) && port > 0 ? port : 5432,
    user,
    password,
    database,
    max: poolMax,
    idleTimeoutMillis,
    connectionTimeoutMillis,
    keepAlive: true,
    keepAliveInitialDelayMillis: 10000,
  });

  candidatePool.on('error', (err) => {
    console.warn('[PostgreSQL Pool Warning]', err.message);
  });

  let client: PoolClient | null = null;
  try {
    client = await candidatePool.connect();
    await client.query('SELECT 1');

    // Create all required tables automatically on startup
    await client.query(`
      CREATE TABLE IF NOT EXISTS system_meta (
        key TEXT PRIMARY KEY,
        value JSONB NOT NULL,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
      );

      CREATE TABLE IF NOT EXISTS users (
        id TEXT PRIMARY KEY,
        email TEXT UNIQUE NOT NULL,
        username TEXT UNIQUE NOT NULL,
        full_name TEXT NOT NULL,
        role TEXT NOT NULL,
        job_title TEXT,
        password_hash TEXT NOT NULL,
        is_active BOOLEAN NOT NULL DEFAULT TRUE,
        permissions JSONB NOT NULL,
        created_at_iso TEXT NOT NULL,
        last_login_iso TEXT
      );

      CREATE TABLE IF NOT EXISTS role_templates (
        id TEXT PRIMARY KEY,
        name TEXT UNIQUE NOT NULL,
        description TEXT,
        permissions JSONB NOT NULL,
        is_system BOOLEAN NOT NULL DEFAULT FALSE,
        created_at_iso TEXT NOT NULL,
        updated_at_iso TEXT
      );

      CREATE TABLE IF NOT EXISTS app_settings (
        id TEXT PRIMARY KEY,
        data JSONB NOT NULL,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
      );

      CREATE TABLE IF NOT EXISTS branches (
        id TEXT PRIMARY KEY,
        code TEXT NOT NULL,
        name TEXT NOT NULL,
        city TEXT NOT NULL,
        manager TEXT NOT NULL,
        category TEXT NOT NULL DEFAULT 'Toko',
        store_type TEXT NOT NULL,
        status TEXT NOT NULL
      );

      ALTER TABLE branches ADD COLUMN IF NOT EXISTS category TEXT NOT NULL DEFAULT 'Toko';

      CREATE TABLE IF NOT EXISTS products (
        id TEXT PRIMARY KEY,
        item_code TEXT NOT NULL,
        sku TEXT NOT NULL,
        name TEXT NOT NULL,
        dept TEXT NOT NULL,
        subdept TEXT NOT NULL,
        category TEXT NOT NULL,
        subcategory TEXT NOT NULL,
        brand TEXT,
        base_uom TEXT NOT NULL,
        cost_price NUMERIC NOT NULL DEFAULT 0,
        sell_price NUMERIC NOT NULL DEFAULT 0,
        min_stock INTEGER NOT NULL DEFAULT 0,
        tag TEXT NOT NULL DEFAULT '',
        status TEXT NOT NULL DEFAULT 'Active',
        image_url TEXT,
        stock_by_branch JSONB NOT NULL DEFAULT '{}'::jsonb,
        daily_cost_by_date JSONB NOT NULL DEFAULT '{}'::jsonb,
        daily_sell_price_by_date JSONB NOT NULL DEFAULT '{}'::jsonb
      );

      ALTER TABLE products ADD COLUMN IF NOT EXISTS tag TEXT NOT NULL DEFAULT '';
      ALTER TABLE products ADD COLUMN IF NOT EXISTS status TEXT NOT NULL DEFAULT 'Active';
      ALTER TABLE products ADD COLUMN IF NOT EXISTS daily_cost_by_date JSONB NOT NULL DEFAULT '{}'::jsonb;
      ALTER TABLE products ADD COLUMN IF NOT EXISTS daily_sell_price_by_date JSONB NOT NULL DEFAULT '{}'::jsonb;

      CREATE TABLE IF NOT EXISTS sales_targets (
        branch_id TEXT PRIMARY KEY,
        daily_spd_target NUMERIC NOT NULL DEFAULT 0,
        daily_std_target NUMERIC NOT NULL DEFAULT 0,
        apc_target NUMERIC NOT NULL DEFAULT 0,
        monthly_targets JSONB NOT NULL DEFAULT '{}'::jsonb
      );

      ALTER TABLE sales_targets ADD COLUMN IF NOT EXISTS monthly_targets JSONB NOT NULL DEFAULT '{}'::jsonb;

      CREATE TABLE IF NOT EXISTS item_targets (
        id TEXT PRIMARY KEY,
        item_code TEXT NOT NULL,
        branch_id TEXT NOT NULL,
        target_ns NUMERIC NOT NULL DEFAULT 0,
        target_gp NUMERIC NOT NULL DEFAULT 0,
        target_gm_pct NUMERIC NOT NULL DEFAULT 0
      );

      CREATE TABLE IF NOT EXISTS transactions (
        id TEXT PRIMARY KEY,
        receipt_no TEXT NOT NULL,
        date_iso TEXT NOT NULL,
        time_str TEXT NOT NULL,
        hour INTEGER NOT NULL,
        branch_id TEXT NOT NULL,
        customer_id TEXT NOT NULL,
        customer_name TEXT NOT NULL,
        cashier_name TEXT NOT NULL,
        payment_method TEXT NOT NULL,
        status TEXT NOT NULL,
        items JSONB NOT NULL DEFAULT '[]'::jsonb,
        total_amount NUMERIC NOT NULL DEFAULT 0,
        total_dpp NUMERIC NOT NULL DEFAULT 0
      );

      CREATE TABLE IF NOT EXISTS daily_stock_snapshots (
        date_iso TEXT NOT NULL,
        branch_id TEXT NOT NULL,
        item_code TEXT NOT NULL,
        qty NUMERIC NOT NULL DEFAULT 0,
        item_name TEXT,
        tag TEXT,
        tag_value TEXT,
        item_status TEXT,
        is_oos_report BOOLEAN NOT NULL DEFAULT FALSE,
        PRIMARY KEY (date_iso, branch_id, item_code)
      );
      ALTER TABLE daily_stock_snapshots ADD COLUMN IF NOT EXISTS item_name TEXT;
      ALTER TABLE daily_stock_snapshots ADD COLUMN IF NOT EXISTS tag TEXT;
      ALTER TABLE daily_stock_snapshots ADD COLUMN IF NOT EXISTS tag_value TEXT;
      ALTER TABLE daily_stock_snapshots ADD COLUMN IF NOT EXISTS item_status TEXT;
      ALTER TABLE daily_stock_snapshots ADD COLUMN IF NOT EXISTS is_oos_report BOOLEAN NOT NULL DEFAULT FALSE;

      CREATE TABLE IF NOT EXISTS daily_perf_records (
        id TEXT PRIMARY KEY,
        date_iso TEXT NOT NULL,
        day_label TEXT NOT NULL,
        branch_id TEXT NOT NULL,
        site_name TEXT NOT NULL,
        spd_actual NUMERIC NOT NULL DEFAULT 0,
        spd_lm NUMERIC NOT NULL DEFAULT 0,
        spd_ly NUMERIC NOT NULL DEFAULT 0,
        spd_growth_lm_pct NUMERIC,
        spd_growth_ly_pct NUMERIC,
        std_actual NUMERIC NOT NULL DEFAULT 0,
        std_lm NUMERIC NOT NULL DEFAULT 0,
        std_ly NUMERIC NOT NULL DEFAULT 0,
        std_growth_lm_pct NUMERIC,
        std_growth_ly_pct NUMERIC,
        apc_actual NUMERIC NOT NULL DEFAULT 0,
        apc_lm NUMERIC NOT NULL DEFAULT 0,
        apc_ly NUMERIC NOT NULL DEFAULT 0,
        apc_growth_lm_pct NUMERIC,
        apc_growth_ly_pct NUMERIC,
        source TEXT,
        gross_profit_actual NUMERIC
      );

      CREATE TABLE IF NOT EXISTS hist_baselines (
        branch_id TEXT NOT NULL,
        subdept TEXT NOT NULL,
        data JSONB NOT NULL,
        PRIMARY KEY (branch_id, subdept)
      );

      CREATE TABLE IF NOT EXISTS hijri_calendar (
        masehi_iso TEXT PRIMARY KEY,
        data JSONB NOT NULL
      );

      CREATE TABLE IF NOT EXISTS upload_logs (
        id TEXT PRIMARY KEY,
        data JSONB NOT NULL,
        uploaded_at_iso TEXT NOT NULL
      );

      CREATE TABLE IF NOT EXISTS master_submenu_datasets (
        kind TEXT PRIMARY KEY,
        headers JSONB NOT NULL DEFAULT '[]'::jsonb,
        rows JSONB NOT NULL DEFAULT '[]'::jsonb,
        updated_at_iso TEXT NOT NULL DEFAULT ''
      );

      CREATE TABLE IF NOT EXISTS simulasi_promo_periods (
        period_key TEXT PRIMARY KEY,
        status TEXT NOT NULL,
        saved_at_iso TEXT NOT NULL,
        item_count INTEGER NOT NULL DEFAULT 0,
        data JSONB NOT NULL
      );

      CREATE TABLE IF NOT EXISTS simulasi_harga_periods (
        period_key TEXT PRIMARY KEY,
        saved_at_iso TEXT NOT NULL,
        item_count INTEGER NOT NULL DEFAULT 0,
        data JSONB NOT NULL
      );

      CREATE TABLE IF NOT EXISTS target_planning_periods (
        period_key TEXT PRIMARY KEY,
        saved_at_iso TEXT NOT NULL,
        item_count INTEGER NOT NULL DEFAULT 0,
        data JSONB NOT NULL
      );

      CREATE TABLE IF NOT EXISTS report_configs (
        key TEXT PRIMARY KEY,
        data JSONB NOT NULL,
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
      );

      CREATE TABLE IF NOT EXISTS ai_sessions (
        id TEXT PRIMARY KEY,
        user_id TEXT NOT NULL,
        title TEXT NOT NULL,
        model_mode TEXT NOT NULL DEFAULT 'standard',
        message_count INTEGER NOT NULL DEFAULT 0,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
      );

      CREATE TABLE IF NOT EXISTS ai_messages (
        id TEXT PRIMARY KEY,
        session_id TEXT NOT NULL REFERENCES ai_sessions(id) ON DELETE CASCADE,
        user_id TEXT NOT NULL,
        role TEXT NOT NULL,
        content TEXT NOT NULL,
        model_used TEXT NOT NULL,
        grounding_sources JSONB NOT NULL DEFAULT '[]'::jsonb,
        meta JSONB NOT NULL DEFAULT '{}'::jsonb,
        created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
      );
      ALTER TABLE ai_messages ADD COLUMN IF NOT EXISTS meta JSONB NOT NULL DEFAULT '{}'::jsonb;

      CREATE TABLE IF NOT EXISTS wa_conversations (
        phone TEXT PRIMARY KEY,
        customer_name TEXT NOT NULL DEFAULT '',
        member_tier TEXT NOT NULL DEFAULT '',
        status TEXT NOT NULL DEFAULT 'ai_auto',
        ai_autopilot BOOLEAN NOT NULL DEFAULT TRUE,
        unread_count INT NOT NULL DEFAULT 0,
        last_message TEXT NOT NULL DEFAULT '',
        last_message_at TIMESTAMP NOT NULL DEFAULT NOW()
      );

      CREATE TABLE IF NOT EXISTS wa_messages (
        id SERIAL PRIMARY KEY,
        wa_message_id TEXT UNIQUE,
        phone TEXT NOT NULL,
        sender_type TEXT NOT NULL,
        message_text TEXT NOT NULL,
        delivery_status TEXT NOT NULL DEFAULT 'sent',
        created_at TIMESTAMP NOT NULL DEFAULT NOW()
      );

      CREATE TABLE IF NOT EXISTS wa_bot_settings (
        id INT PRIMARY KEY DEFAULT 1,
        bot_name TEXT NOT NULL DEFAULT 'AI CS WhatsApp',
        persona_prompt TEXT NOT NULL DEFAULT '',
        knowledge_base TEXT NOT NULL DEFAULT '',
        escalation_keywords TEXT NOT NULL DEFAULT 'komplain,rusak,refund,retur,bocor,pecah,salah kirim,admin,manusia',
        global_autopilot BOOLEAN NOT NULL DEFAULT TRUE
      );

      INSERT INTO wa_bot_settings (id, bot_name, persona_prompt, knowledge_base, escalation_keywords, global_autopilot)
      VALUES (
        1,
        'AI CS WhatsApp',
        'CS Resmi WhatsApp yang ramah, sopan, hangat, dan informatif. Selalu sapa pelanggan dengan "Kak", berikan info harga/stok secara jelas, dan bantu arahkan ke cabang terdekat.',
        E'[Info Stok & Harga]\nProduk unggulan tersedia di seluruh cabang: Kurma Sukkari 1 Kg (Rp 78.000), Kurma Ajwa Premium 500 Gr (Rp 125.000), Minyak Zaitun EV 250 Ml (Rp 109.910), Madu Hutan Murni 500 Ml (Rp 95.000), Kacang Almond Panggang 250 Gr (Rp 62.500).\n\n[Promo Berjalan]\nDiskon 10% khusus Member untuk pembelian Kurma & Madu minimal Rp 150.000, Bundling Hemat Keluarga potongan Rp 15.000, dan Cashback Poin Member 2x akhir pekan.\n\n[Lokasi Cabang & Jam Operasional]\nOutlet Ngagel, Outlet Jemursari, Outlet Nyamplungan (Surabaya), Outlet Kemang (Jakarta Selatan), Outlet Dago (Bandung). Buka setiap hari 08.00 – 21.00 WIB.\n\n[Aturan Retur]\nGaransi retur/tukar maksimal H+3 dengan struk asli dan foto/video kondisi produk.',
        'komplain,rusak,refund,retur,bocor,pecah,salah kirim,admin,manusia',
        TRUE
      )
      ON CONFLICT (id) DO NOTHING;

      -- Indexes for transactions (hot multi-user table: filter, sort, group by, prefix LIKE, JSONB items)
      CREATE INDEX IF NOT EXISTS idx_tx_date ON transactions(date_iso);
      CREATE INDEX IF NOT EXISTS idx_tx_branch ON transactions(branch_id);
      CREATE INDEX IF NOT EXISTS idx_tx_branch_date ON transactions(branch_id, date_iso);
      CREATE INDEX IF NOT EXISTS idx_tx_date_desc_id ON transactions(date_iso DESC, id ASC);
      CREATE INDEX IF NOT EXISTS idx_tx_date_asc_id ON transactions(date_iso ASC, id ASC);
      CREATE INDEX IF NOT EXISTS idx_tx_date_prefix ON transactions(date_iso text_pattern_ops);
      CREATE INDEX IF NOT EXISTS idx_tx_year_month ON transactions(left(date_iso, 7));
      CREATE INDEX IF NOT EXISTS idx_tx_customer_date ON transactions(customer_id, date_iso);
      CREATE INDEX IF NOT EXISTS idx_tx_receipt_no ON transactions(receipt_no);
      CREATE INDEX IF NOT EXISTS idx_tx_status_date ON transactions(status, date_iso);
      CREATE INDEX IF NOT EXISTS idx_tx_items_gin ON transactions USING GIN (items jsonb_path_ops);

      -- Indexes for daily_perf_records (dashboard KPI, Sales Perform, SPD/STD/APC, Monthly PPTX)
      CREATE INDEX IF NOT EXISTS idx_perf_date ON daily_perf_records(date_iso);
      CREATE INDEX IF NOT EXISTS idx_perf_branch ON daily_perf_records(branch_id);
      CREATE INDEX IF NOT EXISTS idx_perf_date_branch ON daily_perf_records(date_iso ASC, branch_id ASC);
      CREATE INDEX IF NOT EXISTS idx_perf_branch_date ON daily_perf_records(branch_id, date_iso);
      CREATE INDEX IF NOT EXISTS idx_perf_source_ym ON daily_perf_records(source, left(date_iso, 7));

      -- Indexes for master products & daily pricing lookups
      CREATE INDEX IF NOT EXISTS idx_products_item_code ON products(item_code);
      CREATE INDEX IF NOT EXISTS idx_products_sku ON products(sku);
      CREATE INDEX IF NOT EXISTS idx_products_hierarchy ON products(dept, subdept, category, subcategory);
      CREATE INDEX IF NOT EXISTS idx_products_tag_status ON products(tag, status);

      -- Indexes for daily_stock_snapshots (Inventory, DSI & OOS reports)
      CREATE INDEX IF NOT EXISTS idx_snap_date ON daily_stock_snapshots(date_iso);
      CREATE INDEX IF NOT EXISTS idx_snap_branch_date ON daily_stock_snapshots(branch_id, date_iso);
      CREATE INDEX IF NOT EXISTS idx_snap_item_code ON daily_stock_snapshots(item_code);
      CREATE INDEX IF NOT EXISTS idx_snap_oos_date ON daily_stock_snapshots(is_oos_report, date_iso, branch_id);

      -- Indexes for branches, targets, baselines, promo, logs & AI/CS tables
      CREATE INDEX IF NOT EXISTS idx_branches_code ON branches(code);
      CREATE INDEX IF NOT EXISTS idx_branches_store_type_status ON branches(store_type, status);
      CREATE INDEX IF NOT EXISTS idx_item_targets_item_branch ON item_targets(item_code, branch_id);
      CREATE INDEX IF NOT EXISTS idx_item_targets_branch ON item_targets(branch_id);
      CREATE INDEX IF NOT EXISTS idx_hist_baselines_subdept ON hist_baselines(subdept);
      CREATE INDEX IF NOT EXISTS idx_upload_logs_uploaded_at ON upload_logs(uploaded_at_iso DESC);
      CREATE INDEX IF NOT EXISTS idx_sim_promo_status ON simulasi_promo_periods(status, period_key);
      CREATE INDEX IF NOT EXISTS idx_ai_sessions_user_updated ON ai_sessions(user_id, updated_at DESC);
      CREATE INDEX IF NOT EXISTS idx_ai_msg_ses ON ai_messages(session_id);
      CREATE INDEX IF NOT EXISTS idx_ai_msg_ses_user_created ON ai_messages(session_id, user_id, created_at ASC);
      CREATE INDEX IF NOT EXISTS idx_wa_msg_phone ON wa_messages(phone, created_at);
      CREATE INDEX IF NOT EXISTS idx_wa_conv_last ON wa_conversations(last_message_at DESC);
    `);

    // Seed default role templates if empty
    const roleCountRes = await client.query<{ cnt: string }>('SELECT COUNT(*)::text AS cnt FROM role_templates');
    if (Number(roleCountRes.rows[0]?.cnt || '0') === 0) {
      for (const role of SERVER_INITIAL_ROLE_TEMPLATES) {
        await client.query(
          `INSERT INTO role_templates (id, name, description, permissions, is_system, created_at_iso, updated_at_iso)
           VALUES ($1, $2, $3, $4::jsonb, $5, $6, $7)
           ON CONFLICT (id) DO NOTHING`,
          [
            role.id,
            role.name,
            role.description || '',
            JSON.stringify(role.permissions),
            Boolean(role.isSystem),
            role.createdAtISO,
            role.updatedAtISO || null,
          ]
        );
      }
    }

    // Seed initial Super Admin ONLY when users table is empty — never using weak hardcoded passwords.
    const userCountRes = await client.query<{ cnt: string }>('SELECT COUNT(*)::text AS cnt FROM users');
    const adminEmail = (process.env.ADMIN_EMAIL || SERVER_DEFAULT_ADMIN_SPEC.email).trim();
    const adminUsername = (process.env.ADMIN_USERNAME || SERVER_DEFAULT_ADMIN_SPEC.username).trim();

    if (Number(userCountRes.rows[0]?.cnt || '0') === 0) {
      const envInitPass = (process.env.ADMIN_INITIAL_PASSWORD || '').trim();
      let initialPass = envInitPass;
      let wasGenerated = false;
      if (!initialPass) {
        initialPass = generateStrongPassword(20);
        wasGenerated = true;
      } else {
        const check = validateStrongPassword(initialPass);
        if (!check.ok) {
          console.warn(
            `⚠️ [SECURITY] ADMIN_INITIAL_PASSWORD di .env kurang kuat (${check.reason}). Disarankan minimal 12 karakter kombinasi huruf besar, huruf kecil, dan angka.`
          );
        }
      }

      await client.query(
        `INSERT INTO users (id, email, username, full_name, role, job_title, password_hash, is_active, permissions, created_at_iso)
         VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9::jsonb, $10)
         ON CONFLICT (id) DO NOTHING`,
        [
          SERVER_DEFAULT_ADMIN_SPEC.id,
          adminEmail,
          adminUsername,
          SERVER_DEFAULT_ADMIN_SPEC.fullName,
          SERVER_DEFAULT_ADMIN_SPEC.role,
          SERVER_DEFAULT_ADMIN_SPEC.jobTitle,
          hashPassword(initialPass),
          true,
          JSON.stringify(SERVER_DEFAULT_ADMIN_SPEC.permissions),
          SERVER_DEFAULT_ADMIN_SPEC.createdAtISO,
        ]
      );

      if (wasGenerated) {
        console.log(
          `[PostgreSQL] Akun Super Admin awal dibuat (${adminEmail} / ${adminUsername}) dengan password acak kuat (bcrypt). Jalankan "npm run admin:set-password" atau set ADMIN_RESET_PASSWORD di .env untuk mengganti password admin.`
        );
      } else {
        console.log(
          `[PostgreSQL] Akun Super Admin awal dibuat (${adminEmail} / ${adminUsername}) menggunakan ADMIN_INITIAL_PASSWORD dari .env (bcrypt).`
        );
      }
    } else {
      // Optional one-shot admin password rotation via ADMIN_RESET_PASSWORD in .env
      const resetPass = (process.env.ADMIN_RESET_PASSWORD || '').trim();
      if (resetPass) {
        const check = validateStrongPassword(resetPass);
        if (!check.ok) {
          console.warn(
            `⚠️ [SECURITY] ADMIN_RESET_PASSWORD ditolak karena tidak memenuhi syarat password kuat: ${check.reason}`
          );
        } else {
          const upd = await client.query(
            `UPDATE users
             SET password_hash = $1
             WHERE id = 'usr-admin' OR LOWER(username) = LOWER($2) OR LOWER(email) = LOWER($3)`,
            [hashPassword(resetPass), adminUsername, adminEmail]
          );
          if ((upd.rowCount ?? 0) > 0) {
            console.log(
              `[PostgreSQL] Password akun admin (${adminUsername}) berhasil di-update dengan hash bcrypt. Hapus ADMIN_RESET_PASSWORD dari .env setelah selesai.`
            );
          }
        }
      }

      // Security audit on startup: warn loudly if any super_admin still uses a weak password (e.g. admin123)
      const adminRows = await client.query<{ id: string; username: string; password_hash: string }>(
        `SELECT id, username, password_hash FROM users WHERE role = 'super_admin' AND is_active = TRUE`
      );
      for (const a of adminRows.rows) {
        if (isKnownWeakPasswordHash(a.password_hash)) {
          console.warn(
            `🚨 [SECURITY WARNING] Akun Super Admin "${a.username}" masih menggunakan password lemah (mis. admin123)! Segera jalankan "npm run admin:set-password" sebelum deploy ke VPS publik.`
          );
        }
      }
    }

    pool = candidatePool;
    pgAvailable = true;
    pgWarningMessage = '';
    console.log(`[PostgreSQL] Terhubung ke database "${database}" di ${host}:${port} dan skema tabel siap.`);
    return true;
  } catch (err: unknown) {
    const reason = err instanceof Error ? err.message : String(err);
    pgAvailable = false;
    pgWarningMessage = `Koneksi PostgreSQL lokal (${host}:${port}/${database}) belum tersedia (${reason}). Server berjalan dalam mode fallback preview.`;
    console.warn(`⚠️ [PostgreSQL] ${pgWarningMessage}`);
    try {
      await candidatePool.end();
    } catch {
      // ignore close errors
    }
    return false;
  } finally {
    if (client) {
      client.release();
    }
  }
}
