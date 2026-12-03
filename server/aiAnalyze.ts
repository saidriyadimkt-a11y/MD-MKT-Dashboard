import { GoogleGenAI, ThinkingLevel, Type, type FunctionDeclaration } from '@google/genai';
import { getPool, isPgAvailable } from './db.ts';

export type AiTierMode = 'fast' | 'standard' | 'deep' | 'agentic';

export interface ChatHistoryTurn {
  role: 'user' | 'assistant';
  content: string;
}

export interface AnalyzeRequestBody {
  message?: unknown;
  history?: unknown;
  mode?: unknown;
  enableWebSearch?: unknown;
  dataContext?: unknown;
}

export interface GroundingSourceItem {
  title: string;
  uri: string;
}

export interface AiTokenUsageResult {
  promptTokens: number;
  outputTokens: number;
  thinkingTokens: number;
  totalTokens: number;
}

export interface AiToolTraceItem {
  toolName: string;
  label: string;
  summary: string;
  rowCount?: number;
}

export interface AnalyzeSuccessResult {
  reply: string;
  modelUsed: string;
  tier: AiTierMode;
  groundingSources: GroundingSourceItem[];
  tokenUsage: AiTokenUsageResult;
  toolsUsed: AiToolTraceItem[];
}

export class AnalyzeHttpError extends Error {
  statusCode: number;

  constructor(statusCode: number, message: string) {
    super(message);
    this.name = 'AnalyzeHttpError';
    this.statusCode = statusCode;
  }
}

const BASE_SYSTEM_PROMPT = `Anda adalah Senior Retail Business, Merchandising & Inventory Analyst untuk jaringan ritel multi-cabang di Indonesia (Lawang Agung / MD & MKT Dashboard).
Tugas Anda membantu pemilik bisnis dan manajer cabang menganalisa data penjualan, gross margin, produktivitas toko, stok/OOS/DSI, CRM member, marketplace, dan target secara tajam, akurat, dan siap dieksekusi.

Pedoman Analisis:
1. Bahasa: Gunakan Bahasa Indonesia profesional yang ringkas dan jelas, pertahankan istilah ritel standar seperti NS (Net Sales DPP), GP (Gross Profit), %GM (Gross Margin %), SPD, STD, APC, MTD, YTD, Growth LM/LY, OOS (Out of Stock), Tag OFMB (O/F/M/B), DSI (Days Sales Inventory), RFM, Net Settlement, Same Store, New Store, dan SKU/Item Code.
2. Berbasis Data Aktual: Selalu rujuk angka, nama cabang, department, dan SKU nyata dari "DATA AKTUAL DASHBOARD" atau hasil tool database. Jangan pernah mengarang angka internal yang tidak ada di data.
3. Format Terstruktur: Sajikan analisa dengan:
   - Ringkasan Eksekutif (2–3 poin kunci dengan angka)
   - Temuan Utama (tabel Markdown / poin bernomor)
   - Identifikasi Anomali & Akar Masalah (root cause)
   - Rekomendasi Aksi Konkret (prioritas 7 hari & 30 hari dengan estimasi dampak)
4. Pencarian Web (Google Search Grounding): Jika pencarian web aktif, padukan tren pasar/harga komoditas eksternal dengan kondisi aktual toko.`;

const DEEP_ADDON_PROMPT = `

MODE DEEP THINKING AKTIF:
- Lakukan analisis sebab-akibat bertahap lintas modul: hubungkan perubahan Sales & %GM dengan mix produk/department, kondisi OOS (terutama tag inti OFMB), DSI kritis/overstok, loyalitas Member RFM, performa Marketplace (termasuk potongan biaya & Net Settlement), serta pencapaian Target vs Aktual.
- Soroti potensi lost sales akibat OOS maupun kebocoran margin (item %GM negatif / terlalu rendah).
- Berikan simulasi angka dampak bisnis dari setiap rekomendasi.`;

const AGENTIC_ADDON_PROMPT = `

MODE AGENTIC SQL DATABASE AKTIF:
- Anda terhubung langsung ke database PostgreSQL internal (read-only) melalui tool investigasi.
- WAJIB panggil tool yang relevan apabila user menanyakan SKU tertentu, cabang tertentu, rentang tanggal detail, tren harian, detail OOS per tag, CRM member, marketplace, target, atau data yang tidak cukup dijawab dari ringkasan konteks saja.
- Anda dapat memanggil lebih dari satu tool untuk memverifikasi akar masalah lintas tabel sebelum menyusun jawaban akhir.
- Skema tabel publik read-only yang tersedia (jika memakai run_safe_readonly_sql):
  • branches (id, code, name, city, category, store_type, status)
  • products (id, item_code, sku, name, dept, subdept, category, subcategory, cost_price, sell_price, min_stock, tag, status, stock_by_branch)
  • transactions (id, receipt_no, date_iso, hour, branch_id, customer_id, customer_name, payment_method, status, items, total_amount, total_dpp)
  • daily_stock_snapshots (date_iso, branch_id, item_code, qty, item_name, tag, tag_value, item_status, is_oos_report)
  • daily_perf_records (date_iso, branch_id, site_name, spd_actual, spd_lm, spd_ly, std_actual, apc_actual, gross_profit_actual)
  • sales_targets (branch_id, daily_spd_target, daily_std_target, apc_target, monthly_targets)
  • item_targets (item_code, branch_id, target_ns, target_gp, target_gm_pct)
  • report_configs (key, data)`;

function isSafeHttpUrl(rawUrl: string): boolean {
  try {
    const parsed = new URL(rawUrl);
    return parsed.protocol === 'https:' || parsed.protocol === 'http:';
  } catch {
    return false;
  }
}

export function normalizeAiTierMode(raw: unknown): AiTierMode {
  if (raw === 'fast' || raw === 'standard' || raw === 'deep' || raw === 'agentic') {
    return raw;
  }
  return 'standard';
}

const BLOCKED_SQL_KEYWORDS =
  /\b(insert|update|delete|drop|alter|truncate|grant|revoke|create|replace|copy|execute|call|do|vacuum|analyze|reindex|cluster|lock|set|reset|listen|notify|prepare|deallocate|pg_sleep|pg_read_file|lo_import|lo_export)\b/i;

const BLOCKED_SQL_TABLES =
  /\b(users|role_templates|app_settings|ai_sessions|ai_messages|password_hash|pg_catalog|pg_shadow|pg_authid|pg_stat|information_schema)\b/i;

/**
 * Strictly validates that an AI-generated SQL query is a single read-only SELECT/WITH query
 * touching only allowed retail analytics tables (no PII/auth tables, no DDL/DML).
 */
export function validateSafeReadOnlySql(rawSql: string): { ok: true; sql: string } | { ok: false; reason: string } {
  const cleaned = String(rawSql ?? '')
    .trim()
    .replace(/\/\*[\s\S]*?\*\//g, ' ')
    .replace(/--[^\n]*/g, ' ')
    .replace(/;+\s*$/, '')
    .trim();

  if (!cleaned) {
    return { ok: false, reason: 'Query SQL kosong.' };
  }
  if (cleaned.length > 2500) {
    return { ok: false, reason: 'Query SQL terlalu panjang (maks 2.500 karakter).' };
  }
  if (cleaned.includes(';')) {
    return { ok: false, reason: 'Multi-statement SQL tidak diizinkan.' };
  }
  if (!/^(select|with)\b/i.test(cleaned)) {
    return { ok: false, reason: 'Hanya query SELECT (read-only) yang diizinkan.' };
  }
  if (BLOCKED_SQL_KEYWORDS.test(cleaned)) {
    return { ok: false, reason: 'Kata kunci SQL tidak diizinkan pada mode read-only.' };
  }
  if (BLOCKED_SQL_TABLES.test(cleaned)) {
    return { ok: false, reason: 'Akses ke tabel sensitif/sistem diblokir demi keamanan.' };
  }

  const hasLimit = /\blimit\s+\d+\b/i.test(cleaned);
  const safeSql = hasLimit ? cleaned : `${cleaned} LIMIT 50`;
  return { ok: true, sql: safeSql };
}

const AGENTIC_FUNCTION_DECLARATIONS: FunctionDeclaration[] = [
  {
    name: 'query_sku_performance',
    description:
      'Mencari performa penjualan (Qty, Net Sales DPP, GP, %GM), harga/HPP master, dan jumlah hari OOS untuk SKU atau kata kunci nama produk tertentu langsung dari database PostgreSQL.',
    parameters: {
      type: Type.OBJECT,
      properties: {
        keyword: {
          type: Type.STRING,
          description: 'Kata kunci nama produk, SKU, atau item_code (misal "kurma ajwa", "zamzam", "2203154")',
        },
        branch_name: {
          type: Type.STRING,
          description: 'Opsional: filter nama cabang (misal "Ngagel", "Nyamplungan", "Malang")',
        },
        start_date: {
          type: Type.STRING,
          description: 'Opsional: tanggal mulai YYYY-MM-DD',
        },
        end_date: {
          type: Type.STRING,
          description: 'Opsional: tanggal akhir YYYY-MM-DD',
        },
        limit: {
          type: Type.INTEGER,
          description: 'Maksimal baris hasil (default 20, maks 40)',
        },
      },
      required: ['keyword'],
    },
  },
  {
    name: 'query_branch_daily_trend',
    description:
      'Mengambil tren performa harian per toko (SPD, STD, APC, Net Sales, GP, %GM, LM, LY) dari database PostgreSQL pada rentang tanggal tertentu.',
    parameters: {
      type: Type.OBJECT,
      properties: {
        branch_name: {
          type: Type.STRING,
          description: 'Opsional: filter nama toko (kosongkan untuk semua toko)',
        },
        start_date: {
          type: Type.STRING,
          description: 'Opsional: tanggal mulai YYYY-MM-DD',
        },
        end_date: {
          type: Type.STRING,
          description: 'Opsional: tanggal akhir YYYY-MM-DD',
        },
        limit: {
          type: Type.INTEGER,
          description: 'Maksimal baris hasil (default 31, maks 60)',
        },
      },
    },
  },
  {
    name: 'query_oos_audit',
    description:
      'Mengaudit kejadian Out of Stock (OOS) dari database daily_stock_snapshots berdasarkan bulan (YYYY-MM), toko, dan/atau tag produk (O, F, M, B, K, OFMB, dll).',
    parameters: {
      type: Type.OBJECT,
      properties: {
        month_ym: {
          type: Type.STRING,
          description: 'Opsional: bulan format YYYY-MM (misal "2026-11")',
        },
        branch_name: {
          type: Type.STRING,
          description: 'Opsional: nama cabang/outlet',
        },
        tag_filter: {
          type: Type.STRING,
          description: 'Opsional: kode tag (misal "O", "F", "M", "B", "K", atau "OFMB" untuk semua tag inti)',
        },
        limit: {
          type: Type.INTEGER,
          description: 'Maksimal item top OOS yang ditampilkan (default 25, maks 40)',
        },
      },
    },
  },
  {
    name: 'query_crm_marketplace_targets',
    description:
      'Mengambil ringkasan data lintas modul dari PostgreSQL: kontribusi CRM Member (member vs non-member, repeat buyer), performa Marketplace (Shopee/Tokopedia/TikTok), dan Target vs Aktual.',
    parameters: {
      type: Type.OBJECT,
      properties: {
        scope: {
          type: Type.STRING,
          description: 'Pilihan: "all", "crm", "marketplace", atau "targets"',
        },
        start_date: {
          type: Type.STRING,
          description: 'Opsional: tanggal mulai YYYY-MM-DD (untuk CRM)',
        },
        end_date: {
          type: Type.STRING,
          description: 'Opsional: tanggal akhir YYYY-MM-DD (untuk CRM)',
        },
      },
      required: ['scope'],
    },
  },
  {
    name: 'run_safe_readonly_sql',
    description:
      'Menjalankan query SQL SELECT read-only ke PostgreSQL untuk pertanyaan analitik custom yang tidak tercakup tool lain. Hanya boleh SELECT pada tabel analitik (branches, products, transactions, daily_stock_snapshots, daily_perf_records, sales_targets, item_targets, report_configs).',
    parameters: {
      type: Type.OBJECT,
      properties: {
        sql: {
          type: Type.STRING,
          description: 'Query SELECT PostgreSQL yang valid (maksimal 50 baris)',
        },
      },
      required: ['sql'],
    },
  },
];

async function executeReadOnlyPgQuery<T extends Record<string, unknown>>(
  sql: string,
  values: unknown[] = []
): Promise<T[]> {
  const client = await getPool().connect();
  try {
    await client.query('BEGIN TRANSACTION READ ONLY');
    await client.query("SET LOCAL statement_timeout = '4000ms'");
    const res = await client.query<T>(sql, values);
    await client.query('COMMIT');
    return res.rows;
  } catch (err) {
    try {
      await client.query('ROLLBACK');
    } catch {
      // ignore rollback error
    }
    throw err;
  } finally {
    client.release();
  }
}

async function runAgenticTool(
  name: string,
  rawArgs: Record<string, unknown>
): Promise<{ result: Record<string, unknown>; trace: AiToolTraceItem }> {
  if (!isPgAvailable()) {
    return {
      result: { error: 'PostgreSQL sedang tidak terhubung; gunakan konteks ringkasan dashboard.' },
      trace: {
        toolName: name,
        label: 'Database Offline',
        summary: 'PostgreSQL tidak terhubung',
        rowCount: 0,
      },
    };
  }

  try {
    if (name === 'query_sku_performance') {
      const keyword = String(rawArgs.keyword ?? '').trim();
      const branchName = String(rawArgs.branch_name ?? '').trim();
      const startDate = String(rawArgs.start_date ?? '').trim();
      const endDate = String(rawArgs.end_date ?? '').trim();
      const limit = Math.min(40, Math.max(5, Number(rawArgs.limit) || 20));
      const likePat = `%${keyword}%`;

      const salesRows = await executeReadOnlyPgQuery(
        `
        WITH expanded AS (
          SELECT
            t.date_iso,
            b.name AS branch_name,
            COALESCE(it->>'itemCode', it->>'sku', '') AS item_code,
            COALESCE(it->>'productName', '') AS product_name,
            COALESCE((it->>'qty')::numeric, 0) AS qty,
            COALESCE(NULLIF((it->>'dpp')::numeric, 0), COALESCE((it->>'total')::numeric, 0) / 1.11) AS dpp,
            COALESCE((it->>'grossProfit')::numeric,
              COALESCE(NULLIF((it->>'dpp')::numeric, 0), COALESCE((it->>'total')::numeric, 0) / 1.11)
              - COALESCE((it->>'costAmount')::numeric, 0)
            ) AS gp
          FROM transactions t
          LEFT JOIN branches b ON b.id = t.branch_id
          CROSS JOIN LATERAL jsonb_array_elements(t.items) AS it
          WHERE t.status <> 'Retur'
            AND ($2 = '' OR t.date_iso >= $2)
            AND ($3 = '' OR t.date_iso <= $3)
            AND ($4 = '' OR COALESCE(b.name, '') ILIKE $5)
            AND (
              COALESCE(it->>'itemCode', '') ILIKE $1
              OR COALESCE(it->>'sku', '') ILIKE $1
              OR COALESCE(it->>'productName', '') ILIKE $1
            )
        )
        SELECT
          item_code,
          MAX(product_name) AS product_name,
          COUNT(DISTINCT date_iso) AS active_days,
          ROUND(SUM(qty)::numeric, 1) AS total_qty,
          ROUND(SUM(dpp)::numeric, 0) AS net_sales_dpp,
          ROUND(SUM(gp)::numeric, 0) AS gross_profit,
          CASE WHEN SUM(dpp) <> 0 THEN ROUND((SUM(gp) / SUM(dpp) * 100)::numeric, 2) ELSE 0 END AS gm_pct
        FROM expanded
        GROUP BY item_code
        ORDER BY net_sales_dpp DESC
        LIMIT $6
        `,
        [likePat, startDate, endDate, branchName, `%${branchName}%`, limit]
      );

      const masterRows = await executeReadOnlyPgQuery(
        `
        SELECT item_code, sku, name, dept, subdept, category, tag, status, cost_price, sell_price, min_stock
        FROM products
        WHERE item_code ILIKE $1 OR sku ILIKE $1 OR name ILIKE $1
        LIMIT 15
        `,
        [likePat]
      );

      const oosRows = await executeReadOnlyPgQuery(
        `
        SELECT s.item_code, MAX(s.item_name) AS item_name, MAX(s.tag) AS tag,
               COUNT(*) AS oos_occurrences, COUNT(DISTINCT s.date_iso) AS oos_days,
               COUNT(DISTINCT s.branch_id) AS affected_stores
        FROM daily_stock_snapshots s
        LEFT JOIN branches b ON b.id = s.branch_id
        WHERE s.qty = 0
          AND ($2 = '' OR s.date_iso >= $2)
          AND ($3 = '' OR s.date_iso <= $3)
          AND ($4 = '' OR COALESCE(b.name, '') ILIKE $5)
          AND (s.item_code ILIKE $1 OR COALESCE(s.item_name, '') ILIKE $1)
        GROUP BY s.item_code
        ORDER BY oos_occurrences DESC
        LIMIT 15
        `,
        [likePat, startDate, endDate, branchName, `%${branchName}%`]
      );

      return {
        result: { keyword, salesSummary: salesRows, masterProducts: masterRows, oosHistory: oosRows },
        trace: {
          toolName: name,
          label: `Audit SKU "${keyword}"`,
          summary: `${salesRows.length} SKU terjual, ${masterRows.length} master item, ${oosRows.length} catatan OOS`,
          rowCount: salesRows.length,
        },
      };
    }

    if (name === 'query_branch_daily_trend') {
      const branchName = String(rawArgs.branch_name ?? '').trim();
      const startDate = String(rawArgs.start_date ?? '').trim();
      const endDate = String(rawArgs.end_date ?? '').trim();
      const limit = Math.min(60, Math.max(7, Number(rawArgs.limit) || 31));

      const rows = await executeReadOnlyPgQuery(
        `
        SELECT
          d.date_iso,
          COALESCE(b.name, d.site_name) AS branch_name,
          ROUND(d.spd_actual::numeric, 0) AS spd_actual,
          ROUND(d.spd_lm::numeric, 0) AS spd_lm,
          ROUND(d.spd_ly::numeric, 0) AS spd_ly,
          ROUND(d.std_actual::numeric, 1) AS std_actual,
          ROUND(d.apc_actual::numeric, 0) AS apc_actual,
          ROUND(COALESCE(d.gross_profit_actual, 0)::numeric, 0) AS gp_actual
        FROM daily_perf_records d
        LEFT JOIN branches b ON b.id = d.branch_id
        WHERE ($1 = '' OR d.date_iso >= $1)
          AND ($2 = '' OR d.date_iso <= $2)
          AND ($3 = '' OR COALESCE(b.name, d.site_name) ILIKE $4)
        ORDER BY d.date_iso DESC, branch_name ASC
        LIMIT $5
        `,
        [startDate, endDate, branchName, `%${branchName}%`, limit]
      );

      return {
        result: { rows },
        trace: {
          toolName: name,
          label: `Tren Harian ${branchName || 'Semua Cabang'}`,
          summary: `${rows.length} baris performa harian diambil`,
          rowCount: rows.length,
        },
      };
    }

    if (name === 'query_oos_audit') {
      const monthYm = String(rawArgs.month_ym ?? '').trim();
      const branchName = String(rawArgs.branch_name ?? '').trim();
      const tagFilter = String(rawArgs.tag_filter ?? '').trim().toUpperCase();
      const limit = Math.min(40, Math.max(5, Number(rawArgs.limit) || 25));

      const tagSummary = await executeReadOnlyPgQuery(
        `
        SELECT
          UPPER(COALESCE(NULLIF(p.tag, ''), NULLIF(s.tag, ''), 'OTH')) AS tag_code,
          COUNT(*) AS oos_events,
          COUNT(DISTINCT s.item_code) AS unique_skus
        FROM daily_stock_snapshots s
        LEFT JOIN products p ON LOWER(p.item_code) = LOWER(s.item_code)
        LEFT JOIN branches b ON b.id = s.branch_id
        WHERE s.qty = 0
          AND ($1 = '' OR s.date_iso LIKE $2)
          AND ($3 = '' OR COALESCE(b.name, '') ILIKE $4)
        GROUP BY 1
        ORDER BY oos_events DESC
        LIMIT 25
        `,
        [monthYm, `${monthYm}%`, branchName, `%${branchName}%`]
      );

      const topOosItems = await executeReadOnlyPgQuery(
        `
        SELECT
          s.item_code,
          COALESCE(MAX(p.name), MAX(s.item_name), s.item_code) AS product_name,
          UPPER(COALESCE(NULLIF(MAX(p.tag), ''), NULLIF(MAX(s.tag), ''), '-')) AS tag_code,
          MAX(p.subdept) AS subdept,
          COUNT(*) AS oos_events,
          COUNT(DISTINCT s.date_iso) AS oos_days,
          STRING_AGG(DISTINCT COALESCE(b.name, s.branch_id), ', ') AS stores
        FROM daily_stock_snapshots s
        LEFT JOIN products p ON LOWER(p.item_code) = LOWER(s.item_code)
        LEFT JOIN branches b ON b.id = s.branch_id
        WHERE s.qty = 0
          AND ($1 = '' OR s.date_iso LIKE $2)
          AND ($3 = '' OR COALESCE(b.name, '') ILIKE $4)
          AND (
            $5 = ''
            OR ($5 = 'OFMB' AND UPPER(COALESCE(NULLIF(p.tag, ''), NULLIF(s.tag, ''), '')) IN ('O','1','2','F','3','4','M','B'))
            OR UPPER(COALESCE(NULLIF(p.tag, ''), NULLIF(s.tag, ''), '')) = $5
          )
        GROUP BY s.item_code
        ORDER BY oos_events DESC
        LIMIT $6
        `,
        [monthYm, `${monthYm}%`, branchName, `%${branchName}%`, tagFilter, limit]
      );

      return {
        result: { monthYm: monthYm || 'all', tagSummary, topOosItems },
        trace: {
          toolName: name,
          label: `Audit OOS ${tagFilter ? `Tag ${tagFilter}` : monthYm || 'Aktif'}`,
          summary: `${topOosItems.length} SKU OOS tertinggi & ${tagSummary.length} ringkasan tag`,
          rowCount: topOosItems.length,
        },
      };
    }

    if (name === 'query_crm_marketplace_targets') {
      const scope = String(rawArgs.scope ?? 'all').toLowerCase();
      const startDate = String(rawArgs.start_date ?? '').trim();
      const endDate = String(rawArgs.end_date ?? '').trim();
      const out: Record<string, unknown> = {};
      let rowCount = 0;

      if (scope === 'all' || scope === 'crm') {
        const crmRows = await executeReadOnlyPgQuery(
          `
          WITH per_cust AS (
            SELECT
              NULLIF(TRIM(customer_id), '') AS cid,
              LOWER(COALESCE(customer_name, '')) AS cname,
              COUNT(*) AS tx_cnt,
              SUM(CASE WHEN total_dpp > 0 THEN total_dpp ELSE total_amount / 1.11 END) AS ns
            FROM transactions
            WHERE status <> 'Retur'
              AND ($1 = '' OR date_iso >= $1)
              AND ($2 = '' OR date_iso <= $2)
            GROUP BY 1, 2
          )
          SELECT
            COUNT(*) FILTER (WHERE cid IS NOT NULL AND cname NOT LIKE '%umum%' AND cname NOT LIKE '%walk%' AND cname NOT LIKE '%guest%') AS unique_members,
            COUNT(*) FILTER (WHERE cid IS NOT NULL AND cname NOT LIKE '%umum%' AND cname NOT LIKE '%walk%' AND cname NOT LIKE '%guest%' AND tx_cnt >= 2) AS repeat_members,
            ROUND(COALESCE(SUM(ns) FILTER (WHERE cid IS NOT NULL AND cname NOT LIKE '%umum%' AND cname NOT LIKE '%walk%' AND cname NOT LIKE '%guest%'), 0)::numeric, 0) AS member_net_sales,
            ROUND(COALESCE(SUM(ns), 0)::numeric, 0) AS total_net_sales
          FROM per_cust
          `,
          [startDate, endDate]
        );
        out.crmMemberSummary = crmRows[0] ?? {};
        rowCount += crmRows.length;
      }

      if (scope === 'all' || scope === 'marketplace') {
        const mpCfg = await executeReadOnlyPgQuery<{ data: Record<string, unknown> }>(
          `SELECT data FROM report_configs WHERE key = 'marketplace_sales_report' LIMIT 1`
        );
        const daily = Array.isArray(mpCfg[0]?.data?.dailyRecords)
          ? (mpCfg[0].data.dailyRecords as Array<Record<string, unknown>>)
          : [];
        const byChannel: Record<string, { netSales: number; orders: number; costs: number; settlement: number; days: number }> = {};
        daily.forEach((r) => {
          const ch = String(r.channel ?? 'unknown');
          if (!byChannel[ch]) byChannel[ch] = { netSales: 0, orders: 0, costs: 0, settlement: 0, days: 0 };
          byChannel[ch].netSales += Number(r.netSales) || 0;
          byChannel[ch].orders += Number(r.paidOrders) || 0;
          const c = (r.costs && typeof r.costs === 'object' ? r.costs : {}) as Record<string, unknown>;
          byChannel[ch].costs +=
            (Number(c.adminFee) || 0) +
            (Number(c.shippingServiceFee) || 0) +
            (Number(c.promoVoucherFee) || 0) +
            (Number(c.adsFee) || 0) +
            (Number(c.otherFee) || 0);
          byChannel[ch].settlement += Number(c.netSettlement) || 0;
          byChannel[ch].days += 1;
        });
        out.marketplaceSummary = { totalDailyRows: daily.length, byChannel };
        rowCount += Object.keys(byChannel).length;
      }

      if (scope === 'all' || scope === 'targets') {
        const tgtRows = await executeReadOnlyPgQuery(
          `
          SELECT COALESCE(b.name, st.branch_id) AS branch_name,
                 st.daily_spd_target, st.daily_std_target, st.apc_target
          FROM sales_targets st
          LEFT JOIN branches b ON b.id = st.branch_id
          ORDER BY branch_name
          LIMIT 25
          `
        );
        out.branchTargets = tgtRows;
        rowCount += tgtRows.length;
      }

      return {
        result: out,
        trace: {
          toolName: name,
          label: `Lintas Modul (${scope.toUpperCase()})`,
          summary: `Data CRM / Marketplace / Target diambil (${rowCount} entri)`,
          rowCount,
        },
      };
    }

    if (name === 'run_safe_readonly_sql') {
      const rawSql = String(rawArgs.sql ?? '');
      const check = validateSafeReadOnlySql(rawSql);
      if (!check.ok) {
        return {
          result: { error: check.reason },
          trace: {
            toolName: name,
            label: 'SQL Ditolak (Keamanan)',
            summary: check.reason,
            rowCount: 0,
          },
        };
      }
      const rows = await executeReadOnlyPgQuery(check.sql);
      return {
        result: { rowCount: rows.length, rows: rows.slice(0, 50) },
        trace: {
          toolName: name,
          label: 'Query SQL Read-Only',
          summary: `${rows.length} baris dikembalikan dari PostgreSQL`,
          rowCount: rows.length,
        },
      };
    }

    return {
      result: { error: `Tool "${name}" tidak dikenal.` },
      trace: {
        toolName: name,
        label: name,
        summary: 'Tool tidak dikenal',
        rowCount: 0,
      },
    };
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    return {
      result: { error: `Gagal mengeksekusi query database: ${msg}` },
      trace: {
        toolName: name,
        label: `Error Tool (${name})`,
        summary: msg.slice(0, 120),
        rowCount: 0,
      },
    };
  }
}

function addUsage(
  acc: AiTokenUsageResult,
  meta?: {
    promptTokenCount?: number;
    candidatesTokenCount?: number;
    thoughtsTokenCount?: number;
    totalTokenCount?: number;
  }
) {
  if (!meta) return;
  const p = Number(meta.promptTokenCount) || 0;
  const o = Number(meta.candidatesTokenCount) || 0;
  const t = Number(meta.thoughtsTokenCount) || 0;
  const tot = Number(meta.totalTokenCount) || p + o + t;
  acc.promptTokens += p;
  acc.outputTokens += o;
  acc.thinkingTokens += t;
  acc.totalTokens += tot;
}

export async function executeRetailAiAnalysis(
  rawBody: AnalyzeRequestBody
): Promise<AnalyzeSuccessResult> {
  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey) {
    throw new AnalyzeHttpError(
      500,
      'Kunci API layanan AI (GEMINI_API_KEY) belum dikonfigurasi pada environment server.'
    );
  }

  const userMessage = typeof rawBody?.message === 'string' ? rawBody.message.trim() : '';
  if (!userMessage) {
    throw new AnalyzeHttpError(400, 'Pesan analisa tidak boleh kosong.');
  }
  if (userMessage.length > 16000) {
    throw new AnalyzeHttpError(400, 'Pesan analisa terlalu panjang (maksimal 16.000 karakter).');
  }

  const tier = normalizeAiTierMode(rawBody?.mode);
  const enableWebSearch = Boolean(rawBody?.enableWebSearch);
  const canUseAgenticTools = tier === 'agentic' && isPgAvailable();

  const preferredModel: 'gemini-4-hydrogen' | 'gemini-3.1-flash-lite' =
    tier === 'fast' && !enableWebSearch ? 'gemini-3.1-flash-lite' : 'gemini-4-hydrogen';

  // Adapt context size per tier to balance token cost vs depth
  const contextCharBudget =
    tier === 'fast' ? 12000 : tier === 'standard' ? 28000 : 52000;

  let contextJson = '{}';
  if (rawBody?.dataContext && typeof rawBody.dataContext === 'object') {
    try {
      contextJson = JSON.stringify(rawBody.dataContext, null, 2).slice(0, contextCharBudget);
    } catch {
      contextJson = '{}';
    }
  }

  const tierInstruction =
    tier === 'agentic'
      ? `${BASE_SYSTEM_PROMPT}${DEEP_ADDON_PROMPT}${AGENTIC_ADDON_PROMPT}`
      : tier === 'deep'
        ? `${BASE_SYSTEM_PROMPT}${DEEP_ADDON_PROMPT}`
        : BASE_SYSTEM_PROMPT;

  const systemInstruction = `${tierInstruction}\n\n=== DATA AKTUAL DASHBOARD SAAT INI ===\n${contextJson}`;

  const historyLimit = tier === 'fast' ? 8 : 16;
  const safeHistory = Array.isArray(rawBody?.history)
    ? rawBody.history
        .slice(-historyLimit)
        .filter(
          (h): h is ChatHistoryTurn =>
            Boolean(h) &&
            typeof h === 'object' &&
            ((h as ChatHistoryTurn).role === 'user' || (h as ChatHistoryTurn).role === 'assistant') &&
            typeof (h as ChatHistoryTurn).content === 'string' &&
            (h as ChatHistoryTurn).content.trim().length > 0
        )
        .map((h) => ({
          role: h.role === 'assistant' ? 'model' : 'user',
          parts: [{ text: h.content.slice(0, 16000) }],
        }))
    : [];

  const ai = new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });

  const tokenUsage: AiTokenUsageResult = {
    promptTokens: 0,
    outputTokens: 0,
    thinkingTokens: 0,
    totalTokens: 0,
  };
  const toolsUsed: AiToolTraceItem[] = [];

  const runWithModel = async (
    targetModel: 'gemini-4-hydrogen' | 'gemini-3.1-flash-lite',
    allowTools: boolean
  ) => {
    const config: {
      systemInstruction: string;
      thinkingConfig?: { thinkingLevel: ThinkingLevel };
      tools?: Array<{ googleSearch: Record<string, never> } | { functionDeclarations: FunctionDeclaration[] }>;
    } = {
      systemInstruction,
    };

    if (targetModel === 'gemini-4-hydrogen') {
      const level =
        tier === 'deep' || tier === 'agentic'
          ? ThinkingLevel.HIGH
          : ThinkingLevel.LOW;
      config.thinkingConfig = { thinkingLevel: level };
    }

    if (allowTools && canUseAgenticTools && targetModel === 'gemini-4-hydrogen') {
      config.tools = [{ functionDeclarations: AGENTIC_FUNCTION_DECLARATIONS }];
    } else if (enableWebSearch && targetModel === 'gemini-4-hydrogen') {
      config.tools = [{ googleSearch: {} }];
    }

    const chat = ai.chats.create({
      model: targetModel,
      config,
      history: safeHistory,
    });

    let response = await chat.sendMessage({ message: userMessage });
    addUsage(tokenUsage, response.usageMetadata);

    // Multi-step Agentic Function-Calling Loop (up to 5 rounds)
    if (allowTools && canUseAgenticTools) {
      for (let step = 0; step < 5; step++) {
        const calls = response.functionCalls;
        if (!calls || calls.length === 0) break;

        const responseParts: Array<{
          functionResponse: { name: string; response: Record<string, unknown> };
        }> = [];

        for (const call of calls) {
          const fnName = String(call.name || '');
          const fnArgs =
            call.args && typeof call.args === 'object'
              ? (call.args as Record<string, unknown>)
              : {};
          const { result, trace } = await runAgenticTool(fnName, fnArgs);
          toolsUsed.push(trace);
          responseParts.push({
            functionResponse: {
              name: fnName,
              response: result,
            },
          });
        }

        response = await chat.sendMessage({
          message: responseParts,
        });
        addUsage(tokenUsage, response.usageMetadata);
      }
    }

    return response;
  };

  let modelUsed: 'gemini-4-hydrogen' | 'gemini-3.1-flash-lite' = preferredModel;
  let response;

  try {
    response = await runWithModel(preferredModel, true);
  } catch (primaryError: unknown) {
    const rawMsg = primaryError instanceof Error ? primaryError.message : String(primaryError);
    const isTransientOverload =
      rawMsg.includes('503') ||
      rawMsg.includes('UNAVAILABLE') ||
      rawMsg.includes('429') ||
      rawMsg.includes('RESOURCE_EXHAUSTED');

    if (isTransientOverload) {
      const fallbackModel =
        preferredModel === 'gemini-4-hydrogen' ? 'gemini-3.1-flash-lite' : 'gemini-4-hydrogen';
      try {
        modelUsed = fallbackModel;
        response = await runWithModel(fallbackModel, false);
      } catch (fallbackError: unknown) {
        const fbMsg =
          fallbackError instanceof Error ? fallbackError.message : String(fallbackError);
        if (fbMsg.includes('503') || fbMsg.includes('UNAVAILABLE')) {
          throw new AnalyzeHttpError(
            503,
            'Layanan AI sedang mengalami lonjakan permintaan sementara. Silakan tunggu beberapa detik lalu coba lagi.'
          );
        }
        if (fbMsg.includes('429') || fbMsg.includes('RESOURCE_EXHAUSTED')) {
          throw new AnalyzeHttpError(
            429,
            'Batas kuota permintaan AI sementara tercapai. Silakan coba lagi sebentar lagi.'
          );
        }
        throw fallbackError;
      }
    } else if (rawMsg.includes('API_KEY_INVALID') || rawMsg.includes('API key not valid')) {
      throw new AnalyzeHttpError(
        401,
        'Kunci API layanan AI (GEMINI_API_KEY) tidak valid pada environment server.'
      );
    } else {
      throw primaryError;
    }
  }

  const replyText = response.text?.trim();
  if (!replyText) {
    throw new AnalyzeHttpError(
      502,
      'Model AI tidak mengembalikan teks jawaban. Silakan coba ulangi pertanyaan.'
    );
  }

  const rawChunks = response.candidates?.[0]?.groundingMetadata?.groundingChunks || [];
  const seenUris = new Set<string>();
  const groundingSources: GroundingSourceItem[] = [];

  for (const chunk of rawChunks) {
    const uri = chunk?.web?.uri;
    const title = chunk?.web?.title;
    if (uri && isSafeHttpUrl(uri) && !seenUris.has(uri) && groundingSources.length < 10) {
      seenUris.add(uri);
      groundingSources.push({
        uri,
        title: title?.trim() || uri,
      });
    }
  }

  return {
    reply: replyText,
    modelUsed,
    tier,
    groundingSources,
    tokenUsage,
    toolsUsed,
  };
}
