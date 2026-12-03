import crypto from 'crypto';
import fs from 'fs';
import path from 'path';
import type { Express, RequestHandler } from 'express';
import { getPool, isPgAvailable } from './db.ts';
import { executeChatbotAiReply } from './aiChatbot.ts';

export type WaConversationStatus = 'ai_auto' | 'needs_cs' | 'resolved';
export type WaSenderType = 'customer' | 'ai' | 'cs';
export type WaDeliveryStatus = 'sent' | 'delivered' | 'read' | 'failed';

export interface WaConversationRow {
  phone: string;
  customer_name: string;
  member_tier: string;
  status: WaConversationStatus;
  ai_autopilot: boolean;
  unread_count: number;
  last_message: string;
  last_message_at: string;
}

export interface WaMessageRow {
  id: number;
  wa_message_id: string | null;
  phone: string;
  sender_type: WaSenderType;
  message_text: string;
  delivery_status: WaDeliveryStatus;
  created_at: string;
}

export interface WaBotSettingsRow {
  id: number;
  bot_name: string;
  persona_prompt: string;
  knowledge_base: string;
  escalation_keywords: string;
  global_autopilot: boolean;
}

interface LocalWaStore {
  nextMsgId: number;
  settings: WaBotSettingsRow;
  conversations: Record<string, WaConversationRow>;
  messages: WaMessageRow[];
}

const LOCAL_WA_FILE = path.resolve(process.cwd(), 'data', 'whatsapp-cloud-store.json');

const DEFAULT_WA_SETTINGS: WaBotSettingsRow = {
  id: 1,
  bot_name: 'AI CS WhatsApp',
  persona_prompt:
    'CS Resmi WhatsApp yang ramah, sopan, hangat, dan informatif. Selalu sapa pelanggan dengan "Kak", berikan info harga/stok secara jelas, dan bantu arahkan ke cabang terdekat.',
  knowledge_base: `[Info Stok & Harga]
Produk unggulan tersedia di seluruh cabang: Kurma Sukkari 1 Kg (Rp 78.000), Kurma Ajwa Premium 500 Gr (Rp 125.000), Minyak Zaitun EV 250 Ml (Rp 109.910), Madu Hutan Murni 500 Ml (Rp 95.000), Kacang Almond Panggang 250 Gr (Rp 62.500).

[Promo Berjalan]
Diskon 10% khusus Member untuk pembelian Kurma & Madu minimal Rp 150.000, Bundling Hemat Keluarga potongan Rp 15.000, dan Cashback Poin Member 2x setiap akhir pekan.

[Lokasi Cabang & Jam Operasional]
Outlet Ngagel, Outlet Jemursari, Outlet Nyamplungan (Surabaya), Outlet Kemang (Jakarta Selatan), Outlet Dago (Bandung). Buka setiap hari 08.00 – 21.00 WIB.

[Aturan Retur]
Garansi retur/tukar maksimal H+3 dengan struk asli dan foto/video kondisi produk.`,
  escalation_keywords: 'komplain,rusak,refund,retur,bocor,pecah,salah kirim,admin,manusia',
  global_autopilot: true,
};

function createSeedLocalStore(): LocalWaStore {
  const now = Date.now();
  const isoAgo = (mins: number) => new Date(now - mins * 60_000).toISOString();
  return {
    nextMsgId: 8,
    settings: { ...DEFAULT_WA_SETTINGS },
    conversations: {
      '6281234567890': {
        phone: '6281234567890',
        customer_name: 'Ibu Rina Kartika',
        member_tier: 'Member Gold',
        status: 'ai_auto',
        ai_autopilot: true,
        unread_count: 1,
        last_message:
          'Boleh Kak, kalau beli 2 box jadinya kena diskon 10% ya? Sekalian tanya Minyak Zaitun 250ml ada?',
        last_message_at: isoAgo(4),
      },
      '6285788214410': {
        phone: '6285788214410',
        customer_name: 'Bapak Arif Hidayat',
        member_tier: '',
        status: 'needs_cs',
        ai_autopilot: false,
        unread_count: 2,
        last_message: 'Struknya masih ada nomor INV-2611-0842. Ditunggu konfirmasi admin ya.',
        last_message_at: isoAgo(14),
      },
      '6281129045521': {
        phone: '6281129045521',
        customer_name: 'Nadia Kusuma',
        member_tier: 'Member Silver',
        status: 'resolved',
        ai_autopilot: true,
        unread_count: 0,
        last_message: 'Sip terima kasih infonya Kak!',
        last_message_at: isoAgo(62),
      },
    },
    messages: [
      {
        id: 1,
        wa_message_id: 'seed-wa-1',
        phone: '6281234567890',
        sender_type: 'customer',
        message_text:
          'Assalamualaikum Kak, mau tanya Kurma Ajwa Premium 500gr ready di Outlet Ngagel? Harganya berapa ya?',
        delivery_status: 'read',
        created_at: isoAgo(6),
      },
      {
        id: 2,
        wa_message_id: 'seed-wa-2',
        phone: '6281234567890',
        sender_type: 'ai',
        message_text:
          'Waalaikumsalam Kak Rina! Kurma Ajwa Premium 500 Gr tersedia dengan harga Rp 125.000 dan ready di Outlet Ngagel (buka 08.00–21.00 WIB). Sebagai Member Gold, Kakak berhak diskon 10% untuk pembelian Kurma & Madu min. Rp 150.000 minggu ini.',
        delivery_status: 'delivered',
        created_at: isoAgo(5),
      },
      {
        id: 3,
        wa_message_id: 'seed-wa-3',
        phone: '6281234567890',
        sender_type: 'customer',
        message_text:
          'Boleh Kak, kalau beli 2 box jadinya kena diskon 10% ya? Sekalian tanya Minyak Zaitun 250ml ada?',
        delivery_status: 'read',
        created_at: isoAgo(4),
      },
      {
        id: 4,
        wa_message_id: 'seed-wa-4',
        phone: '6285788214410',
        sender_type: 'customer',
        message_text:
          'Halo admin, saya baru beli Madu Hutan 500ml di Outlet Jemursari kemarin tapi tutup segelnya rembes/bocor. Bisa minta tukar dengan admin langsung?',
        delivery_status: 'read',
        created_at: isoAgo(16),
      },
      {
        id: 5,
        wa_message_id: 'seed-wa-5',
        phone: '6285788214410',
        sender_type: 'ai',
        message_text:
          'Mohon maaf atas ketidaknyamanannya, Pak Arif. Percakapan ini segera kami teruskan ke Admin CS manusia agar dibantu proses tukar barang (garansi retur H+3). Mohon lampirkan foto struk dan kondisi produk ya, Pak.',
        delivery_status: 'delivered',
        created_at: isoAgo(15),
      },
      {
        id: 6,
        wa_message_id: 'seed-wa-6',
        phone: '6285788214410',
        sender_type: 'customer',
        message_text: 'Struknya masih ada nomor INV-2611-0842. Ditunggu konfirmasi admin ya.',
        delivery_status: 'read',
        created_at: isoAgo(14),
      },
      {
        id: 7,
        wa_message_id: 'seed-wa-7',
        phone: '6281129045521',
        sender_type: 'customer',
        message_text: 'Sip terima kasih infonya Kak!',
        delivery_status: 'read',
        created_at: isoAgo(62),
      },
    ],
  };
}

let cachedLocalStore: LocalWaStore | null = null;

function readLocalWaStore(): LocalWaStore {
  if (cachedLocalStore) return cachedLocalStore;
  try {
    if (fs.existsSync(LOCAL_WA_FILE)) {
      const raw = fs.readFileSync(LOCAL_WA_FILE, 'utf-8');
      const parsed = JSON.parse(raw) as Partial<LocalWaStore>;
      if (parsed && parsed.conversations && Array.isArray(parsed.messages)) {
        cachedLocalStore = {
          nextMsgId: typeof parsed.nextMsgId === 'number' ? parsed.nextMsgId : parsed.messages.length + 1,
          settings: { ...DEFAULT_WA_SETTINGS, ...(parsed.settings ?? {}) },
          conversations: parsed.conversations,
          messages: parsed.messages,
        };
        return cachedLocalStore;
      }
    }
  } catch (err) {
    console.warn('[WhatsApp Local Store] Gagal membaca cache lokal:', err);
  }
  cachedLocalStore = createSeedLocalStore();
  writeLocalWaStore(cachedLocalStore);
  return cachedLocalStore;
}

function writeLocalWaStore(store: LocalWaStore): void {
  cachedLocalStore = store;
  try {
    const dir = path.dirname(LOCAL_WA_FILE);
    if (!fs.existsSync(dir)) {
      fs.mkdirSync(dir, { recursive: true });
    }
    fs.writeFileSync(LOCAL_WA_FILE, JSON.stringify(store, null, 2), 'utf-8');
  } catch (err) {
    console.warn('[WhatsApp Local Store] Gagal menyimpan cache lokal:', err);
  }
}

export function getMetaCloudConfig() {
  const phoneNumberId = (process.env.WA_PHONE_NUMBER_ID || '').trim();
  const accessToken = (process.env.WA_ACCESS_TOKEN || '').trim();
  const verifyToken = (process.env.WA_VERIFY_TOKEN || '').trim();
  const rawVersion = (process.env.WA_API_VERSION || 'v21.0').trim();
  const apiVersion = /^v\d+\.\d+$/.test(rawVersion) ? rawVersion : 'v21.0';
  const metaApiConfigured = Boolean(phoneNumberId && accessToken);

  return {
    phoneNumberId,
    accessToken,
    verifyToken,
    apiVersion,
    metaApiConfigured,
  };
}

function normalizePhone(raw: string): string {
  const digits = String(raw || '').replace(/\D/g, '');
  if (!digits) return '';
  if (digits.startsWith('0')) return `62${digits.slice(1)}`;
  return digits.slice(0, 20);
}

function timingSafeMatch(a: string, b: string): boolean {
  const bufA = Buffer.from(a, 'utf-8');
  const bufB = Buffer.from(b, 'utf-8');
  if (bufA.length !== bufB.length) return false;
  return crypto.timingSafeEqual(bufA, bufB);
}

function findEscalationKeyword(text: string, keywordsCsv: string): string | null {
  const lower = text.toLowerCase();
  const keywords = keywordsCsv
    .split(/[,;\n]+/)
    .map((k) => k.trim().toLowerCase())
    .filter((k) => k.length >= 2);
  for (const kw of keywords) {
    if (lower.includes(kw)) {
      return kw;
    }
  }
  return null;
}

function toIsoTimestamp(val: unknown): string {
  if (val instanceof Date) return val.toISOString();
  if (typeof val === 'string' && val.trim()) {
    const parsed = new Date(val);
    if (!Number.isNaN(parsed.getTime())) return parsed.toISOString();
  }
  return new Date().toISOString();
}

// ---------- Persistence Layer (PostgreSQL + Local Disk Fallback) ----------

async function dbGetBotSettings(): Promise<WaBotSettingsRow> {
  if (!isPgAvailable()) {
    return { ...readLocalWaStore().settings };
  }
  const res = await getPool().query<WaBotSettingsRow>(
    'SELECT id, bot_name, persona_prompt, knowledge_base, escalation_keywords, global_autopilot FROM wa_bot_settings WHERE id = 1 LIMIT 1'
  );
  if (res.rows.length > 0) {
    return res.rows[0];
  }
  await getPool().query(
    `INSERT INTO wa_bot_settings (id, bot_name, persona_prompt, knowledge_base, escalation_keywords, global_autopilot)
     VALUES (1, $1, $2, $3, $4, $5)
     ON CONFLICT (id) DO NOTHING`,
    [
      DEFAULT_WA_SETTINGS.bot_name,
      DEFAULT_WA_SETTINGS.persona_prompt,
      DEFAULT_WA_SETTINGS.knowledge_base,
      DEFAULT_WA_SETTINGS.escalation_keywords,
      DEFAULT_WA_SETTINGS.global_autopilot,
    ]
  );
  return { ...DEFAULT_WA_SETTINGS };
}

async function dbUpdateBotSettings(patch: Partial<WaBotSettingsRow>): Promise<WaBotSettingsRow> {
  const current = await dbGetBotSettings();
  const next: WaBotSettingsRow = {
    id: 1,
    bot_name:
      typeof patch.bot_name === 'string' && patch.bot_name.trim()
        ? patch.bot_name.trim().slice(0, 120)
        : current.bot_name,
    persona_prompt:
      typeof patch.persona_prompt === 'string'
        ? patch.persona_prompt.trim().slice(0, 4000)
        : current.persona_prompt,
    knowledge_base:
      typeof patch.knowledge_base === 'string'
        ? patch.knowledge_base.trim().slice(0, 20000)
        : current.knowledge_base,
    escalation_keywords:
      typeof patch.escalation_keywords === 'string'
        ? patch.escalation_keywords.trim().slice(0, 2000)
        : current.escalation_keywords,
    global_autopilot:
      typeof patch.global_autopilot === 'boolean'
        ? patch.global_autopilot
        : current.global_autopilot,
  };

  if (!isPgAvailable()) {
    const store = readLocalWaStore();
    store.settings = next;
    writeLocalWaStore(store);
    return next;
  }

  await getPool().query(
    `INSERT INTO wa_bot_settings (id, bot_name, persona_prompt, knowledge_base, escalation_keywords, global_autopilot)
     VALUES (1, $1, $2, $3, $4, $5)
     ON CONFLICT (id) DO UPDATE SET
       bot_name = EXCLUDED.bot_name,
       persona_prompt = EXCLUDED.persona_prompt,
       knowledge_base = EXCLUDED.knowledge_base,
       escalation_keywords = EXCLUDED.escalation_keywords,
       global_autopilot = EXCLUDED.global_autopilot`,
    [
      next.bot_name,
      next.persona_prompt,
      next.knowledge_base,
      next.escalation_keywords,
      next.global_autopilot,
    ]
  );
  return next;
}

async function dbListConversations(): Promise<WaConversationRow[]> {
  if (!isPgAvailable()) {
    const store = readLocalWaStore();
    return Object.values(store.conversations).sort((a, b) =>
      b.last_message_at.localeCompare(a.last_message_at)
    );
  }

  const res = await getPool().query<{
    phone: string;
    customer_name: string;
    member_tier: string;
    status: string;
    ai_autopilot: boolean;
    unread_count: number;
    last_message: string;
    last_message_at: Date | string;
  }>(
    `SELECT phone, customer_name, member_tier, status, ai_autopilot, unread_count, last_message, last_message_at
     FROM wa_conversations
     ORDER BY last_message_at DESC
     LIMIT 300`
  );

  return res.rows.map((r) => ({
    phone: r.phone,
    customer_name: r.customer_name || r.phone,
    member_tier: r.member_tier || '',
    status:
      r.status === 'needs_cs' || r.status === 'resolved' ? r.status : 'ai_auto',
    ai_autopilot: Boolean(r.ai_autopilot),
    unread_count: Number(r.unread_count) || 0,
    last_message: r.last_message || '',
    last_message_at: toIsoTimestamp(r.last_message_at),
  }));
}

async function dbGetConversation(phone: string): Promise<WaConversationRow | null> {
  if (!isPgAvailable()) {
    const store = readLocalWaStore();
    return store.conversations[phone] ?? null;
  }

  const res = await getPool().query<{
    phone: string;
    customer_name: string;
    member_tier: string;
    status: string;
    ai_autopilot: boolean;
    unread_count: number;
    last_message: string;
    last_message_at: Date | string;
  }>(
    `SELECT phone, customer_name, member_tier, status, ai_autopilot, unread_count, last_message, last_message_at
     FROM wa_conversations WHERE phone = $1 LIMIT 1`,
    [phone]
  );
  if (res.rows.length === 0) return null;
  const r = res.rows[0];
  return {
    phone: r.phone,
    customer_name: r.customer_name || r.phone,
    member_tier: r.member_tier || '',
    status:
      r.status === 'needs_cs' || r.status === 'resolved' ? r.status : 'ai_auto',
    ai_autopilot: Boolean(r.ai_autopilot),
    unread_count: Number(r.unread_count) || 0,
    last_message: r.last_message || '',
    last_message_at: toIsoTimestamp(r.last_message_at),
  };
}

async function dbGetMessages(phone: string, resetUnread: boolean): Promise<WaMessageRow[]> {
  if (!isPgAvailable()) {
    const store = readLocalWaStore();
    if (resetUnread && store.conversations[phone]) {
      store.conversations[phone].unread_count = 0;
      writeLocalWaStore(store);
    }
    return store.messages
      .filter((m) => m.phone === phone)
      .sort((a, b) => a.created_at.localeCompare(b.created_at) || a.id - b.id);
  }

  if (resetUnread) {
    await getPool().query(
      'UPDATE wa_conversations SET unread_count = 0 WHERE phone = $1',
      [phone]
    );
  }

  const res = await getPool().query<{
    id: number;
    wa_message_id: string | null;
    phone: string;
    sender_type: string;
    message_text: string;
    delivery_status: string;
    created_at: Date | string;
  }>(
    `SELECT id, wa_message_id, phone, sender_type, message_text, delivery_status, created_at
     FROM wa_messages
     WHERE phone = $1
     ORDER BY created_at ASC, id ASC
     LIMIT 300`,
    [phone]
  );

  return res.rows.map((r) => ({
    id: Number(r.id),
    wa_message_id: r.wa_message_id,
    phone: r.phone,
    sender_type:
      r.sender_type === 'ai' || r.sender_type === 'cs' ? r.sender_type : 'customer',
    message_text: r.message_text,
    delivery_status:
      r.delivery_status === 'delivered' ||
      r.delivery_status === 'read' ||
      r.delivery_status === 'failed'
        ? r.delivery_status
        : 'sent',
    created_at: toIsoTimestamp(r.created_at),
  }));
}

async function dbInsertMessageDedup(params: {
  waMessageId: string | null;
  phone: string;
  senderType: WaSenderType;
  messageText: string;
  deliveryStatus: WaDeliveryStatus;
}): Promise<{ inserted: boolean; row: WaMessageRow | null }> {
  const now = new Date().toISOString();

  if (!isPgAvailable()) {
    const store = readLocalWaStore();
    if (
      params.waMessageId &&
      store.messages.some((m) => m.wa_message_id === params.waMessageId)
    ) {
      return { inserted: false, row: null };
    }
    const row: WaMessageRow = {
      id: store.nextMsgId++,
      wa_message_id: params.waMessageId,
      phone: params.phone,
      sender_type: params.senderType,
      message_text: params.messageText,
      delivery_status: params.deliveryStatus,
      created_at: now,
    };
    store.messages.push(row);
    writeLocalWaStore(store);
    return { inserted: true, row };
  }

  const res = await getPool().query<{
    id: number;
    wa_message_id: string | null;
    phone: string;
    sender_type: string;
    message_text: string;
    delivery_status: string;
    created_at: Date | string;
  }>(
    `INSERT INTO wa_messages (wa_message_id, phone, sender_type, message_text, delivery_status, created_at)
     VALUES ($1, $2, $3, $4, $5, NOW())
     ON CONFLICT (wa_message_id) DO NOTHING
     RETURNING id, wa_message_id, phone, sender_type, message_text, delivery_status, created_at`,
    [
      params.waMessageId,
      params.phone,
      params.senderType,
      params.messageText,
      params.deliveryStatus,
    ]
  );

  if (res.rows.length === 0) {
    return { inserted: false, row: null };
  }
  const r = res.rows[0];
  return {
    inserted: true,
    row: {
      id: Number(r.id),
      wa_message_id: r.wa_message_id,
      phone: r.phone,
      sender_type:
        r.sender_type === 'ai' || r.sender_type === 'cs' ? r.sender_type : 'customer',
      message_text: r.message_text,
      delivery_status:
        r.delivery_status === 'delivered' ||
        r.delivery_status === 'read' ||
        r.delivery_status === 'failed'
          ? r.delivery_status
          : 'sent',
      created_at: toIsoTimestamp(r.created_at),
    },
  };
}

async function dbUpdateMessageDeliveryStatus(
  waMessageId: string,
  deliveryStatus: WaDeliveryStatus
): Promise<void> {
  if (!waMessageId) return;
  if (!isPgAvailable()) {
    const store = readLocalWaStore();
    const target = store.messages.find((m) => m.wa_message_id === waMessageId);
    if (target) {
      target.delivery_status = deliveryStatus;
      writeLocalWaStore(store);
    }
    return;
  }
  await getPool().query(
    'UPDATE wa_messages SET delivery_status = $1 WHERE wa_message_id = $2',
    [deliveryStatus, waMessageId]
  );
}

async function dbUpsertConversation(params: {
  phone: string;
  customerName?: string;
  memberTier?: string;
  status?: WaConversationStatus;
  aiAutopilot?: boolean;
  incrementUnread?: number;
  resetUnread?: boolean;
  lastMessage?: string;
}): Promise<WaConversationRow> {
  const existing = await dbGetConversation(params.phone);
  const now = new Date().toISOString();

  const customer_name =
    params.customerName?.trim() || existing?.customer_name || `+${params.phone}`;
  const member_tier =
    params.memberTier !== undefined ? params.memberTier : existing?.member_tier || '';
  const status: WaConversationStatus = params.status ?? existing?.status ?? 'ai_auto';
  const ai_autopilot =
    typeof params.aiAutopilot === 'boolean'
      ? params.aiAutopilot
      : existing
        ? existing.ai_autopilot
        : status === 'ai_auto';
  const unread_count = params.resetUnread
    ? 0
    : Math.max(0, (existing?.unread_count ?? 0) + (params.incrementUnread ?? 0));
  const last_message =
    params.lastMessage !== undefined
      ? params.lastMessage.slice(0, 1000)
      : existing?.last_message || '';
  const last_message_at = params.lastMessage !== undefined ? now : existing?.last_message_at || now;

  const row: WaConversationRow = {
    phone: params.phone,
    customer_name,
    member_tier,
    status,
    ai_autopilot,
    unread_count,
    last_message,
    last_message_at,
  };

  if (!isPgAvailable()) {
    const store = readLocalWaStore();
    store.conversations[params.phone] = row;
    writeLocalWaStore(store);
    return row;
  }

  await getPool().query(
    `INSERT INTO wa_conversations (phone, customer_name, member_tier, status, ai_autopilot, unread_count, last_message, last_message_at)
     VALUES ($1, $2, $3, $4, $5, $6, $7, $8::timestamp)
     ON CONFLICT (phone) DO UPDATE SET
       customer_name = EXCLUDED.customer_name,
       member_tier = EXCLUDED.member_tier,
       status = EXCLUDED.status,
       ai_autopilot = EXCLUDED.ai_autopilot,
       unread_count = EXCLUDED.unread_count,
       last_message = EXCLUDED.last_message,
       last_message_at = EXCLUDED.last_message_at`,
    [
      row.phone,
      row.customer_name,
      row.member_tier,
      row.status,
      row.ai_autopilot,
      row.unread_count,
      row.last_message,
      row.last_message_at,
    ]
  );

  return row;
}

// ---------- Meta WhatsApp Business Cloud API Outbound Sender ----------

interface MetaSendResult {
  sentViaMeta: boolean;
  waMessageId: string | null;
  deliveryStatus: WaDeliveryStatus;
  errorMessage?: string;
}

async function sendTextViaMetaCloudApi(
  toPhone: string,
  text: string
): Promise<MetaSendResult> {
  const { phoneNumberId, accessToken, apiVersion, metaApiConfigured } = getMetaCloudConfig();
  if (!metaApiConfigured) {
    return {
      sentViaMeta: false,
      waMessageId: `local-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      deliveryStatus: 'sent',
      errorMessage: 'WA_PHONE_NUMBER_ID / WA_ACCESS_TOKEN belum dikonfigurasi di .env server.',
    };
  }

  const endpoint = `https://graph.facebook.com/${apiVersion}/${encodeURIComponent(phoneNumberId)}/messages`;
  try {
    const response = await fetch(endpoint, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        messaging_product: 'whatsapp',
        recipient_type: 'individual',
        to: toPhone,
        type: 'text',
        text: {
          preview_url: false,
          body: text.slice(0, 4096),
        },
      }),
    });

    const data = (await response.json().catch(() => ({}))) as {
      messages?: Array<{ id?: string }>;
      error?: { message?: string };
    };

    if (!response.ok) {
      const apiErr = data?.error?.message || `HTTP ${response.status} dari Meta Graph API`;
      console.error('[WhatsApp Cloud API] Gagal kirim pesan:', apiErr);
      return {
        sentViaMeta: false,
        waMessageId: `failed-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        deliveryStatus: 'failed',
        errorMessage: apiErr,
      };
    }

    const metaId =
      data?.messages?.[0]?.id ||
      `wamid.out.${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
    return {
      sentViaMeta: true,
      waMessageId: metaId,
      deliveryStatus: 'sent',
    };
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err);
    console.error('[WhatsApp Cloud API] Network error saat kirim pesan:', msg);
    return {
      sentViaMeta: false,
      waMessageId: `failed-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      deliveryStatus: 'failed',
      errorMessage: msg,
    };
  }
}

// ---------- Core Incoming Message Processor (Real Webhook + Local Simulation) ----------

async function processIncomingWhatsAppMessage(params: {
  phone: string;
  customerName: string;
  waMessageId: string;
  messageText: string;
  sendToMeta: boolean;
  memberTier?: string;
}): Promise<{
  deduplicated: boolean;
  conversation: WaConversationRow;
  aiReplied: boolean;
  escalated: boolean;
  aiError?: string;
}> {
  const cleanPhone = normalizePhone(params.phone);
  const cleanText = params.messageText.trim().slice(0, 4000);

  const insertedCustomer = await dbInsertMessageDedup({
    waMessageId: params.waMessageId,
    phone: cleanPhone,
    senderType: 'customer',
    messageText: cleanText,
    deliveryStatus: 'read',
  });

  if (!insertedCustomer.inserted) {
    const existingConv = (await dbGetConversation(cleanPhone)) ?? {
      phone: cleanPhone,
      customer_name: params.customerName || `+${cleanPhone}`,
      member_tier: params.memberTier || '',
      status: 'ai_auto' as const,
      ai_autopilot: true,
      unread_count: 0,
      last_message: cleanText,
      last_message_at: new Date().toISOString(),
    };
    return {
      deduplicated: true,
      conversation: existingConv,
      aiReplied: false,
      escalated: false,
    };
  }

  const [settings, existingConv] = await Promise.all([
    dbGetBotSettings(),
    dbGetConversation(cleanPhone),
  ]);

  // Reopen resolved threads when customer texts again
  const baseAutopilot =
    existingConv && existingConv.status !== 'resolved'
      ? existingConv.ai_autopilot
      : settings.global_autopilot;

  const matchedKeyword = findEscalationKeyword(cleanText, settings.escalation_keywords);

  if (matchedKeyword) {
    const escalatedConv = await dbUpsertConversation({
      phone: cleanPhone,
      customerName: params.customerName || existingConv?.customer_name,
      memberTier: params.memberTier ?? existingConv?.member_tier,
      status: 'needs_cs',
      aiAutopilot: false,
      incrementUnread: 1,
      lastMessage: cleanText,
    });

    // Send polite empathetic escalation acknowledgement when global autopilot was on
    if (settings.global_autopilot) {
      const holdText = `Mohon maaf atas ketidaknyamanannya, Kak ${escalatedConv.customer_name}. Pesan Kakak terkait "${matchedKeyword}" sudah kami terima dan segera kami teruskan ke Admin CS manusia agar ditangani langsung. Mohon kesediaannya menunggu sebentar ya, Kak.`;
      const sendRes = params.sendToMeta
        ? await sendTextViaMetaCloudApi(cleanPhone, holdText)
        : {
            sentViaMeta: false,
            waMessageId: `sim-esc-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            deliveryStatus: 'sent' as WaDeliveryStatus,
          };

      await dbInsertMessageDedup({
        waMessageId: sendRes.waMessageId,
        phone: cleanPhone,
        senderType: 'ai',
        messageText: holdText,
        deliveryStatus: sendRes.deliveryStatus,
      });
    }

    return {
      deduplicated: false,
      conversation: escalatedConv,
      aiReplied: settings.global_autopilot,
      escalated: true,
    };
  }

  const nextStatus: WaConversationStatus =
    existingConv && existingConv.status === 'needs_cs'
      ? 'needs_cs'
      : baseAutopilot && settings.global_autopilot
        ? 'ai_auto'
        : 'needs_cs';

  const updatedConv = await dbUpsertConversation({
    phone: cleanPhone,
    customerName: params.customerName || existingConv?.customer_name,
    memberTier: params.memberTier ?? existingConv?.member_tier,
    status: nextStatus,
    aiAutopilot: nextStatus === 'ai_auto' ? baseAutopilot : false,
    incrementUnread: 1,
    lastMessage: cleanText,
  });

  // If AI Auto-Pilot is active globally & on this conversation, reply via Gemini API
  if (settings.global_autopilot && updatedConv.ai_autopilot && updatedConv.status === 'ai_auto') {
    try {
      const allMsgs = await dbGetMessages(cleanPhone, false);
      const recent6 = allMsgs.slice(-6).map((m) => ({
        sender: m.sender_type,
        text: m.message_text,
        timestampISO: m.created_at,
      }));

      const aiResult = await executeChatbotAiReply({
        channel: 'whatsapp',
        mode: 'auto-reply',
        customerName: updatedConv.customer_name,
        customerHandle: `+${cleanPhone}`,
        memberStatus: updatedConv.member_tier,
        latestCustomerMessage: cleanText,
        messages: recent6,
        knowledgeBase: {
          persona: settings.persona_prompt,
          stockAndPriceInfo: settings.knowledge_base,
        },
      });

      const sendRes = params.sendToMeta
        ? await sendTextViaMetaCloudApi(cleanPhone, aiResult.reply)
        : {
            sentViaMeta: false,
            waMessageId: `sim-ai-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            deliveryStatus: 'sent' as WaDeliveryStatus,
          };

      await dbInsertMessageDedup({
        waMessageId: sendRes.waMessageId,
        phone: cleanPhone,
        senderType: 'ai',
        messageText: aiResult.reply,
        deliveryStatus: sendRes.deliveryStatus,
      });

      const finalConv = await dbUpsertConversation({
        phone: cleanPhone,
        status: aiResult.needsHumanCs ? 'needs_cs' : 'ai_auto',
        aiAutopilot: aiResult.needsHumanCs ? false : true,
        lastMessage: aiResult.reply,
      });

      return {
        deduplicated: false,
        conversation: finalConv,
        aiReplied: true,
        escalated: aiResult.needsHumanCs,
      };
    } catch (err: unknown) {
      const aiErrMsg = err instanceof Error ? err.message : 'Gagal menyusun balasan AI.';
      console.error('[WhatsApp Auto-Reply Error]:', aiErrMsg);
      return {
        deduplicated: false,
        conversation: updatedConv,
        aiReplied: false,
        escalated: false,
        aiError: aiErrMsg,
      };
    }
  }

  return {
    deduplicated: false,
    conversation: updatedConv,
    aiReplied: false,
    escalated: false,
  };
}

// ---------- Express Route Registration ----------

export function registerWhatsAppRoutes(app: Express, requireAuth: RequestHandler): void {
  // 1. Official Meta Webhook Verification (GET /api/whatsapp/webhook)
  app.get('/api/whatsapp/webhook', (req, res) => {
    const mode = typeof req.query['hub.mode'] === 'string' ? req.query['hub.mode'] : '';
    const token =
      typeof req.query['hub.verify_token'] === 'string' ? req.query['hub.verify_token'] : '';
    const challenge =
      typeof req.query['hub.challenge'] === 'string' ? req.query['hub.challenge'] : '';

    const { verifyToken } = getMetaCloudConfig();
    if (!verifyToken) {
      return res.status(503).type('text/plain').send('WA_VERIFY_TOKEN belum dikonfigurasi di server.');
    }

    if (mode === 'subscribe' && token && timingSafeMatch(token, verifyToken)) {
      return res.status(200).type('text/plain').send(challenge);
    }

    return res.status(403).type('text/plain').send('Forbidden');
  });

  // 2. Official Meta Cloud API Webhook Receiver (POST /api/whatsapp/webhook)
  app.post('/api/whatsapp/webhook', async (req, res) => {
    // Verify Meta X-Hub-Signature-256 when WA_APP_SECRET is configured
    const waAppSecret = (process.env.WA_APP_SECRET || '').trim();
    if (waAppSecret) {
      const sigHeader = req.headers['x-hub-signature-256'];
      const rawBody = (req as typeof req & { rawBody?: Buffer }).rawBody;
      if (typeof sigHeader !== 'string' || !sigHeader.startsWith('sha256=') || !rawBody) {
        return res.status(401).json({ error: 'Signature webhook WhatsApp tidak valid.' });
      }
      const expected = `sha256=${crypto.createHmac('sha256', waAppSecret).update(rawBody).digest('hex')}`;
      if (!timingSafeMatch(sigHeader, expected)) {
        return res.status(401).json({ error: 'Verifikasi signature webhook WhatsApp gagal.' });
      }
    }

    const body = req.body as {
      object?: string;
      entry?: Array<{
        changes?: Array<{
          value?: {
            contacts?: Array<{ wa_id?: string; profile?: { name?: string } }>;
            messages?: Array<{
              id?: string;
              from?: string;
              type?: string;
              text?: { body?: string };
              button?: { text?: string };
              interactive?: {
                button_reply?: { title?: string };
                list_reply?: { title?: string };
              };
            }>;
            statuses?: Array<{
              id?: string;
              status?: string;
            }>;
          };
        }>;
      }>;
    };

    if (!body || typeof body !== 'object' || !Array.isArray(body.entry)) {
      return res.status(400).json({ error: 'Payload webhook WhatsApp tidak valid.' });
    }

    // Acknowledge Meta immediately with 200 OK while processing events safely
    res.status(200).json({ status: 'EVENT_RECEIVED' });

    try {
      for (const entry of body.entry) {
        const changes = Array.isArray(entry?.changes) ? entry.changes : [];
        for (const change of changes) {
          const val = change?.value;
          if (!val) continue;

          // Handle delivery status callbacks (sent / delivered / read / failed)
          if (Array.isArray(val.statuses)) {
            for (const st of val.statuses) {
              const id = typeof st?.id === 'string' ? st.id : '';
              const status = st?.status;
              if (
                id &&
                (status === 'sent' ||
                  status === 'delivered' ||
                  status === 'read' ||
                  status === 'failed')
              ) {
                await dbUpdateMessageDeliveryStatus(id, status);
              }
            }
          }

          // Handle incoming customer messages
          if (Array.isArray(val.messages)) {
            const contacts = Array.isArray(val.contacts) ? val.contacts : [];
            for (const msg of val.messages) {
              const waMessageId = typeof msg?.id === 'string' ? msg.id.trim() : '';
              const from = typeof msg?.from === 'string' ? msg.from.trim() : '';
              if (!waMessageId || !from) continue;

              const matchedContact =
                contacts.find((c) => c?.wa_id === from) ?? contacts[0];
              const profileName =
                typeof matchedContact?.profile?.name === 'string'
                  ? matchedContact.profile.name.trim()
                  : '';

              let textBody = '';
              if (msg.type === 'text' && typeof msg.text?.body === 'string') {
                textBody = msg.text.body;
              } else if (typeof msg.button?.text === 'string') {
                textBody = msg.button.text;
              } else if (typeof msg.interactive?.button_reply?.title === 'string') {
                textBody = msg.interactive.button_reply.title;
              } else if (typeof msg.interactive?.list_reply?.title === 'string') {
                textBody = msg.interactive.list_reply.title;
              } else if (msg.type) {
                textBody = `[Pesan media: ${msg.type}]`;
              }

              if (!textBody.trim()) continue;

              await processIncomingWhatsAppMessage({
                phone: from,
                customerName: profileName || `+${normalizePhone(from)}`,
                waMessageId,
                messageText: textBody,
                sendToMeta: true,
              });
            }
          }
        }
      }
    } catch (err) {
      console.error('[WhatsApp Webhook Processing Error]:', err);
    }
  });

  // 3a. List conversations (GET /api/whatsapp/conversations)
  app.get('/api/whatsapp/conversations', requireAuth, async (_req, res) => {
    try {
      const [conversations, settings] = await Promise.all([
        dbListConversations(),
        dbGetBotSettings(),
      ]);
      const cfg = getMetaCloudConfig();
      return res.json({
        conversations,
        globalAutopilot: settings.global_autopilot,
        metaApiConfigured: cfg.metaApiConfigured,
        apiVersion: cfg.apiVersion,
        phoneNumberId: cfg.phoneNumberId,
        storageMode: isPgAvailable() ? 'postgres' : 'local-disk',
      });
    } catch (err) {
      console.error('Error in GET /api/whatsapp/conversations:', err);
      return res.status(500).json({ error: 'Gagal memuat daftar percakapan WhatsApp.' });
    }
  });

  // 3b. Get messages for a phone & reset unread_count = 0 (GET /api/whatsapp/messages/:phone)
  app.get('/api/whatsapp/messages/:phone', requireAuth, async (req, res) => {
    try {
      const phone = normalizePhone(String(req.params.phone || ''));
      if (!phone) {
        return res.status(400).json({ error: 'Nomor WhatsApp tidak valid.' });
      }
      const [messages, conversation] = await Promise.all([
        dbGetMessages(phone, true),
        dbGetConversation(phone),
      ]);
      return res.json({
        phone,
        conversation,
        messages,
      });
    } catch (err) {
      console.error('Error in GET /api/whatsapp/messages/:phone:', err);
      return res.status(500).json({ error: 'Gagal memuat riwayat pesan WhatsApp.' });
    }
  });

  // 4. Send manual CS reply via Meta Cloud API (POST /api/whatsapp/send)
  app.post('/api/whatsapp/send', requireAuth, async (req, res) => {
    try {
      const body = (req.body || {}) as {
        phone?: unknown;
        messageText?: unknown;
        text?: unknown;
        customerName?: unknown;
      };
      const phone = normalizePhone(typeof body.phone === 'string' ? body.phone : '');
      const rawText =
        typeof body.messageText === 'string'
          ? body.messageText
          : typeof body.text === 'string'
            ? body.text
            : '';
      const messageText = rawText.trim().slice(0, 4096);

      if (!phone) {
        return res.status(400).json({ error: 'Nomor WhatsApp tujuan wajib diisi.' });
      }
      if (!messageText) {
        return res.status(400).json({ error: 'Isi pesan tidak boleh kosong.' });
      }

      const metaRes = await sendTextViaMetaCloudApi(phone, messageText);
      const inserted = await dbInsertMessageDedup({
        waMessageId: metaRes.waMessageId,
        phone,
        senderType: 'cs',
        messageText,
        deliveryStatus: metaRes.deliveryStatus,
      });

      const conversation = await dbUpsertConversation({
        phone,
        customerName:
          typeof body.customerName === 'string' && body.customerName.trim()
            ? body.customerName.trim()
            : undefined,
        status: 'needs_cs',
        aiAutopilot: false,
        resetUnread: true,
        lastMessage: messageText,
      });

      return res.json({
        ok: true,
        sentViaMeta: metaRes.sentViaMeta,
        warning: metaRes.errorMessage,
        message: inserted.row,
        conversation,
      });
    } catch (err) {
      console.error('Error in POST /api/whatsapp/send:', err);
      return res.status(500).json({ error: 'Gagal mengirim pesan WhatsApp.' });
    }
  });

  // 5a. Update conversation mode / status (PATCH /api/whatsapp/conversations/:phone)
  app.patch('/api/whatsapp/conversations/:phone', requireAuth, async (req, res) => {
    try {
      const phone = normalizePhone(String(req.params.phone || ''));
      if (!phone) {
        return res.status(400).json({ error: 'Nomor WhatsApp tidak valid.' });
      }
      const body = (req.body || {}) as {
        status?: unknown;
        ai_autopilot?: unknown;
        aiAutopilot?: unknown;
        resetUnread?: unknown;
      };

      const validStatus: WaConversationStatus | undefined =
        body.status === 'ai_auto' ||
        body.status === 'needs_cs' ||
        body.status === 'resolved'
          ? body.status
          : undefined;

      const autopilotVal =
        typeof body.ai_autopilot === 'boolean'
          ? body.ai_autopilot
          : typeof body.aiAutopilot === 'boolean'
            ? body.aiAutopilot
            : validStatus === 'ai_auto'
              ? true
              : validStatus === 'needs_cs'
                ? false
                : undefined;

      const updated = await dbUpsertConversation({
        phone,
        status: validStatus,
        aiAutopilot: autopilotVal,
        resetUnread: Boolean(body.resetUnread) || validStatus === 'resolved',
      });

      return res.json({ ok: true, conversation: updated });
    } catch (err) {
      console.error('Error in PATCH /api/whatsapp/conversations/:phone:', err);
      return res.status(500).json({ error: 'Gagal memperbarui status percakapan WhatsApp.' });
    }
  });

  // 5b. Get WhatsApp Bot Settings & Meta Connection Status (GET /api/whatsapp/settings)
  app.get('/api/whatsapp/settings', requireAuth, async (_req, res) => {
    try {
      const settings = await dbGetBotSettings();
      const cfg = getMetaCloudConfig();
      return res.json({
        settings,
        meta: {
          metaApiConfigured: cfg.metaApiConfigured,
          phoneNumberId: cfg.phoneNumberId,
          apiVersion: cfg.apiVersion,
          webhookPath: '/api/whatsapp/webhook',
          verifyToken: cfg.verifyToken,
          storageMode: isPgAvailable() ? 'postgres' : 'local-disk',
        },
      });
    } catch (err) {
      console.error('Error in GET /api/whatsapp/settings:', err);
      return res.status(500).json({ error: 'Gagal memuat pengaturan WhatsApp Bot.' });
    }
  });

  // 5c. Update WhatsApp Bot Settings (PUT /api/whatsapp/settings)
  app.put('/api/whatsapp/settings', requireAuth, async (req, res) => {
    try {
      const body = (req.body || {}) as Partial<WaBotSettingsRow>;
      const updated = await dbUpdateBotSettings({
        bot_name: body.bot_name,
        persona_prompt: body.persona_prompt,
        knowledge_base: body.knowledge_base,
        escalation_keywords: body.escalation_keywords,
        global_autopilot: body.global_autopilot,
      });
      return res.json({ ok: true, settings: updated });
    } catch (err) {
      console.error('Error in PUT /api/whatsapp/settings:', err);
      return res.status(500).json({ error: 'Gagal menyimpan pengaturan WhatsApp Bot.' });
    }
  });

  // 6. Local Simulation Endpoint (runs exact PostgreSQL + Escalation + Gemini pipeline without sending to fake Meta numbers)
  app.post('/api/whatsapp/simulate', requireAuth, async (req, res) => {
    try {
      const body = (req.body || {}) as {
        phone?: unknown;
        customerName?: unknown;
        memberTier?: unknown;
        messageText?: unknown;
      };
      const phone = normalizePhone(typeof body.phone === 'string' ? body.phone : '');
      const customerName =
        typeof body.customerName === 'string' && body.customerName.trim()
          ? body.customerName.trim().slice(0, 120)
          : `+${phone}`;
      const memberTier =
        typeof body.memberTier === 'string' ? body.memberTier.trim().slice(0, 60) : '';
      const messageText =
        typeof body.messageText === 'string' ? body.messageText.trim().slice(0, 4000) : '';

      if (!phone || !messageText) {
        return res.status(400).json({ error: 'Nomor WhatsApp dan teks simulasi wajib diisi.' });
      }

      const simId = `sim-in-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
      const result = await processIncomingWhatsAppMessage({
        phone,
        customerName,
        memberTier,
        waMessageId: simId,
        messageText,
        sendToMeta: false,
      });

      const messages = await dbGetMessages(phone, true);
      const refreshedConv = await dbGetConversation(phone);

      return res.json({
        ok: true,
        conversation: refreshedConv ?? result.conversation,
        messages,
        aiReplied: result.aiReplied,
        escalated: result.escalated,
        aiError: result.aiError,
      });
    } catch (err) {
      console.error('Error in POST /api/whatsapp/simulate:', err);
      return res.status(500).json({ error: 'Gagal menjalankan simulasi pesan WhatsApp.' });
    }
  });
}
