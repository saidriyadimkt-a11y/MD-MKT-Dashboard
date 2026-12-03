import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';
import { AnalyzeHttpError } from './aiAnalyze.ts';

export type ChatbotChannelId = 'whatsapp' | 'instagram' | 'facebook' | 'tiktok';

export interface ChatbotHistoryMessage {
  sender: 'customer' | 'ai' | 'cs' | 'system';
  text: string;
  timestampISO?: string;
}

export interface ChatbotKnowledgeBasePayload {
  persona?: string;
  stockAndPriceInfo?: string;
  activePromos?: string;
  branchLocations?: string;
  returnPolicy?: string;
}

export interface ChatbotReplyRequestBody {
  channel?: unknown;
  mode?: unknown; // 'auto-reply' | 'suggest'
  customerName?: unknown;
  customerHandle?: unknown;
  memberStatus?: unknown;
  latestCustomerMessage?: unknown;
  messages?: unknown;
  knowledgeBase?: unknown;
  storeCatalogSummary?: unknown;
  branchListSummary?: unknown;
}

export interface ChatbotReplySuccessResult {
  reply: string;
  needsHumanCs: boolean;
  escalationReason: string;
  modelUsed: string;
}

const CHANNEL_STYLE_GUIDE: Record<ChatbotChannelId, string> = {
  whatsapp:
    'Kanal WhatsApp Official: Gunakan Bahasa Indonesia yang ramah, sopan, hangat, dan terstruktur rapi (boleh gunakan sapaan Kak/Bapak/Ibu, poin singkat bila perlu, maksimal 3–5 kalimat).',
  instagram:
    'Kanal Instagram DM: Gunakan Bahasa Indonesia yang ramah, modern, ringkas, dan bersahabat khas admin brand retail (maksimal 2–4 kalimat).',
  facebook:
    'Kanal Facebook Messenger: Gunakan Bahasa Indonesia yang sopan, informatif, jelas, dan membantu untuk pelanggan keluarga/ritel (maksimal 3–5 kalimat).',
  tiktok:
    'Kanal TikTok Chat: Gunakan Bahasa Indonesia yang ramah, cepat tanggap, energik namun tetap sopan (maksimal 2–4 kalimat).',
};

function normalizeChannel(raw: unknown): ChatbotChannelId {
  if (raw === 'whatsapp' || raw === 'instagram' || raw === 'facebook' || raw === 'tiktok') {
    return raw;
  }
  return 'whatsapp';
}

function safeStr(raw: unknown, maxLen: number): string {
  if (typeof raw !== 'string') return '';
  return raw.trim().slice(0, maxLen);
}

export async function executeChatbotAiReply(
  rawBody: ChatbotReplyRequestBody
): Promise<ChatbotReplySuccessResult> {
  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey) {
    throw new AnalyzeHttpError(
      500,
      'Kunci API layanan AI (GEMINI_API_KEY) belum dikonfigurasi pada environment server.'
    );
  }

  const channel = normalizeChannel(rawBody?.channel);
  const mode = rawBody?.mode === 'suggest' ? 'suggest' : 'auto-reply';
  const customerName = safeStr(rawBody?.customerName, 120) || 'Pelanggan';
  const customerHandle = safeStr(rawBody?.customerHandle, 120);
  const memberStatus = safeStr(rawBody?.memberStatus, 120);
  const latestCustomerMessage = safeStr(rawBody?.latestCustomerMessage, 4000);

  const kbRaw =
    rawBody?.knowledgeBase && typeof rawBody.knowledgeBase === 'object'
      ? (rawBody.knowledgeBase as ChatbotKnowledgeBasePayload)
      : {};

  const persona =
    safeStr(kbRaw.persona, 2000) ||
    'Asisten Customer Service toko ritel yang ramah, cepat, akurat, dan solutif.';
  const stockAndPriceInfo = safeStr(kbRaw.stockAndPriceInfo, 4000);
  const activePromos = safeStr(kbRaw.activePromos, 3000);
  const branchLocations = safeStr(kbRaw.branchLocations, 3000);
  const returnPolicy = safeStr(kbRaw.returnPolicy, 3000);
  const storeCatalogSummary = safeStr(rawBody?.storeCatalogSummary, 6000);
  const branchListSummary = safeStr(rawBody?.branchListSummary, 3000);

  const rawMessages = Array.isArray(rawBody?.messages) ? rawBody.messages : [];
  const safeMessages = rawMessages
    .slice(-16)
    .filter(
      (m): m is ChatbotHistoryMessage =>
        Boolean(m) &&
        typeof m === 'object' &&
        typeof (m as ChatbotHistoryMessage).text === 'string' &&
        (m as ChatbotHistoryMessage).text.trim().length > 0 &&
        (m as ChatbotHistoryMessage).sender !== 'system'
    )
    .map((m) => {
      const label =
        m.sender === 'customer'
          ? `Pelanggan (${customerName})`
          : m.sender === 'cs'
            ? 'Admin CS'
            : 'AI CS';
      return `${label}: ${m.text.trim().slice(0, 1500)}`;
    });

  if (!latestCustomerMessage && safeMessages.length === 0) {
    throw new AnalyzeHttpError(400, 'Riwayat pesan pelanggan tidak boleh kosong.');
  }

  const systemInstruction = `Anda adalah Asisten Customer Service AI untuk jaringan toko ritel multi-cabang.
${CHANNEL_STYLE_GUIDE[channel]}

=== PERSONA & SOP TOKO ===
${persona}

=== KNOWLEDGE BASE TOKO ===
[Info Stok & Harga]
${stockAndPriceInfo || '(Belum diisi khusus — rujuk katalog produk di bawah)'}

[Promo Berjalan]
${activePromos || '(Tidak ada catatan promo khusus)'}

[Lokasi Cabang & Jam Operasional]
${branchLocations || branchListSummary || '(Tersedia di cabang resmi toko kami)'}

[Aturan Retur & Komplain]
${returnPolicy || 'Retur maksimal H+3 dengan struk belanja & foto/video kondisi produk. Komplain kerusakan atau permintaan refund wajib ditangani Admin CS manusia.'}

=== DATA KATALOG & CABANG AKTIF ===
${storeCatalogSummary || '(Gunakan Knowledge Base di atas)'}
${branchListSummary ? `\nDaftar Cabang Sistem:\n${branchListSummary}` : ''}

=== ATURAN ESKALASI (needsHumanCs) ===
Tetapkan "needsHumanCs": true HANYA JIKA pelanggan:
1. Mengajukan komplain barang rusak, cacat, kadaluarsa, salah kirim, atau kurang qty.
2. Meminta retur, tukar barang, refund dana, atau kendala pembayaran/transaksi gagal.
3. Menunjukkan kekecewaan/kemarahan atau secara eksplisit meminta berbicara dengan Admin/CS manusia.
4. Menanyakan detail transaksi/invoice spesifik yang tidak tersedia di Knowledge Base.

Jika "needsHumanCs": true pada mode auto-reply:
- Tulis respons empati, minta maaf dengan tulus, sampaikan bahwa percakapan segera diteruskan ke Admin CS manusia, dan minta pelanggan melampirkan nomor struk/foto produk jika relevan.
- Isi "escalationReason" dengan ringkasan singkat alasan eskalasi (maksimal 8 kata).

Jika "needsHumanCs": false:
- Jawab pertanyaan pelanggan secara langsung, akurat berdasarkan Knowledge Base & Katalog Aktif, sopan, dan ajak melanjutkan transaksi/kunjungan ke toko.
- Jangan mengarang harga atau promo yang tidak ada di Knowledge Base/Katalog.
- Isi "escalationReason" dengan string kosong "".

${
  mode === 'suggest'
    ? 'MODE SAAT INI: Buat DRAF SARAN BALASAN yang siap dikirim oleh Admin CS manusia kepada pelanggan. Jangan tulis embel-embel "Berikut drafnya:", langsung tulis isi balasan siap kirim.'
    : 'MODE SAAT INI: Balas langsung secara otomatis sebagai AI CS atas pesan terbaru pelanggan.'
}`;

  const promptText = `Identitas Pelanggan: ${customerName}${customerHandle ? ` (${customerHandle})` : ''}${memberStatus ? ` | Status Member: ${memberStatus}` : ''}

Riwayat Percakapan Terakhir:
${safeMessages.join('\n')}
${
  latestCustomerMessage &&
  !safeMessages[safeMessages.length - 1]?.includes(latestCustomerMessage.slice(0, 80))
    ? `\nPesan Terbaru Pelanggan: ${latestCustomerMessage}`
    : ''
}

Hasilkan respons JSON terstruktur sesuai schema.`;

  const ai = new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });

  const runModel = async (targetModel: 'gemini-4-hydrogen' | 'gemini-3.1-flash-lite') => {
    const config: {
      systemInstruction: string;
      responseMimeType: string;
      responseSchema: Record<string, unknown>;
      thinkingConfig?: { thinkingLevel: ThinkingLevel };
    } = {
      systemInstruction,
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          reply: {
            type: Type.STRING,
            description: 'Teks balasan customer service dalam Bahasa Indonesia yang siap dikirim.',
          },
          needsHumanCs: {
            type: Type.BOOLEAN,
            description: 'True jika butuh eskalasi ke Admin CS manusia (komplain/retur/refund/minta admin).',
          },
          escalationReason: {
            type: Type.STRING,
            description: 'Alasan singkat eskalasi ke CS, atau string kosong jika tidak perlu eskalasi.',
          },
        },
        required: ['reply', 'needsHumanCs', 'escalationReason'],
      },
    };

    if (targetModel === 'gemini-4-hydrogen') {
      config.thinkingConfig = {
        thinkingLevel: ThinkingLevel.LOW,
      };
    }

    return ai.models.generateContent({
      model: targetModel,
      contents: promptText,
      config,
    });
  };

  let modelUsed: 'gemini-4-hydrogen' | 'gemini-3.1-flash-lite' = 'gemini-4-hydrogen';
  let response;

  try {
    response = await runModel('gemini-4-hydrogen');
  } catch (primaryErr: unknown) {
    const rawMsg = primaryErr instanceof Error ? primaryErr.message : String(primaryErr);
    const isTransient =
      rawMsg.includes('503') ||
      rawMsg.includes('UNAVAILABLE') ||
      rawMsg.includes('429') ||
      rawMsg.includes('RESOURCE_EXHAUSTED');

    if (isTransient) {
      try {
        modelUsed = 'gemini-3.1-flash-lite';
        response = await runModel('gemini-3.1-flash-lite');
      } catch (fbErr: unknown) {
        const fbMsg = fbErr instanceof Error ? fbErr.message : String(fbErr);
        if (fbMsg.includes('429') || fbMsg.includes('RESOURCE_EXHAUSTED')) {
          throw new AnalyzeHttpError(
            429,
            'Batas kuota permintaan AI sementara tercapai. Silakan coba lagi sebentar lagi.'
          );
        }
        throw new AnalyzeHttpError(
          503,
          'Layanan AI CS sedang sibuk sementara. Silakan coba beberapa detik lagi.'
        );
      }
    } else if (rawMsg.includes('API_KEY_INVALID') || rawMsg.includes('API key not valid')) {
      throw new AnalyzeHttpError(
        401,
        'Kunci API layanan AI (GEMINI_API_KEY) tidak valid pada environment server.'
      );
    } else {
      throw primaryErr;
    }
  }

  const rawText = response.text?.trim();
  if (!rawText) {
    throw new AnalyzeHttpError(502, 'Model AI tidak mengembalikan jawaban.');
  }

  let parsed: { reply?: unknown; needsHumanCs?: unknown; escalationReason?: unknown } = {};
  try {
    parsed = JSON.parse(rawText);
  } catch {
    return {
      reply: rawText,
      needsHumanCs: false,
      escalationReason: '',
      modelUsed,
    };
  }

  const reply =
    typeof parsed.reply === 'string' && parsed.reply.trim() ? parsed.reply.trim() : rawText;
  const needsHumanCs = Boolean(parsed.needsHumanCs);
  const escalationReason =
    typeof parsed.escalationReason === 'string' ? parsed.escalationReason.trim().slice(0, 120) : '';

  return {
    reply,
    needsHumanCs,
    escalationReason,
    modelUsed,
  };
}
