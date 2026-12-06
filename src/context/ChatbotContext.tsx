import React, { createContext, useCallback, useContext, useEffect, useMemo, useRef, useState } from 'react';
import { useRetailStore } from './RetailStoreContext';
import { apiFetch } from '../lib/apiClient';
import { readStoredMasterDataset } from '../utils/masterSubmenuStorage';
import { formatIDR } from '../utils/formatters';

export type ChatbotChannelId = 'whatsapp' | 'instagram' | 'facebook' | 'tiktok';

export type ConversationStatus = 'ai-auto' | 'needs-cs' | 'resolved';

export interface ChatbotMessage {
  id: string;
  sender: 'customer' | 'ai' | 'cs' | 'system';
  text: string;
  timestampISO: string;
  senderLabel?: string;
  deliveryStatus?: 'sent' | 'delivered' | 'read' | 'failed';
}

export interface WhatsAppMetaStatus {
  loaded: boolean;
  metaApiConfigured: boolean;
  phoneNumberId: string;
  apiVersion: string;
  webhookPath: string;
  verifyToken: string;
  storageMode: 'postgres' | 'local-disk';
  botName: string;
  escalationKeywords: string;
}

export interface ChatbotConversation {
  id: string;
  channel: ChatbotChannelId;
  customerName: string;
  customerHandle: string; // Phone for WA, @handle for IG/TikTok, Messenger profile for FB
  memberBadge?: string; // Optional manual/default member badge; overridden by live Master Member lookup
  status: ConversationStatus;
  unreadCount: number;
  lastMessageAtISO: string;
  escalationReason?: string;
  messages: ChatbotMessage[];
}

export interface ChannelKnowledgeBase {
  persona: string;
  stockAndPriceInfo: string;
  activePromos: string;
  branchLocations: string;
  returnPolicy: string;
}

export interface ChannelSettings {
  webhookUrl: string;
  apiToken: string;
  accountId: string; // Phone Number ID (WA), IG Business ID, FB Page ID, TikTok Shop ID
  webhookConnected: boolean;
  knowledgeBase: ChannelKnowledgeBase;
}

export interface ChannelState {
  channel: ChatbotChannelId;
  aiAutoPilot: boolean;
  selectedConversationId: string | null;
  conversations: ChatbotConversation[];
  settings: ChannelSettings;
}

export interface ChatbotChannelMeta {
  id: ChatbotChannelId;
  name: string;
  shortLabel: string;
  handleLabel: string;
  accountIdLabel: string;
  accentBg: string;
  accentText: string;
  accentSoft: string;
  accentRing: string;
  avatarBg: string;
}

export const CHATBOT_CHANNELS: Record<ChatbotChannelId, ChatbotChannelMeta> = {
  whatsapp: {
    id: 'whatsapp',
    name: 'WhatsApp',
    shortLabel: 'WA',
    handleLabel: 'Nomor WhatsApp',
    accountIdLabel: 'WhatsApp Phone Number ID',
    accentBg: 'bg-emerald-600 dark:bg-emerald-500',
    accentText: 'text-emerald-700 dark:text-emerald-400',
    accentSoft: 'bg-emerald-50 dark:bg-emerald-950/50 border-emerald-200 dark:border-emerald-800/70',
    accentRing: 'ring-emerald-500/30',
    avatarBg: 'bg-emerald-600 text-white',
  },
  instagram: {
    id: 'instagram',
    name: 'Instagram',
    shortLabel: 'IG',
    handleLabel: 'Username Instagram',
    accountIdLabel: 'Instagram Business Account ID',
    accentBg: 'bg-gradient-to-r from-fuchsia-600 to-pink-600',
    accentText: 'text-fuchsia-700 dark:text-fuchsia-400',
    accentSoft: 'bg-fuchsia-50 dark:bg-fuchsia-950/40 border-fuchsia-200 dark:border-fuchsia-800/70',
    accentRing: 'ring-fuchsia-500/30',
    avatarBg: 'bg-gradient-to-br from-fuchsia-600 to-pink-500 text-white',
  },
  facebook: {
    id: 'facebook',
    name: 'Facebook',
    shortLabel: 'FB',
    handleLabel: 'Profil Messenger',
    accountIdLabel: 'Facebook Page ID',
    accentBg: 'bg-blue-600 dark:bg-blue-500',
    accentText: 'text-blue-700 dark:text-blue-400',
    accentSoft: 'bg-blue-50 dark:bg-blue-950/45 border-blue-200 dark:border-blue-800/70',
    accentRing: 'ring-blue-500/30',
    avatarBg: 'bg-blue-600 text-white',
  },
  tiktok: {
    id: 'tiktok',
    name: 'TikTok',
    shortLabel: 'TT',
    handleLabel: 'Username TikTok',
    accountIdLabel: 'TikTok Business / Shop ID',
    accentBg: 'bg-slate-900 dark:bg-cyan-500',
    accentText: 'text-cyan-700 dark:text-cyan-400',
    accentSoft: 'bg-cyan-50 dark:bg-cyan-950/45 border-cyan-200 dark:border-cyan-800/70',
    accentRing: 'ring-cyan-500/30',
    avatarBg: 'bg-slate-900 dark:bg-cyan-600 text-white',
  },
};

const STORAGE_KEY = 'mdmkt_omnichannel_chatbot_v1';

function minutesAgoISO(mins: number): string {
  return new Date(Date.now() - mins * 60_000).toISOString();
}

function buildDefaultWebhookUrl(channel: ChatbotChannelId): string {
  const pathSuffix =
    channel === 'whatsapp' ? '/api/whatsapp/webhook' : `/api/webhooks/chatbot/${channel}`;
  if (typeof window !== 'undefined' && window.location?.origin) {
    return `${window.location.origin}${pathSuffix}`;
  }
  return `https://app.retail-dashboard.local${pathSuffix}`;
}

function createDefaultKnowledgeBase(channel: ChatbotChannelId): ChannelKnowledgeBase {
  const personaMap: Record<ChatbotChannelId, string> = {
    whatsapp:
      'CS Resmi WhatsApp yang ramah, sopan, hangat, dan informatif. Selalu sapa pelanggan dengan "Kak", berikan info harga/stok secara jelas, dan bantu arahkan ke cabang terdekat.',
    instagram:
      'Admin Instagram DM yang bersahabat, ringkas, responsif, dan paham produk unggulan serta promo katalog terbaru.',
    facebook:
      'Admin Facebook Messenger yang sopan, sabar, dan membantu menjawab pertanyaan produk, jam buka outlet, serta program member keluarga.',
    tiktok:
      'Admin TikTok Chat yang cepat tanggap, energik, ramah, dan sigap menjelaskan stok produk viral, promo live, serta ketentuan pengiriman.',
  };

  return {
    persona: personaMap[channel],
    stockAndPriceInfo:
      'Produk unggulan tersedia di seluruh cabang: Kurma Sukkari 1 Kg (Rp 78.000), Kurma Ajwa Premium 500 Gr (Rp 125.000), Minyak Zaitun EV 250 Ml (Rp 109.910), Madu Hutan Murni 500 Ml (Rp 95.000), Kacang Almond Panggang 250 Gr (Rp 62.500). Stok diperbarui setiap pagi.',
    activePromos:
      'Promo Minggu Ini: Diskon 10% khusus Member untuk pembelian Kurma & Madu minimal Rp 150.000, Bundling Hemat Keluarga potongan Rp 15.000, serta Cashback Poin Member 2x setiap akhir pekan.',
    branchLocations:
      'Cabang Aktif: Outlet Ngagel (Surabaya), Outlet Jemursari (Surabaya), Outlet Nyamplungan (Surabaya), Outlet Kemang (Jakarta Selatan), Outlet Dago (Bandung). Jam operasional setiap hari 08.00 – 21.00 WIB.',
    returnPolicy:
      'Garansi retur/tukar produk maksimal 3 hari sejak tanggal pembelian dengan membawa struk asli serta foto/video unboxing jika produk rusak, bocor, atau salah kirim. Kasus komplain, retur, dan refund wajib dieskalasi ke Admin CS manusia.',
  };
}

function createInitialChannels(): Record<ChatbotChannelId, ChannelState> {
  return {
    whatsapp: {
      channel: 'whatsapp',
      aiAutoPilot: true,
      selectedConversationId: 'wa-conv-1',
      settings: {
        webhookUrl: buildDefaultWebhookUrl('whatsapp'),
        apiToken: '',
        accountId: 'WA-BIZ-628119002400',
        webhookConnected: true,
        knowledgeBase: createDefaultKnowledgeBase('whatsapp'),
      },
      conversations: [
        {
          id: 'wa-conv-1',
          channel: 'whatsapp',
          customerName: 'Ibu Rina Kartika',
          customerHandle: '+62 812-3456-7890',
          memberBadge: 'Member Gold',
          status: 'ai-auto',
          unreadCount: 1,
          lastMessageAtISO: minutesAgoISO(4),
          messages: [
            {
              id: 'wa-m-1',
              sender: 'customer',
              text: 'Assalamualaikum Kak, mau tanya Kurma Ajwa Premium 500gr ready di Outlet Ngagel? Harganya berapa ya?',
              timestampISO: minutesAgoISO(6),
            },
            {
              id: 'wa-m-2',
              sender: 'ai',
              text: 'Waalaikumsalam Kak Rina! Kurma Ajwa Premium 500 Gr tersedia dengan harga Rp 125.000 dan ready di Outlet Ngagel (buka 08.00–21.00 WIB). Sebagai Member Gold, Kakak juga berhak diskon 10% untuk pembelanjaan Kurma & Madu min. Rp 150.000 minggu ini. Mau kami bantu sisihkan stoknya, Kak?',
              timestampISO: minutesAgoISO(5),
            },
            {
              id: 'wa-m-3',
              sender: 'customer',
              text: 'Boleh Kak, kalau beli 2 box jadinya kena diskon 10% ya? Sekalian tanya Minyak Zaitun 250ml ada?',
              timestampISO: minutesAgoISO(4),
            },
          ],
        },
        {
          id: 'wa-conv-2',
          channel: 'whatsapp',
          customerName: 'Bapak Arif Hidayat',
          customerHandle: '+62 857-8821-4410',
          status: 'needs-cs',
          unreadCount: 2,
          lastMessageAtISO: minutesAgoISO(14),
          escalationReason: 'Komplain kemasan bocor & minta tukar barang',
          messages: [
            {
              id: 'wa-m-4',
              sender: 'customer',
              text: 'Halo admin, saya baru beli Madu Hutan 500ml di Outlet Jemursari kemarin tapi tutup segelnya rembes/bocor. Bisa minta tukar dengan admin langsung?',
              timestampISO: minutesAgoISO(16),
            },
            {
              id: 'wa-m-5',
              sender: 'ai',
              text: 'Mohon maaf sekali atas ketidaknyamanannya, Pak Arif. Untuk keluhan produk rembes/bocor, percakapan ini langsung kami teruskan ke Admin CS manusia agar segera dibantu proses tukar barang (garansi retur H+3). Mohon berkenan melampirkan foto struk dan kondisi botol ya, Pak.',
              timestampISO: minutesAgoISO(15),
            },
            {
              id: 'wa-m-6',
              sender: 'system',
              text: 'Eskalasi otomatis ke Admin CS · Alasan: Komplain kemasan bocor & minta tukar barang',
              timestampISO: minutesAgoISO(15),
            },
            {
              id: 'wa-m-7',
              sender: 'customer',
              text: 'Struknya masih ada nomor INV-2611-0842. Ditunggu konfirmasi admin ya.',
              timestampISO: minutesAgoISO(14),
            },
          ],
        },
        {
          id: 'wa-conv-3',
          channel: 'whatsapp',
          customerName: 'Nadia Kusuma',
          customerHandle: '+62 811-2904-5521',
          memberBadge: 'Member Silver',
          status: 'resolved',
          unreadCount: 0,
          lastMessageAtISO: minutesAgoISO(62),
          messages: [
            {
              id: 'wa-m-8',
              sender: 'customer',
              text: 'Jam buka Outlet Dago Bandung hari Minggu sampai jam berapa Kak?',
              timestampISO: minutesAgoISO(65),
            },
            {
              id: 'wa-m-9',
              sender: 'ai',
              text: 'Halo Kak Nadia! Outlet Dago Bandung buka setiap hari termasuk hari Minggu mulai pukul 08.00 sampai 21.00 WIB. Ditunggu kunjungannya ya, Kak!',
              timestampISO: minutesAgoISO(64),
            },
            {
              id: 'wa-m-10',
              sender: 'customer',
              text: 'Sip terima kasih infonya Kak!',
              timestampISO: minutesAgoISO(62),
            },
          ],
        },
      ],
    },

    instagram: {
      channel: 'instagram',
      aiAutoPilot: true,
      selectedConversationId: 'ig-conv-1',
      settings: {
        webhookUrl: buildDefaultWebhookUrl('instagram'),
        apiToken: '',
        accountId: 'IG-BIZ-178414092817',
        webhookConnected: true,
        knowledgeBase: createDefaultKnowledgeBase('instagram'),
      },
      conversations: [
        {
          id: 'ig-conv-1',
          channel: 'instagram',
          customerName: 'Nadia Rahmawati',
          customerHandle: '@nadia.rahmawati',
          memberBadge: 'Member Gold',
          status: 'ai-auto',
          unreadCount: 1,
          lastMessageAtISO: minutesAgoISO(8),
          messages: [
            {
              id: 'ig-m-1',
              sender: 'customer',
              text: 'Kak yang di story tadi bundling hemat keluarga isinya apa aja ya? Promo sampai kapan?',
              timestampISO: minutesAgoISO(8),
            },
          ],
        },
        {
          id: 'ig-conv-2',
          channel: 'instagram',
          customerName: 'Bima Pratama',
          customerHandle: '@bima_pratama99',
          status: 'needs-cs',
          unreadCount: 1,
          lastMessageAtISO: minutesAgoISO(29),
          escalationReason: 'Salah kirim varian produk',
          messages: [
            {
              id: 'ig-m-2',
              sender: 'customer',
              text: 'Min aku pesan Kurma Sukkari tapi yang sampai kurma jenis lain, tolong sambungkan ke admin CS ya buat penukaran.',
              timestampISO: minutesAgoISO(30),
            },
            {
              id: 'ig-m-3',
              sender: 'ai',
              text: 'Halo Kak Bima, mohon maaf atas ketidaksesuaian produk yang diterima. Chat ini sudah kami eskalasi ke Admin CS agar segera dibantu penukaran. Boleh bantu kirimkan nomor pesanan & foto paketnya ya Kak?',
              timestampISO: minutesAgoISO(29),
            },
            {
              id: 'ig-m-4',
              sender: 'system',
              text: 'Eskalasi otomatis ke Admin CS · Alasan: Salah kirim varian produk',
              timestampISO: minutesAgoISO(29),
            },
          ],
        },
      ],
    },

    facebook: {
      channel: 'facebook',
      aiAutoPilot: true,
      selectedConversationId: 'fb-conv-1',
      settings: {
        webhookUrl: buildDefaultWebhookUrl('facebook'),
        apiToken: '',
        accountId: 'FB-PAGE-1094827165',
        webhookConnected: true,
        knowledgeBase: createDefaultKnowledgeBase('facebook'),
      },
      conversations: [
        {
          id: 'fb-conv-1',
          channel: 'facebook',
          customerName: 'Dewi Kartika Sari',
          customerHandle: 'Dewi Kartika Sari (Messenger)',
          status: 'ai-auto',
          unreadCount: 1,
          lastMessageAtISO: minutesAgoISO(11),
          messages: [
            {
              id: 'fb-m-1',
              sender: 'customer',
              text: 'Selamat siang, apakah di cabang Jakarta (Kemang) tersedia Kacang Almond Panggang dan ada promo member akhir pekan?',
              timestampISO: minutesAgoISO(11),
            },
          ],
        },
        {
          id: 'fb-conv-2',
          channel: 'facebook',
          customerName: 'Hendra Wijaya',
          customerHandle: 'Hendra Wijaya (Messenger)',
          status: 'resolved',
          unreadCount: 0,
          lastMessageAtISO: minutesAgoISO(95),
          messages: [
            {
              id: 'fb-m-2',
              sender: 'customer',
              text: 'Lokasi cabang Surabaya di mana saja ya?',
              timestampISO: minutesAgoISO(98),
            },
            {
              id: 'fb-m-3',
              sender: 'cs',
              text: 'Halo Pak Hendra, di Surabaya kami hadir di Outlet Ngagel, Outlet Jemursari, dan Outlet Nyamplungan. Buka setiap hari pukul 08.00–21.00 WIB.',
              timestampISO: minutesAgoISO(95),
            },
          ],
        },
      ],
    },

    tiktok: {
      channel: 'tiktok',
      aiAutoPilot: true,
      selectedConversationId: 'tt-conv-1',
      settings: {
        webhookUrl: buildDefaultWebhookUrl('tiktok'),
        apiToken: '',
        accountId: 'TT-SHOP-749201844',
        webhookConnected: true,
        knowledgeBase: createDefaultKnowledgeBase('tiktok'),
      },
      conversations: [
        {
          id: 'tt-conv-1',
          channel: 'tiktok',
          customerName: 'Farah Daily',
          customerHandle: '@farah.dailyhaul',
          status: 'ai-auto',
          unreadCount: 1,
          lastMessageAtISO: minutesAgoISO(5),
          messages: [
            {
              id: 'tt-m-1',
              sender: 'customer',
              text: 'Kak keranjang kuning Kurma Sukkari 1kg masih ready? Bisa kirim hari ini gak?',
              timestampISO: minutesAgoISO(5),
            },
          ],
        },
        {
          id: 'tt-conv-2',
          channel: 'tiktok',
          customerName: 'Dimas Katalog',
          customerHandle: '@dimas.katalog',
          status: 'needs-cs',
          unreadCount: 1,
          lastMessageAtISO: minutesAgoISO(22),
          escalationReason: 'Kendala pembayaran & permintaan refund',
          messages: [
            {
              id: 'tt-m-2',
              sender: 'customer',
              text: 'Min tolong bantu cek dong, pembayaran QRIS saya terpotong 2x saat checkout. Saya mau bicara sama CS manusia untuk refund.',
              timestampISO: minutesAgoISO(23),
            },
            {
              id: 'tt-m-3',
              sender: 'ai',
              text: 'Halo Kak Dimas, mohon maaf atas kendala pembayaran ganda tersebut. Tim Admin CS kami segera mengambil alih chat ini untuk verifikasi dan proses refund ya Kak. Mohon siapkan bukti transaksi QRIS-nya.',
              timestampISO: minutesAgoISO(22),
            },
            {
              id: 'tt-m-4',
              sender: 'system',
              text: 'Eskalasi otomatis ke Admin CS · Alasan: Kendala pembayaran & permintaan refund',
              timestampISO: minutesAgoISO(22),
            },
          ],
        },
      ],
    },
  };
}

interface IncomingSimTemplate {
  customerName: string;
  customerHandle: string;
  memberBadge?: string;
  text: string;
}

const INCOMING_SIM_POOL: Record<ChatbotChannelId, IncomingSimTemplate[]> = {
  whatsapp: [
    {
      customerName: 'Siti Rahayu',
      customerHandle: '+62 813-9901-2244',
      memberBadge: 'Member Gold',
      text: 'Halo Kak, mau cek stok & harga Kurma Sukkari 1 Kg dan Madu Hutan Murni hari ini berapa ya?',
    },
    {
      customerName: 'Fajar Nugroho',
      customerHandle: '+62 821-4470-1182',
      text: 'Siang Kak, ada promo hari ini untuk pembelian bundling keluarga?',
    },
    {
      customerName: 'Lestari Putri',
      customerHandle: '+62 856-7712-9033',
      text: 'Kak paket pesanan saya barusan sampai tapi toplesnya pecah dan barang rusak. Saya minta komplain & bicara sama admin CS ya!',
    },
  ],
  instagram: [
    {
      customerName: 'Rizka Amalia',
      customerHandle: '@rizka.hijabstyle',
      text: 'Hai min! Minyak Zaitun EV 250ml harganya berapa ya & ada promo member gak hari ini?',
    },
    {
      customerName: 'Andi Saputra',
      customerHandle: '@andi_saputra.id',
      text: 'Min barang yang aku terima kemarin penyok & segel rusak, mau retur dan minta admin CS handle dong.',
    },
    {
      customerName: 'Clara Oktavia',
      customerHandle: '@clara.oktavia',
      text: 'Cabang Bandung alamatnya di mana min? Buka sampai jam berapa?',
    },
  ],
  facebook: [
    {
      customerName: 'Yusuf Ramadhan',
      customerHandle: 'Yusuf Ramadhan (Messenger)',
      text: 'Assalamualaikum admin, mau tanya harga Kurma Ajwa 500gr dan apakah ada promo akhir pekan?',
    },
    {
      customerName: 'Siti Aminah',
      customerHandle: 'Siti Aminah (Messenger)',
      text: 'Admin saya beli 3 pcs tapi di dalam paket kurang 1 item. Tolong sambungkan ke CS manusia untuk komplain.',
    },
  ],
  tiktok: [
    {
      customerName: 'Putri Shop',
      customerHandle: '@putri.ramadan_shop',
      text: 'Kak spill harga & stok Kacang Almond Panggang dong, ada promo hari ini gak?',
    },
    {
      customerName: 'Raka Pratama',
      customerHandle: '@raka.vlogs',
      text: 'Min paket dari live kemarin bocor/rusak pas dibuka, aku mau komplain retur langsung ke admin!',
    },
  ],
};

interface MemberLookupEntry {
  name: string;
  phone: string;
  tier: string;
  code: string;
}

interface ServerWaConv {
  phone: string;
  customer_name: string;
  member_tier: string;
  status: 'ai_auto' | 'needs_cs' | 'resolved';
  ai_autopilot: boolean;
  unread_count: number;
  last_message: string;
  last_message_at: string;
}

interface ServerWaMsg {
  id: number;
  wa_message_id: string | null;
  phone: string;
  sender_type: 'customer' | 'ai' | 'cs';
  message_text: string;
  delivery_status: 'sent' | 'delivered' | 'read' | 'failed';
  created_at: string;
}

interface ServerWaSettings {
  id: number;
  bot_name: string;
  persona_prompt: string;
  knowledge_base: string;
  escalation_keywords: string;
  global_autopilot: boolean;
}

function mapWaStatusToUi(s: string): ConversationStatus {
  if (s === 'needs_cs') return 'needs-cs';
  if (s === 'resolved') return 'resolved';
  return 'ai-auto';
}

function mapUiStatusToWa(s: ConversationStatus): 'ai_auto' | 'needs_cs' | 'resolved' {
  if (s === 'needs-cs') return 'needs_cs';
  if (s === 'resolved') return 'resolved';
  return 'ai_auto';
}

function formatWaPhoneDisplay(phone: string): string {
  const digits = phone.replace(/\D/g, '');
  if (!digits) return phone;
  return digits.startsWith('+') ? digits : `+${digits}`;
}

function mapServerMessagesToUi(msgs: ServerWaMsg[]): ChatbotMessage[] {
  return msgs.map((m) => ({
    id: `wa-db-${m.id}`,
    sender: m.sender_type,
    text: m.message_text,
    timestampISO: m.created_at,
    deliveryStatus: m.delivery_status,
  }));
}

function parseCombinedKnowledgeBase(rawKb: string, fallback: ChannelKnowledgeBase): ChannelKnowledgeBase {
  if (!rawKb.trim()) return fallback;
  const extract = (header: string): string => {
    const regex = new RegExp(`\\[${header}\\]\\s*([\\s\\S]*?)(?=\\n\\[|$)`, 'i');
    const match = rawKb.match(regex);
    return match ? match[1].trim() : '';
  };
  const stockAndPriceInfo = extract('Info Stok & Harga');
  const activePromos = extract('Promo Berjalan');
  const branchLocations = extract('Lokasi Cabang & Jam Operasional');
  const returnPolicy = extract('Aturan Retur');
  if (!stockAndPriceInfo && !activePromos && !branchLocations && !returnPolicy) {
    return { ...fallback, stockAndPriceInfo: rawKb.trim() };
  }
  return {
    persona: fallback.persona,
    stockAndPriceInfo: stockAndPriceInfo || fallback.stockAndPriceInfo,
    activePromos: activePromos || fallback.activePromos,
    branchLocations: branchLocations || fallback.branchLocations,
    returnPolicy: returnPolicy || fallback.returnPolicy,
  };
}

function combineKnowledgeBaseText(kb: ChannelKnowledgeBase): string {
  return [
    `[Info Stok & Harga]\n${kb.stockAndPriceInfo.trim()}`,
    `[Promo Berjalan]\n${kb.activePromos.trim()}`,
    `[Lokasi Cabang & Jam Operasional]\n${kb.branchLocations.trim()}`,
    `[Aturan Retur]\n${kb.returnPolicy.trim()}`,
  ].join('\n\n');
}

interface ChatbotContextValue {
  channels: Record<ChatbotChannelId, ChannelState>;
  waMetaStatus: WhatsAppMetaStatus;
  channelBadgeCounts: Record<ChatbotChannelId, number>;
  totalChatbotBadgeCount: number;
  aiBusyConvIds: Record<string, boolean>;
  suggestBusyConvIds: Record<string, boolean>;
  refreshWhatsAppFromServer: () => Promise<void>;
  selectConversation: (channel: ChatbotChannelId, convId: string) => void;
  toggleChannelAutoPilot: (channel: ChatbotChannelId, nextVal?: boolean) => void;
  setConversationStatus: (
    channel: ChatbotChannelId,
    convId: string,
    status: ConversationStatus
  ) => void;
  updateChannelSettings: (
    channel: ChatbotChannelId,
    patch: Partial<ChannelSettings> & {
      knowledgeBase?: Partial<ChannelKnowledgeBase>;
      botName?: string;
      escalationKeywords?: string;
    }
  ) => void;
  sendCsMessage: (channel: ChatbotChannelId, convId: string, text: string) => void;
  simulateIncomingConversation: (channel: ChatbotChannelId) => Promise<void>;
  simulateCustomerMessageInThread: (
    channel: ChatbotChannelId,
    convId: string,
    text: string
  ) => Promise<void>;
  requestAiSuggestedReply: (channel: ChatbotChannelId, convId: string) => Promise<string | null>;
  resolveMemberStatus: (customerName: string, customerHandle: string, fallbackBadge?: string) => string;
  buildCatalogSyncText: () => string;
  buildBranchesSyncText: () => string;
}

const ChatbotContext = createContext<ChatbotContextValue | undefined>(undefined);

function loadPersistedChannels(): Record<ChatbotChannelId, ChannelState> {
  const defaults = createInitialChannels();
  if (typeof window === 'undefined') return defaults;
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) return defaults;
    const parsed = JSON.parse(raw) as Partial<Record<ChatbotChannelId, ChannelState>>;
    const ids: ChatbotChannelId[] = ['whatsapp', 'instagram', 'facebook', 'tiktok'];
    const merged = { ...defaults };
    for (const id of ids) {
      const saved = parsed[id];
      if (saved && Array.isArray(saved.conversations) && saved.settings) {
        merged[id] = {
          channel: id,
          aiAutoPilot: typeof saved.aiAutoPilot === 'boolean' ? saved.aiAutoPilot : defaults[id].aiAutoPilot,
          selectedConversationId:
            saved.selectedConversationId ?? saved.conversations[0]?.id ?? null,
          conversations: saved.conversations,
          settings: {
            ...defaults[id].settings,
            ...saved.settings,
            knowledgeBase: {
              ...defaults[id].settings.knowledgeBase,
              ...(saved.settings.knowledgeBase ?? {}),
            },
          },
        };
      }
    }
    return merged;
  } catch {
    return defaults;
  }
}

export const ChatbotProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const { products, branches, currentUser, pushToast } = useRetailStore();
  const [channels, setChannels] = useState<Record<ChatbotChannelId, ChannelState>>(() =>
    loadPersistedChannels()
  );
  const [waMetaStatus, setWaMetaStatus] = useState<WhatsAppMetaStatus>({
    loaded: false,
    metaApiConfigured: false,
    phoneNumberId: '',
    apiVersion: 'v21.0',
    webhookPath: '/api/whatsapp/webhook',
    verifyToken: '',
    storageMode: 'local-disk',
    botName: 'AI CS WhatsApp',
    escalationKeywords: 'komplain,rusak,refund,retur,bocor,pecah,salah kirim,admin,manusia',
  });
  const [aiBusyConvIds, setAiBusyConvIds] = useState<Record<string, boolean>>({});
  const [suggestBusyConvIds, setSuggestBusyConvIds] = useState<Record<string, boolean>>({});
  const [simCounters, setSimCounters] = useState<Record<ChatbotChannelId, number>>({
    whatsapp: 0,
    instagram: 0,
    facebook: 0,
    tiktok: 0,
  });
  const [memberIndex, setMemberIndex] = useState<MemberLookupEntry[]>([]);
  const waRefreshInFlightRef = useRef(false);

  // Persist non-WhatsApp channels & fallback snapshot to localStorage cleanly
  useEffect(() => {
    try {
      window.localStorage.setItem(STORAGE_KEY, JSON.stringify(channels));
    } catch {
      // Ignore storage quota errors cleanly
    }
  }, [channels]);

  const fetchWhatsAppMessagesForPhone = useCallback(async (phone: string) => {
    if (!phone) return;
    const res = await apiFetch<{
      phone: string;
      conversation?: ServerWaConv | null;
      messages?: ServerWaMsg[];
    }>(`/api/whatsapp/messages/${encodeURIComponent(phone)}`, { silent: true });
    if (!res.ok || !res.data || !Array.isArray(res.data.messages)) return;

    const uiMsgs = mapServerMessagesToUi(res.data.messages);
    setChannels((prev) => {
      const wa = prev.whatsapp;
      return {
        ...prev,
        whatsapp: {
          ...wa,
          conversations: wa.conversations.map((c) =>
            c.id === phone
              ? {
                  ...c,
                  unreadCount: 0,
                  messages: uiMsgs,
                }
              : c
          ),
        },
      };
    });
  }, []);

  const refreshWhatsAppFromServer = useCallback(async () => {
    if (!currentUser || waRefreshInFlightRef.current) return;
    waRefreshInFlightRef.current = true;
    try {
      const [convRes, settingsRes] = await Promise.all([
        apiFetch<{
          conversations?: ServerWaConv[];
          globalAutopilot?: boolean;
          metaApiConfigured?: boolean;
          apiVersion?: string;
          phoneNumberId?: string;
          storageMode?: 'postgres' | 'local-disk';
        }>('/api/whatsapp/conversations', { silent: true }),
        apiFetch<{
          settings?: ServerWaSettings;
          meta?: {
            metaApiConfigured?: boolean;
            phoneNumberId?: string;
            apiVersion?: string;
            webhookPath?: string;
            verifyToken?: string;
            storageMode?: 'postgres' | 'local-disk';
          };
        }>('/api/whatsapp/settings', { silent: true }),
      ]);

      if (settingsRes.ok && settingsRes.data) {
        const s = settingsRes.data.settings;
        const m = settingsRes.data.meta;
        setWaMetaStatus((prev) => ({
          loaded: true,
          metaApiConfigured: Boolean(m?.metaApiConfigured),
          phoneNumberId: m?.phoneNumberId || '',
          apiVersion: m?.apiVersion || 'v21.0',
          webhookPath: m?.webhookPath || '/api/whatsapp/webhook',
          verifyToken: m?.verifyToken || '',
          storageMode: m?.storageMode === 'postgres' ? 'postgres' : 'local-disk',
          botName: s?.bot_name || prev.botName,
          escalationKeywords: s?.escalation_keywords || prev.escalationKeywords,
        }));

        if (s) {
          setChannels((prev) => {
            const wa = prev.whatsapp;
            const parsedKb = parseCombinedKnowledgeBase(
              s.knowledge_base,
              wa.settings.knowledgeBase
            );
            return {
              ...prev,
              whatsapp: {
                ...wa,
                aiAutoPilot: Boolean(s.global_autopilot),
                settings: {
                  ...wa.settings,
                  webhookUrl: buildDefaultWebhookUrl('whatsapp'),
                  accountId: m?.phoneNumberId || wa.settings.accountId,
                  webhookConnected: Boolean(m?.metaApiConfigured),
                  knowledgeBase: {
                    ...parsedKb,
                    persona: s.persona_prompt || parsedKb.persona,
                  },
                },
              },
            };
          });
        }
      }

      if (convRes.ok && convRes.data && Array.isArray(convRes.data.conversations)) {
        const serverConvs = convRes.data.conversations;
        let phoneToLoadMessages: string | null = null;

        setChannels((prev) => {
          const wa = prev.whatsapp;
          const existingById = new Map(wa.conversations.map((c) => [c.id, c]));
          const mapped: ChatbotConversation[] = serverConvs.map((sc) => {
            const prevConv = existingById.get(sc.phone);
            return {
              id: sc.phone,
              channel: 'whatsapp',
              customerName: sc.customer_name || formatWaPhoneDisplay(sc.phone),
              customerHandle: formatWaPhoneDisplay(sc.phone),
              memberBadge: sc.member_tier || prevConv?.memberBadge,
              status: mapWaStatusToUi(sc.status),
              unreadCount: sc.unread_count,
              lastMessageAtISO: sc.last_message_at,
              messages:
                prevConv && prevConv.messages.length > 0
                  ? prevConv.messages
                  : sc.last_message
                    ? [
                        {
                          id: `wa-preview-${sc.phone}`,
                          sender: 'customer',
                          text: sc.last_message,
                          timestampISO: sc.last_message_at,
                        },
                      ]
                    : [],
            };
          });

          const nextSelected =
            wa.selectedConversationId && mapped.some((m) => m.id === wa.selectedConversationId)
              ? wa.selectedConversationId
              : mapped[0]?.id ?? null;

          phoneToLoadMessages = nextSelected;

          return {
            ...prev,
            whatsapp: {
              ...wa,
              selectedConversationId: nextSelected,
              conversations: mapped,
            },
          };
        });

        if (phoneToLoadMessages) {
          await fetchWhatsAppMessagesForPhone(phoneToLoadMessages);
        }
      }
    } finally {
      waRefreshInFlightRef.current = false;
    }
  }, [currentUser, fetchWhatsAppMessagesForPhone]);

  // Initial load & live 30s silent sync from PostgreSQL / Meta Webhook backend
  useEffect(() => {
    if (!currentUser) return;
    void refreshWhatsAppFromServer();
    const timer = window.setInterval(() => {
      if (document.visibilityState === 'visible') {
        void refreshWhatsAppFromServer();
      }
    }, 30000);
    return () => window.clearInterval(timer);
  }, [currentUser, refreshWhatsAppFromServer]);

  // Load Master Member dataset for automatic member badge matching
  useEffect(() => {
    const syncMemberIndex = () => {
      const dataset = readStoredMasterDataset('master-member');
      if (!dataset || !Array.isArray(dataset.rows)) return;
      const entries: MemberLookupEntry[] = [];
      for (const row of dataset.rows.slice(0, 5000)) {
        const vals = Object.entries(row);
        let name = '';
        let phone = '';
        let tier = '';
        let code = '';
        for (const [k, v] of vals) {
          const lk = k.toLowerCase();
          const sv = String(v ?? '').trim();
          if (!sv) continue;
          if (!name && (lk.includes('nama') || lk.includes('name') || lk.includes('member'))) {
            name = sv;
          } else if (
            !phone &&
            (lk.includes('hp') || lk.includes('telp') || lk.includes('phone') || lk.includes('wa'))
          ) {
            phone = sv;
          } else if (
            !tier &&
            (lk.includes('tier') || lk.includes('level') || lk.includes('kelas') || lk.includes('grade'))
          ) {
            tier = sv;
          } else if (
            !code &&
            (lk.includes('id') || lk.includes('kode') || lk.includes('code') || lk.includes('no'))
          ) {
            code = sv;
          }
        }
        if (name || phone) {
          entries.push({ name, phone, tier: tier || 'Member', code });
        }
      }
      setMemberIndex(entries);
    };

    syncMemberIndex();
    const handler = () => syncMemberIndex();
    window.addEventListener('mdmkt:master-dataset-updated', handler);
    return () => {
      window.removeEventListener('mdmkt:master-dataset-updated', handler);
    };
  }, []);

  const resolveMemberStatus = useCallback(
    (customerName: string, customerHandle: string, fallbackBadge?: string): string => {
      const cleanName = customerName.toLowerCase().replace(/^(ibu|bapak|pak|bu|kak)\s+/i, '').trim();
      const digits = customerHandle.replace(/\D/g, '');
      const last8 = digits.length >= 8 ? digits.slice(-8) : '';

      for (const m of memberIndex) {
        const mDigits = m.phone.replace(/\D/g, '');
        if (last8 && mDigits.endsWith(last8)) {
          return `${m.tier}${m.code ? ` · ${m.code}` : ''}`;
        }
        if (cleanName.length >= 4 && m.name.toLowerCase().includes(cleanName)) {
          return `${m.tier}${m.code ? ` · ${m.code}` : ''}`;
        }
      }
      return fallbackBadge || '';
    },
    [memberIndex]
  );

  const buildCatalogSyncText = useCallback(() => {
    const activeProds = products
      .filter((p) => p.status !== 'Inactive' && (p.sellPrice > 0 || p.costPrice > 0))
      .slice(0, 25);
    if (activeProds.length === 0) {
      return 'Belum ada produk aktif di Master Produk.';
    }
    return activeProds
      .map(
        (p) =>
          `- ${p.name} (SKU ${p.sku || p.itemCode}): Harga ${p.sellPrice > 0 ? formatIDR(p.sellPrice) : 'hubungi cabang'} | Kategori ${p.category}`
      )
      .join('\n');
  }, [products]);

  const buildBranchesSyncText = useCallback(() => {
    const activeBranches = branches.filter((b) => b.status === 'aktif' && b.category !== 'Warehouse');
    if (activeBranches.length === 0) {
      return 'Cabang resmi buka setiap hari pukul 08.00 – 21.00 WIB.';
    }
    return activeBranches
      .map((b) => `- ${b.name} (${b.city}) · Jam operasional 08.00 – 21.00 WIB`)
      .join('\n');
  }, [branches]);

  const channelBadgeCounts = useMemo<Record<ChatbotChannelId, number>>(() => {
    const countFor = (ch: ChatbotChannelId) =>
      channels[ch].conversations.reduce((acc, conv) => {
        if (conv.status === 'resolved') return acc;
        if (conv.status === 'needs-cs') return acc + Math.max(1, conv.unreadCount);
        return acc + conv.unreadCount;
      }, 0);
    return {
      whatsapp: countFor('whatsapp'),
      instagram: countFor('instagram'),
      facebook: countFor('facebook'),
      tiktok: countFor('tiktok'),
    };
  }, [channels]);

  const totalChatbotBadgeCount = useMemo(
    () =>
      channelBadgeCounts.whatsapp +
      channelBadgeCounts.instagram +
      channelBadgeCounts.facebook +
      channelBadgeCounts.tiktok,
    [channelBadgeCounts]
  );

  const selectConversation = useCallback(
    (channel: ChatbotChannelId, convId: string) => {
      setChannels((prev) => {
        const ch = prev[channel];
        return {
          ...prev,
          [channel]: {
            ...ch,
            selectedConversationId: convId,
            conversations: ch.conversations.map((c) =>
              c.id === convId ? { ...c, unreadCount: 0 } : c
            ),
          },
        };
      });
      if (channel === 'whatsapp') {
        void fetchWhatsAppMessagesForPhone(convId);
      }
    },
    [fetchWhatsAppMessagesForPhone]
  );

  const toggleChannelAutoPilot = useCallback(
    (channel: ChatbotChannelId, nextVal?: boolean) => {
      let resolvedValue = true;
      setChannels((prev) => {
        const ch = prev[channel];
        const value = typeof nextVal === 'boolean' ? nextVal : !ch.aiAutoPilot;
        resolvedValue = value;
        return {
          ...prev,
          [channel]: {
            ...ch,
            aiAutoPilot: value,
          },
        };
      });
      if (channel === 'whatsapp') {
        void apiFetch('/api/whatsapp/settings', {
          method: 'PUT',
          body: JSON.stringify({ global_autopilot: resolvedValue }),
          silent: true,
        });
      }
    },
    []
  );

  const setConversationStatus = useCallback(
    (channel: ChatbotChannelId, convId: string, status: ConversationStatus) => {
      const now = new Date().toISOString();
      const label =
        status === 'ai-auto'
          ? 'Mode dialihkan ke AI Auto-Pilot'
          : status === 'needs-cs'
            ? 'Percakapan diambil alih oleh Admin CS (Takeover CS)'
            : 'Percakapan ditandai Selesai oleh Admin CS';

      setChannels((prev) => {
        const ch = prev[channel];
        return {
          ...prev,
          [channel]: {
            ...ch,
            conversations: ch.conversations.map((c) => {
              if (c.id !== convId) return c;
              return {
                ...c,
                status,
                unreadCount: status === 'resolved' ? 0 : c.unreadCount,
                escalationReason: status === 'ai-auto' ? undefined : c.escalationReason,
                messages: [
                  ...c.messages,
                  {
                    id: `sys-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
                    sender: 'system',
                    text: label,
                    timestampISO: now,
                  },
                ],
              };
            }),
          },
        };
      });

      if (channel === 'whatsapp') {
        void apiFetch(`/api/whatsapp/conversations/${encodeURIComponent(convId)}`, {
          method: 'PATCH',
          body: JSON.stringify({
            status: mapUiStatusToWa(status),
            ai_autopilot: status === 'ai-auto',
            resetUnread: status === 'resolved',
          }),
          silent: true,
        });
      }
    },
    []
  );

  const updateChannelSettings = useCallback(
    (
      channel: ChatbotChannelId,
      patch: Partial<ChannelSettings> & {
        knowledgeBase?: Partial<ChannelKnowledgeBase>;
        botName?: string;
        escalationKeywords?: string;
      }
    ) => {
      const currentWaKb = channels.whatsapp.settings.knowledgeBase;
      const mergedWaKb: ChannelKnowledgeBase = {
        ...currentWaKb,
        ...(patch.knowledgeBase ?? {}),
      };

      setChannels((prev) => {
        const ch = prev[channel];
        return {
          ...prev,
          [channel]: {
            ...ch,
            settings: {
              ...ch.settings,
              ...patch,
              knowledgeBase: {
                ...ch.settings.knowledgeBase,
                ...(patch.knowledgeBase ?? {}),
              },
            },
          },
        };
      });

      if (channel === 'whatsapp') {
        const nextBotName = patch.botName?.trim() || waMetaStatus.botName;
        const nextKeywords =
          typeof patch.escalationKeywords === 'string'
            ? patch.escalationKeywords.trim()
            : waMetaStatus.escalationKeywords;

        setWaMetaStatus((prev) => ({
          ...prev,
          botName: nextBotName,
          escalationKeywords: nextKeywords,
        }));

        void apiFetch('/api/whatsapp/settings', {
          method: 'PUT',
          body: JSON.stringify({
            bot_name: nextBotName,
            persona_prompt: mergedWaKb.persona,
            knowledge_base: combineKnowledgeBaseText(mergedWaKb),
            escalation_keywords: nextKeywords,
            global_autopilot: channels.whatsapp.aiAutoPilot,
          }),
        }).then((res) => {
          if (res.ok) {
            pushToast('Pengaturan & Knowledge Base WhatsApp berhasil disimpan ke database');
          } else {
            pushToast(res.error || 'Gagal menyimpan pengaturan WhatsApp ke server', 'warning');
          }
        });
        return;
      }

      pushToast(`Pengaturan & Knowledge Base ${CHATBOT_CHANNELS[channel].name} berhasil disimpan`);
    },
    [channels.whatsapp.settings.knowledgeBase, channels.whatsapp.aiAutoPilot, waMetaStatus.botName, waMetaStatus.escalationKeywords, pushToast]
  );

  const sendCsMessage = useCallback(
    (channel: ChatbotChannelId, convId: string, text: string) => {
      const clean = text.trim();
      if (!clean) return;
      const now = new Date().toISOString();
      const tempId = `cs-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      const targetConv = channels[channel].conversations.find((c) => c.id === convId);

      setChannels((prev) => {
        const ch = prev[channel];
        const updated = ch.conversations.map((c) => {
          if (c.id !== convId) return c;
          const nextStatus: ConversationStatus =
            c.status === 'resolved' ? 'needs-cs' : c.status === 'ai-auto' ? 'needs-cs' : c.status;
          return {
            ...c,
            status: nextStatus,
            unreadCount: 0,
            lastMessageAtISO: now,
            messages: [
              ...c.messages,
              {
                id: tempId,
                sender: 'cs' as const,
                text: clean,
                timestampISO: now,
                deliveryStatus: 'sent' as const,
              },
            ],
          };
        });
        updated.sort((a, b) => b.lastMessageAtISO.localeCompare(a.lastMessageAtISO));
        return {
          ...prev,
          [channel]: {
            ...ch,
            conversations: updated,
          },
        };
      });

      if (channel === 'whatsapp') {
        void apiFetch<{
          ok?: boolean;
          sentViaMeta?: boolean;
          warning?: string;
          message?: ServerWaMsg | null;
        }>('/api/whatsapp/send', {
          method: 'POST',
          body: JSON.stringify({
            phone: convId,
            messageText: clean,
            customerName: targetConv?.customerName,
          }),
        }).then((res) => {
          if (!res.ok) {
            pushToast(res.error || 'Gagal mengirim pesan WhatsApp ke server', 'warning');
            return;
          }
          if (res.data?.message) {
            const savedMsg = res.data.message;
            setChannels((prev) => ({
              ...prev,
              whatsapp: {
                ...prev.whatsapp,
                conversations: prev.whatsapp.conversations.map((c) =>
                  c.id === convId
                    ? {
                        ...c,
                        messages: c.messages.map((m) =>
                          m.id === tempId
                            ? {
                                ...m,
                                id: `wa-db-${savedMsg.id}`,
                                deliveryStatus: savedMsg.delivery_status,
                              }
                            : m
                        ),
                      }
                    : c
                ),
              },
            }));
          }
          if (res.data?.sentViaMeta) {
            pushToast('Pesan CS terkirim via Meta WhatsApp Cloud API', 'success');
          } else if (res.data?.warning) {
            pushToast(`Tersimpan di database · ${res.data.warning}`, 'info');
          }
        });
      }
    },
    [channels, pushToast]
  );

  const callChatbotApi = useCallback(
    async (
      channel: ChatbotChannelId,
      conv: ChatbotConversation,
      mode: 'auto-reply' | 'suggest',
      latestCustomerMessage: string,
      kb: ChannelKnowledgeBase
    ): Promise<{ reply: string; needsHumanCs: boolean; escalationReason: string }> => {
      const memberStatus = resolveMemberStatus(
        conv.customerName,
        conv.customerHandle,
        conv.memberBadge
      );
      const res = await apiFetch<{
        reply?: string;
        needsHumanCs?: boolean;
        escalationReason?: string;
      }>('/api/chatbot/reply', {
        method: 'POST',
        body: JSON.stringify({
          channel,
          mode,
          customerName: conv.customerName,
          customerHandle: conv.customerHandle,
          memberStatus,
          latestCustomerMessage,
          messages: conv.messages.slice(-14).map((m) => ({
            sender: m.sender,
            text: m.text,
            timestampISO: m.timestampISO,
          })),
          knowledgeBase: kb,
          storeCatalogSummary: buildCatalogSyncText(),
          branchListSummary: buildBranchesSyncText(),
        }),
      });

      if (!res.ok || !res.data) {
        throw new Error(
          res.error || `Gagal menghubungi layanan AI CS (HTTP ${res.status}).`
        );
      }
      return {
        reply: String(res.data.reply ?? '').trim(),
        needsHumanCs: Boolean(res.data.needsHumanCs),
        escalationReason: String(res.data.escalationReason ?? '').trim(),
      };
    },
    [resolveMemberStatus, buildCatalogSyncText, buildBranchesSyncText]
  );

  const triggerAutoReplyIfEligible = useCallback(
    async (
      channel: ChatbotChannelId,
      convSnapshot: ChatbotConversation,
      latestText: string,
      kb: ChannelKnowledgeBase
    ) => {
      setAiBusyConvIds((prev) => ({ ...prev, [convSnapshot.id]: true }));
      try {
        const result = await callChatbotApi(channel, convSnapshot, 'auto-reply', latestText, kb);
        const now = new Date().toISOString();

        setChannels((prev) => {
          const ch = prev[channel];
          const updated = ch.conversations.map((c) => {
            if (c.id !== convSnapshot.id) return c;
            const nextMessages: ChatbotMessage[] = [
              ...c.messages,
              {
                id: `ai-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
                sender: 'ai',
                text: result.reply,
                timestampISO: now,
              },
            ];
            if (result.needsHumanCs) {
              nextMessages.push({
                id: `sys-${Date.now() + 1}-${Math.random().toString(36).slice(2, 6)}`,
                sender: 'system',
                text: `Eskalasi otomatis ke Admin CS${result.escalationReason ? ` · Alasan: ${result.escalationReason}` : ''}`,
                timestampISO: now,
              });
            }
            return {
              ...c,
              status: result.needsHumanCs ? ('needs-cs' as const) : c.status,
              escalationReason: result.needsHumanCs
                ? result.escalationReason || 'Membutuhkan tindak lanjut Admin CS'
                : c.escalationReason,
              unreadCount: result.needsHumanCs ? Math.max(1, c.unreadCount) : c.unreadCount,
              lastMessageAtISO: now,
              messages: nextMessages,
            };
          });
          updated.sort((a, b) => b.lastMessageAtISO.localeCompare(a.lastMessageAtISO));
          return {
            ...prev,
            [channel]: {
              ...ch,
              conversations: updated,
            },
          };
        });

        if (result.needsHumanCs) {
          pushToast(
            `Chat ${convSnapshot.customerName} (${CHATBOT_CHANNELS[channel].name}) dieskalasi ke Butuh CS`,
            'info'
          );
        }
      } catch (err: unknown) {
        const msg = err instanceof Error ? err.message : 'Gagal menghasilkan balasan AI otomatis.';
        pushToast(msg, 'warning');
      } finally {
        setAiBusyConvIds((prev) => {
          const next = { ...prev };
          delete next[convSnapshot.id];
          return next;
        });
      }
    },
    [callChatbotApi, pushToast]
  );

  const simulateCustomerMessageInThread = useCallback(
    async (channel: ChatbotChannelId, convId: string, text: string) => {
      const clean = text.trim();
      if (!clean) return;

      const chState = channels[channel];
      const targetConv = chState.conversations.find((c) => c.id === convId);
      if (!targetConv) return;

      if (channel === 'whatsapp') {
        setAiBusyConvIds((prev) => ({ ...prev, [convId]: true }));
        try {
          const res = await apiFetch<{
            ok?: boolean;
            conversation?: ServerWaConv;
            messages?: ServerWaMsg[];
            escalated?: boolean;
            aiError?: string;
          }>('/api/whatsapp/simulate', {
            method: 'POST',
            body: JSON.stringify({
              phone: convId,
              customerName: targetConv.customerName,
              memberTier: targetConv.memberBadge || '',
              messageText: clean,
            }),
          });
          if (!res.ok || !res.data) {
            pushToast(res.error || 'Gagal menjalankan simulasi WhatsApp.', 'warning');
            return;
          }
          if (res.data.conversation && Array.isArray(res.data.messages)) {
            const sc = res.data.conversation;
            const uiMsgs = mapServerMessagesToUi(res.data.messages);
            setChannels((prev) => {
              const wa = prev.whatsapp;
              const nextList = wa.conversations.map((c) =>
                c.id === sc.phone
                  ? {
                      ...c,
                      status: mapWaStatusToUi(sc.status),
                      unreadCount: 0,
                      lastMessageAtISO: sc.last_message_at,
                      messages: uiMsgs,
                    }
                  : c
              );
              nextList.sort((a, b) => b.lastMessageAtISO.localeCompare(a.lastMessageAtISO));
              return {
                ...prev,
                whatsapp: {
                  ...wa,
                  conversations: nextList,
                },
              };
            });
          }
          if (res.data.escalated) {
            pushToast(
              `Chat ${targetConv.customerName} (WhatsApp) dieskalasi otomatis ke Butuh CS`,
              'info'
            );
          } else if (res.data.aiError) {
            pushToast(res.data.aiError, 'warning');
          }
        } finally {
          setAiBusyConvIds((prev) => {
            const next = { ...prev };
            delete next[convId];
            return next;
          });
        }
        return;
      }

      const now = new Date().toISOString();
      const newCustomerMsg: ChatbotMessage = {
        id: `cust-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        sender: 'customer',
        text: clean,
        timestampISO: now,
      };

      const reopenedStatus: ConversationStatus =
        targetConv.status === 'resolved'
          ? chState.aiAutoPilot
            ? 'ai-auto'
            : 'needs-cs'
          : targetConv.status;

      const updatedConv: ChatbotConversation = {
        ...targetConv,
        status: reopenedStatus,
        unreadCount: chState.selectedConversationId === convId ? 0 : targetConv.unreadCount + 1,
        lastMessageAtISO: now,
        messages: [...targetConv.messages, newCustomerMsg],
      };

      setChannels((prev) => {
        const ch = prev[channel];
        const nextList = ch.conversations.map((c) => (c.id === convId ? updatedConv : c));
        nextList.sort((a, b) => b.lastMessageAtISO.localeCompare(a.lastMessageAtISO));
        return {
          ...prev,
          [channel]: {
            ...ch,
            conversations: nextList,
          },
        };
      });

      if (chState.aiAutoPilot && reopenedStatus === 'ai-auto') {
        await triggerAutoReplyIfEligible(channel, updatedConv, clean, chState.settings.knowledgeBase);
      }
    },
    [channels, triggerAutoReplyIfEligible, pushToast]
  );

  const simulateIncomingConversation = useCallback(
    async (channel: ChatbotChannelId) => {
      const pool = INCOMING_SIM_POOL[channel];
      const idx = simCounters[channel] % pool.length;
      const template = pool[idx];
      setSimCounters((prev) => ({ ...prev, [channel]: prev[channel] + 1 }));

      if (channel === 'whatsapp') {
        const simPhone = template.customerHandle.replace(/\D/g, '') || `62813${Date.now().toString().slice(-8)}`;
        setAiBusyConvIds((prev) => ({ ...prev, [simPhone]: true }));
        try {
          const res = await apiFetch<{
            ok?: boolean;
            conversation?: ServerWaConv;
            messages?: ServerWaMsg[];
            escalated?: boolean;
            aiError?: string;
          }>('/api/whatsapp/simulate', {
            method: 'POST',
            body: JSON.stringify({
              phone: simPhone,
              customerName: template.customerName,
              memberTier: template.memberBadge || '',
              messageText: template.text,
            }),
          });
          if (!res.ok || !res.data || !res.data.conversation) {
            pushToast(res.error || 'Gagal menyimulasikan chat masuk WhatsApp.', 'warning');
            return;
          }
          const sc = res.data.conversation;
          const uiMsgs = Array.isArray(res.data.messages)
            ? mapServerMessagesToUi(res.data.messages)
            : [];
          const newUiConv: ChatbotConversation = {
            id: sc.phone,
            channel: 'whatsapp',
            customerName: sc.customer_name || template.customerName,
            customerHandle: formatWaPhoneDisplay(sc.phone),
            memberBadge: sc.member_tier || template.memberBadge,
            status: mapWaStatusToUi(sc.status),
            unreadCount: 0,
            lastMessageAtISO: sc.last_message_at,
            messages: uiMsgs,
          };

          setChannels((prev) => {
            const wa = prev.whatsapp;
            const filtered = wa.conversations.filter((c) => c.id !== sc.phone);
            return {
              ...prev,
              whatsapp: {
                ...wa,
                selectedConversationId: sc.phone,
                conversations: [newUiConv, ...filtered],
              },
            };
          });

          pushToast(`Simulasi chat masuk dari ${template.customerName} (WhatsApp)`);
          if (res.data.escalated) {
            pushToast(`Chat ${template.customerName} otomatis dieskalasi ke Butuh CS`, 'info');
          } else if (res.data.aiError) {
            pushToast(res.data.aiError, 'warning');
          }
        } finally {
          setAiBusyConvIds((prev) => {
            const next = { ...prev };
            delete next[simPhone];
            return next;
          });
        }
        return;
      }

      const now = new Date().toISOString();
      const chState = channels[channel];
      const newConvId = `${channel}-sim-${Date.now()}`;
      const initialStatus: ConversationStatus = chState.aiAutoPilot ? 'ai-auto' : 'needs-cs';

      const newConv: ChatbotConversation = {
        id: newConvId,
        channel,
        customerName: template.customerName,
        customerHandle: template.customerHandle,
        memberBadge: template.memberBadge,
        status: initialStatus,
        unreadCount: 0,
        lastMessageAtISO: now,
        messages: [
          {
            id: `cust-${Date.now()}`,
            sender: 'customer',
            text: template.text,
            timestampISO: now,
          },
        ],
      };

      setChannels((prev) => {
        const ch = prev[channel];
        return {
          ...prev,
          [channel]: {
            ...ch,
            selectedConversationId: newConvId,
            conversations: [newConv, ...ch.conversations],
          },
        };
      });

      pushToast(`Chat masuk baru dari ${template.customerName} (${CHATBOT_CHANNELS[channel].name})`);

      if (chState.aiAutoPilot) {
        await triggerAutoReplyIfEligible(
          channel,
          newConv,
          template.text,
          chState.settings.knowledgeBase
        );
      }
    },
    [channels, simCounters, pushToast, triggerAutoReplyIfEligible]
  );

  const requestAiSuggestedReply = useCallback(
    async (channel: ChatbotChannelId, convId: string): Promise<string | null> => {
      const chState = channels[channel];
      const conv = chState.conversations.find((c) => c.id === convId);
      if (!conv) return null;

      const lastCustomerMsg =
        [...conv.messages].reverse().find((m) => m.sender === 'customer')?.text ??
        conv.messages[conv.messages.length - 1]?.text ??
        '';

      setSuggestBusyConvIds((prev) => ({ ...prev, [convId]: true }));
      try {
        const result = await callChatbotApi(
          channel,
          conv,
          'suggest',
          lastCustomerMsg,
          chState.settings.knowledgeBase
        );
        return result.reply;
      } catch (err: unknown) {
        const msg = err instanceof Error ? err.message : 'Gagal membuat saran balasan AI.';
        pushToast(msg, 'warning');
        return null;
      } finally {
        setSuggestBusyConvIds((prev) => {
          const next = { ...prev };
          delete next[convId];
          return next;
        });
      }
    },
    [channels, callChatbotApi, pushToast]
  );

  const value = useMemo<ChatbotContextValue>(
    () => ({
      channels,
      waMetaStatus,
      channelBadgeCounts,
      totalChatbotBadgeCount,
      aiBusyConvIds,
      suggestBusyConvIds,
      refreshWhatsAppFromServer,
      selectConversation,
      toggleChannelAutoPilot,
      setConversationStatus,
      updateChannelSettings,
      sendCsMessage,
      simulateIncomingConversation,
      simulateCustomerMessageInThread,
      requestAiSuggestedReply,
      resolveMemberStatus,
      buildCatalogSyncText,
      buildBranchesSyncText,
    }),
    [
      channels,
      waMetaStatus,
      channelBadgeCounts,
      totalChatbotBadgeCount,
      aiBusyConvIds,
      suggestBusyConvIds,
      refreshWhatsAppFromServer,
      selectConversation,
      toggleChannelAutoPilot,
      setConversationStatus,
      updateChannelSettings,
      sendCsMessage,
      simulateIncomingConversation,
      simulateCustomerMessageInThread,
      requestAiSuggestedReply,
      resolveMemberStatus,
      buildCatalogSyncText,
      buildBranchesSyncText,
    ]
  );

  return <ChatbotContext.Provider value={value}>{children}</ChatbotContext.Provider>;
};

export function useChatbot(): ChatbotContextValue {
  const ctx = useContext(ChatbotContext);
  if (!ctx) {
    throw new Error('useChatbot must be used within ChatbotProvider');
  }
  return ctx;
}
