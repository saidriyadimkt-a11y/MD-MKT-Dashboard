import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Bot,
  CheckCircle2,
  Headphones,
  Loader2,
  MessageCircle,
  Search,
  Send,
  Sparkles,
  UserCheck,
} from 'lucide-react';
import {
  CHATBOT_CHANNELS,
  ChatbotChannelId,
  ChatbotConversation,
  ConversationStatus,
  useChatbot,
} from '../../context/ChatbotContext';

interface ChatbotChannelViewProps {
  channel: ChatbotChannelId;
}

type StatusFilter = 'all' | ConversationStatus;

function getInitials(name: string): string {
  const clean = name.replace(/^(ibu|bapak|pak|bu|kak)\s+/i, '').trim();
  const parts = clean.split(/\s+/).filter(Boolean);
  if (parts.length === 0) return 'PL';
  if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
  return (parts[0][0] + parts[1][0]).toUpperCase();
}

function formatChatTime(iso: string): string {
  try {
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return '';
    return d.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
  } catch {
    return '';
  }
}

const CUSTOMER_SIM_SCENARIOS: Array<{ label: string; text: string; tone: 'neutral' | 'warn' }> = [
  {
    label: 'Tanya stok & harga',
    text: 'Kak, mau tanya Kurma Ajwa 500gr sama Minyak Zaitun 250ml stoknya ready nggak ya? Harganya berapa?',
    tone: 'neutral',
  },
  {
    label: 'Tanya promo hari ini',
    text: 'Halo Kak, hari ini ada promo atau diskon khusus member apa saja ya di toko?',
    tone: 'neutral',
  },
  {
    label: 'Komplain barang rusak / minta admin',
    text: 'Admin tolong dong, barang pesanan saya baru dibuka ternyata kemasannya pecah dan rusak! Saya mau komplain retur & bicara langsung sama CS manusia.',
    tone: 'warn',
  },
];

const PlatformGlyph: React.FC<{ channel: ChatbotChannelId; className?: string }> = ({
  channel,
  className = 'w-5 h-5',
}) => {
  if (channel === 'whatsapp') {
    return (
      <svg viewBox="0 0 24 24" fill="none" className={className} aria-hidden="true">
        <path
          d="M12 2.25c-5.385 0-9.75 4.365-9.75 9.75 0 1.725.45 3.39 1.305 4.86L2.25 21.75l5.04-1.275A9.71 9.71 0 0 0 12 21.75c5.385 0 9.75-4.365 9.75-9.75S17.385 2.25 12 2.25Z"
          stroke="currentColor"
          strokeWidth="1.9"
          strokeLinejoin="round"
        />
        <path
          d="M9.15 8.55c-.22-.49-.46-.5-.67-.51h-.57c-.2 0-.52.08-.79.38-.27.3-1.04 1.02-1.04 2.48 0 1.46 1.06 2.88 1.21 3.08.15.2 2.05 3.29 5.06 4.48 2.5 1 3.01.8 3.55.75.54-.05 1.75-.72 2-1.41.25-.69.25-1.29.17-1.41-.07-.12-.27-.2-.57-.35-.3-.15-1.75-.86-2.02-.96-.27-.1-.47-.15-.67.15-.2.3-.77.96-.94 1.16-.17.2-.35.22-.64.08-.3-.15-1.25-.46-2.38-1.47-.88-.78-1.47-1.75-1.64-2.05-.17-.3-.02-.46.13-.61.13-.13.3-.35.44-.52.15-.17.2-.3.3-.5.1-.2.05-.37-.02-.52-.08-.15-.65-1.62-.92-2.22Z"
          fill="currentColor"
        />
      </svg>
    );
  }
  if (channel === 'instagram') {
    return (
      <svg viewBox="0 0 24 24" fill="none" className={className} aria-hidden="true">
        <rect x="3" y="3" width="18" height="18" rx="5" stroke="currentColor" strokeWidth="1.9" />
        <circle cx="12" cy="12" r="4" stroke="currentColor" strokeWidth="1.9" />
        <circle cx="17.2" cy="6.8" r="1.2" fill="currentColor" />
      </svg>
    );
  }
  if (channel === 'facebook') {
    return (
      <svg viewBox="0 0 24 24" fill="none" className={className} aria-hidden="true">
        <path
          d="M12 2.5c-5.25 0-9.5 3.96-9.5 8.85 0 2.79 1.38 5.28 3.55 6.9V21.5l3.23-1.78c.86.24 1.77.38 2.72.38 5.25 0 9.5-3.96 9.5-8.85S17.25 2.5 12 2.5Z"
          stroke="currentColor"
          strokeWidth="1.9"
          strokeLinejoin="round"
        />
        <path
          d="m8.2 13.6 2.8-4.4 2.3 2.2 2.9-2.2-2.8 4.4-2.3-2.2-2.9 2.2Z"
          fill="currentColor"
        />
      </svg>
    );
  }
  return (
    <svg viewBox="0 0 24 24" fill="none" className={className} aria-hidden="true">
      <path
        d="M14.5 3v11.2a3.8 3.8 0 1 1-3-3.72"
        stroke="currentColor"
        strokeWidth="2"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d="M14.5 3c.7 2.4 2.4 4.1 5 4.5"
        stroke="currentColor"
        strokeWidth="2"
        strokeLinecap="round"
      />
    </svg>
  );
};

export const ChatbotChannelView: React.FC<ChatbotChannelViewProps> = ({ channel }) => {
  const {
    channels,
    waMetaStatus,
    aiBusyConvIds,
    suggestBusyConvIds,
    refreshWhatsAppFromServer,
    selectConversation,
    setConversationStatus,
    sendCsMessage,
    simulateCustomerMessageInThread,
    requestAiSuggestedReply,
    resolveMemberStatus,
  } = useChatbot();

  const meta = CHATBOT_CHANNELS[channel];
  const chState = channels[channel];
  const isWhatsApp = channel === 'whatsapp';

  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');
  const [composerText, setComposerText] = useState('');

  const messagesEndRef = useRef<HTMLDivElement | null>(null);
  const composerInputRef = useRef<HTMLTextAreaElement | null>(null);

  // Refresh WhatsApp from PostgreSQL/server when opening WhatsApp channel
  useEffect(() => {
    if (isWhatsApp) {
      void refreshWhatsAppFromServer();
    }
  }, [isWhatsApp, refreshWhatsAppFromServer]);

  // Reset local filter/composer when switching channel
  useEffect(() => {
    setSearchQuery('');
    setStatusFilter('all');
    setComposerText('');
  }, [channel]);

  // Status counts for left panel filter tabs
  const statusCounts = useMemo(() => {
    let aiAuto = 0;
    let needsCs = 0;
    let resolved = 0;
    for (const c of chState.conversations) {
      if (c.status === 'ai-auto') aiAuto++;
      else if (c.status === 'needs-cs') needsCs++;
      else resolved++;
    }
    return {
      all: chState.conversations.length,
      'ai-auto': aiAuto,
      'needs-cs': needsCs,
      resolved,
    };
  }, [chState.conversations]);

  const filteredConversations = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return chState.conversations.filter((c) => {
      if (statusFilter !== 'all' && c.status !== statusFilter) return false;
      if (!q) return true;
      const inName = c.customerName.toLowerCase().includes(q);
      const inHandle = c.customerHandle.toLowerCase().includes(q);
      const inMsgs = c.messages.some((m) => m.text.toLowerCase().includes(q));
      return inName || inHandle || inMsgs;
    });
  }, [chState.conversations, searchQuery, statusFilter]);

  const activeConversation: ChatbotConversation | null = useMemo(() => {
    if (chState.selectedConversationId) {
      const found = chState.conversations.find((c) => c.id === chState.selectedConversationId);
      if (found) return found;
    }
    return filteredConversations[0] ?? chState.conversations[0] ?? null;
  }, [chState.conversations, chState.selectedConversationId, filteredConversations]);

  const isAiReplying = activeConversation ? Boolean(aiBusyConvIds[activeConversation.id]) : false;
  const isSuggesting = activeConversation
    ? Boolean(suggestBusyConvIds[activeConversation.id])
    : false;

  useEffect(() => {
    messagesEndRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [activeConversation?.id, activeConversation?.messages.length, isAiReplying]);

  const handleSendCsReply = (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    if (!activeConversation) return;
    const trimmed = composerText.trim();
    if (!trimmed) return;
    sendCsMessage(channel, activeConversation.id, trimmed);
    setComposerText('');
    composerInputRef.current?.focus();
  };

  const handleRequestSuggestion = async () => {
    if (!activeConversation || isSuggesting) return;
    const draft = await requestAiSuggestedReply(channel, activeConversation.id);
    if (draft) {
      setComposerText(draft);
      composerInputRef.current?.focus();
    }
  };

  const handleQuickCustomerScenario = async (text: string) => {
    if (!activeConversation || isAiReplying) return;
    await simulateCustomerMessageInThread(channel, activeConversation.id, text);
  };

  const activeMemberLabel = activeConversation
    ? resolveMemberStatus(
        activeConversation.customerName,
        activeConversation.customerHandle,
        activeConversation.memberBadge
      )
    : '';

  const renderStatusText = (status: ConversationStatus) => {
    if (status === 'ai-auto') {
      return (
        <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#F9A602] dark:text-indigo-400">
          <Bot className="w-3 h-3" />
          <span>AI Auto</span>
        </span>
      );
    }
    if (status === 'needs-cs') {
      return (
        <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-amber-700 dark:text-amber-400">
          <AlertTriangle className="w-3 h-3" />
          <span>Butuh CS</span>
        </span>
      );
    }
    return (
      <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-emerald-700 dark:text-emerald-400">
        <CheckCircle2 className="w-3 h-3" />
        <span>Selesai</span>
      </span>
    );
  };

  return (
    <div className="flex-1 min-h-0 h-full flex flex-col overflow-hidden">
      {/* Main WhatsApp-Style Unified Two-Column Chat Frame (Full-Bleed Edge-to-Edge) */}
      <div className="flex-1 min-h-0 flex flex-col lg:flex-row bg-white dark:bg-[#111B21] overflow-hidden">
        {/* B. Panel Kiri — Daftar Percakapan (WhatsApp Sidebar Style) */}
        <section className="w-full lg:w-[340px] xl:w-[370px] shrink-0 flex flex-col min-h-0 max-h-[38%] lg:max-h-none bg-white dark:bg-[#111B21] border-b lg:border-b-0 lg:border-r border-[#E8E2CC] dark:border-slate-800">
          <div className="shrink-0 p-2.5 border-b border-[#EFE9D4] dark:border-slate-800 space-y-2">
            {/* Compact Channel Title & API Status directly above Search (WhatsApp Header Style) */}
            <div className="flex items-center justify-between gap-2 px-0.5">
              <div className="flex items-center gap-2 min-w-0">
                <div
                  className={`w-6 h-6 rounded-lg flex items-center justify-center shrink-0 text-white shadow-2xs ${meta.accentBg}`}
                >
                  <PlatformGlyph channel={channel} className="w-3.5 h-3.5" />
                </div>
                <h1 className="font-display text-[13px] font-bold text-[#5C4E0E] dark:text-white tracking-tight truncate">
                  Omnichannel AI CS · {meta.name}
                </h1>
              </div>
              {isWhatsApp ? (
                waMetaStatus.metaApiConfigured ? (
                  <span className="inline-flex items-center gap-1 text-[10px] font-semibold text-emerald-700 dark:text-emerald-400 shrink-0">
                    <span className="w-1.5 h-1.5 rounded-full bg-emerald-500 animate-pulse" />
                    <span>Meta Cloud API Aktif</span>
                  </span>
                ) : (
                  <span className="inline-flex items-center gap-1 text-[10px] font-semibold text-amber-700 dark:text-amber-400 shrink-0">
                    <span className="w-1.5 h-1.5 rounded-full bg-amber-500" />
                    <span>Menunggu Token API</span>
                  </span>
                )
              ) : (
                <span className="inline-flex items-center gap-1 text-[10px] font-semibold text-emerald-700 dark:text-emerald-400 shrink-0">
                  <span className="w-1.5 h-1.5 rounded-full bg-emerald-500 animate-pulse" />
                  <span>Terhubung</span>
                </span>
              )}
            </div>

            {/* Search Input */}
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-[#7A6A22]/70 dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder={`Cari atau mulai obrolan ${meta.name}...`}
                className="w-full pl-8 pr-3 py-1.5 text-xs rounded-full border border-[#E8E2CC] dark:border-slate-700/80 bg-[#FDF9EC]/80 dark:bg-[#202C33] text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-emerald-500/40"
              />
            </div>

            {/* Status Filter Pills (WhatsApp Style) */}
            <div className="flex items-center gap-1 overflow-x-auto no-scrollbar">
              {(
                [
                  { id: 'all', label: 'Semua', count: statusCounts.all },
                  { id: 'ai-auto', label: 'AI Auto', count: statusCounts['ai-auto'] },
                  { id: 'needs-cs', label: 'Butuh CS', count: statusCounts['needs-cs'] },
                  { id: 'resolved', label: 'Selesai', count: statusCounts.resolved },
                ] as const
              ).map((tab) => {
                const active = statusFilter === tab.id;
                return (
                  <button
                    key={tab.id}
                    type="button"
                    onClick={() => setStatusFilter(tab.id)}
                    className={`px-2.5 py-1 rounded-full text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 ${
                      active
                        ? 'bg-[#7A6A22] text-white dark:bg-[#00A884]/25 dark:text-[#25D366]'
                        : 'bg-[#FDF9EC] text-[#5C4E0E] dark:bg-[#202C33] dark:text-slate-300 hover:bg-[#EFE9D4] dark:hover:bg-[#2A3942]'
                    }`}
                  >
                    {tab.label}
                    <span className="ml-1 opacity-80 font-mono-num">{tab.count}</span>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Independently Scrollable Conversation List */}
          <div className="flex-1 min-h-0 overflow-y-auto divide-y divide-[#EFE9D4]/60 dark:divide-slate-800/70">
            {filteredConversations.length === 0 ? (
              <div className="p-6 text-center space-y-2">
                <MessageCircle className="w-6 h-6 mx-auto text-[#7A6A22]/40 dark:text-slate-600" />
                <p className="text-xs text-[#7A6A22] dark:text-slate-400">
                  Tidak ada percakapan {meta.name} untuk filter ini.
                </p>
              </div>
            ) : (
              filteredConversations.map((conv) => {
                const isSelected = activeConversation?.id === conv.id;
                const lastNonSystemMsg =
                  [...conv.messages].reverse().find((m) => m.sender !== 'system') ??
                  conv.messages[conv.messages.length - 1];
                const isBusy = Boolean(aiBusyConvIds[conv.id]);
                return (
                  <button
                    key={conv.id}
                    type="button"
                    onClick={() => selectConversation(channel, conv.id)}
                    className={`w-full text-left px-3 py-2.5 transition-colors flex items-center gap-2.5 ${
                      isSelected
                        ? 'bg-[#FDF9EC] dark:bg-[#2A3942]'
                        : 'hover:bg-[#FDF9EC]/60 dark:hover:bg-[#202C33]/80'
                    }`}
                  >
                    {/* Avatar Initials */}
                    <div
                      className={`w-10 h-10 rounded-full flex items-center justify-center text-xs font-bold shrink-0 ${
                        isSelected
                          ? meta.avatarBg
                          : 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-700 dark:text-slate-100'
                      }`}
                    >
                      {getInitials(conv.customerName)}
                    </div>

                    <div className="min-w-0 flex-1 space-y-0.5">
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-[13px] font-semibold text-[#5C4E0E] dark:text-slate-100 truncate">
                          {conv.customerName}
                        </span>
                        <span className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 shrink-0">
                          {formatChatTime(conv.lastMessageAtISO)}
                        </span>
                      </div>

                      <div className="flex items-center justify-between gap-2">
                        <p className="text-xs text-slate-600 dark:text-slate-400 truncate">
                          {isBusy ? (
                            <span className="italic text-[#7A6A22] dark:text-emerald-400">
                              AI CS sedang mengetik...
                            </span>
                          ) : (
                            lastNonSystemMsg?.text || 'Belum ada pesan'
                          )}
                        </p>
                        {conv.unreadCount > 0 && (
                          <span className="inline-flex items-center justify-center min-w-[18px] h-[18px] px-1.5 rounded-full text-[10px] font-mono-num font-bold bg-[#25D366] text-slate-950 shrink-0">
                            {conv.unreadCount}
                          </span>
                        )}
                      </div>

                      <div className="flex items-center justify-between gap-2">
                        {renderStatusText(conv.status)}
                      </div>
                    </div>
                  </button>
                );
              })
            )}
          </div>
        </section>

        {/* C. Panel Kanan — Jendela Percakapan WhatsApp Style */}
        <section className="flex-1 flex flex-col min-w-0 min-h-0 bg-[#F7F3E6] dark:bg-[#0B141A]">
          {!activeConversation ? (
            <div className="flex-1 flex flex-col items-center justify-center p-8 text-center space-y-2.5">
              <div className="w-11 h-11 rounded-2xl bg-white dark:bg-[#202C33] flex items-center justify-center text-[#7A6A22] dark:text-emerald-400 shadow-xs">
                <PlatformGlyph channel={channel} className="w-5 h-5" />
              </div>
              <div className="text-sm font-bold text-[#5C4E0E] dark:text-white">
                Pilih percakapan {meta.name}
              </div>
              <p className="text-xs text-[#7A6A22] dark:text-slate-400 max-w-sm">
                Pilih salah satu pelanggan di panel kiri atau klik &ldquo;+ Simulasi Chat&rdquo; untuk menguji respons AI CS.
              </p>
            </div>
          ) : (
            <>
              {/* Frozen Compact Contact Header */}
              <div className="shrink-0 px-3.5 py-2 border-b border-[#E8E2CC] dark:border-slate-800 bg-white dark:bg-[#202C33] flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2.5 min-w-0">
                  <div
                    className={`w-8 h-8 rounded-full flex items-center justify-center text-[11px] font-bold shrink-0 ${meta.avatarBg}`}
                  >
                    {getInitials(activeConversation.customerName)}
                  </div>
                  <div className="min-w-0">
                    <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5">
                      <h2 className="text-[13px] font-bold text-[#5C4E0E] dark:text-white truncate leading-tight">
                        {activeConversation.customerName}
                      </h2>
                      {activeMemberLabel && (
                        <span className="inline-flex items-center gap-1 text-[10px] font-semibold text-[#7A6A22] dark:text-amber-300">
                          <UserCheck className="w-3 h-3" />
                          <span>{activeMemberLabel}</span>
                        </span>
                      )}
                    </div>
                    <div className="text-[11px] text-[#7A6A22] dark:text-slate-400 flex flex-wrap items-center gap-1.5 font-mono-num leading-tight">
                      <span>{activeConversation.customerHandle}</span>
                      <span aria-hidden="true">·</span>
                      <span className="font-sans">{meta.name}</span>
                      {activeConversation.escalationReason && activeConversation.status === 'needs-cs' && (
                        <>
                          <span aria-hidden="true">·</span>
                          <span className="font-sans font-medium text-amber-700 dark:text-amber-400">
                            {activeConversation.escalationReason}
                          </span>
                        </>
                      )}
                    </div>
                  </div>
                </div>

                {/* Conversation Mode Switch & Mark Resolved (Compact) */}
                <div className="flex flex-wrap items-center gap-1.5">
                  <div className="inline-flex items-center p-0.5 rounded-lg bg-[#FDF9EC] dark:bg-[#111B21] border border-[#E8E2CC] dark:border-slate-700">
                    <button
                      type="button"
                      onClick={() =>
                        setConversationStatus(channel, activeConversation.id, 'ai-auto')
                      }
                      className={`inline-flex items-center gap-1 px-2 py-1 rounded-md text-[11px] font-semibold transition-colors ${
                        activeConversation.status === 'ai-auto'
                          ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602]'
                          : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#EFE9D4]/70 dark:hover:bg-slate-800'
                      }`}
                    >
                      <Bot className="w-3 h-3" />
                      <span>AI Auto-Pilot</span>
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        setConversationStatus(channel, activeConversation.id, 'needs-cs')
                      }
                      className={`inline-flex items-center gap-1 px-2 py-1 rounded-md text-[11px] font-semibold transition-colors ${
                        activeConversation.status === 'needs-cs'
                          ? 'bg-amber-600 text-white'
                          : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#EFE9D4]/70 dark:hover:bg-slate-800'
                      }`}
                    >
                      <Headphones className="w-3 h-3" />
                      <span>Takeover CS</span>
                    </button>
                  </div>

                  <button
                    type="button"
                    onClick={() =>
                      setConversationStatus(channel, activeConversation.id, 'resolved')
                    }
                    disabled={activeConversation.status === 'resolved'}
                    className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-semibold border transition-colors ${
                      activeConversation.status === 'resolved'
                        ? 'bg-emerald-50 dark:bg-emerald-950/40 border-emerald-200 dark:border-emerald-800/70 text-emerald-700 dark:text-emerald-400 cursor-default'
                        : 'bg-white dark:bg-[#111B21] border-[#D4CCB0] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 hover:border-emerald-500 hover:text-emerald-700 dark:hover:text-emerald-400'
                    }`}
                  >
                    <CheckCircle2 className="w-3 h-3" />
                    <span>
                      {activeConversation.status === 'resolved' ? 'Selesai' : 'Tandai Selesai'}
                    </span>
                  </button>
                </div>
              </div>

              {/* Independently Scrollable Chat Messages Area */}
              <div className="flex-1 min-h-0 overflow-y-auto px-4 sm:px-6 py-3 space-y-2.5">
                {activeConversation.messages.map((msg) => {
                  if (msg.sender === 'system') {
                    return (
                      <div key={msg.id} className="flex items-center justify-center py-0.5">
                        <div className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-300 bg-white/90 dark:bg-[#182229] px-3 py-1 rounded-lg shadow-2xs text-center">
                          {msg.text} · {formatChatTime(msg.timestampISO)}
                        </div>
                      </div>
                    );
                  }

                  const isCustomer = msg.sender === 'customer';
                  const isAi = msg.sender === 'ai';

                  return (
                    <div
                      key={msg.id}
                      className={`flex flex-col ${isCustomer ? 'items-start' : 'items-end'}`}
                    >
                      <div
                        className={`max-w-[85%] sm:max-w-[74%] rounded-xl px-3 py-2 text-xs sm:text-[13px] leading-relaxed whitespace-pre-wrap shadow-2xs ${
                          isCustomer
                            ? 'rounded-tl-xs bg-white dark:bg-[#202C33] text-slate-800 dark:text-slate-100 border border-[#E8E2CC]/80 dark:border-slate-700/50'
                            : isAi
                              ? 'rounded-tr-xs bg-[#EFE7CE] dark:bg-[#1E3A5F] text-[#3B3208] dark:text-slate-100 border border-[#D9CFA8] dark:border-indigo-500/30'
                              : 'rounded-tr-xs bg-[#D9FDD3] dark:bg-[#005C4B] text-slate-900 dark:text-slate-100'
                        }`}
                      >
                        <div className="flex items-center gap-1.5 mb-0.5 text-[10px] font-semibold">
                          {isCustomer ? (
                            <span className="text-[#7A6A22] dark:text-emerald-400">
                              {activeConversation.customerName}
                            </span>
                          ) : isAi ? (
                            <span className="inline-flex items-center gap-1 text-[#5C4E0E] dark:text-indigo-300">
                              <Bot className="w-3 h-3" />
                              <span>AI CS</span>
                            </span>
                          ) : (
                            <span className="inline-flex items-center gap-1 text-emerald-800 dark:text-emerald-300">
                              <Headphones className="w-3 h-3" />
                              <span>CS</span>
                            </span>
                          )}
                        </div>
                        <div>{msg.text}</div>
                        <div className="flex items-center justify-end gap-1 mt-1 text-[10px] font-mono-num opacity-70">
                          <span>{formatChatTime(msg.timestampISO)}</span>
                          {isWhatsApp && !isCustomer && msg.deliveryStatus && (
                            <span
                              className={`font-sans font-medium ${
                                msg.deliveryStatus === 'failed'
                                  ? 'text-rose-600 dark:text-rose-300 opacity-100'
                                  : msg.deliveryStatus === 'read'
                                    ? 'text-sky-600 dark:text-sky-300 opacity-100'
                                    : ''
                              }`}
                            >
                              ·{' '}
                              {msg.deliveryStatus === 'read'
                                ? 'Dibaca'
                                : msg.deliveryStatus === 'delivered'
                                  ? 'Tersampaikan'
                                  : msg.deliveryStatus === 'failed'
                                    ? 'Gagal kirim'
                                    : 'Terkirim'}
                            </span>
                          )}
                        </div>
                      </div>
                    </div>
                  );
                })}

                {isAiReplying && (
                  <div className="flex flex-col items-end">
                    <div className="inline-flex items-center gap-2 rounded-xl rounded-tr-xs px-3 py-2 text-xs bg-[#EFE7CE] dark:bg-[#1E3A5F] text-[#5C4E0E] dark:text-indigo-200 border border-[#D9CFA8] dark:border-indigo-500/30">
                      <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      <span>AI CS sedang menyusun balasan...</span>
                    </div>
                  </div>
                )}

                <div ref={messagesEndRef} />
              </div>

              {/* Frozen Bottom Input & Alat Bantu CS (WhatsApp Style) */}
              <div className="shrink-0 border-t border-[#E8E2CC] dark:border-slate-800 bg-white dark:bg-[#202C33] px-3 py-2 space-y-1.5">
                {/* Compact Quick Tools Row: Simulasi Pesan + Saran AI */}
                <div className="flex flex-wrap items-center justify-between gap-1.5">
                  <div className="flex flex-wrap items-center gap-1">
                    <span className="text-[10px] font-semibold text-[#7A6A22] dark:text-slate-400 mr-0.5">
                      Simulasi:
                    </span>
                    {CUSTOMER_SIM_SCENARIOS.map((sc) => (
                      <button
                        key={sc.label}
                        type="button"
                        disabled={isAiReplying}
                        onClick={() => handleQuickCustomerScenario(sc.text)}
                        className={`px-2 py-0.5 rounded-md text-[10px] font-medium border transition-colors disabled:opacity-50 ${
                          sc.tone === 'warn'
                            ? 'border-amber-300 dark:border-amber-700/70 bg-amber-50/70 dark:bg-amber-950/40 text-amber-800 dark:text-amber-300 hover:bg-amber-100 dark:hover:bg-amber-950/70'
                            : 'border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-[#111B21] text-[#5C4E0E] dark:text-slate-300 hover:bg-[#EFE9D4] dark:hover:bg-slate-800'
                        }`}
                      >
                        {sc.label}
                      </button>
                    ))}
                  </div>

                  <button
                    type="button"
                    onClick={handleRequestSuggestion}
                    disabled={isSuggesting}
                    className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-md text-[10px] font-semibold border border-[#D4CCB0] dark:border-indigo-500/40 bg-[#FDF9EC] dark:bg-indigo-950/50 text-[#5C4E0E] dark:text-indigo-200 hover:bg-[#EFE9D4] dark:hover:bg-indigo-950/80 transition-colors disabled:opacity-60"
                  >
                    {isSuggesting ? (
                      <Loader2 className="w-3 h-3 animate-spin" />
                    ) : (
                      <Sparkles className="w-3 h-3 text-[#7A6A22] dark:text-indigo-400" />
                    )}
                    <span>{isSuggesting ? 'Menyusun...' : 'Saran Balasan AI'}</span>
                  </button>
                </div>

                {/* WhatsApp-Style Single-Row Composer */}
                <form onSubmit={handleSendCsReply} className="flex items-end gap-2">
                  <textarea
                    ref={composerInputRef}
                    rows={1}
                    value={composerText}
                    onChange={(e) => setComposerText(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && !e.shiftKey) {
                        e.preventDefault();
                        handleSendCsReply();
                      }
                    }}
                    placeholder={`Ketik pesan untuk ${activeConversation.customerName}... (Enter kirim)`}
                    className="flex-1 resize-none px-3.5 py-2 text-xs sm:text-[13px] leading-snug max-h-24 rounded-full border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/80 dark:bg-[#2A3942] text-slate-800 dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-emerald-500/40"
                  />
                  <button
                    type="submit"
                    disabled={!composerText.trim()}
                    className="inline-flex items-center justify-center gap-1.5 px-3.5 h-[36px] rounded-full bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#00A884] dark:hover:bg-[#008F6F] text-white text-xs font-semibold transition-colors disabled:opacity-45 shrink-0"
                  >
                    <Send className="w-3.5 h-3.5" />
                    <span>Kirim</span>
                  </button>
                </form>
              </div>
            </>
          )}
        </section>
      </div>
    </div>
  );
};
