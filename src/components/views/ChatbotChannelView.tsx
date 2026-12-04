import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Bot,
  Check,
  CheckCircle2,
  Copy,
  Headphones,
  Loader2,
  MessageCircle,
  MessageSquarePlus,
  RefreshCw,
  Search,
  Send,
  Settings2,
  Sparkles,
  UserCheck,
  X,
} from 'lucide-react';
import {
  CHATBOT_CHANNELS,
  ChatbotChannelId,
  ChatbotConversation,
  ConversationStatus,
  useChatbot,
} from '../../context/ChatbotContext';
import { useRetailStore } from '../../context/RetailStoreContext';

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
  } = useChatbot();
  const { pushToast } = useRetailStore();

  const meta = CHATBOT_CHANNELS[channel];
  const chState = channels[channel];
  const isWhatsApp = channel === 'whatsapp';

  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');
  const [composerText, setComposerText] = useState('');
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [settingsTab, setSettingsTab] = useState<'webhook' | 'kb'>('kb');
  const [copiedWebhook, setCopiedWebhook] = useState(false);
  const [copiedVerifyToken, setCopiedVerifyToken] = useState(false);
  const [simulatingIncoming, setSimulatingIncoming] = useState(false);

  // Settings Modal Draft State
  const [draftToken, setDraftToken] = useState(chState.settings.apiToken);
  const [draftAccountId, setDraftAccountId] = useState(chState.settings.accountId);
  const [draftBotName, setDraftBotName] = useState(waMetaStatus.botName);
  const [draftEscalationKeywords, setDraftEscalationKeywords] = useState(
    waMetaStatus.escalationKeywords
  );
  const [draftPersona, setDraftPersona] = useState(chState.settings.knowledgeBase.persona);
  const [draftStockPrice, setDraftStockPrice] = useState(
    chState.settings.knowledgeBase.stockAndPriceInfo
  );
  const [draftPromos, setDraftPromos] = useState(chState.settings.knowledgeBase.activePromos);
  const [draftBranches, setDraftBranches] = useState(
    chState.settings.knowledgeBase.branchLocations
  );
  const [draftReturnPolicy, setDraftReturnPolicy] = useState(
    chState.settings.knowledgeBase.returnPolicy
  );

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
    setSettingsOpen(false);
  }, [channel]);

  const openSettingsModal = () => {
    setDraftToken(chState.settings.apiToken);
    setDraftAccountId(chState.settings.accountId);
    setDraftBotName(waMetaStatus.botName);
    setDraftEscalationKeywords(waMetaStatus.escalationKeywords);
    setDraftPersona(chState.settings.knowledgeBase.persona);
    setDraftStockPrice(chState.settings.knowledgeBase.stockAndPriceInfo);
    setDraftPromos(chState.settings.knowledgeBase.activePromos);
    setDraftBranches(chState.settings.knowledgeBase.branchLocations);
    setDraftReturnPolicy(chState.settings.knowledgeBase.returnPolicy);
    setSettingsOpen(true);
  };

  const handleSaveSettings = (e: React.FormEvent) => {
    e.preventDefault();
    updateChannelSettings(channel, {
      ...(isWhatsApp
        ? {
            botName: draftBotName.trim(),
            escalationKeywords: draftEscalationKeywords.trim(),
          }
        : {
            apiToken: draftToken.trim(),
            accountId: draftAccountId.trim(),
          }),
      knowledgeBase: {
        persona: draftPersona.trim(),
        stockAndPriceInfo: draftStockPrice.trim(),
        activePromos: draftPromos.trim(),
        branchLocations: draftBranches.trim(),
        returnPolicy: draftReturnPolicy.trim(),
      },
    });
    setSettingsOpen(false);
  };

  const waOfficialWebhookUrl =
    typeof window !== 'undefined' && window.location?.origin
      ? `${window.location.origin}${waMetaStatus.webhookPath || '/api/whatsapp/webhook'}`
      : '/api/whatsapp/webhook';

  const handleCopyWebhook = async () => {
    try {
      await navigator.clipboard.writeText(
        isWhatsApp ? waOfficialWebhookUrl : chState.settings.webhookUrl
      );
      setCopiedWebhook(true);
      pushToast('Webhook URL disalin ke clipboard');
      window.setTimeout(() => setCopiedWebhook(false), 1800);
    } catch {
      pushToast('Gagal menyalin Webhook URL', 'warning');
    }
  };

  const handleCopyVerifyToken = async () => {
    const tokenVal = waMetaStatus.verifyToken;
    if (!tokenVal) {
      pushToast('Atur WA_VERIFY_TOKEN terlebih dahulu pada file .env server', 'info');
      return;
    }
    try {
      await navigator.clipboard.writeText(tokenVal);
      setCopiedVerifyToken(true);
      pushToast('Verify Token disalin ke clipboard');
      window.setTimeout(() => setCopiedVerifyToken(false), 1800);
    } catch {
      pushToast('Gagal menyalin Verify Token', 'warning');
    }
  };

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

  const handleSimulateIncoming = async () => {
    if (simulatingIncoming) return;
    setSimulatingIncoming(true);
    try {
      await simulateIncomingConversation(channel);
    } finally {
      setSimulatingIncoming(false);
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
    <div className="space-y-4">
      {/* A. Header Workspace & Kontrol AI Channel */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          {/* Channel Identity & Breadcrumb */}
          <div className="flex items-start sm:items-center gap-3.5 min-w-0">
            <div
              className={`w-11 h-11 rounded-xl flex items-center justify-center shrink-0 text-white shadow-sm ${meta.accentBg}`}
            >
              <PlatformGlyph channel={channel} className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <div className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400 truncate">
                Marketing <span className="mx-1">/</span> Event &amp; CS{' '}
                <span className="mx-1">/</span> Chatbot <span className="mx-1">/</span>{' '}
                <span className="font-semibold text-[#5C4E0E] dark:text-white">{meta.name}</span>
              </div>
              <div className="flex flex-wrap items-center gap-x-3 gap-y-1 mt-0.5">
                <h1 className="font-display text-lg sm:text-xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
                  Omnichannel AI CS · {meta.name}
                </h1>
                {isWhatsApp ? (
                  waMetaStatus.metaApiConfigured ? (
                    <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-emerald-700 dark:text-emerald-400">
                      <span className="w-2 h-2 rounded-full bg-emerald-500 animate-pulse" />
                      <span>Meta Cloud API Aktif</span>
                    </span>
                  ) : (
                    <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-amber-700 dark:text-amber-400">
                      <span className="w-2 h-2 rounded-full bg-amber-500" />
                      <span>Menunggu Token API</span>
                    </span>
                  )
                ) : (
                  <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-emerald-700 dark:text-emerald-400">
                    <span className="w-2 h-2 rounded-full bg-emerald-500 animate-pulse" />
                    <span>Terhubung (Webhook Aktif)</span>
                  </span>
                )}
              </div>
            </div>
          </div>

          {/* Right Controls: AI Auto-Pilot Toggle, Settings & KB, Simulate Incoming */}
          <div className="flex flex-wrap items-center gap-2.5">
            {/* Global AI Auto-Pilot Toggle */}
            <button
              type="button"
              role="switch"
              aria-checked={chState.aiAutoPilot}
              onClick={() => toggleChannelAutoPilot(channel)}
              className={`inline-flex items-center gap-2.5 px-3.5 py-2 rounded-xl border text-xs font-semibold transition-colors ${
                chState.aiAutoPilot
                  ? 'bg-[#FDF9EC] dark:bg-indigo-950/50 border-[#D4CCB0] dark:border-indigo-500/40 text-[#5C4E0E] dark:text-indigo-200'
                  : 'bg-slate-50 dark:bg-slate-900 border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-400'
              }`}
            >
              <Bot
                className={`w-4 h-4 ${
                  chState.aiAutoPilot
                    ? 'text-[#7A6A22] dark:text-indigo-400'
                    : 'text-slate-400'
                }`}
              />
              <span>AI Auto-Pilot</span>
              <span
                className={`relative inline-flex h-5 w-9 items-center rounded-full transition-colors ${
                  chState.aiAutoPilot
                    ? 'bg-[#7A6A22] dark:bg-[#F9A602]'
                    : 'bg-slate-300 dark:bg-slate-700'
                }`}
              >
                <span
                  className={`inline-block h-3.5 w-3.5 transform rounded-full bg-white transition-transform ${
                    chState.aiAutoPilot ? 'translate-x-4.5' : 'translate-x-1'
                  }`}
                />
              </span>
              <span className="text-[11px] font-bold">
                {chState.aiAutoPilot ? 'ON' : 'OFF'}
              </span>
            </button>

            {/* Settings & Knowledge Base Button */}
            <button
              type="button"
              onClick={openSettingsModal}
              className="inline-flex items-center gap-2 px-3.5 py-2 rounded-xl border border-[#D4CCB0] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800/90 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#EFE9D4] dark:hover:bg-slate-800 transition-colors"
            >
              <Settings2 className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400" />
              <span>Pengaturan &amp; Knowledge Base</span>
            </button>

            {/* Simulate Incoming Chat */}
            <button
              type="button"
              onClick={handleSimulateIncoming}
              disabled={simulatingIncoming}
              className="inline-flex items-center gap-2 px-3.5 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors disabled:opacity-60"
            >
              {simulatingIncoming ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <MessageSquarePlus className="w-4 h-4" />
              )}
              <span>+ Simulasi Chat Masuk</span>
            </button>
          </div>
        </div>
      </div>

      {/* Main Two-Column Chat Workspace */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 min-h-[620px] lg:h-[calc(100vh-220px)]">
        {/* B. Panel Kiri — Daftar Percakapan (Khusus Channel Aktif) */}
        <section className="lg:col-span-4 xl:col-span-4 flex flex-col bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
          <div className="p-3.5 border-b border-[#EFE9D4] dark:border-slate-800 space-y-3">
            {/* Search Input */}
            <div className="relative">
              <Search className="w-4 h-4 text-[#7A6A22]/70 dark:text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder={`Cari pelanggan atau pesan ${meta.name}...`}
                className="w-full pl-9 pr-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/70 dark:bg-slate-900/90 text-[#5C4E0E] dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
              />
            </div>

            {/* Status Filter Segmented Controls */}
            <div className="grid grid-cols-4 gap-1 p-1 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#EFE9D4] dark:border-slate-800">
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
                    className={`px-1.5 py-1.5 rounded-lg text-[11px] font-semibold transition-colors truncate ${
                      active
                        ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602] shadow-xs'
                        : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#EFE9D4]/70 dark:hover:bg-slate-800'
                    }`}
                  >
                    {tab.label}
                    <span className="ml-1 opacity-75 font-mono-num">({tab.count})</span>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Conversation List */}
          <div className="flex-1 overflow-y-auto divide-y divide-[#EFE9D4]/70 dark:divide-slate-800/80">
            {filteredConversations.length === 0 ? (
              <div className="p-8 text-center space-y-2">
                <MessageCircle className="w-7 h-7 mx-auto text-[#7A6A22]/40 dark:text-slate-600" />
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
                    className={`w-full text-left p-3.5 transition-colors flex items-start gap-3 ${
                      isSelected
                        ? 'bg-[#FDF9EC] dark:bg-indigo-950/35'
                        : 'hover:bg-[#FDF9EC]/50 dark:hover:bg-slate-800/45'
                    }`}
                  >
                    {/* Avatar Initials */}
                    <div
                      className={`w-10 h-10 rounded-full flex items-center justify-center text-xs font-bold shrink-0 ${
                        isSelected
                          ? meta.avatarBg
                          : 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-slate-800 dark:text-slate-200'
                      }`}
                    >
                      {getInitials(conv.customerName)}
                    </div>

                    <div className="min-w-0 flex-1 space-y-1">
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-xs sm:text-[13px] font-bold text-[#5C4E0E] dark:text-white truncate">
                          {conv.customerName}
                        </span>
                        <span className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 shrink-0">
                          {formatChatTime(conv.lastMessageAtISO)}
                        </span>
                      </div>

                      <p className="text-xs text-slate-600 dark:text-slate-300 truncate">
                        {isBusy ? (
                          <span className="italic text-[#7A6A22] dark:text-indigo-400">
                            AI CS sedang mengetik balasan...
                          </span>
                        ) : (
                          lastNonSystemMsg?.text || 'Belum ada pesan'
                        )}
                      </p>

                      <div className="flex items-center justify-between gap-2 pt-0.5">
                        {renderStatusText(conv.status)}
                        {conv.unreadCount > 0 && (
                          <span className="inline-flex items-center justify-center min-w-[18px] h-[18px] px-1.5 rounded-full text-[10px] font-mono-num font-bold bg-rose-600 text-white">
                            {conv.unreadCount}
                          </span>
                        )}
                      </div>
                    </div>
                  </button>
                );
              })
            )}
          </div>
        </section>

        {/* C. Panel Kanan — Jendela Percakapan & Asisten AI CS */}
        <section className="lg:col-span-8 xl:col-span-8 flex flex-col bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8E2CC] dark:border-slate-800 overflow-hidden">
          {!activeConversation ? (
            <div className="flex-1 flex flex-col items-center justify-center p-8 text-center space-y-3">
              <div className="w-12 h-12 rounded-2xl bg-[#FDF9EC] dark:bg-slate-800 flex items-center justify-center text-[#7A6A22] dark:text-indigo-400">
                <PlatformGlyph channel={channel} className="w-6 h-6" />
              </div>
              <div className="text-sm font-bold text-[#5C4E0E] dark:text-white">
                Pilih percakapan {meta.name}
              </div>
              <p className="text-xs text-[#7A6A22] dark:text-slate-400 max-w-sm">
                Pilih salah satu pelanggan di panel kiri atau klik &ldquo;+ Simulasi Chat Masuk&rdquo; untuk menguji respons AI CS.
              </p>
            </div>
          ) : (
            <>
              {/* Header Chat */}
              <div className="px-4 py-3.5 border-b border-[#EFE9D4] dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-3 min-w-0">
                  <div
                    className={`w-10 h-10 rounded-full flex items-center justify-center text-xs font-bold shrink-0 ${meta.avatarBg}`}
                  >
                    {getInitials(activeConversation.customerName)}
                  </div>
                  <div className="min-w-0">
                    <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5">
                      <h2 className="text-sm font-bold text-[#5C4E0E] dark:text-white truncate">
                        {activeConversation.customerName}
                      </h2>
                      {activeMemberLabel && (
                        <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#7A6A22] dark:text-amber-300">
                          <UserCheck className="w-3.5 h-3.5" />
                          <span>{activeMemberLabel}</span>
                        </span>
                      )}
                    </div>
                    <div className="text-xs text-[#7A6A22] dark:text-slate-400 flex flex-wrap items-center gap-1.5 font-mono-num">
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

                {/* Conversation Mode Switch & Mark Resolved */}
                <div className="flex flex-wrap items-center gap-1.5">
                  <div className="inline-flex items-center p-0.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700">
                    <button
                      type="button"
                      onClick={() =>
                        setConversationStatus(channel, activeConversation.id, 'ai-auto')
                      }
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                        activeConversation.status === 'ai-auto'
                          ? 'bg-[#7A6A22] text-white dark:bg-[#F9A602]'
                          : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#EFE9D4]/70 dark:hover:bg-slate-800'
                      }`}
                    >
                      <Bot className="w-3.5 h-3.5" />
                      <span>AI Auto-Pilot</span>
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        setConversationStatus(channel, activeConversation.id, 'needs-cs')
                      }
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                        activeConversation.status === 'needs-cs'
                          ? 'bg-amber-600 text-white'
                          : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#EFE9D4]/70 dark:hover:bg-slate-800'
                      }`}
                    >
                      <Headphones className="w-3.5 h-3.5" />
                      <span>Takeover CS</span>
                    </button>
                  </div>

                  <button
                    type="button"
                    onClick={() =>
                      setConversationStatus(channel, activeConversation.id, 'resolved')
                    }
                    disabled={activeConversation.status === 'resolved'}
                    className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold border transition-colors ${
                      activeConversation.status === 'resolved'
                        ? 'bg-emerald-50 dark:bg-emerald-950/40 border-emerald-200 dark:border-emerald-800/70 text-emerald-700 dark:text-emerald-400 cursor-default'
                        : 'bg-white dark:bg-slate-800 border-[#D4CCB0] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200 hover:border-emerald-500 hover:text-emerald-700 dark:hover:text-emerald-400'
                    }`}
                  >
                    <CheckCircle2 className="w-3.5 h-3.5" />
                    <span>
                      {activeConversation.status === 'resolved' ? 'Selesai' : 'Tandai Selesai'}
                    </span>
                  </button>
                </div>
              </div>

              {/* Area Riwayat Pesan */}
              <div className="flex-1 overflow-y-auto p-4 sm:p-5 space-y-3.5 bg-[#FDF9EC]/45 dark:bg-[#0B1021]/60">
                {activeConversation.messages.map((msg) => {
                  if (msg.sender === 'system') {
                    return (
                      <div key={msg.id} className="flex items-center justify-center py-1">
                        <div className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400 bg-[#EFE9D4]/75 dark:bg-slate-800/80 px-3 py-1 rounded-lg text-center">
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
                      <div className="flex items-center gap-1.5 mb-1 px-1 text-[10px] font-semibold">
                        {isCustomer ? (
                          <span className="text-[#7A6A22] dark:text-slate-400">
                            {activeConversation.customerName}
                          </span>
                        ) : isAi ? (
                          <span className="inline-flex items-center gap-1 text-[#5C4E0E] dark:text-indigo-300">
                            <Bot className="w-3 h-3" />
                            <span>AI CS</span>
                          </span>
                        ) : (
                          <span className="inline-flex items-center gap-1 text-emerald-700 dark:text-emerald-400">
                            <Headphones className="w-3 h-3" />
                            <span>CS</span>
                          </span>
                        )}
                        <span className="text-slate-400 font-mono-num">
                          · {formatChatTime(msg.timestampISO)}
                        </span>
                        {isWhatsApp && !isCustomer && msg.deliveryStatus && (
                          <span
                            className={`text-[10px] font-medium ${
                              msg.deliveryStatus === 'failed'
                                ? 'text-rose-600 dark:text-rose-400'
                                : msg.deliveryStatus === 'read'
                                  ? 'text-sky-600 dark:text-sky-400'
                                  : 'text-slate-400'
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

                      <div
                        className={`max-w-[85%] sm:max-w-[76%] rounded-2xl px-4 py-2.5 text-xs sm:text-[13px] leading-relaxed whitespace-pre-wrap ${
                          isCustomer
                            ? 'rounded-tl-sm bg-white dark:bg-[#151C2C] text-slate-800 dark:text-slate-100 border border-[#E8E2CC] dark:border-slate-700/80'
                            : isAi
                              ? 'rounded-tr-sm bg-[#DDD5B8]/85 dark:bg-[#F9A602] text-[#3B3208] dark:text-white border border-[#C9C09D] dark:border-indigo-500/40'
                              : 'rounded-tr-sm bg-emerald-700 dark:bg-emerald-600 text-white'
                        }`}
                      >
                        {msg.text}
                      </div>
                    </div>
                  );
                })}

                {isAiReplying && (
                  <div className="flex flex-col items-end">
                    <div className="flex items-center gap-1 mb-1 px-1 text-[10px] font-semibold text-[#5C4E0E] dark:text-indigo-300">
                      <Bot className="w-3 h-3" />
                      <span>AI CS</span>
                    </div>
                    <div className="inline-flex items-center gap-2 rounded-2xl rounded-tr-sm px-4 py-2.5 text-xs bg-[#DDD5B8]/70 dark:bg-[#F9A602]/30 text-[#5C4E0E] dark:text-indigo-200 border border-[#C9C09D] dark:border-indigo-500/40">
                      <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      <span>Menyusun balasan otomatis berdasarkan Knowledge Base...</span>
                    </div>
                  </div>
                )}

                <div ref={messagesEndRef} />
              </div>

              {/* Area Input & Alat Bantu CS (Bagian Bawah) */}
              <div className="border-t border-[#EFE9D4] dark:border-slate-800 bg-white dark:bg-[#151C2C] p-3.5 space-y-2.5">
                {/* Kotak Mini Simulasi Pesan Pelanggan */}
                <div className="flex flex-wrap items-center gap-1.5 pb-2 border-b border-[#EFE9D4]/80 dark:border-slate-800/80">
                  <span className="text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mr-1">
                    Simulasi Pesan Pelanggan:
                  </span>
                  {CUSTOMER_SIM_SCENARIOS.map((sc) => (
                    <button
                      key={sc.label}
                      type="button"
                      disabled={isAiReplying}
                      onClick={() => handleQuickCustomerScenario(sc.text)}
                      className={`px-2.5 py-1 rounded-lg text-[11px] font-medium border transition-colors disabled:opacity-50 ${
                        sc.tone === 'warn'
                          ? 'border-amber-300 dark:border-amber-700/70 bg-amber-50/70 dark:bg-amber-950/30 text-amber-800 dark:text-amber-300 hover:bg-amber-100 dark:hover:bg-amber-950/60'
                          : 'border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800/80 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#EFE9D4] dark:hover:bg-slate-700'
                      }`}
                    >
                      {sc.label}
                    </button>
                  ))}
                </div>

                {/* Tombol Cepat Minta Saran Balasan AI */}
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <button
                    type="button"
                    onClick={handleRequestSuggestion}
                    disabled={isSuggesting}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold border border-[#D4CCB0] dark:border-indigo-500/40 bg-[#FDF9EC] dark:bg-indigo-950/50 text-[#5C4E0E] dark:text-indigo-200 hover:bg-[#EFE9D4] dark:hover:bg-indigo-950/80 transition-colors disabled:opacity-60"
                  >
                    {isSuggesting ? (
                      <Loader2 className="w-3.5 h-3.5 animate-spin" />
                    ) : (
                      <Sparkles className="w-3.5 h-3.5 text-[#7A6A22] dark:text-indigo-400" />
                    )}
                    <span>
                      {isSuggesting
                        ? 'Menyusun saran balasan AI...'
                        : 'Minta Saran Balasan AI'}
                    </span>
                  </button>

                  <span className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                    {activeConversation.status === 'ai-auto' && chState.aiAutoPilot
                      ? 'Auto-Pilot aktif untuk chat ini · Membalas manual otomatis Takeover CS'
                      : 'Mode CS Manual aktif'}
                  </span>
                </div>

                {/* Text Input & Send Button */}
                <form onSubmit={handleSendCsReply} className="flex items-end gap-2">
                  <textarea
                    ref={composerInputRef}
                    rows={2}
                    value={composerText}
                    onChange={(e) => setComposerText(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && !e.shiftKey) {
                        e.preventDefault();
                        handleSendCsReply();
                      }
                    }}
                    placeholder={`Ketik balasan CS untuk ${activeConversation.customerName} di ${meta.name}... (Enter untuk kirim)`}
                    className="flex-1 resize-none px-3.5 py-2.5 text-xs sm:text-sm rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/60 dark:bg-slate-900 text-slate-800 dark:text-slate-100 placeholder:text-[#7A6A22]/60 dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
                  />
                  <button
                    type="submit"
                    disabled={!composerText.trim()}
                    className="inline-flex items-center justify-center gap-1.5 px-4 py-2.5 h-[42px] rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors disabled:opacity-45 shrink-0"
                  >
                    <Send className="w-4 h-4" />
                    <span>Kirim</span>
                  </button>
                </form>
              </div>
            </>
          )}
        </section>
      </div>

      {/* Modal Pengaturan & Knowledge Base */}
      {settingsOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/60 backdrop-blur-[1px]"
          onClick={() => setSettingsOpen(false)}
        >
          <div
            className="w-full max-w-2xl max-h-[88vh] flex flex-col rounded-2xl bg-white dark:bg-[#151C2C] border border-[#E8E2CC] dark:border-slate-700 shadow-2xl overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            {/* Modal Header */}
            <div className="flex items-center justify-between px-5 py-4 border-b border-[#EFE9D4] dark:border-slate-800">
              <div className="flex items-center gap-2.5">
                <div
                  className={`w-9 h-9 rounded-xl flex items-center justify-center text-white ${meta.accentBg}`}
                >
                  <PlatformGlyph channel={channel} className="w-4 h-4" />
                </div>
                <div>
                  <h3 className="font-display text-base font-bold text-[#5C4E0E] dark:text-white">
                    Pengaturan &amp; Knowledge Base · {meta.name}
                  </h3>
                  <p className="text-xs text-[#7A6A22] dark:text-slate-400">
                    Konfigurasi webhook channel dan SOP/FAQ yang dipakai AI CS {meta.name}.
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setSettingsOpen(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800"
                aria-label="Tutup modal"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* Modal Tabs */}
            <div className="px-5 pt-3 flex items-center gap-2 border-b border-[#EFE9D4] dark:border-slate-800">
              <button
                type="button"
                onClick={() => setSettingsTab('kb')}
                className={`px-3.5 py-2 text-xs font-semibold border-b-2 transition-colors ${
                  settingsTab === 'kb'
                    ? 'border-[#7A6A22] text-[#5C4E0E] dark:border-[#F9A602] dark:text-white'
                    : 'border-transparent text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-slate-200'
                }`}
              >
                Persona &amp; SOP / FAQ AI CS
              </button>
              <button
                type="button"
                onClick={() => setSettingsTab('webhook')}
                className={`px-3.5 py-2 text-xs font-semibold border-b-2 transition-colors ${
                  settingsTab === 'webhook'
                    ? 'border-[#7A6A22] text-[#5C4E0E] dark:border-[#F9A602] dark:text-white'
                    : 'border-transparent text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-slate-200'
                }`}
              >
                Webhook &amp; Kredensial Channel
              </button>
            </div>

            {/* Modal Form Body */}
            <form onSubmit={handleSaveSettings} className="flex-1 overflow-y-auto p-5 space-y-4">
              {settingsTab === 'webhook' ? (
                isWhatsApp ? (
                  <div className="space-y-4">
                    {/* Official Meta Cloud API Status Banner */}
                    <div
                      className={`p-3.5 rounded-xl border text-xs flex items-start justify-between gap-3 ${
                        waMetaStatus.metaApiConfigured
                          ? 'bg-emerald-50/70 dark:bg-emerald-950/30 border-emerald-200 dark:border-emerald-800/70 text-emerald-900 dark:text-emerald-200'
                          : 'bg-amber-50/70 dark:bg-amber-950/30 border-amber-200 dark:border-amber-800/70 text-amber-900 dark:text-amber-200'
                      }`}
                    >
                      <div className="space-y-1">
                        <div className="font-bold flex items-center gap-1.5">
                          <span
                            className={`w-2 h-2 rounded-full ${
                              waMetaStatus.metaApiConfigured ? 'bg-emerald-500' : 'bg-amber-500'
                            }`}
                          />
                          <span>
                            {waMetaStatus.metaApiConfigured
                              ? 'Meta Cloud API Aktif'
                              : 'Menunggu Token API (Konfigurasi .env Server)'}
                          </span>
                        </div>
                        <p className="text-[11px] opacity-90 leading-relaxed">
                          {waMetaStatus.metaApiConfigured
                            ? `Terhubung ke Meta Graph API ${waMetaStatus.apiVersion} · Phone Number ID: ${waMetaStatus.phoneNumberId}. Pesan masuk & balasan CS/AI tersinkron otomatis.`
                            : 'Isi WA_PHONE_NUMBER_ID, WA_ACCESS_TOKEN, dan WA_VERIFY_TOKEN pada file .env server lalu restart server agar balasan terkirim langsung ke WhatsApp asli.'}
                        </p>
                      </div>
                    </div>

                    {/* Copyable Official Webhook Endpoint */}
                    <div>
                      <label className="block text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1.5">
                        Callback Webhook URL (Meta Developer Console)
                      </label>
                      <div className="flex items-center gap-2">
                        <input
                          type="text"
                          readOnly
                          value={waOfficialWebhookUrl}
                          className="flex-1 px-3 py-2 text-xs font-mono-num rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/80 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200"
                        />
                        <button
                          type="button"
                          onClick={handleCopyWebhook}
                          className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#D4CCB0] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-slate-700 transition-colors"
                        >
                          {copiedWebhook ? (
                            <Check className="w-3.5 h-3.5 text-emerald-600" />
                          ) : (
                            <Copy className="w-3.5 h-3.5" />
                          )}
                          <span>{copiedWebhook ? 'Tersalin' : 'Salin'}</span>
                        </button>
                      </div>
                      <p className="text-[11px] text-[#7A6A22] dark:text-slate-400 mt-1">
                        Endpoint resmi: <span className="font-mono-num">/api/whatsapp/webhook</span> (subscribe ke field <span className="font-mono-num">messages</span>).
                      </p>
                    </div>

                    {/* Copyable Verify Token */}
                    <div>
                      <label className="block text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1.5">
                        Verify Token (<span className="font-mono-num">WA_VERIFY_TOKEN</span>)
                      </label>
                      <div className="flex items-center gap-2">
                        <input
                          type="text"
                          readOnly
                          value={
                            waMetaStatus.verifyToken ||
                            'Belum diatur di .env server (WA_VERIFY_TOKEN)'
                          }
                          className="flex-1 px-3 py-2 text-xs font-mono-num rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/80 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200"
                        />
                        <button
                          type="button"
                          onClick={handleCopyVerifyToken}
                          disabled={!waMetaStatus.verifyToken}
                          className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#D4CCB0] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-slate-700 transition-colors disabled:opacity-50"
                        >
                          {copiedVerifyToken ? (
                            <Check className="w-3.5 h-3.5 text-emerald-600" />
                          ) : (
                            <Copy className="w-3.5 h-3.5" />
                          )}
                          <span>{copiedVerifyToken ? 'Tersalin' : 'Salin'}</span>
                        </button>
                      </div>
                    </div>

                    {/* Read-Only Server Environment Summary */}
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
                      <div className="p-3 rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/50 dark:bg-slate-900/60">
                        <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                          WA_PHONE_NUMBER_ID
                        </div>
                        <div className="font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-100 mt-0.5 truncate">
                          {waMetaStatus.phoneNumberId || 'Belum diisi di .env'}
                        </div>
                      </div>
                      <div className="p-3 rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/50 dark:bg-slate-900/60">
                        <div className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                          WA_API_VERSION · WA_ACCESS_TOKEN
                        </div>
                        <div className="font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-100 mt-0.5">
                          {waMetaStatus.apiVersion} ·{' '}
                          {waMetaStatus.metaApiConfigured ? 'Token Tersimpan di Server' : 'Belum Diisi'}
                        </div>
                      </div>
                    </div>
                  </div>
                ) : (
                  <div className="space-y-4">
                    <div>
                      <label className="block text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1.5">
                        Webhook URL ({meta.name})
                      </label>
                      <div className="flex items-center gap-2">
                        <input
                          type="text"
                          readOnly
                          value={chState.settings.webhookUrl}
                          className="flex-1 px-3 py-2 text-xs font-mono-num rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/80 dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-200"
                        />
                        <button
                          type="button"
                          onClick={handleCopyWebhook}
                          className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#D4CCB0] dark:border-slate-700 bg-white dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FDF9EC] dark:hover:bg-slate-700 transition-colors"
                        >
                          {copiedWebhook ? (
                            <Check className="w-3.5 h-3.5 text-emerald-600" />
                          ) : (
                            <Copy className="w-3.5 h-3.5" />
                          )}
                          <span>{copiedWebhook ? 'Tersalin' : 'Salin'}</span>
                        </button>
                      </div>
                    </div>

                    <div>
                      <label className="block text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1.5">
                        {meta.accountIdLabel}
                      </label>
                      <input
                        type="text"
                        value={draftAccountId}
                        onChange={(e) => setDraftAccountId(e.target.value)}
                        placeholder={`Masukkan ${meta.accountIdLabel}...`}
                        className="w-full px-3 py-2 text-xs font-mono-num rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-slate-800 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
                      />
                    </div>

                    <div>
                      <label className="block text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1.5">
                        API Token / Access Token ({meta.name})
                      </label>
                      <input
                        type="password"
                        value={draftToken}
                        onChange={(e) => setDraftToken(e.target.value)}
                        placeholder={`Tempel Access Token integrasi ${meta.name}...`}
                        className="w-full px-3 py-2 text-xs font-mono-num rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-slate-800 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
                      />
                      <p className="text-[11px] text-[#7A6A22] dark:text-slate-400 mt-1">
                        Digunakan untuk otentikasi webhook resmi kanal {meta.name} (Meta Graph / TikTok Business).
                      </p>
                    </div>
                  </div>
                )
              ) : (
                <div className="space-y-4">
                  {isWhatsApp && (
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      <div>
                        <label className="block text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                          Nama Bot WhatsApp
                        </label>
                        <input
                          type="text"
                          value={draftBotName}
                          onChange={(e) => setDraftBotName(e.target.value)}
                          className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-slate-800 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                          Kata Kunci Eskalasi Otomatis (pisah koma)
                        </label>
                        <input
                          type="text"
                          value={draftEscalationKeywords}
                          onChange={(e) => setDraftEscalationKeywords(e.target.value)}
                          placeholder="komplain,rusak,refund,admin,manusia"
                          className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-slate-800 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
                        />
                      </div>
                    </div>
                  )}

                  <div>
                    <label className="block text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                      Persona &amp; Gaya Komunikasi AI CS
                    </label>
                    <textarea
                      rows={2}
                      value={draftPersona}
                      onChange={(e) => setDraftPersona(e.target.value)}
                      className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-slate-800 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
                    />
                  </div>

                  <div>
                    <div className="flex items-center justify-between mb-1">
                      <label className="text-xs font-semibold text-[#5C4E0E] dark:text-slate-200">
                        Info Stok &amp; Harga Produk
                      </label>
                      <button
                        type="button"
                        onClick={() => setDraftStockPrice(buildCatalogSyncText())}
                        className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#7A6A22] dark:text-indigo-400 hover:underline"
                      >
                        <RefreshCw className="w-3 h-3" />
                        <span>Ambil dari Master Produk</span>
                      </button>
                    </div>
                    <textarea
                      rows={3}
                      value={draftStockPrice}
                      onChange={(e) => setDraftStockPrice(e.target.value)}
                      className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-slate-800 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                      Promo Berjalan
                    </label>
                    <textarea
                      rows={2}
                      value={draftPromos}
                      onChange={(e) => setDraftPromos(e.target.value)}
                      className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-slate-800 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
                    />
                  </div>

                  <div>
                    <div className="flex items-center justify-between mb-1">
                      <label className="text-xs font-semibold text-[#5C4E0E] dark:text-slate-200">
                        Lokasi Cabang &amp; Jam Operasional
                      </label>
                      <button
                        type="button"
                        onClick={() => setDraftBranches(buildBranchesSyncText())}
                        className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#7A6A22] dark:text-indigo-400 hover:underline"
                      >
                        <RefreshCw className="w-3 h-3" />
                        <span>Ambil dari Master Cabang</span>
                      </button>
                    </div>
                    <textarea
                      rows={2}
                      value={draftBranches}
                      onChange={(e) => setDraftBranches(e.target.value)}
                      className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-slate-800 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 mb-1">
                      Aturan Retur &amp; Eskalasi Komplain
                    </label>
                    <textarea
                      rows={2}
                      value={draftReturnPolicy}
                      onChange={(e) => setDraftReturnPolicy(e.target.value)}
                      className="w-full px-3 py-2 text-xs rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC]/50 dark:bg-slate-900 text-slate-800 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-[#7A6A22]/30 dark:focus:ring-[#F9A602]/40"
                    />
                  </div>
                </div>
              )}

              {/* Modal Footer */}
              <div className="pt-3 border-t border-[#EFE9D4] dark:border-slate-800 flex items-center justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setSettingsOpen(false)}
                  className="px-4 py-2 rounded-xl border border-[#D4CCB0] dark:border-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FDF9EC] dark:hover:bg-slate-800 transition-colors"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
                >
                  Simpan Pengaturan
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
