import React, { useEffect, useState } from 'react';
import {
  Bot,
  CheckCircle2,
  Globe,
  KeyRound,
  Loader2,
  MessageSquarePlus,
  Save,
  Settings2,
  Sparkles,
} from 'lucide-react';
import {
  CHATBOT_CHANNELS,
  ChatbotChannelId,
  useChatbot,
} from '../../context/ChatbotContext';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { useLanguage } from '../../context/LanguageContext';
import { canUserManageChatbotApi } from '../../utils/permissionUtils';

const CHANNEL_ORDER: ChatbotChannelId[] = ['whatsapp', 'instagram', 'facebook', 'tiktok'];

export const ChatbotSettingsView: React.FC = () => {
  const {
    channels,
    waMetaStatus,
    toggleChannelAutoPilot,
    updateChannelSettings,
    simulateIncomingConversation,
  } = useChatbot();
  const { currentUser, pushToast } = useRetailStore();
  const { t } = useLanguage();

  const canSeeConnectionPanel = canUserManageChatbotApi(
    currentUser?.permissions,
    currentUser?.role
  );

  const [activeChannel, setActiveChannel] = useState<ChatbotChannelId>('whatsapp');
  const [simulatingIncoming, setSimulatingIncoming] = useState(false);
  const chState = channels[activeChannel];
  const chMeta = CHATBOT_CHANNELS[activeChannel];

  const [webhookUrl, setWebhookUrl] = useState(chState.settings.webhookUrl);
  const [accountId, setAccountId] = useState(chState.settings.accountId);
  const [apiToken, setApiToken] = useState(chState.settings.apiToken);
  const [persona, setPersona] = useState(chState.settings.knowledgeBase.persona);
  const [stockAndPriceInfo, setStockAndPriceInfo] = useState(
    chState.settings.knowledgeBase.stockAndPriceInfo
  );
  const [activePromos, setActivePromos] = useState(chState.settings.knowledgeBase.activePromos);
  const [branchLocations, setBranchLocations] = useState(
    chState.settings.knowledgeBase.branchLocations
  );
  const [returnPolicy, setReturnPolicy] = useState(chState.settings.knowledgeBase.returnPolicy);

  useEffect(() => {
    const s = channels[activeChannel].settings;
    setWebhookUrl(s.webhookUrl);
    setAccountId(s.accountId);
    setApiToken(s.apiToken);
    setPersona(s.knowledgeBase.persona);
    setStockAndPriceInfo(s.knowledgeBase.stockAndPriceInfo);
    setActivePromos(s.knowledgeBase.activePromos);
    setBranchLocations(s.knowledgeBase.branchLocations);
    setReturnPolicy(s.knowledgeBase.returnPolicy);
  }, [activeChannel, channels]);

  const handleSave = (e: React.FormEvent) => {
    e.preventDefault();
    updateChannelSettings(activeChannel, {
      ...(canSeeConnectionPanel
        ? {
            webhookUrl: webhookUrl.trim(),
            accountId: accountId.trim(),
            apiToken: apiToken.trim(),
          }
        : {}),
      knowledgeBase: {
        persona,
        stockAndPriceInfo,
        activePromos,
        branchLocations,
        returnPolicy,
      },
    });
    pushToast(`${t('chatbotSavedToast')} (${chMeta.name})`, 'success');
  };

  const handleSimulateIncoming = async () => {
    if (simulatingIncoming) return;
    setSimulatingIncoming(true);
    try {
      await simulateIncomingConversation(activeChannel);
      pushToast(`Simulasi chat masuk ditambahkan ke ${chMeta.name}`, 'success');
    } finally {
      setSimulatingIncoming(false);
    }
  };

  return (
    <div className="space-y-5 animate-fade-in">
      {/* Header */}
      <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E6DCC6] dark:border-slate-800 p-4 sm:p-5 shadow-xs flex flex-col xl:flex-row xl:items-center xl:justify-between gap-4">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 rounded-xl bg-[#FAF6EF] dark:bg-indigo-950/60 border border-[#E6DCC6] dark:border-indigo-800/50 flex items-center justify-center shrink-0">
            <Settings2 className="w-5 h-5 text-[#B8860B] dark:text-[#F9A602]" />
          </div>
          <h1 className="font-display text-xl font-bold text-[#3B2314] dark:text-white tracking-tight">
            {t('chatbotSettingsTitle')}
          </h1>
        </div>

        {/* Channel Tabs + Quick Controls (AI Auto-Pilot, + Simulasi Chat, Refresh) */}
        <div className="flex flex-wrap items-center gap-2">
          {/* AI Auto-Pilot ON/OFF Toggle */}
          <button
            type="button"
            role="switch"
            aria-checked={chState.aiAutoPilot}
            onClick={() => toggleChannelAutoPilot(activeChannel)}
            className={`inline-flex items-center gap-2 px-3 py-1.5 rounded-xl border text-xs font-semibold transition-colors ${
              chState.aiAutoPilot
                ? 'bg-[#FDF9EC] dark:bg-indigo-950/50 border-[#D4CCB0] dark:border-indigo-500/40 text-[#5C4E0E] dark:text-indigo-200'
                : 'bg-slate-50 dark:bg-slate-900 border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-400'
            }`}
          >
            <Bot
              className={`w-3.5 h-3.5 ${
                chState.aiAutoPilot ? 'text-[#7A6A22] dark:text-indigo-400' : 'text-slate-400'
              }`}
            />
            <span>AI Auto-Pilot</span>
            <span
              className={`relative inline-flex h-4 w-7 items-center rounded-full transition-colors ${
                chState.aiAutoPilot
                  ? 'bg-[#7A6A22] dark:bg-[#F9A602]'
                  : 'bg-slate-300 dark:bg-slate-700'
              }`}
            >
              <span
                className={`inline-block h-3 w-3 transform rounded-full bg-white transition-transform ${
                  chState.aiAutoPilot ? 'translate-x-3.5' : 'translate-x-0.5'
                }`}
              />
            </span>
            <span className="text-[10px] font-bold">{chState.aiAutoPilot ? 'ON' : 'OFF'}</span>
          </button>

          {/* Simulate Incoming Chat */}
          <button
            type="button"
            onClick={handleSimulateIncoming}
            disabled={simulatingIncoming}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors disabled:opacity-60"
          >
            {simulatingIncoming ? (
              <Loader2 className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <MessageSquarePlus className="w-3.5 h-3.5" />
            )}
            <span>+ Simulasi Chat</span>
          </button>

          <TableRefreshButton size="sm" />

          <div className="inline-flex flex-wrap p-1 rounded-xl bg-[#FAF6EF] dark:bg-slate-900 border border-[#E6DCC6] dark:border-slate-800 gap-1">
            {CHANNEL_ORDER.map((chId) => {
              const meta = CHATBOT_CHANNELS[chId];
              const selected = activeChannel === chId;
              return (
                <button
                  key={chId}
                  type="button"
                  onClick={() => setActiveChannel(chId)}
                  className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                    selected
                      ? 'bg-[#3B2314] text-[#F5D061] dark:bg-[#F9A602] dark:text-white shadow-xs'
                      : 'text-[#6B4E31] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
                  }`}
                >
                  {meta.name}
                </button>
              );
            })}
          </div>
        </div>
      </div>

      {/* Main Form */}
      <form onSubmit={handleSave} className="grid grid-cols-1 lg:grid-cols-3 gap-5">
        {/* Left: Connection & Auto-Pilot (Hidden for users without canManageChatbotApi, e.g. Admin CS) */}
        {canSeeConnectionPanel && (
          <div className="bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E6DCC6] dark:border-slate-800 p-5 shadow-xs space-y-4">
            <div className="flex items-center justify-between gap-2 pb-3 border-b border-[#EFE9D4] dark:border-slate-800">
              <div className="flex items-center gap-2">
                <Bot className="w-4 h-4 text-[#D4A017] dark:text-[#F9A602]" />
                <h2 className="font-display text-sm font-bold text-[#3B2314] dark:text-white">
                  {chMeta.name} — Koneksi &amp; AI
                </h2>
              </div>
              {activeChannel === 'whatsapp' && waMetaStatus.loaded && (
                <span
                  className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[10px] font-bold ${
                    waMetaStatus.metaApiConfigured
                      ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-300'
                      : 'bg-amber-100 text-amber-800 dark:bg-amber-950/60 dark:text-amber-300'
                  }`}
                >
                  <CheckCircle2 className="w-3 h-3" />
                  {waMetaStatus.metaApiConfigured ? 'Meta API Live' : 'Mode Simulasi'}
                </span>
              )}
            </div>

            <label className="flex items-center justify-between gap-3 p-3 rounded-xl bg-[#FAF6EF] dark:bg-slate-900 border border-[#E6DCC6] dark:border-slate-800 cursor-pointer">
              <div className="flex items-center gap-2.5">
                <Sparkles className="w-4 h-4 text-[#D4A017] dark:text-[#F9A602]" />
                <span className="text-xs font-semibold text-[#3B2314] dark:text-slate-100">
                  {t('chatbotAutoPilot')}
                </span>
              </div>
              <input
                type="checkbox"
                checked={chState.aiAutoPilot}
                onChange={(e) => toggleChannelAutoPilot(activeChannel, e.target.checked)}
                className="w-4 h-4 rounded border-[#C9C09D] dark:border-slate-600 text-[#3B2314] dark:text-[#F9A602] focus:ring-[#D4A017]"
              />
            </label>

            <div className="space-y-3 text-xs">
              <div>
                <label className="flex items-center gap-1.5 font-semibold text-[#5A3A22] dark:text-slate-300 mb-1">
                  <Globe className="w-3.5 h-3.5 text-[#B8860B] dark:text-indigo-400" />
                  <span>{t('chatbotWebhookUrl')}</span>
                </label>
                <input
                  type="text"
                  value={webhookUrl}
                  onChange={(e) => setWebhookUrl(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-[#FAF6EF]/60 dark:bg-[#0F172A] text-[#3B2314] dark:text-white font-mono-num text-[11px]"
                />
              </div>

              <div>
                <label className="block font-semibold text-[#5A3A22] dark:text-slate-300 mb-1">
                  {chMeta.accountIdLabel || t('chatbotAccountId')}
                </label>
                <input
                  type="text"
                  value={accountId}
                  onChange={(e) => setAccountId(e.target.value)}
                  className="w-full px-3 py-2 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-[#FAF6EF]/60 dark:bg-[#0F172A] text-[#3B2314] dark:text-white font-mono-num text-[11px]"
                />
              </div>

              <div>
                <label className="flex items-center gap-1.5 font-semibold text-[#5A3A22] dark:text-slate-300 mb-1">
                  <KeyRound className="w-3.5 h-3.5 text-[#B8860B] dark:text-indigo-400" />
                  <span>{t('chatbotApiToken')}</span>
                </label>
                <input
                  type="password"
                  value={apiToken}
                  onChange={(e) => setApiToken(e.target.value)}
                  placeholder="••••••••••••"
                  className="w-full px-3 py-2 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-[#FAF6EF]/60 dark:bg-[#0F172A] text-[#3B2314] dark:text-white font-mono-num text-[11px]"
                />
              </div>
            </div>

            <button
              type="submit"
              className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-[#3B2314] hover:bg-[#5A3A22] dark:bg-[#F9A602] dark:hover:bg-indigo-500 text-white text-xs font-semibold transition-colors"
            >
              <Save className="w-4 h-4 text-[#D4A017] dark:text-white" />
              <span>{t('chatbotSaveSettings')}</span>
            </button>
          </div>
        )}

        {/* Right: Knowledge Base Fields */}
        <div
          className={`${
            canSeeConnectionPanel ? 'lg:col-span-2' : 'lg:col-span-3'
          } bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E6DCC6] dark:border-slate-800 p-5 shadow-xs space-y-4 text-xs`}
        >
          <div className="flex items-center justify-between gap-2 pb-3 border-b border-[#EFE9D4] dark:border-slate-800">
            <h2 className="font-display text-sm font-bold text-[#3B2314] dark:text-white">
              Pengaturan &amp; Knowledge Base — {chMeta.name}
            </h2>
            {!canSeeConnectionPanel && (
              <button
                type="submit"
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-1.5 rounded-xl bg-[#3B2314] hover:bg-[#5A3A22] dark:bg-[#F9A602] dark:hover:bg-indigo-500 text-white text-xs font-semibold transition-colors"
              >
                <Save className="w-3.5 h-3.5 text-[#D4A017] dark:text-white" />
                <span>Simpan Knowledge Base</span>
              </button>
            )}
          </div>

          <div>
            <label className="block font-semibold text-[#5A3A22] dark:text-slate-300 mb-1">
              {t('chatbotPersona')}
            </label>
            <textarea
              rows={2}
              value={persona}
              onChange={(e) => setPersona(e.target.value)}
              className="w-full px-3 py-2 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-[#FAF6EF]/60 dark:bg-[#0F172A] text-[#3B2314] dark:text-white leading-relaxed"
            />
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div>
              <label className="block font-semibold text-[#5A3A22] dark:text-slate-300 mb-1">
                {t('chatbotStockInfo')}
              </label>
              <textarea
                rows={4}
                value={stockAndPriceInfo}
                onChange={(e) => setStockAndPriceInfo(e.target.value)}
                className="w-full px-3 py-2 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-[#FAF6EF]/60 dark:bg-[#0F172A] text-[#3B2314] dark:text-white leading-relaxed"
              />
            </div>

            <div>
              <label className="block font-semibold text-[#5A3A22] dark:text-slate-300 mb-1">
                {t('chatbotActivePromos')}
              </label>
              <textarea
                rows={4}
                value={activePromos}
                onChange={(e) => setActivePromos(e.target.value)}
                className="w-full px-3 py-2 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-[#FAF6EF]/60 dark:bg-[#0F172A] text-[#3B2314] dark:text-white leading-relaxed"
              />
            </div>

            <div>
              <label className="block font-semibold text-[#5A3A22] dark:text-slate-300 mb-1">
                {t('chatbotBranches')}
              </label>
              <textarea
                rows={3}
                value={branchLocations}
                onChange={(e) => setBranchLocations(e.target.value)}
                className="w-full px-3 py-2 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-[#FAF6EF]/60 dark:bg-[#0F172A] text-[#3B2314] dark:text-white leading-relaxed"
              />
            </div>

            <div>
              <label className="block font-semibold text-[#5A3A22] dark:text-slate-300 mb-1">
                {t('chatbotReturnPolicy')}
              </label>
              <textarea
                rows={3}
                value={returnPolicy}
                onChange={(e) => setReturnPolicy(e.target.value)}
                className="w-full px-3 py-2 rounded-xl border border-[#E6DCC6] dark:border-slate-700 bg-[#FAF6EF]/60 dark:bg-[#0F172A] text-[#3B2314] dark:text-white leading-relaxed"
              />
            </div>
          </div>
        </div>
      </form>
    </div>
  );
};
