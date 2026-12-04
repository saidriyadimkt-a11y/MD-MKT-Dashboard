import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Sparkles,
  Send,
  Plus,
  Trash2,
  Globe,
  Zap,
  BrainCircuit,
  MessageSquare,
  ExternalLink,
  Download,
  ChevronDown,
  ChevronUp,
  Store,
  PackageX,
  TrendingUp,
  Database,
  Check,
  Coins,
  Wrench,
  Layers,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { useAuth } from '../../context/AuthContext';
import { apiFetch } from '../../lib/apiClient';
import {
  AiChatMessage,
  AiChatSession,
  AiGroundingSource,
  AiModelMode,
  AiTokenUsage,
  AiToolCallTrace,
} from '../../types/retail';
import { formatCompactIDR, formatIDR, formatPercent } from '../../utils/formatters';
import {
  filterBranchesBySelection,
  formatBranchSelectionLabel,
} from '../../utils/branchFilter';
import {
  isEligibleForOosByTag,
  normalizeTagCode,
  readTagProductRules,
} from '../../utils/tagProductRules';
import { resolveLineNsAndGp } from '../../utils/gmMetrics';
import { deduplicateTransactions } from '../../utils/salesDedup';
import { readMarketplaceSalesDataset } from '../../utils/marketplaceSalesEngine';
import { REFERENCE_TODAY_ISO } from '../../data/seedData';
import {
  ReportSlideDeck,
  ReportSlideItem,
  SlideshowTriggerButton,
} from '../common/ReportSlideshow';

const LOCAL_SESSIONS_KEY = 'retailpulse_v2_ai_sessions';
const LOCAL_MESSAGES_KEY = 'retailpulse_v2_ai_messages';

interface AiTierOptionMeta {
  id: AiModelMode;
  name: string;
  shortLabel: string;
  engineLabel: string;
  tokenBadge: string;
  description: string;
  accentClass: string;
  badgeBgClass: string;
}

const AI_TIER_OPTIONS: AiTierOptionMeta[] = [
  {
    id: 'fast',
    name: 'Fast',
    shortLabel: 'Fast',
    engineLabel: 'Gemini Flash-Lite',
    tokenBadge: 'Hemat Token',
    description: 'Respon tercepat & paling irit token untuk rekap KPI harian dan cek angka singkat.',
    accentClass: 'text-amber-600 dark:text-amber-400',
    badgeBgClass: 'bg-amber-50 text-amber-700 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-800',
  },
  {
    id: 'standard',
    name: 'Balanced',
    shortLabel: 'Balanced',
    engineLabel: 'Gemini · Thinking Low',
    tokenBadge: 'Token Sedang',
    description: 'Seimbang antara kecepatan & ketajaman untuk diagnosa rutin Sales, %GM, OOS & Web Search.',
    accentClass: 'text-[#F9A602] dark:text-indigo-400',
    badgeBgClass: 'bg-indigo-50 text-indigo-700 border-indigo-200 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-800',
  },
  {
    id: 'deep',
    name: 'Deep Thinking',
    shortLabel: 'Deep Thinking',
    engineLabel: 'Gemini · Thinking High',
    tokenBadge: 'Penalaran Tinggi',
    description: 'Penalaran bertahap lintas modul (Sales, %GM, OOS/OFMB, CRM Member, Marketplace) + simulasi dampak.',
    accentClass: 'text-violet-600 dark:text-violet-400',
    badgeBgClass: 'bg-violet-50 text-violet-700 border-violet-200 dark:bg-violet-950/60 dark:text-violet-300 dark:border-violet-800',
  },
  {
    id: 'agentic',
    name: 'Agentic SQL',
    shortLabel: 'Agentic SQL',
    engineLabel: 'Thinking High + PostgreSQL',
    tokenBadge: 'Live Database',
    description: 'Investigasi langsung ke database PostgreSQL (read-only) untuk membedah SKU, cabang, atau tanggal spesifik.',
    accentClass: 'text-emerald-600 dark:text-emerald-400',
    badgeBgClass: 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800',
  },
];

function getTierMeta(mode?: AiModelMode): AiTierOptionMeta {
  return AI_TIER_OPTIONS.find((t) => t.id === mode) ?? AI_TIER_OPTIONS[1];
}

function renderTierIcon(mode: AiModelMode, className = 'w-4 h-4') {
  if (mode === 'fast') return <Zap className={className} />;
  if (mode === 'deep') return <BrainCircuit className={className} />;
  if (mode === 'agentic') return <Database className={className} />;
  return <Sparkles className={className} />;
}

interface PromptPreset {
  id: string;
  title: string;
  subtitle: string;
  prompt: string;
  enableWebSearch: boolean;
  mode: AiModelMode;
}

const PROMPT_PRESETS: PromptPreset[] = [
  {
    id: 'perf-gm',
    title: 'Diagnosa Sales & Anomali %GM',
    subtitle: 'Bedah akar masalah penurunan Growth & SKU margin rendah/negatif',
    prompt:
      'Analisa performa NS, GP, dan %GM periode aktif lintas cabang dan subdepartment. Soroti anomali SKU bermargin rendah/negatif, lalu susun 3 langkah perbaikan konkret beserta estimasi tambahan GP.',
    enableWebSearch: false,
    mode: 'deep',
  },
  {
    id: 'agentic-sku-oos',
    title: 'Investigasi Database OOS Tag OFMB',
    subtitle: 'Query langsung PostgreSQL untuk SKU OOS berulang & lost sales',
    prompt:
      'Gunakan tool database untuk mengaudit item Out of Stock (OOS) khususnya tag inti OFMB (O, F, M, B) pada periode terbaru. Tampilkan 10 SKU paling sering OOS beserta toko terdampak dan prioritas restok 7 hari.',
    enableWebSearch: false,
    mode: 'agentic',
  },
  {
    id: 'cross-module-exec',
    title: 'Executive Briefing Lintas Modul',
    subtitle: 'Padukan Toko Offline, CRM Member RFM, dan Marketplace Settlement',
    prompt:
      'Susun Executive Briefing menyeluruh yang menghubungkan performa Toko Offline (SPD/STD/APC), loyalitas CRM Member (repeat rate), dan performa Marketplace (Net Sales vs Biaya vs Net Settlement). Berikan prioritas strategis bulan ini.',
    enableWebSearch: false,
    mode: 'deep',
  },
  {
    id: 'market-search',
    title: 'Riset Tren Pasar Retail (Web)',
    subtitle: 'Padukan data toko dengan tren harga & konsumen terkini',
    prompt:
      'Cari tren ritel dan kebutuhan konsumen terkini di Indonesia untuk kategori Kurma, Madu/Herbal, Minuman, dan Perlengkapan Ibadah, lalu hubungkan dengan performa stok & penjualan toko kami saat ini.',
    enableWebSearch: true,
    mode: 'standard',
  },
];

function renderInlineMarkdown(text: string): React.ReactNode[] {
  const parts = text.split(/(\*\*[^*]+\*\*|`[^`]+`)/g);
  return parts.map((part, idx) => {
    if (part.startsWith('**') && part.endsWith('**')) {
      return (
        <strong key={idx} className="font-semibold text-slate-900 dark:text-white">
          {part.slice(2, -2)}
        </strong>
      );
    }
    if (part.startsWith('`') && part.endsWith('`')) {
      return (
        <code
          key={idx}
          className="px-1.5 py-0.5 rounded bg-slate-100 dark:bg-slate-800 text-[#F9A602] dark:text-indigo-300 font-mono text-[12px]"
        >
          {part.slice(1, -1)}
        </code>
      );
    }
    return <React.Fragment key={idx}>{part}</React.Fragment>;
  });
}

const MarkdownAnalysis: React.FC<{ content: string }> = ({ content }) => {
  const lines = content.split('\n');
  const blocks: React.ReactNode[] = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i];
    const trimmed = line.trim();

    if (!trimmed) {
      i++;
      continue;
    }

    // Markdown table block
    if (
      trimmed.startsWith('|') &&
      i + 1 < lines.length &&
      /^\|[\s:|-]+\|/.test(lines[i + 1].trim())
    ) {
      const headerCells = trimmed
        .slice(1, trimmed.endsWith('|') ? -1 : undefined)
        .split('|')
        .map((c) => c.trim());
      i += 2; // skip header & separator
      const rows: string[][] = [];
      while (i < lines.length && lines[i].trim().startsWith('|')) {
        const rowLine = lines[i].trim();
        const cells = rowLine
          .slice(1, rowLine.endsWith('|') ? -1 : undefined)
          .split('|')
          .map((c) => c.trim());
        rows.push(cells);
        i++;
      }
      blocks.push(
        <div
          key={`tbl-${i}`}
          className="my-3 overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-700"
        >
          <table className="w-full text-left text-xs border-collapse">
            <thead className="bg-slate-50 dark:bg-slate-800/80 text-slate-600 dark:text-slate-300">
              <tr>
                {headerCells.map((cell, ci) => (
                  <th
                    key={ci}
                    className="px-3 py-2 font-semibold border-b border-slate-200 dark:border-slate-700 whitespace-nowrap"
                  >
                    {renderInlineMarkdown(cell)}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800 bg-white dark:bg-slate-900">
              {rows.map((row, ri) => (
                <tr key={ri} className="hover:bg-slate-50/70 dark:hover:bg-slate-800/40">
                  {headerCells.map((_, ci) => (
                    <td
                      key={ci}
                      className="px-3 py-2 text-slate-700 dark:text-slate-200 font-mono-num whitespace-nowrap"
                    >
                      {renderInlineMarkdown(row[ci] ?? '')}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      );
      continue;
    }

    // Headings
    if (trimmed.startsWith('### ')) {
      blocks.push(
        <h4
          key={`h3-${i}`}
          className="font-display text-sm font-bold text-slate-900 dark:text-white mt-3.5 mb-1.5"
        >
          {renderInlineMarkdown(trimmed.slice(4))}
        </h4>
      );
      i++;
      continue;
    }
    if (trimmed.startsWith('## ')) {
      blocks.push(
        <h3
          key={`h2-${i}`}
          className="font-display text-[15px] font-bold text-slate-900 dark:text-white mt-4 mb-1.5"
        >
          {renderInlineMarkdown(trimmed.slice(3))}
        </h3>
      );
      i++;
      continue;
    }
    if (trimmed.startsWith('# ')) {
      blocks.push(
        <h2
          key={`h1-${i}`}
          className="font-display text-base font-bold text-slate-900 dark:text-white mt-4 mb-2"
        >
          {renderInlineMarkdown(trimmed.slice(2))}
        </h2>
      );
      i++;
      continue;
    }

    // Unordered list
    if (/^[-*]\s+/.test(trimmed)) {
      const items: string[] = [];
      while (i < lines.length && /^[-*]\s+/.test(lines[i].trim())) {
        items.push(lines[i].trim().replace(/^[-*]\s+/, ''));
        i++;
      }
      blocks.push(
        <ul key={`ul-${i}`} className="my-2 space-y-1.5 pl-4 list-disc text-slate-700 dark:text-slate-200">
          {items.map((it, idx) => (
            <li key={idx} className="leading-relaxed">
              {renderInlineMarkdown(it)}
            </li>
          ))}
        </ul>
      );
      continue;
    }

    // Ordered list
    if (/^\d+\.\s+/.test(trimmed)) {
      const items: string[] = [];
      while (i < lines.length && /^\d+\.\s+/.test(lines[i].trim())) {
        items.push(lines[i].trim().replace(/^\d+\.\s+/, ''));
        i++;
      }
      blocks.push(
        <ol key={`ol-${i}`} className="my-2 space-y-1.5 pl-5 list-decimal text-slate-700 dark:text-slate-200">
          {items.map((it, idx) => (
            <li key={idx} className="leading-relaxed">
              {renderInlineMarkdown(it)}
            </li>
          ))}
        </ol>
      );
      continue;
    }

    // Paragraph
    blocks.push(
      <p key={`p-${i}`} className="leading-relaxed text-slate-700 dark:text-slate-200 my-1.5">
        {renderInlineMarkdown(trimmed)}
      </p>
    );
    i++;
  }

  return <div className="text-[13.5px] space-y-1">{blocks}</div>;
};

export const AiAnalisaView: React.FC = () => {
  const {
    accessibleBranches: branches,
    currentUser,
    products,
    itemTargets,
    dailyStockSnapshots,
    histBaselines,
    filters,
    dateBounds,
    filteredTransactions,
    kpiSummary,
    branchPerformance,
    calendarComparisonMode,
    resolveItemHierarchy,
    pushToast,
  } = useRetailStore();
  const { user, dbConnected } = useAuth();

  const [sessions, setSessions] = useState<AiChatSession[]>(() => {
    try {
      const raw = localStorage.getItem(LOCAL_SESSIONS_KEY);
      return raw ? (JSON.parse(raw) as AiChatSession[]) : [];
    } catch {
      return [];
    }
  });

  const [localMessagesBySession, setLocalMessagesBySession] = useState<
    Record<string, AiChatMessage[]>
  >(() => {
    try {
      const raw = localStorage.getItem(LOCAL_MESSAGES_KEY);
      return raw ? (JSON.parse(raw) as Record<string, AiChatMessage[]>) : {};
    } catch {
      return {};
    }
  });

  const [serverMessages, setServerMessages] = useState<AiChatMessage[]>([]);
  const [activeSessionId, setActiveSessionId] = useState<string | null>(null);
  const [modelMode, setModelMode] = useState<AiModelMode>('standard');
  const [tierMenuOpen, setTierMenuOpen] = useState(false);
  const [enableWebSearch, setEnableWebSearch] = useState<boolean>(true);
  const [inputText, setInputText] = useState('');
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [showContextMobile, setShowContextMobile] = useState(false);
  const [slideshowOpen, setSlideshowOpen] = useState(false);

  const messagesEndRef = useRef<HTMLDivElement | null>(null);
  const tierMenuRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!tierMenuOpen) return;
    const handleOutside = (ev: MouseEvent) => {
      if (tierMenuRef.current && !tierMenuRef.current.contains(ev.target as Node)) {
        setTierMenuOpen(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    return () => document.removeEventListener('mousedown', handleOutside);
  }, [tierMenuOpen]);

  const isPgSynced = Boolean(user && dbConnected);

  // Sync local sessions/messages to localStorage when PG is unavailable (preview fallback)
  useEffect(() => {
    if (!isPgSynced) {
      try {
        localStorage.setItem(LOCAL_SESSIONS_KEY, JSON.stringify(sessions));
        localStorage.setItem(LOCAL_MESSAGES_KEY, JSON.stringify(localMessagesBySession));
      } catch {
        // Ignore storage quota issues
      }
    }
  }, [sessions, localMessagesBySession, isPgSynced]);

  // Load AI sessions from local PostgreSQL API when connected
  useEffect(() => {
    if (!isPgSynced || !user) return;
    let cancelled = false;
    (async () => {
      const res = await apiFetch<{ sessions?: AiChatSession[] }>('/api/ai/sessions');
      if (!cancelled && res.ok && Array.isArray(res.data?.sessions)) {
        setSessions(res.data.sessions);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [isPgSynced, user]);

  // Load messages for active session from PostgreSQL API
  useEffect(() => {
    if (!isPgSynced || !user || !activeSessionId) {
      setServerMessages([]);
      return;
    }
    let cancelled = false;
    (async () => {
      const res = await apiFetch<{ messages?: AiChatMessage[] }>(
        `/api/ai/sessions/${encodeURIComponent(activeSessionId)}/messages`
      );
      if (!cancelled && res.ok && Array.isArray(res.data?.messages)) {
        setServerMessages(res.data.messages);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [isPgSynced, user, activeSessionId]);

  const activeMessages = useMemo(() => {
    if (!activeSessionId) return [];
    return isPgSynced ? serverMessages : localMessagesBySession[activeSessionId] || [];
  }, [activeSessionId, isPgSynced, serverMessages, localMessagesBySession]);

  useEffect(() => {
    messagesEndRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [activeMessages.length, isAnalyzing]);

  // Build live dashboard data summary for Gemini context
  const liveRetailSummary = useMemo(() => {
    const selectedBranch = formatBranchSelectionLabel(
      branches,
      filters.selectedBranchId,
      { allLabel: 'Semua Toko', maxNames: 6 }
    );

    const deptAgg = new Map<
      string,
      { dept: string; ns: number; gp: number; qty: number; unmapped: boolean }
    >();
    const skuAgg = new Map<
      string,
      { itemCode: string; name: string; dept: string; ns: number; gp: number; qty: number }
    >();

    let totalNs = 0;
    let totalGp = 0;
    let unmappedCount = 0;

    // Fast O(T) pre-aggregation for sold qty per branch::itemCode + CRM member summary
    const soldQtyByBranchItem = new Map<string, number>();
    const memberTxCount = new Map<string, number>();
    let memberNetSales = 0;
    let nonMemberNetSales = 0;

    const dedupedFilteredTx = deduplicateTransactions(filteredTransactions).filter(
      (tx) => tx.status !== 'Retur'
    );

    dedupedFilteredTx.forEach((tx) => {
      let txNs = 0;
      tx.items.forEach((item) => {
        const h = resolveItemHierarchy(item.itemCode, item.productName, item.unitPrice, item, tx.dateISO);
        if (!h.mapped) unmappedCount++;
        const { ns, gp } = resolveLineNsAndGp(item, h.costPrice, Boolean(h.hasDailyCost), tx.dateISO);
        totalNs += ns;
        totalGp += gp;
        txNs += ns;

        const biKey = `${tx.branchId}::${item.itemCode.toLowerCase()}`;
        soldQtyByBranchItem.set(biKey, (soldQtyByBranchItem.get(biKey) ?? 0) + item.qty);

        const dCur = deptAgg.get(h.subdept) || {
          dept: h.subdept,
          ns: 0,
          gp: 0,
          qty: 0,
          unmapped: !h.mapped,
        };
        dCur.ns += ns;
        dCur.gp += gp;
        dCur.qty += item.qty;
        deptAgg.set(h.subdept, dCur);

        const sCur = skuAgg.get(h.itemCode) || {
          itemCode: h.itemCode,
          name: h.name,
          dept: h.subdept,
          ns: 0,
          gp: 0,
          qty: 0,
        };
        sCur.ns += ns;
        sCur.gp += gp;
        sCur.qty += item.qty;
        skuAgg.set(h.itemCode, sCur);
      });

      const cid = (tx.customerId || '').trim();
      const cname = (tx.customerName || '').trim().toLowerCase();
      const isMember =
        Boolean(cid) &&
        !cname.includes('umum') &&
        !cname.includes('walk') &&
        !cname.includes('guest');
      if (isMember) {
        memberTxCount.set(cid, (memberTxCount.get(cid) ?? 0) + 1);
        memberNetSales += txNs;
      } else {
        nonMemberNetSales += txNs;
      }
    });

    const deptList = Array.from(deptAgg.values())
      .map((d) => ({
        subdepartment: d.dept,
        ns: Math.round(d.ns),
        gp: Math.round(d.gp),
        gmPct: d.ns > 0 ? Number(((d.gp / d.ns) * 100).toFixed(2)) : 0,
        contPct: totalNs > 0 ? Number(((d.ns / totalNs) * 100).toFixed(2)) : 0,
        qty: d.qty,
      }))
      .sort((a, b) => b.ns - a.ns);

    const allSkuMetrics = Array.from(skuAgg.values()).map((s) => ({
      ...s,
      ns: Math.round(s.ns),
      gp: Math.round(s.gp),
      gmPct: s.ns > 0 ? Number(((s.gp / s.ns) * 100).toFixed(2)) : 0,
    }));

    const topSkus = [...allSkuMetrics].sort((a, b) => b.ns - a.ns).slice(0, 12);
    const lowMarginAnomalies = allSkuMetrics
      .filter((s) => s.ns >= 50000 && s.gmPct < 15)
      .sort((a, b) => a.gmPct - b.gmPct)
      .slice(0, 8);

    // OOS & DSI Alerts per branch & SKU (O(B * P) fast indexed lookup)
    const activeBranches = filterBranchesBySelection(branches, filters.selectedBranchId);

    const oosAlerts: { branch: string; itemCode: string; name: string; category: string; tag: string }[] = [];
    const oosTagBuckets: Record<string, number> = { O: 0, F: 0, M: 0, B: 0, K: 0, OTH: 0 };
    const dsiCritical: {
      branch: string;
      itemCode: string;
      name: string;
      stock: number;
      avgDailyQty: number;
      dsiDays: number;
    }[] = [];

    const avgDays = Math.max(1, kpiSummary.workingDays);
    const currentTagRules = readTagProductRules();
    activeBranches.forEach((branch) => {
      products.forEach((p) => {
        const stock = p.stockByBranch[branch.id] ?? 0;
        const tCode = normalizeTagCode(p.tag, currentTagRules);
        const eligibleOos = isEligibleForOosByTag({
          status: p.status,
          tag: p.tag,
          branchCategory: branch.category,
          rules: currentTagRules,
        });
        if (stock <= 0 && eligibleOos) {
          oosAlerts.push({
            branch: branch.name,
            itemCode: p.sku || p.itemCode,
            name: p.name,
            category: p.category,
            tag: tCode || 'OTH',
          });
          if (tCode === 'O' || tCode === '1' || tCode === '2') oosTagBuckets.O += 1;
          else if (tCode === 'F' || tCode === '3' || tCode === '4') oosTagBuckets.F += 1;
          else if (tCode === 'M') oosTagBuckets.M += 1;
          else if (tCode === 'B') oosTagBuckets.B += 1;
          else if (tCode === 'K') oosTagBuckets.K += 1;
          else oosTagBuckets.OTH += 1;
        }
        const soldInBranch =
          soldQtyByBranchItem.get(`${branch.id}::${p.itemCode.toLowerCase()}`) ?? 0;
        const avgDaily = soldInBranch / avgDays;
        const dsi = avgDaily > 0 ? stock / avgDaily : stock > 0 ? 999 : 0;
        if (stock > 0 && avgDaily > 0 && dsi < 7) {
          dsiCritical.push({
            branch: branch.name,
            itemCode: p.itemCode,
            name: p.name,
            stock,
            avgDailyQty: Number(avgDaily.toFixed(2)),
            dsiDays: Number(dsi.toFixed(1)),
          });
        }
      });
    });

    // Cross-Module: CRM Member Summary
    const uniqueMemberCount = memberTxCount.size;
    let repeatMemberCount = 0;
    memberTxCount.forEach((cnt) => {
      if (cnt >= 2) repeatMemberCount += 1;
    });
    const crmSummary = {
      uniqueMembersActive: uniqueMemberCount,
      repeatMembers: repeatMemberCount,
      repeatRatePct:
        uniqueMemberCount > 0 ? Number(((repeatMemberCount / uniqueMemberCount) * 100).toFixed(1)) : 0,
      memberNetSales: Math.round(memberNetSales),
      nonMemberNetSales: Math.round(nonMemberNetSales),
      memberSalesSharePct:
        memberNetSales + nonMemberNetSales > 0
          ? Number(((memberNetSales / (memberNetSales + nonMemberNetSales)) * 100).toFixed(1))
          : 0,
    };

    // Cross-Module: Marketplace Sales Summary (Shopee, Tokopedia, TikTok Shop)
    const mpDataset = readMarketplaceSalesDataset();
    const mpByChannel: Record<
      string,
      { netSales: number; orders: number; costs: number; netSettlement: number }
    > = {};
    let mpTotalNetSales = 0;
    let mpTotalSettlement = 0;
    let mpTotalCosts = 0;
    const mpStartISO = dateBounds.startISO;
    const mpEndISO = dateBounds.endISO;
    mpDataset.dailyRecords.forEach((rec) => {
      if (mpStartISO && rec.dateISO < mpStartISO) return;
      if (mpEndISO && rec.dateISO > mpEndISO) return;
      const totCost =
        rec.costs.adminFee +
        rec.costs.shippingServiceFee +
        rec.costs.promoVoucherFee +
        rec.costs.adsFee +
        rec.costs.otherFee;
      if (!mpByChannel[rec.channel]) {
        mpByChannel[rec.channel] = { netSales: 0, orders: 0, costs: 0, netSettlement: 0 };
      }
      mpByChannel[rec.channel].netSales += rec.netSales;
      mpByChannel[rec.channel].orders += rec.paidOrders;
      mpByChannel[rec.channel].costs += totCost;
      mpByChannel[rec.channel].netSettlement += rec.costs.netSettlement;
      mpTotalNetSales += rec.netSales;
      mpTotalCosts += totCost;
      mpTotalSettlement += rec.costs.netSettlement;
    });

    const marketplaceSummary = {
      isSampleData: mpDataset.isSampleData,
      totalNetSales: Math.round(mpTotalNetSales),
      totalBiayaMarketplace: Math.round(mpTotalCosts),
      totalNetSettlement: Math.round(mpTotalSettlement),
      costRatioPct:
        mpTotalNetSales > 0 ? Number(((mpTotalCosts / mpTotalNetSales) * 100).toFixed(2)) : 0,
      perChannel: Object.entries(mpByChannel).map(([channel, v]) => ({
        channel,
        netSales: Math.round(v.netSales),
        orders: v.orders,
        costs: Math.round(v.costs),
        netSettlement: Math.round(v.netSettlement),
      })),
    };

    // Latest snapshot date OOS count
    const latestSnapDate =
      dailyStockSnapshots.length > 0
        ? dailyStockSnapshots.reduce(
            (max, s) => (s.dateISO > max ? s.dateISO : max),
            dailyStockSnapshots[0].dateISO
          )
        : REFERENCE_TODAY_ISO;

    const sameStoreMtdTarget = histBaselines
      .filter((b) =>
        activeBranches.some((ab) => ab.id === b.branchId && ab.storeType === 'Same Store')
      )
      .reduce((acc, b) => acc + (b.ytd2026TargetNs / 12) * Math.min(1, kpiSummary.workingDays / 30), 0);

    return {
      filterAktif: {
        cabang: selectedBranch,
        tanggalMulai: dateBounds.startISO,
        tanggalSelesai: dateBounds.endISO,
        jumlahHariKerjaAktif: kpiSummary.workingDays,
        jumlahTokoAktif: kpiSummary.storeCount,
        basisTahunPembandingLY:
          calendarComparisonMode === 'hijriyah'
            ? 'Hijriyah (Convert Master Kalender)'
            : 'Masehi',
      },
      ringkasanKpi: {
        netSalesIncVat: Math.round(kpiSummary.netSales),
        netSalesExclVatDpp: Math.round(totalNs),
        grossProfit: Math.round(totalGp),
        gmPct: totalNs > 0 ? Number(((totalGp / totalNs) * 100).toFixed(2)) : 0,
        salesGrowthVsPeriodeLaluPct: Number(kpiSummary.salesDeltaPct.toFixed(2)),
        lyNetSales: Math.round(kpiSummary.lyNetSales),
        nsGrowthLyPct:
          kpiSummary.nsGrowthLyPct !== null
            ? Number(kpiSummary.nsGrowthLyPct.toFixed(2))
            : null,
        totalTransaksi: kpiSummary.totalTransactions,
        returCount: kpiSummary.returCount,
        spd: Math.round(kpiSummary.spd),
        lySpd: Math.round(kpiSummary.lySpd),
        spdGrowthLyPct:
          kpiSummary.spdGrowthLyPct !== null
            ? Number(kpiSummary.spdGrowthLyPct.toFixed(2))
            : null,
        targetSpd: Math.round(kpiSummary.targetSpd),
        std: Number(kpiSummary.std.toFixed(2)),
        targetStd: Number(kpiSummary.targetStd.toFixed(2)),
        apc: Math.round(kpiSummary.apc),
        targetApc: Math.round(kpiSummary.targetApc),
        sameStoreEstimatedPeriodTargetNs: Math.round(sameStoreMtdTarget),
      },
      performaCabang: branchPerformance.map((bp) => ({
        cabang: bp.branch.name,
        klasifikasi: bp.branch.storeType,
        netSales: Math.round(bp.netSales),
        txCount: bp.txCount,
        spd: Math.round(bp.spd),
        lySpd: bp.lySpd !== undefined ? Math.round(bp.lySpd) : null,
        spdGrowthLyPct:
          bp.spdGrowthLyPct !== null && bp.spdGrowthLyPct !== undefined
            ? Number(bp.spdGrowthLyPct.toFixed(2))
            : null,
        targetSpd: Math.round(bp.targetSpd),
        pencapaianSpdPct: Number(bp.achievementPct.toFixed(1)),
        std: Number(bp.std.toFixed(2)),
        targetStd: bp.targetStd,
        apc: Math.round(bp.apc),
        targetApc: bp.targetApc,
      })),
      performaSubdepartment: deptList.slice(0, 18),
      topProdukSku: topSkus,
      anomaliMarginRendahAtauNegatif: lowMarginAnomalies,
      kesehatanStok: {
        tanggalSnapshotTerbaru: latestSnapDate,
        jumlahOosSaatIni: oosAlerts.length,
        oosPerTag: oosTagBuckets,
        daftarOosSample: oosAlerts.slice(0, 15),
        daftarDsiKritisKurang7Hari: dsiCritical
          .sort((a, b) => a.dsiDays - b.dsiDays)
          .slice(0, 12),
        jumlahBarisTransaksiBelumTerpetakanMaster: unmappedCount,
        totalItemTargetTerdaftar: itemTargets.length,
      },
      ringkasanCrmMember: crmSummary,
      ringkasanMarketplace: marketplaceSummary,
    };
  }, [
    filters.selectedBranchId,
    branches,
    dateBounds,
    filteredTransactions,
    resolveItemHierarchy,
    products,
    dailyStockSnapshots,
    histBaselines,
    kpiSummary,
    branchPerformance,
    calendarComparisonMode,
    itemTargets.length,
  ]);

  const handleStartNewSession = () => {
    setActiveSessionId(null);
    setInputText('');
  };

  const handleDeleteSession = async (sessionId: string) => {
    if (isPgSynced && user) {
      await apiFetch(`/api/ai/sessions/${encodeURIComponent(sessionId)}`, {
        method: 'DELETE',
      });
      setSessions((prev) => prev.filter((s) => s.id !== sessionId));
    } else {
      setSessions((prev) => prev.filter((s) => s.id !== sessionId));
      setLocalMessagesBySession((prev) => {
        const copy = { ...prev };
        delete copy[sessionId];
        return copy;
      });
    }
    if (activeSessionId === sessionId) {
      setActiveSessionId(null);
      setServerMessages([]);
    }
    pushToast('Sesi analisa dihapus', 'info');
  };

  const sendMessage = async (rawPrompt?: string, overrideSearch?: boolean, overrideMode?: AiModelMode) => {
    const prompt = (rawPrompt ?? inputText).trim();
    if (!prompt || isAnalyzing) return;

    const effectiveMode = overrideMode ?? modelMode;
    const effectiveSearch = overrideSearch ?? enableWebSearch;
    if (overrideMode) setModelMode(overrideMode);
    if (overrideSearch !== undefined) setEnableWebSearch(overrideSearch);

    setInputText('');
    setIsAnalyzing(true);

    const nowISO = new Date().toISOString();
    let targetSessionId = activeSessionId;
    const historyForApi = activeMessages.map((m) => ({
      role: m.role,
      content: m.content,
    }));

    const userMsgId = `msg-u-${Date.now()}`;
    const userMsg: AiChatMessage = {
      id: userMsgId,
      role: 'user',
      content: prompt,
      modelUsed: effectiveMode === 'fast' && !effectiveSearch ? 'gemini-3.1-flash-lite' : 'gemini-4-hydrogen',
      tier: effectiveMode,
      groundingSources: [],
      createdAtISO: nowISO,
    };

    try {
      // 1. Ensure session exists & persist user message
      if (!targetSessionId) {
        targetSessionId = `ses-${Date.now().toString(36)}`;
        setActiveSessionId(targetSessionId);
        const title = prompt.length > 56 ? `${prompt.slice(0, 53)}...` : prompt;

        if (isPgSynced && user) {
          await apiFetch('/api/ai/sessions', {
            method: 'POST',
            body: JSON.stringify({
              id: targetSessionId,
              title,
              modelMode: effectiveMode,
              messageCount: 1,
            }),
          });
        }
        setSessions((prev) => [
          {
            id: targetSessionId!,
            title,
            modelMode: effectiveMode,
            messageCount: 1,
            updatedAtISO: nowISO,
          },
          ...prev,
        ]);
      }

      if (isPgSynced && user) {
        setServerMessages((prev) => [...prev, userMsg]);
        await apiFetch(`/api/ai/sessions/${encodeURIComponent(targetSessionId)}/messages`, {
          method: 'POST',
          body: JSON.stringify({
            id: userMsgId,
            role: 'user',
            content: prompt.slice(0, 40000),
            modelUsed: userMsg.modelUsed,
            groundingSources: [],
          }),
        });
      } else {
        setLocalMessagesBySession((prev) => ({
          ...prev,
          [targetSessionId!]: [...(prev[targetSessionId!] || []), userMsg],
        }));
      }

      // 2. Call server-side Gemini endpoint (authenticated via apiFetch)
      const aiRes = await apiFetch<{
        reply?: string;
        modelUsed?: string;
        tier?: AiModelMode;
        groundingSources?: AiGroundingSource[];
        tokenUsage?: AiTokenUsage;
        toolsUsed?: AiToolCallTrace[];
        error?: string;
      }>('/api/ai/analyze', {
        method: 'POST',
        body: JSON.stringify({
          message: prompt,
          history: historyForApi,
          mode: effectiveMode,
          enableWebSearch: effectiveSearch,
          dataContext: liveRetailSummary,
        }),
      });

      const payload = aiRes.data || {};
      if (!aiRes.ok || !payload.reply) {
        if (aiRes.status === 404) {
          throw new Error(
            'Endpoint AI (/api/ai/analyze) belum tersedia di server (HTTP 404).'
          );
        }
        if (aiRes.status === 502 || aiRes.status === 504) {
          throw new Error(
            'Server AI mengalami timeout saat menganalisa data. Coba beralih ke mode "Fast" atau "Balanced" atau perpendek pertanyaan.'
          );
        }
        throw new Error(
          aiRes.error || payload.error || `Gagal mendapatkan hasil analisa dari AI (HTTP ${aiRes.status}).`
        );
      }

      const assistantMsgId = `msg-a-${Date.now()}`;
      const groundingSources = Array.isArray(payload.groundingSources)
        ? payload.groundingSources
            .filter((src) => {
              if (!src || typeof src.uri !== 'string') return false;
              try {
                const parsed = new URL(src.uri);
                return parsed.protocol === 'https:' || parsed.protocol === 'http:';
              } catch {
                return false;
              }
            })
            .slice(0, 10)
        : [];
      const modelUsed = payload.modelUsed || 'gemini-4-hydrogen';
      const resolvedTier = payload.tier || effectiveMode;
      const tokenUsage = payload.tokenUsage;
      const toolsUsed = Array.isArray(payload.toolsUsed) ? payload.toolsUsed : [];

      const assistantMsg: AiChatMessage = {
        id: assistantMsgId,
        role: 'assistant',
        content: payload.reply,
        modelUsed,
        tier: resolvedTier,
        groundingSources,
        ...(tokenUsage ? { tokenUsage } : {}),
        ...(toolsUsed.length > 0 ? { toolsUsed } : {}),
        createdAtISO: new Date().toISOString(),
      };

      // 3. Persist assistant response
      if (isPgSynced && user) {
        setServerMessages((prev) => [...prev, assistantMsg]);
        await apiFetch(`/api/ai/sessions/${encodeURIComponent(targetSessionId)}/messages`, {
          method: 'POST',
          body: JSON.stringify({
            id: assistantMsgId,
            role: 'assistant',
            content: assistantMsg.content.slice(0, 40000),
            modelUsed,
            tier: resolvedTier,
            groundingSources,
            tokenUsage,
            toolsUsed,
          }),
        });
        await apiFetch(`/api/ai/sessions/${encodeURIComponent(targetSessionId)}`, {
          method: 'PUT',
          body: JSON.stringify({
            modelMode: effectiveMode,
            messageCount: historyForApi.length + 2,
          }),
        });
        setSessions((prev) =>
          prev.map((s) =>
            s.id === targetSessionId
              ? {
                  ...s,
                  modelMode: effectiveMode,
                  messageCount: historyForApi.length + 2,
                  updatedAtISO: new Date().toISOString(),
                }
              : s
          )
        );
      } else {
        setLocalMessagesBySession((prev) => ({
          ...prev,
          [targetSessionId!]: [...(prev[targetSessionId!] || []), assistantMsg],
        }));
        setSessions((prev) =>
          prev.map((s) =>
            s.id === targetSessionId
              ? {
                  ...s,
                  modelMode: effectiveMode,
                  messageCount: (localMessagesBySession[targetSessionId!]?.length || 0) + 2,
                  updatedAtISO: new Date().toISOString(),
                }
              : s
          )
        );
      }
    } catch (error: unknown) {
      const msg = error instanceof Error ? error.message : 'Proses analisa AI gagal.';
      pushToast(msg, 'warning');
      const errReply: AiChatMessage = {
        id: `msg-err-${Date.now()}`,
        role: 'assistant',
        content: `Maaf, terjadi kendala saat memproses analisa: ${msg}`,
        modelUsed: 'system',
        groundingSources: [],
        createdAtISO: new Date().toISOString(),
      };
      if (isPgSynced) {
        setServerMessages((prev) => [...prev, errReply]);
      } else if (targetSessionId) {
        setLocalMessagesBySession((prev) => ({
          ...prev,
          [targetSessionId!]: [...(prev[targetSessionId!] || []), errReply],
        }));
      }
    } finally {
      setIsAnalyzing(false);
    }
  };

  const handleExportMarkdown = () => {
    if (activeMessages.length === 0) return;
    const activeTitle =
      sessions.find((s) => s.id === activeSessionId)?.title || 'Analisa Data Sales Dashboard';
    const mdLines = [
      `# ${activeTitle}`,
      `Periode Konteks: ${dateBounds.startISO} s/d ${dateBounds.endISO} | Toko: ${liveRetailSummary.filterAktif.cabang}`,
      '',
      ...activeMessages.flatMap((m) => [
        m.role === 'user' ? `## Pertanyaan Manajer` : `## Analisa AI (${m.modelUsed})`,
        m.content,
        ...(m.groundingSources.length > 0
          ? [
              '',
              '**Referensi Google Search:**',
              ...m.groundingSources.map((s) => `- [${s.title}](${s.uri})`),
            ]
          : []),
        '',
        '---',
        '',
      ]),
    ].join('\n');

    const blob = new Blob([mdLines], { type: 'text/markdown;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `analisa_ai_retail_${dateBounds.endISO}.md`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
    pushToast('Hasil analisa berhasil diekspor ke Markdown (.md)');
  };

  const aiSlides = useMemo<ReportSlideItem[]>(() => {
    const slides: ReportSlideItem[] = [
      {
        id: 'ai-snapshot',
        title: 'Ringkasan Kondisi Toko (Data Terbaca AI)',
        subtitle: `Toko: ${liveRetailSummary.filterAktif.cabang} · Periode ${dateBounds.startISO} — ${dateBounds.endISO}`,
        content: (
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5">
              <div className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">Net Sales</div>
              <div className="font-mono-num text-2xl font-bold text-[#5C4E0E] dark:text-white mt-2">
                {formatIDR(kpiSummary.netSales)}
              </div>
              <div className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
                {kpiSummary.totalTransactions.toLocaleString('id-ID')} transaksi · {kpiSummary.storeCount} toko
              </div>
            </div>
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5">
              <div className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">Gross Margin (%GM)</div>
              <div className="font-mono-num text-2xl font-bold text-[#5C4E0E] dark:text-white mt-2">
                {formatPercent(liveRetailSummary.ringkasanKpi.gmPct)}
              </div>
              <div className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
                SPD {formatIDR(kpiSummary.spd)}
              </div>
            </div>
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5">
              <div className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">Out of Stock (OOS)</div>
              <div className="font-mono-num text-2xl font-bold text-rose-600 dark:text-rose-400 mt-2">
                {liveRetailSummary.kesehatanStok.jumlahOosSaatIni} item
              </div>
              <div className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
                Monitoring stok kosong aktif
              </div>
            </div>
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5">
              <div className="text-xs font-semibold text-[#7A6A22] dark:text-slate-400">DSI Kritis (&lt; 7 Hari)</div>
              <div className="font-mono-num text-2xl font-bold text-amber-600 dark:text-amber-400 mt-2">
                {liveRetailSummary.kesehatanStok.daftarDsiKritisKurang7Hari.length} SKU
              </div>
              <div className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
                Perlu prioritas restok segera
              </div>
            </div>
          </div>
        ),
      },
    ];

    const assistantPairs: Array<{ question?: string; answer: AiChatMessage }> = [];
    for (let i = 0; i < activeMessages.length; i++) {
      const m = activeMessages[i];
      if (m.role === 'assistant') {
        const prevUser =
          i > 0 && activeMessages[i - 1].role === 'user' ? activeMessages[i - 1].content : undefined;
        assistantPairs.push({ question: prevUser, answer: m });
      }
    }

    if (assistantPairs.length === 0) {
      slides.push({
        id: 'ai-empty',
        title: 'Hasil Analisa AI Data Retail',
        subtitle: 'Belum ada hasil analisa pada sesi aktif',
        content: (
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-8 text-center">
            <p className="text-sm text-[#7A6A22] dark:text-slate-300">
              Jalankan salah satu preset atau ajukan pertanyaan analisa pada halaman AI Analisa Data untuk menampilkannya sebagai slide presentasi.
            </p>
          </div>
        ),
      });
    } else {
      assistantPairs.forEach((pair, idx) => {
        slides.push({
          id: `ai-ans-${pair.answer.id}`,
          title: `Temuan & Rekomendasi Analisa AI #${idx + 1}`,
          subtitle: pair.question
            ? `Topik: ${pair.question.slice(0, 140)}${pair.question.length > 140 ? '...' : ''}`
            : `Model: ${pair.answer.modelUsed}`,
          content: (
            <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-6 sm:p-8 space-y-4">
              <MarkdownAnalysis content={pair.answer.content} />
              {pair.answer.groundingSources.length > 0 && (
                <div className="pt-4 border-t border-slate-200 dark:border-slate-800">
                  <div className="text-xs font-semibold uppercase tracking-wider text-slate-400 mb-2">
                    Sumber Referensi Google Search
                  </div>
                  <div className="flex flex-wrap gap-2">
                    {pair.answer.groundingSources.map((src, sIdx) => (
                      <a
                        key={sIdx}
                        href={src.uri}
                        target="_blank"
                        rel="noopener noreferrer"
                        className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs text-[#5C4E0E] dark:text-slate-200"
                      >
                        <span className="truncate max-w-[260px]">{src.title}</span>
                        <ExternalLink className="w-3 h-3 shrink-0" />
                      </a>
                    ))}
                  </div>
                </div>
              )}
            </div>
          ),
        });
      });
    }

    return slides;
  }, [liveRetailSummary, dateBounds.startISO, dateBounds.endISO, kpiSummary, activeMessages]);

  const activeTierMeta = getTierMeta(modelMode);

  const sessionTokenStats = useMemo(() => {
    let total = 0;
    let prompt = 0;
    let output = 0;
    let thinking = 0;
    activeMessages.forEach((m) => {
      if (m.tokenUsage) {
        total += m.tokenUsage.totalTokens || 0;
        prompt += m.tokenUsage.promptTokens || 0;
        output += m.tokenUsage.outputTokens || 0;
        thinking += m.tokenUsage.thinkingTokens || 0;
      }
    });
    return { total, prompt, output, thinking };
  }, [activeMessages]);

  return (
    <div className="space-y-4">
      {/* Header Row */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="font-display text-xl sm:text-2xl font-bold text-slate-900 dark:text-white flex items-center gap-2.5">
            <span className="w-8 h-8 rounded-xl bg-[#F9A602]/10 text-[#F9A602] flex items-center justify-center">
              <Sparkles className="w-4 h-4" />
            </span>
            <span>AI Analisa Data Retail</span>
          </h1>
          <p className="text-sm text-slate-500 dark:text-slate-400 mt-0.5">
            Asisten analis multi-turn terhubung ke data penjualan, %GM, SPD/STD/APC, OOS/DSI, dan Google Search.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <TableRefreshButton />
          <SlideshowTriggerButton onClick={() => setSlideshowOpen(true)} />
          {activeMessages.length > 0 && (currentUser?.permissions.canExport ?? false) && (
            <button
              type="button"
              onClick={handleExportMarkdown}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 text-xs sm:text-sm font-medium transition-colors"
            >
              <Download className="w-4 h-4 text-slate-500" />
              <span>Ekspor .MD</span>
            </button>
          )}
          <button
            type="button"
            onClick={handleStartNewSession}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#F9A602] hover:bg-[#D98E00] text-white text-xs sm:text-sm font-semibold shadow-sm shadow-indigo-500/20 transition-colors"
          >
            <Plus className="w-4 h-4" />
            <span>Analisa Baru</span>
          </button>
        </div>
      </div>

      <ReportSlideDeck
        isOpen={slideshowOpen}
        onClose={() => setSlideshowOpen(false)}
        reportTitle="AI Analisa Data Retail"
        reportSubtitle={`Toko: ${liveRetailSummary.filterAktif.cabang} · Periode ${dateBounds.startISO} — ${dateBounds.endISO}`}
        presentationSlides={aiSlides}
      >
      {/* Main Split Workspace */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        {/* Left Sidebar: Sessions & Live Context Snapshot */}
        <div className="lg:col-span-4 xl:col-span-3 space-y-4">
          {/* Live Data Snapshot Card */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4 shadow-xs">
            <div className="flex items-center justify-between gap-2 mb-3">
              <span className="text-xs font-semibold uppercase tracking-wider text-slate-400 dark:text-slate-500">
                Konteks Data Terbaca AI
              </span>
              <button
                type="button"
                onClick={() => setShowContextMobile((v) => !v)}
                className="lg:hidden p-1 rounded-lg text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800"
                aria-label="Toggle ringkasan konteks"
              >
                {showContextMobile ? (
                  <ChevronUp className="w-4 h-4" />
                ) : (
                  <ChevronDown className="w-4 h-4" />
                )}
              </button>
            </div>

            <div className={`${showContextMobile ? 'block' : 'hidden'} lg:block space-y-2.5 text-xs`}>
              <div className="flex items-center justify-between py-1.5 border-b border-slate-100 dark:border-slate-800">
                <span className="text-slate-500 dark:text-slate-400 flex items-center gap-1.5">
                  <Store className="w-3.5 h-3.5 text-[#F9A602]" />
                  Toko
                </span>
                <span className="font-semibold text-slate-800 dark:text-slate-100">
                  {liveRetailSummary.filterAktif.cabang}
                </span>
              </div>
              <div className="flex items-center justify-between py-1.5 border-b border-slate-100 dark:border-slate-800">
                <span className="text-slate-500 dark:text-slate-400">Periode</span>
                <span className="font-mono-num font-medium text-slate-700 dark:text-slate-200">
                  {dateBounds.startISO} — {dateBounds.endISO}
                </span>
              </div>
              <div className="flex items-center justify-between py-1.5 border-b border-slate-100 dark:border-slate-800">
                <span className="text-slate-500 dark:text-slate-400 flex items-center gap-1.5">
                  <TrendingUp className="w-3.5 h-3.5 text-emerald-500" />
                  Net Sales / %GM
                </span>
                <span className="font-mono-num font-semibold text-slate-800 dark:text-slate-100">
                  {formatCompactIDR(kpiSummary.netSales)} ({formatPercent(liveRetailSummary.ringkasanKpi.gmPct)})
                </span>
              </div>
              <div className="flex items-center justify-between py-1.5 border-b border-slate-100 dark:border-slate-800">
                <span className="text-slate-500 dark:text-slate-400 flex items-center gap-1.5">
                  <PackageX className="w-3.5 h-3.5 text-rose-500" />
                  Item OOS / DSI Kritis
                </span>
                <span className="font-mono-num font-semibold text-rose-600 dark:text-rose-400">
                  {liveRetailSummary.kesehatanStok.jumlahOosSaatIni} OOS ·{' '}
                  {liveRetailSummary.kesehatanStok.daftarDsiKritisKurang7Hari.length} DSI
                </span>
              </div>
              <div className="flex items-center justify-between py-1.5 border-b border-slate-100 dark:border-slate-800">
                <span className="text-slate-500 dark:text-slate-400 flex items-center gap-1.5">
                  <Layers className="w-3.5 h-3.5 text-violet-500" />
                  CRM &amp; Marketplace
                </span>
                <span className="font-mono-num font-medium text-slate-700 dark:text-slate-200">
                  {liveRetailSummary.ringkasanCrmMember.uniqueMembersActive} mbr ·{' '}
                  {formatCompactIDR(liveRetailSummary.ringkasanMarketplace.totalNetSales)}
                </span>
              </div>
              <div className="flex items-center justify-between py-1">
                <span className="text-slate-500 dark:text-slate-400 flex items-center gap-1.5">
                  <Coins className="w-3.5 h-3.5 text-amber-500" />
                  Token Sesi Ini
                </span>
                <span
                  title={`Input: ${sessionTokenStats.prompt.toLocaleString('id-ID')} · Thinking: ${sessionTokenStats.thinking.toLocaleString('id-ID')} · Output: ${sessionTokenStats.output.toLocaleString('id-ID')}`}
                  className="font-mono-num font-semibold text-slate-800 dark:text-slate-100"
                >
                  {sessionTokenStats.total.toLocaleString('id-ID')} token
                </span>
              </div>
            </div>
          </div>

          {/* Session History List */}
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 p-4 shadow-xs">
            <div className="text-xs font-semibold uppercase tracking-wider text-slate-400 dark:text-slate-500 mb-3">
              Riwayat Analisa ({sessions.length})
            </div>

            {sessions.length === 0 ? (
              <div className="text-xs text-slate-400 dark:text-slate-500 py-6 text-center">
                Belum ada riwayat percakapan. Pilih topik cepat atau ketik pertanyaan di kanan.
              </div>
            ) : (
              <div className="space-y-1.5 max-h-[340px] overflow-y-auto pr-1">
                {sessions.map((ses) => {
                  const isActive = ses.id === activeSessionId;
                  return (
                    <div
                      key={ses.id}
                      className={`group flex items-center gap-2 p-2.5 rounded-xl border transition-colors cursor-pointer ${
                        isActive
                          ? 'bg-[#F9A602]/10 border-[#F9A602]/30 text-[#F9A602] dark:text-indigo-300'
                          : 'border-transparent hover:bg-slate-50 dark:hover:bg-slate-800/70 text-slate-700 dark:text-slate-300'
                      }`}
                      onClick={() => setActiveSessionId(ses.id)}
                    >
                      <MessageSquare className="w-3.5 h-3.5 shrink-0 opacity-70" />
                      <div className="flex-1 min-w-0">
                        <div className="text-xs font-medium truncate">{ses.title}</div>
                        <div className="text-[11px] text-slate-400 dark:text-slate-500 font-mono-num">
                          {ses.messageCount} pesan · {getTierMeta(ses.modelMode).shortLabel}
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          void handleDeleteSession(ses.id);
                        }}
                        className="opacity-0 group-hover:opacity-100 p-1 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 dark:hover:bg-rose-950/40 transition-all"
                        aria-label="Hapus sesi"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>

        {/* Right Panel: Multi-turn Chat Interface */}
        <div className="lg:col-span-8 xl:col-span-9 bg-white dark:bg-slate-900 rounded-2xl border border-slate-200/80 dark:border-slate-800 shadow-xs flex flex-col h-[calc(100vh-200px)] min-h-[540px]">
          {/* Chat Top Bar: Gemini-Style 4-Tier Model Selector + Token Meter + Web Search Toggle */}
          <div className="flex flex-wrap items-center justify-between gap-3 px-4 sm:px-5 py-3 border-b border-slate-100 dark:border-slate-800">
            <div className="flex flex-wrap items-center gap-2.5">
              {/* Gemini-Style Dropdown Tier Switcher */}
              <div className="relative" ref={tierMenuRef}>
                <button
                  type="button"
                  onClick={() => setTierMenuOpen((v) => !v)}
                  className="inline-flex items-center gap-2 px-3 py-1.5 rounded-xl border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800/90 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
                >
                  <span className={activeTierMeta.accentClass}>
                    {renderTierIcon(activeTierMeta.id, 'w-4 h-4')}
                  </span>
                  <div className="text-left leading-tight">
                    <div className="text-xs font-bold text-slate-900 dark:text-white flex items-center gap-1.5">
                      <span>{activeTierMeta.name}</span>
                      <span
                        className={`hidden sm:inline-flex items-center px-1.5 py-0.2 rounded text-[10px] font-semibold border ${activeTierMeta.badgeBgClass}`}
                      >
                        {activeTierMeta.tokenBadge}
                      </span>
                    </div>
                    <div className="text-[10px] text-slate-500 dark:text-slate-400">
                      {activeTierMeta.engineLabel}
                    </div>
                  </div>
                  <ChevronDown
                    className={`w-3.5 h-3.5 text-slate-400 transition-transform ml-0.5 ${
                      tierMenuOpen ? 'rotate-180' : ''
                    }`}
                  />
                </button>

                {tierMenuOpen && (
                  <div className="absolute left-0 top-full mt-2 w-[330px] sm:w-[370px] rounded-2xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-[#151C2C] shadow-2xl z-50 overflow-hidden">
                    <div className="px-3.5 py-2.5 border-b border-slate-100 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-900/50 flex items-center justify-between">
                      <span className="text-[11px] font-bold uppercase tracking-wider text-slate-500 dark:text-slate-400">
                        Pilih Tingkatan AI Gemini
                      </span>
                      <span className="text-[10px] text-slate-400">
                        API Key: GEMINI_API_KEY
                      </span>
                    </div>
                    <div className="p-1.5 space-y-1">
                      {AI_TIER_OPTIONS.map((opt) => {
                        const isSelected = modelMode === opt.id;
                        const isDisabledAgentic = opt.id === 'agentic' && !dbConnected;
                        return (
                          <button
                            key={opt.id}
                            type="button"
                            onClick={() => {
                              setModelMode(opt.id);
                              setTierMenuOpen(false);
                              if (opt.id === 'agentic' && !dbConnected) {
                                pushToast(
                                  'PostgreSQL belum terhubung; Agentic akan otomatis memakai Deep Thinking.',
                                  'info'
                                );
                              }
                            }}
                            className={`w-full text-left p-2.5 rounded-xl border transition-all flex items-start gap-2.5 ${
                              isSelected
                                ? 'bg-indigo-50/70 dark:bg-indigo-950/50 border-[#F9A602]/50'
                                : 'border-transparent hover:bg-slate-50 dark:hover:bg-slate-800/70'
                            }`}
                          >
                            <span
                              className={`mt-0.5 w-7 h-7 rounded-lg flex items-center justify-center shrink-0 bg-white dark:bg-slate-900 border border-slate-200/80 dark:border-slate-700 ${opt.accentClass}`}
                            >
                              {renderTierIcon(opt.id, 'w-3.5 h-3.5')}
                            </span>
                            <div className="flex-1 min-w-0">
                              <div className="flex items-center justify-between gap-2">
                                <span className="text-xs font-bold text-slate-900 dark:text-white flex items-center gap-1.5">
                                  <span>{opt.name}</span>
                                  <span
                                    className={`px-1.5 py-0.5 rounded text-[10px] font-semibold border ${opt.badgeBgClass}`}
                                  >
                                    {opt.tokenBadge}
                                  </span>
                                </span>
                                {isSelected && (
                                  <Check className="w-4 h-4 text-[#F9A602] shrink-0" />
                                )}
                              </div>
                              <div className="text-[10.5px] font-medium text-slate-500 dark:text-slate-400 mt-0.5">
                                {opt.engineLabel}
                                {isDisabledAgentic ? ' · (DB Offline — fallback Deep)' : ''}
                              </div>
                              <p className="text-[11px] text-slate-500 dark:text-slate-400 mt-1 leading-snug">
                                {opt.description}
                              </p>
                            </div>
                          </button>
                        );
                      })}
                    </div>
                  </div>
                )}
              </div>

              {/* Compact Quick Tier Pills on wider screens */}
              <div className="hidden xl:inline-flex items-center rounded-xl bg-slate-100 dark:bg-slate-800 p-0.5 text-[11px]">
                {AI_TIER_OPTIONS.map((opt) => (
                  <button
                    key={`pill-${opt.id}`}
                    type="button"
                    onClick={() => setModelMode(opt.id)}
                    className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg font-semibold transition-all ${
                      modelMode === opt.id
                        ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-white shadow-2xs'
                        : 'text-slate-500 dark:text-slate-400 hover:text-slate-800 dark:hover:text-slate-200'
                    }`}
                  >
                    <span className={modelMode === opt.id ? opt.accentClass : ''}>
                      {renderTierIcon(opt.id, 'w-3 h-3')}
                    </span>
                    <span>{opt.shortLabel}</span>
                  </button>
                ))}
              </div>
            </div>

            {modelMode === 'agentic' ? (
              <div className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-emerald-50 dark:bg-emerald-950/50 border border-emerald-200 dark:border-emerald-800 text-[11px] font-semibold text-emerald-700 dark:text-emerald-300">
                <Database className="w-3.5 h-3.5" />
                <span>PostgreSQL Read-Only Tools Aktif</span>
              </div>
            ) : (
              <label className="inline-flex items-center gap-2 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={enableWebSearch}
                  onChange={(e) => setEnableWebSearch(e.target.checked)}
                  className="sr-only peer"
                />
                <span className="w-9 h-5 rounded-full bg-slate-200 dark:bg-slate-700 peer-checked:bg-[#F9A602] relative transition-colors after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:w-4 after:h-4 after:rounded-full after:bg-white after:transition-transform peer-checked:after:translate-x-4" />
                <span className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 dark:text-slate-200">
                  <Globe className="w-3.5 h-3.5 text-[#F9A602]" />
                  <span>Google Search</span>
                </span>
              </label>
            )}
          </div>

          {/* Scrollable Messages Area */}
          <div className="flex-1 overflow-y-auto px-4 sm:px-6 py-5 space-y-5">
            {activeMessages.length === 0 ? (
              <div className="h-full flex flex-col justify-center max-w-2xl mx-auto py-4">
                <div className="text-center mb-6">
                  <div className="w-12 h-12 rounded-2xl bg-[#F9A602]/10 text-[#F9A602] flex items-center justify-center mx-auto mb-3">
                    <Sparkles className="w-6 h-6" />
                  </div>
                  <h2 className="font-display text-lg font-bold text-slate-900 dark:text-white">
                    Siap Menganalisa Performa Toko Anda
                  </h2>
                  <p className="text-sm text-slate-500 dark:text-slate-400 mt-1">
                    Data aktif saat ini: <strong className="text-slate-700 dark:text-slate-200">{liveRetailSummary.filterAktif.cabang}</strong> ·{' '}
                    <span className="font-mono-num">{formatIDR(kpiSummary.netSales)}</span> ({kpiSummary.totalTransactions} transaksi).
                  </p>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  {PROMPT_PRESETS.map((preset) => {
                    const pTier = getTierMeta(preset.mode);
                    return (
                      <button
                        key={preset.id}
                        type="button"
                        onClick={() =>
                          void sendMessage(preset.prompt, preset.enableWebSearch, preset.mode)
                        }
                        className="text-left p-4 rounded-2xl border border-slate-200/90 dark:border-slate-800 hover:border-[#F9A602]/60 hover:bg-indigo-50/30 dark:hover:bg-indigo-950/20 transition-all group"
                      >
                        <div className="flex items-center justify-between gap-2 mb-1.5">
                          <span className="font-display text-sm font-bold text-slate-900 dark:text-white group-hover:text-[#F9A602] dark:group-hover:text-indigo-300">
                            {preset.title}
                          </span>
                          <span
                            className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[10px] font-semibold border shrink-0 ${pTier.badgeBgClass}`}
                          >
                            {renderTierIcon(pTier.id, 'w-2.5 h-2.5')}
                            <span>{pTier.shortLabel}</span>
                          </span>
                        </div>
                        <p className="text-xs text-slate-500 dark:text-slate-400 leading-relaxed">
                          {preset.subtitle}
                        </p>
                      </button>
                    );
                  })}
                </div>
              </div>
            ) : (
              <>
                {activeMessages.map((msg) => {
                  const isUser = msg.role === 'user';
                  return (
                    <div
                      key={msg.id}
                      className={`flex ${isUser ? 'justify-end' : 'justify-start'}`}
                    >
                      <div
                        className={`max-w-[92%] sm:max-w-[85%] rounded-2xl px-4 py-3.5 ${
                          isUser
                            ? 'bg-[#F9A602] text-white'
                            : 'bg-slate-50 dark:bg-slate-800/75 border border-slate-200/70 dark:border-slate-700/70 text-slate-800 dark:text-slate-100'
                        }`}
                      >
                        {isUser ? (
                          <p className="text-sm leading-relaxed whitespace-pre-wrap">{msg.content}</p>
                        ) : (
                          <div>
                            {/* Agentic Tool Calls Trace */}
                            {msg.toolsUsed && msg.toolsUsed.length > 0 && (
                              <div className="mb-3 pb-2.5 border-b border-slate-200/70 dark:border-slate-700/70">
                                <div className="text-[10.5px] font-bold uppercase tracking-wider text-emerald-700 dark:text-emerald-400 mb-1.5 flex items-center gap-1.5">
                                  <Wrench className="w-3 h-3" />
                                  <span>
                                    Investigasi Database PostgreSQL ({msg.toolsUsed.length} langkah)
                                  </span>
                                </div>
                                <div className="flex flex-wrap gap-1.5">
                                  {msg.toolsUsed.map((t, tIdx) => (
                                    <span
                                      key={tIdx}
                                      title={`${t.toolName}: ${t.summary}`}
                                      className="inline-flex items-center gap-1.5 px-2 py-0.5 rounded-lg bg-emerald-50/80 dark:bg-emerald-950/50 border border-emerald-200/80 dark:border-emerald-800 text-[11px] text-emerald-800 dark:text-emerald-300"
                                    >
                                      <Database className="w-2.5 h-2.5 shrink-0" />
                                      <span className="font-semibold">{t.label}</span>
                                      <span className="opacity-75">· {t.summary}</span>
                                    </span>
                                  ))}
                                </div>
                              </div>
                            )}

                            <MarkdownAnalysis content={msg.content} />

                            {msg.groundingSources.length > 0 && (
                              <div className="mt-4 pt-3 border-t border-slate-200/80 dark:border-slate-700">
                                <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-400 dark:text-slate-400 mb-2 flex items-center gap-1.5">
                                  <Globe className="w-3 h-3 text-[#F9A602]" />
                                  <span>Sumber Referensi Google Search</span>
                                </div>
                                <div className="flex flex-wrap gap-2">
                                  {msg.groundingSources.map((src, idx) => (
                                    <a
                                      key={idx}
                                      href={src.uri}
                                      target="_blank"
                                      rel="noopener noreferrer"
                                      className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-xs text-slate-700 dark:text-slate-200 hover:border-[#F9A602] hover:text-[#F9A602] transition-colors max-w-[260px]"
                                    >
                                      <span className="truncate">{src.title}</span>
                                      <ExternalLink className="w-3 h-3 shrink-0 opacity-70" />
                                    </a>
                                  ))}
                                </div>
                              </div>
                            )}

                            {/* Tier & Token Usage Footer Pill */}
                            <div className="mt-3 pt-2.5 border-t border-slate-200/60 dark:border-slate-700/60 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-400 dark:text-slate-400">
                              <span className="inline-flex items-center gap-1.5 font-medium">
                                <span className={getTierMeta(msg.tier).accentClass}>
                                  {renderTierIcon(msg.tier ?? 'standard', 'w-3 h-3')}
                                </span>
                                <span className="font-semibold text-slate-600 dark:text-slate-300">
                                  {getTierMeta(msg.tier).name}
                                </span>
                                <span className="opacity-70 font-mono-num">({msg.modelUsed})</span>
                              </span>

                              {msg.tokenUsage && msg.tokenUsage.totalTokens > 0 && (
                                <span className="inline-flex items-center gap-1 font-mono-num px-2 py-0.5 rounded-md bg-white/80 dark:bg-slate-900/70 border border-slate-200/70 dark:border-slate-700/70 text-[10.5px] text-slate-600 dark:text-slate-300">
                                  <Coins className="w-3 h-3 text-amber-500" />
                                  <span>
                                    {msg.tokenUsage.totalTokens.toLocaleString('id-ID')} token
                                  </span>
                                  <span className="opacity-70">
                                    (In {msg.tokenUsage.promptTokens.toLocaleString('id-ID')}
                                    {msg.tokenUsage.thinkingTokens > 0
                                      ? ` / Think ${msg.tokenUsage.thinkingTokens.toLocaleString('id-ID')}`
                                      : ''}
                                    {' / Out '}
                                    {msg.tokenUsage.outputTokens.toLocaleString('id-ID')})
                                  </span>
                                </span>
                              )}
                            </div>
                          </div>
                        )}
                      </div>
                    </div>
                  );
                })}

                {isAnalyzing && (
                  <div className="flex justify-start">
                    <div className="bg-slate-50 dark:bg-slate-800/75 border border-slate-200/70 dark:border-slate-700/70 rounded-2xl px-4 py-3 flex items-center gap-2.5 text-xs font-medium text-slate-600 dark:text-slate-300">
                      <span className="w-2 h-2 rounded-full bg-[#F9A602] animate-ping" />
                      <span>
                        {modelMode === 'agentic'
                          ? 'Agentic AI sedang menginvestigasi database PostgreSQL & menyusun analisa...'
                          : modelMode === 'deep'
                            ? 'Deep Thinking AI sedang menalar data lintas modul secara mendalam...'
                            : modelMode === 'fast'
                              ? 'Fast AI sedang meringkas jawaban cepat...'
                              : `AI sedang menganalisa data toko${
                                  enableWebSearch ? ' & mencari referensi pasar...' : '...'
                                }`}
                      </span>
                    </div>
                  </div>
                )}
                <div ref={messagesEndRef} />
              </>
            )}
          </div>

          {/* Sticky Composer */}
          <form
            onSubmit={(e) => {
              e.preventDefault();
              void sendMessage();
            }}
            className="p-3.5 sm:p-4 border-t border-slate-100 dark:border-slate-800 bg-slate-50/50 dark:bg-slate-900/70 rounded-b-2xl"
          >
            <div className="flex items-end gap-2.5">
              <textarea
                rows={2}
                value={inputText}
                onChange={(e) => setInputText(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && !e.shiftKey) {
                    e.preventDefault();
                    void sendMessage();
                  }
                }}
                placeholder="Tanyakan analisa penjualan, department paling drop, strategi restok OOS/DSI, atau tren ritel..."
                className="flex-1 resize-none rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-3.5 py-2.5 text-sm text-slate-800 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-[#F9A602]/30 focus:border-[#F9A602]"
              />
              <button
                type="submit"
                disabled={isAnalyzing || !inputText.trim()}
                className="inline-flex items-center justify-center gap-2 px-4 py-3 rounded-xl bg-[#F9A602] hover:bg-[#D98E00] disabled:opacity-50 disabled:cursor-not-allowed text-white text-sm font-semibold transition-colors shrink-0"
              >
                <Send className="w-4 h-4" />
                <span className="hidden sm:inline">Analisa</span>
              </button>
            </div>
          </form>
        </div>
      </div>
      </ReportSlideDeck>
    </div>
  );
};
