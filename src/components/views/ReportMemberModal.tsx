import React, { useEffect, useMemo, useState } from 'react';
import {
  Check,
  Copy,
  Gift,
  MessageSquare,
  Package,
  Receipt,
  Send,
  Sparkles,
  UserCheck,
  X,
} from 'lucide-react';
import { MemberRfmProfile, resolveSegmentMeta } from '../../utils/memberAnalytics';
import { formatDateID, formatIDR } from '../../utils/formatters';

interface ReportMemberModalProps {
  member: MemberRfmProfile | null;
  onClose: () => void;
  onNotify: (msg: string, type?: 'success' | 'info' | 'warning') => void;
}

type CampaignTemplateType = 'point-burning' | 'win-back' | 'vip-exclusive' | 'bundling-offer';

export const ReportMemberModal: React.FC<ReportMemberModalProps> = ({
  member,
  onClose,
  onNotify,
}) => {
  const [templateType, setTemplateType] = useState<CampaignTemplateType>('point-burning');
  const [voucherCode, setVoucherCode] = useState('LA-MEMBER15');
  const [promoValue, setPromoValue] = useState('Potongan Rp 25.000');
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    if (!member) return;
    if (member.segment === 'At Risk' || member.segment === 'Dormant') {
      setTemplateType('win-back');
      setVoucherCode(`KANGEN-${member.customerId.slice(-4)}`);
      setPromoValue('Diskon Spesial 10% (min. belanja Rp 150rb)');
    } else if (member.totalPoints > 500) {
      setTemplateType('point-burning');
      setVoucherCode(`POIN-${member.customerId.slice(-4)}`);
      setPromoValue('Voucher Belanja Rp 50.000 untuk tukar 500 poin');
    } else if (member.segment === 'Champions') {
      setTemplateType('vip-exclusive');
      setVoucherCode(`VIP-${member.customerId.slice(-4)}`);
      setPromoValue('Prioritas Pre-Order & Free Delivery VIP');
    } else {
      setTemplateType('bundling-offer');
      setVoucherCode(`HEMAT-${member.customerId.slice(-4)}`);
      setPromoValue('Paket Hemat Bundling Diskon 12%');
    }
    setCopied(false);
  }, [member]);

  const draftMessage = useMemo(() => {
    if (!member) return '';
    const topItem = member.favoriteItems[0]?.itemName ?? 'produk favorit pilihan';
    const topFamily = member.favoriteItems[0]?.itemFamily ?? 'produk pilihan';

    switch (templateType) {
      case 'point-burning':
        return (
          `Assalamu'alaikum Kak ${member.customerName} (${member.customerId}),\n` +
          `Saat ini Kakak memiliki *${member.totalPoints.toLocaleString('id-ID')} Poin Aktif* di ${member.site}. ` +
          `Yuk tukarkan poin Kakak sebelum akhir bulan untuk mendapatkan *${promoValue}*!\n` +
          `Tunjukkan kode *${voucherCode}* di kasir ${member.site}. Terima kasih telah menjadi pelanggan setia kami.`
        );
      case 'win-back':
        return (
          `Assalamu'alaikum Kak ${member.customerName}, kami merindukan kunjungan Kakak di ${member.site}!\n` +
          `Khusus untuk Kakak, nikmati *${promoValue}* untuk pembelian ${topFamily} dan produk segar lainnya.\n` +
          `Gunakan kode voucher *${voucherCode}* di kasir berlaku 7 hari ke depan.`
        );
      case 'vip-exclusive':
        return (
          `Salam hangat untuk Member VIP kami, Kak ${member.customerName} (${member.customerId})!\n` +
          `Sebagai bentuk apresiasi atas ${member.frequency}x transaksi Kakak di ${member.site}, nikmati *${promoValue}* termasuk stok prioritas ${topItem}.\n` +
          `Kode VIP Kakak: *${voucherCode}*.`
        );
      case 'bundling-offer':
      default:
        return (
          `Halo Kak ${member.customerName} (${member.customerId}), ada penawaran spesial dari ${member.site}!\n` +
          `Karena Kakak menyukai kategori *${topFamily}*, dapatkan *${promoValue}* untuk paket bundling pilihan minggu ini.\n` +
          `Sebutkan kode *${voucherCode}* saat checkout di kasir ya Kak.`
        );
    }
  }, [member, templateType, voucherCode, promoValue]);

  if (!member) return null;

  const segMeta = resolveSegmentMeta(member.segment, undefined, member.segmentColorHex);

  const handleCopyMessage = async () => {
    try {
      await navigator.clipboard.writeText(draftMessage);
      setCopied(true);
      onNotify(`Draft WhatsApp untuk ${member.customerName} disalin ke clipboard`, 'success');
      setTimeout(() => setCopied(false), 2000);
    } catch {
      onNotify('Tidak dapat mengakses clipboard browser secara otomatis.', 'warning');
    }
  };

  const handleSimulateBlast = () => {
    onNotify(
      `Simulasi campaign "${templateType}" (${voucherCode}) siap dikirim ke ${member.customerName} (${member.customerId})`,
      'success'
    );
  };

  return (
    <div
      className="fixed inset-0 z-[100] flex items-center justify-center bg-slate-950/60 backdrop-blur-xs p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="member-modal-title"
    >
      <div className="bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-800 rounded-2xl shadow-2xl w-full max-w-4xl max-h-[90vh] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-4 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4] dark:bg-slate-900/90 flex items-start justify-between gap-4">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2">
              <UserCheck className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
              <h2
                id="member-modal-title"
                className="font-display text-base font-bold text-[#5C4E0E] dark:text-white truncate"
              >
                {member.customerName}
              </h2>
              <span className="font-mono-num text-xs font-semibold px-2 py-0.5 rounded-md bg-white dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-[#5C4E0E] dark:text-slate-200">
                {member.customerId}
              </span>
              <span
                className={`text-[11px] font-semibold px-2.5 py-0.5 rounded-md border ${segMeta.badgeClass}`}
              >
                {segMeta.label}
              </span>
            </div>
            <p className="text-xs text-[#7A6A22] dark:text-slate-400 mt-1">
              {member.site} · Terdaftar {formatDateID(member.registerDateISO)} · Sensitivitas:{' '}
              <strong className="text-[#5C4E0E] dark:text-slate-200">{member.sensitivity}</strong>
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Tutup modal detail member"
            className="p-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-800 text-[#7A6A22] dark:text-slate-300 hover:text-[#5C4E0E] dark:hover:text-white transition-colors"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-5 space-y-5">
          {/* Quick Member Metrics */}
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
            <div className="p-3 rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-800/50">
              <p className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400">
                Total Points
              </p>
              <p className="font-mono-num tabular-nums text-lg font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                {member.totalPoints.toLocaleString('id-ID')} pts
              </p>
            </div>
            <div className="p-3 rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-800/50">
              <p className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400">
                Total Spend
              </p>
              <p className="font-mono-num tabular-nums text-lg font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                {formatIDR(member.monetary)}
              </p>
            </div>
            <div className="p-3 rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-800/50">
              <p className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400">
                Frekuensi / Diskon
              </p>
              <p className="font-mono-num tabular-nums text-lg font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                {member.frequency}x · {member.discountRatioPct.toFixed(1)}%
              </p>
            </div>
            <div className="p-3 rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC] dark:bg-slate-800/50">
              <p className="text-[11px] font-medium text-[#7A6A22] dark:text-slate-400">
                Skor RFM (R-F-M)
              </p>
              <p className="font-mono-num tabular-nums text-lg font-bold text-[#5C4E0E] dark:text-white mt-0.5">
                {member.rScore}-{member.fScore}-{member.mScore}
                <span className="text-xs font-normal text-[#7A6A22] dark:text-slate-400 ml-1.5">
                  ({member.lastTransactionISO ? formatDateID(member.lastTransactionISO) : 'Belum ada'})
                </span>
              </p>
            </div>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
            {/* Left: Favorite Items & Recent Orders */}
            <div className="space-y-4">
              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 p-4">
                <div className="flex items-center gap-2 mb-3">
                  <Package className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400" />
                  <h3 className="font-display text-xs font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-200">
                    Riwayat Produk Favorit
                  </h3>
                </div>
                {member.favoriteItems.length === 0 ? (
                  <p className="text-xs text-[#7A6A22] dark:text-slate-400 py-4 text-center">
                    Belum ada riwayat pembelian produk pada periode ini.
                  </p>
                ) : (
                  <div className="space-y-2 max-h-56 overflow-y-auto pr-1">
                    {member.favoriteItems.map((it) => (
                      <div
                        key={it.itemCode}
                        className="flex items-center justify-between gap-3 py-1.5 border-b border-[#EFE9D4] dark:border-slate-800 last:border-0 text-xs"
                      >
                        <div className="min-w-0">
                          <p className="font-semibold text-[#5C4E0E] dark:text-slate-100 truncate">
                            {it.itemName}
                          </p>
                          <p className="text-[11px] text-[#7A6A22] dark:text-slate-400 truncate">
                            {it.itemFamily} · {it.orderCount} struk
                          </p>
                        </div>
                        <div className="text-right font-mono-num tabular-nums shrink-0">
                          <p className="font-bold text-[#5C4E0E] dark:text-white">
                            {formatIDR(it.totalSpend)}
                          </p>
                          <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                            {it.qty.toLocaleString('id-ID')} pcs
                          </p>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 p-4">
                <div className="flex items-center gap-2 mb-3">
                  <Receipt className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400" />
                  <h3 className="font-display text-xs font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-200">
                    Transaksi Terakhir
                  </h3>
                </div>
                {member.recentOrders.length === 0 ? (
                  <p className="text-xs text-[#7A6A22] dark:text-slate-400 py-3 text-center">
                    Member ini belum memiliki struk pada periode filter aktif.
                  </p>
                ) : (
                  <div className="space-y-2">
                    {member.recentOrders.map((ord) => (
                      <div
                        key={ord.orderNo}
                        className="flex items-center justify-between gap-2 text-xs py-1.5 border-b border-[#EFE9D4] dark:border-slate-800 last:border-0"
                      >
                        <div>
                          <p className="font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-100">
                            {ord.orderNo}
                          </p>
                          <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                            {formatDateID(ord.dateISO)} · {ord.site} ({ord.itemCount} item)
                          </p>
                        </div>
                        <div className="text-right font-mono-num tabular-nums">
                          <p className="font-bold text-[#5C4E0E] dark:text-white">
                            {formatIDR(ord.total)}
                          </p>
                          {ord.discount > 0 && (
                            <p className="text-[10px] text-amber-700 dark:text-amber-400">
                              Disc {formatIDR(ord.discount)}
                            </p>
                          )}
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>

            {/* Right: Campaign Simulator */}
            <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FDF9EC]/70 dark:bg-slate-800/30 p-4 flex flex-col gap-3.5">
              <div className="flex items-center gap-2">
                <Sparkles className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400" />
                <h3 className="font-display text-xs font-bold uppercase tracking-wider text-[#5C4E0E] dark:text-slate-200">
                  Target Campaign (WhatsApp Blast / Voucher)
                </h3>
              </div>

              <div className="grid grid-cols-2 gap-2">
                {(
                  [
                    { id: 'point-burning', label: 'Point Burning' },
                    { id: 'win-back', label: 'Win-Back Voucher' },
                    { id: 'vip-exclusive', label: 'VIP Exclusive' },
                    { id: 'bundling-offer', label: 'Bundling Offer' },
                  ] as Array<{ id: CampaignTemplateType; label: string }>
                ).map((tpl) => (
                  <button
                    key={tpl.id}
                    type="button"
                    onClick={() => setTemplateType(tpl.id)}
                    className={`px-3 py-2 rounded-xl border text-xs font-semibold text-left transition-colors ${
                      templateType === tpl.id
                        ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white border-transparent'
                        : 'bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-300 border-[#E8E2CC] dark:border-slate-700 hover:bg-[#FAF5E4] dark:hover:bg-slate-800'
                    }`}
                  >
                    {tpl.label}
                  </button>
                ))}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                <div>
                  <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                    Kode Voucher
                  </label>
                  <input
                    type="text"
                    value={voucherCode}
                    onChange={(e) => setVoucherCode(e.target.value.toUpperCase())}
                    className="w-full px-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-mono-num font-semibold text-[#5C4E0E] dark:text-white outline-none focus:border-[#7A6A22] dark:focus:border-indigo-500"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400 mb-1">
                    Benefit Promo
                  </label>
                  <input
                    type="text"
                    value={promoValue}
                    onChange={(e) => setPromoValue(e.target.value)}
                    className="w-full px-3 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs text-[#5C4E0E] dark:text-white outline-none focus:border-[#7A6A22] dark:focus:border-indigo-500"
                  />
                </div>
              </div>

              <div>
                <div className="flex items-center justify-between mb-1">
                  <span className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
                    <MessageSquare className="w-3.5 h-3.5" />
                    Preview Draft WhatsApp
                  </span>
                  <span className="inline-flex items-center gap-1 text-[11px] text-[#7A6A22] dark:text-slate-400">
                    <Gift className="w-3 h-3" />
                    Personalisasi Otomatis
                  </span>
                </div>
                <textarea
                  readOnly
                  rows={6}
                  value={draftMessage}
                  className="w-full p-3 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs leading-relaxed text-[#5C4E0E] dark:text-slate-200 resize-none outline-none"
                />
              </div>

              <div className="flex flex-wrap items-center justify-end gap-2 pt-1">
                <button
                  type="button"
                  onClick={handleCopyMessage}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors"
                >
                  {copied ? <Check className="w-3.5 h-3.5 text-emerald-600" /> : <Copy className="w-3.5 h-3.5" />}
                  {copied ? 'Tersalin' : 'Salin Draft WhatsApp'}
                </button>
                <button
                  type="button"
                  onClick={handleSimulateBlast}
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
                >
                  <Send className="w-3.5 h-3.5" />
                  Simulasi Kirim Campaign
                </button>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
