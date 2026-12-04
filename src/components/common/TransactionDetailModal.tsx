import React from 'react';
import { X, Receipt, Store, User, CreditCard, Calendar } from 'lucide-react';
import { Transaction } from '../../types/retail';
import { useRetailStore } from '../../context/RetailStoreContext';
import { formatDateID, formatIDR } from '../../utils/formatters';

interface TransactionDetailModalProps {
  transaction: Transaction | null;
  onClose: () => void;
}

export const TransactionDetailModal: React.FC<TransactionDetailModalProps> = ({
  transaction,
  onClose,
}) => {
  const { branches, resolveItemHierarchy } = useRetailStore();

  if (!transaction) return null;

  const branchName =
    branches.find((b) => b.id === transaction.branchId)?.name ?? transaction.branchId;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/45 backdrop-blur-[1px] no-print"
      onClick={onClose}
    >
      <div
        className="w-full max-w-xl rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between px-6 py-4 border-b border-slate-100 dark:border-slate-800">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-xl bg-indigo-50 dark:bg-indigo-950/60 flex items-center justify-center text-[#F9A602] dark:text-indigo-400">
              <Receipt className="w-4 h-4" />
            </div>
            <div>
              <h3 className="text-base font-bold text-slate-900 dark:text-white font-mono-num">
                {transaction.receiptNo}
              </h3>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Detail Invoice · Lookup Otomatis Master Produk
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800"
            aria-label="Tutup"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-6 space-y-5">
          <div className="grid grid-cols-2 gap-3 text-xs">
            <div className="flex items-center gap-2 text-slate-600 dark:text-slate-300">
              <Store className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <span className="truncate">{branchName}</span>
            </div>
            <div className="flex items-center gap-2 text-slate-600 dark:text-slate-300">
              <Calendar className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <span className="font-mono-num">
                {formatDateID(transaction.dateISO)} · {transaction.timeStr}
              </span>
            </div>
            <div className="flex items-center gap-2 text-slate-600 dark:text-slate-300">
              <User className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <span className="truncate">
                {transaction.customerName} ({transaction.customerId})
              </span>
            </div>
            <div className="flex items-center gap-2 text-slate-600 dark:text-slate-300">
              <CreditCard className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <span>
                {transaction.paymentMethod} ·{' '}
                <strong
                  className={
                    transaction.status === 'Selesai'
                      ? 'text-emerald-600 dark:text-emerald-400'
                      : transaction.status === 'Proses'
                        ? 'text-amber-600 dark:text-amber-400'
                        : 'text-rose-600 dark:text-rose-400'
                  }
                >
                  {transaction.status}
                </strong>
              </span>
            </div>
          </div>

          <div className="border-t border-b border-slate-100 dark:border-slate-800 py-3 space-y-3 max-h-64 overflow-y-auto">
            {transaction.items.map((item, idx) => {
              const resolved = resolveItemHierarchy(item.itemCode, item.productName, item.unitPrice, item);
              return (
                <div key={`${item.itemCode}-${idx}`} className="flex items-center justify-between gap-3">
                  <div className="min-w-0">
                    <div className="text-sm font-medium text-slate-800 dark:text-slate-100 truncate">
                      {item.productName}
                    </div>
                    <div className="text-[11px] text-slate-400 font-mono-num">
                      SKU: {item.itemCode} · {item.qty} {item.baseUom ?? 'PC'} x {formatIDR(item.unitPrice)}
                    </div>
                    <div className="text-[11px] text-[#F9A602] dark:text-indigo-400 truncate">
                      {resolved.dept} → {resolved.subdept} → {resolved.category} → {resolved.subcategory}
                    </div>
                  </div>
                  <div className="text-right shrink-0">
                    <div className="text-sm font-semibold text-slate-900 dark:text-white font-mono-num">
                      {formatIDR(item.total)}
                    </div>
                    <div className="text-[10px] text-slate-400 font-mono-num">
                      DPP {formatIDR(item.dpp)}
                    </div>
                  </div>
                </div>
              );
            })}
          </div>

          <div className="flex items-center justify-between">
            <div className="text-xs text-slate-500">
              DPP Total: <strong className="font-mono-num">{formatIDR(transaction.totalDpp)}</strong>
            </div>
            <div className="text-right">
              <span className="text-xs text-slate-400 mr-2">Grand Total</span>
              <span className="text-xl font-bold text-slate-900 dark:text-white font-mono-num">
                {formatIDR(transaction.totalAmount)}
              </span>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
