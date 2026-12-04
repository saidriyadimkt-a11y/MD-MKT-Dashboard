import React from 'react';
import { CheckCircle2, Info, AlertTriangle, X } from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';

export const ToastContainer: React.FC = () => {
  const { toasts, dismissToast } = useRetailStore();

  if (toasts.length === 0) return null;

  return (
    <div className="fixed bottom-5 right-5 z-50 flex flex-col gap-2 max-w-sm w-full pointer-events-none px-4 sm:px-0 no-print">
      {toasts.map((toast) => {
        const Icon =
          toast.type === 'warning'
            ? AlertTriangle
            : toast.type === 'info'
              ? Info
              : CheckCircle2;
        const iconColor =
          toast.type === 'warning'
            ? 'text-amber-600 dark:text-amber-400'
            : toast.type === 'info'
              ? 'text-indigo-600 dark:text-indigo-400'
              : 'text-emerald-600 dark:text-emerald-400';

        return (
          <div
            key={toast.id}
            className="pointer-events-auto flex items-center gap-3 px-4 py-3 rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-lg text-sm text-slate-800 dark:text-slate-100 transition-all duration-200"
          >
            <Icon className={`w-4 h-4 shrink-0 ${iconColor}`} />
            <span className="flex-1 font-medium leading-snug">{toast.title}</span>
            <button
              type="button"
              onClick={() => dismissToast(toast.id)}
              className="p-1 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200 transition-colors"
              aria-label="Tutup notifikasi"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
        );
      })}
    </div>
  );
};
