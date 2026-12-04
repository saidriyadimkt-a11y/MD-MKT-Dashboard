import React, { useMemo } from 'react';
import { ChevronLeft, ChevronRight, ChevronsLeft, ChevronsRight } from 'lucide-react';

interface ModuleTablePaginationProps {
  currentPage: number;
  totalItems: number;
  pageSize: number;
  onPageChange: (page: number) => void;
  onPageSizeChange: (size: number) => void;
  unitLabel?: string;
  pageSizeOptions?: readonly number[];
}

const DEFAULT_PAGE_SIZE_OPTIONS = [25, 50, 100, 200] as const;

export const ModuleTablePagination: React.FC<ModuleTablePaginationProps> = ({
  currentPage,
  totalItems,
  pageSize,
  onPageChange,
  onPageSizeChange,
  unitLabel = 'item',
  pageSizeOptions = DEFAULT_PAGE_SIZE_OPTIONS,
}) => {
  const totalPages = Math.max(1, Math.ceil(totalItems / pageSize));
  const safePage = Math.min(Math.max(1, currentPage), totalPages);

  const pageNumbers = useMemo(() => {
    const pages: Array<number | 'ellipsis-left' | 'ellipsis-right'> = [];
    if (totalPages <= 7) {
      for (let i = 1; i <= totalPages; i++) pages.push(i);
      return pages;
    }
    pages.push(1);
    if (safePage > 3) pages.push('ellipsis-left');
    const start = Math.max(2, safePage - 1);
    const end = Math.min(totalPages - 1, safePage + 1);
    for (let i = start; i <= end; i++) pages.push(i);
    if (safePage < totalPages - 2) pages.push('ellipsis-right');
    pages.push(totalPages);
    return pages;
  }, [safePage, totalPages]);

  const startItem = totalItems === 0 ? 0 : (safePage - 1) * pageSize + 1;
  const endItem = Math.min(totalItems, safePage * pageSize);

  return (
    <div className="no-print mt-3 pt-3 border-t border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-3 text-xs">
      <div className="flex flex-wrap items-center gap-3">
        <div className="text-[#7A6A22] dark:text-slate-400 font-mono-num">
          Menampilkan{' '}
          <span className="font-semibold text-[#5C4E0E] dark:text-white">
            {startItem.toLocaleString('id-ID')}–{endItem.toLocaleString('id-ID')}
          </span>{' '}
          dari{' '}
          <span className="font-semibold text-[#5C4E0E] dark:text-white">
            {totalItems.toLocaleString('id-ID')}
          </span>{' '}
          {unitLabel}
        </div>

        <label className="inline-flex items-center gap-1.5 text-[#7A6A22] dark:text-slate-400">
          <span>Baris:</span>
          <select
            value={pageSize}
            onChange={(e) => {
              onPageSizeChange(Number(e.target.value));
              onPageChange(1);
            }}
            className="px-2 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-100 font-mono-num font-semibold focus:outline-none focus:ring-1 focus:ring-[#7A6A22] dark:focus:ring-[#F9A602]"
          >
            {pageSizeOptions.map((opt) => (
              <option key={opt} value={opt}>
                {opt}
              </option>
            ))}
          </select>
        </label>
      </div>

      {totalPages > 1 && (
        <div className="flex items-center gap-1">
          <button
            type="button"
            disabled={safePage <= 1}
            onClick={() => onPageChange(1)}
            aria-label="Halaman pertama"
            className="p-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-300 disabled:opacity-40 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors"
          >
            <ChevronsLeft className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            disabled={safePage <= 1}
            onClick={() => onPageChange(safePage - 1)}
            aria-label="Halaman sebelumnya"
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 font-medium text-[#5C4E0E] dark:text-slate-200 disabled:opacity-40 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors"
          >
            <ChevronLeft className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">Prev</span>
          </button>

          <div className="hidden sm:flex items-center gap-1 mx-0.5">
            {pageNumbers.map((item) =>
              typeof item === 'string' ? (
                <span key={item} className="px-1.5 text-[#7A6A22]/60 dark:text-slate-500 select-none">
                  …
                </span>
              ) : (
                <button
                  key={item}
                  type="button"
                  onClick={() => onPageChange(item)}
                  className={`min-w-[28px] h-7 px-2 rounded-lg font-mono-num font-semibold transition-colors ${
                    item === safePage
                      ? 'bg-[#DDD5B8] text-[#5C4E0E] border border-[#C8BD94] dark:bg-[#F9A602] dark:text-white dark:border-[#F9A602] shadow-xs'
                      : 'border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#7A6A22] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-800'
                  }`}
                >
                  {item}
                </button>
              )
            )}
          </div>

          <span className="sm:hidden px-2 font-mono-num text-[#5C4E0E] dark:text-slate-300">
            {safePage} / {totalPages}
          </span>

          <button
            type="button"
            disabled={safePage >= totalPages}
            onClick={() => onPageChange(safePage + 1)}
            aria-label="Halaman berikutnya"
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 font-medium text-[#5C4E0E] dark:text-slate-200 disabled:opacity-40 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors"
          >
            <span className="hidden sm:inline">Next</span>
            <ChevronRight className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            disabled={safePage >= totalPages}
            onClick={() => onPageChange(totalPages)}
            aria-label="Halaman terakhir"
            className="p-1.5 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-300 disabled:opacity-40 hover:bg-[#FAF5E4] dark:hover:bg-slate-800 transition-colors"
          >
            <ChevronsRight className="w-3.5 h-3.5" />
          </button>
        </div>
      )}
    </div>
  );
};
