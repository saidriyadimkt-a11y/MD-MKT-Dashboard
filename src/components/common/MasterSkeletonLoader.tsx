import React from 'react';
import { Loader2 } from 'lucide-react';

export type MasterSkeletonVariant =
  | 'master-table'
  | 'master-kalender'
  | 'master-monitoring'
  | 'generic';

interface MasterSkeletonLoaderProps {
  variant?: MasterSkeletonVariant;
  label?: string;
}

const ShimmerBlock: React.FC<{ className?: string }> = ({ className = '' }) => (
  <div
    className={`animate-pulse rounded-lg bg-[#EFE9D4] dark:bg-slate-800 ${className}`}
    aria-hidden="true"
  />
);

export const MasterSkeletonLoader: React.FC<MasterSkeletonLoaderProps> = ({
  variant = 'master-table',
  label = 'Memuat data...',
}) => {
  return (
    <div className="space-y-5" aria-busy="true" aria-live="polite">
      {/* Header Skeleton with Subtle Live Loading Indicator */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="space-y-2">
          <div className="inline-flex items-center gap-2 text-xs font-semibold text-[#7A6A22] dark:text-indigo-400">
            <Loader2 className="w-3.5 h-3.5 animate-spin shrink-0" />
            <span>{label}</span>
          </div>
          <ShimmerBlock className="h-7 w-56 sm:w-72 rounded-xl" />
          <ShimmerBlock className="h-4 w-72 sm:w-96" />
        </div>
        <div className="flex items-center gap-2">
          <ShimmerBlock className="h-9 w-24 rounded-xl" />
          <ShimmerBlock className="h-9 w-32 rounded-xl" />
        </div>
      </div>

      {variant === 'master-kalender' && (
        <>
          <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-3.5">
            {Array.from({ length: 4 }).map((_, i) => (
              <div
                key={i}
                className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-2.5"
              >
                <ShimmerBlock className="h-3.5 w-28" />
                <ShimmerBlock className="h-7 w-24" />
                <ShimmerBlock className="h-3 w-36" />
              </div>
            ))}
          </div>

          <div className="grid grid-cols-1 xl:grid-cols-12 gap-5">
            <div className="xl:col-span-5 bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-4">
              <ShimmerBlock className="h-5 w-48" />
              <div className="grid grid-cols-2 gap-3">
                <ShimmerBlock className="h-10 w-full rounded-xl" />
                <ShimmerBlock className="h-10 w-full rounded-xl" />
              </div>
              <ShimmerBlock className="h-10 w-full rounded-xl" />
              <ShimmerBlock className="h-10 w-full rounded-xl" />
            </div>
            <div className="xl:col-span-7 bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-4">
              <ShimmerBlock className="h-5 w-60" />
              <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
                <ShimmerBlock className="h-24 w-full rounded-xl" />
                <ShimmerBlock className="h-24 w-full rounded-xl" />
                <ShimmerBlock className="h-24 w-full rounded-xl" />
              </div>
            </div>
          </div>
        </>
      )}

      {variant === 'master-monitoring' && (
        <>
          <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-5 gap-3.5">
            {Array.from({ length: 5 }).map((_, i) => (
              <div
                key={i}
                className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 space-y-2.5"
              >
                <ShimmerBlock className="h-3.5 w-24" />
                <ShimmerBlock className="h-7 w-20" />
                <ShimmerBlock className="h-3 w-32" />
              </div>
            ))}
          </div>
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-3.5">
            <ShimmerBlock className="h-5 w-64" />
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
              {Array.from({ length: 8 }).map((_, i) => (
                <ShimmerBlock key={i} className="h-20 w-full rounded-xl" />
              ))}
            </div>
          </div>
        </>
      )}

      {(variant === 'master-table' || variant === 'generic') && (
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <ShimmerBlock className="h-5 w-48" />
            <div className="flex items-center gap-2">
              <ShimmerBlock className="h-8 w-28 rounded-xl" />
              <ShimmerBlock className="h-8 w-36 rounded-xl" />
            </div>
          </div>
          <ShimmerBlock className="h-28 w-full rounded-2xl" />
        </div>
      )}

      {/* Table Skeleton Card */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-5 space-y-3.5">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <ShimmerBlock className="h-5 w-52" />
          <ShimmerBlock className="h-8 w-48 rounded-xl" />
        </div>
        <div className="space-y-2.5 pt-2">
          <ShimmerBlock className="h-9 w-full rounded-xl" />
          {Array.from({ length: 6 }).map((_, idx) => (
            <div key={idx} className="grid grid-cols-12 gap-3 py-1.5">
              <ShimmerBlock className="col-span-2 h-4" />
              <ShimmerBlock className="col-span-4 h-4" />
              <ShimmerBlock className="col-span-3 h-4" />
              <ShimmerBlock className="col-span-3 h-4" />
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};
