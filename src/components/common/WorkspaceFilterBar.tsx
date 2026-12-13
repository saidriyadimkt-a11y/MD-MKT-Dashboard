import React, { useEffect, useRef, useState } from 'react';
import { CalendarRange, Check, ChevronDown, Store } from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';
import { useLanguage } from '../../context/LanguageContext';
import {
  encodeSelectedBranchIds,
  formatBranchSelectionLabel,
  isAllBranchesSelected,
  parseSelectedBranchIds,
} from '../../utils/branchFilter';
import { SingleCalendarRangePicker } from './SingleCalendarRangePicker';

export interface WorkspaceFilterBarProps {
  /** Show multi-select Store / Branch selector (default: true) */
  showStore?: boolean;
  /** Show Period calendar range picker (default: true) */
  showPeriod?: boolean;
  /** Show LY comparison calendar mode switch: Masehi / Hijriyah (default: false) */
  showLySwitch?: boolean;
  /** Dropdown alignment for store & calendar popovers (default: 'left') */
  align?: 'left' | 'right';
  /** Optional extra container classes */
  className?: string;
}

export const WorkspaceFilterBar: React.FC<WorkspaceFilterBarProps> = ({
  showStore = true,
  showPeriod = true,
  showLySwitch = false,
  align = 'left',
  className = '',
}) => {
  const {
    accessibleBranches,
    currentUser,
    filters,
    dateBounds,
    calendarComparisonMode,
    setCalendarComparisonMode,
    setSelectedBranchId,
    setCustomDateRange,
  } = useRetailStore();
  const { language, t } = useLanguage();

  const [branchMenuOpen, setBranchMenuOpen] = useState(false);
  const branchMenuRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!branchMenuOpen) return;
    const handleOutside = (e: MouseEvent) => {
      if (branchMenuRef.current && !branchMenuRef.current.contains(e.target as Node)) {
        setBranchMenuOpen(false);
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setBranchMenuOpen(false);
    };
    document.addEventListener('mousedown', handleOutside);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [branchMenuOpen]);

  const isSingleBranchRestricted =
    Boolean(currentUser?.permissions?.allowedBranchIds?.length) &&
    accessibleBranches.length === 1;

  const accessibleBranchIds = accessibleBranches.map((b) => b.id);
  const allBranchesLabel = currentUser?.permissions?.allowedBranchIds?.length
    ? `${t('allAccessStores')} (${accessibleBranches.length})`
    : t('allStores');
  const isAllBranchChecked = isAllBranchesSelected(filters.selectedBranchId);
  const selectedBranchIdSet = new Set(
    isAllBranchChecked
      ? accessibleBranchIds
      : parseSelectedBranchIds(filters.selectedBranchId)
  );
  const selectedBranchCount = isAllBranchChecked
    ? accessibleBranches.length
    : accessibleBranches.filter((b) => selectedBranchIdSet.has(b.id)).length;
  const branchButtonLabel = formatBranchSelectionLabel(
    accessibleBranches,
    filters.selectedBranchId,
    { allLabel: allBranchesLabel, compact: true }
  );
  const branchButtonTitle = formatBranchSelectionLabel(
    accessibleBranches,
    filters.selectedBranchId,
    { allLabel: allBranchesLabel, compact: false, maxNames: 10 }
  );

  const handleToggleBranchItem = (branchId: string) => {
    if (isSingleBranchRestricted) return;
    const nextIds = new Set(
      isAllBranchChecked
        ? accessibleBranchIds
        : parseSelectedBranchIds(filters.selectedBranchId)
    );
    if (nextIds.has(branchId)) {
      nextIds.delete(branchId);
    } else {
      nextIds.add(branchId);
    }
    setSelectedBranchId(encodeSelectedBranchIds(Array.from(nextIds), accessibleBranchIds));
  };

  const handleSelectOnlyBranch = (branchId: string) => {
    if (isSingleBranchRestricted) return;
    setSelectedBranchId(encodeSelectedBranchIds([branchId], accessibleBranchIds));
  };

  const handleSelectAllBranches = () => {
    if (isSingleBranchRestricted) return;
    setSelectedBranchId('all');
  };

  if (!showStore && !showPeriod && !showLySwitch) return null;

  return (
    <div
      className={`no-print inline-flex flex-wrap items-center gap-2 ${className}`}
      role="region"
      aria-label="Filter Toko dan Periode"
    >
      {/* Multi-Select Store Selector */}
      {showStore && (
        <div ref={branchMenuRef} className="relative flex items-center">
          <button
            type="button"
            disabled={isSingleBranchRestricted}
            onClick={() => setBranchMenuOpen((v) => !v)}
            title={branchButtonTitle}
            aria-haspopup="listbox"
            aria-expanded={branchMenuOpen}
            className={`h-9 inline-flex items-center gap-2 pl-3 pr-2.5 max-w-[200px] text-xs font-semibold rounded-xl border transition-all whitespace-nowrap disabled:opacity-75 disabled:cursor-not-allowed cursor-pointer shadow-2xs ${
              branchMenuOpen
                ? 'border-[#7A6A22] dark:border-[#F9A602] ring-2 ring-[#7A6A22]/15 dark:ring-[#F9A602]/25 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-white'
                : 'border-[#E8E2CC] dark:border-slate-700/90 bg-white dark:bg-slate-900 text-[#5C4E0E] dark:text-slate-100 hover:border-[#C9BE98] dark:hover:border-slate-600 hover:bg-[#FDF9EC] dark:hover:bg-slate-800/90'
            }`}
          >
            <Store className="w-3.5 h-3.5 text-[#7A6A22] dark:text-slate-400 shrink-0" />
            <span className="truncate">{branchButtonLabel}</span>
            {!isAllBranchChecked && selectedBranchCount > 1 && (
              <span className="inline-flex items-center justify-center min-w-[18px] h-[16px] px-1 rounded-md text-[10px] font-bold font-mono-num bg-[#7A6A22] dark:bg-[#F9A602] text-white shrink-0">
                {selectedBranchCount}
              </span>
            )}
            <ChevronDown
              className={`w-3.5 h-3.5 text-[#7A6A22]/80 dark:text-slate-400 shrink-0 transition-transform ${
                branchMenuOpen ? 'rotate-180' : ''
              }`}
            />
          </button>

          {branchMenuOpen && !isSingleBranchRestricted && (
            <div
              role="listbox"
              aria-multiselectable="true"
              className={`absolute ${
                align === 'right' ? 'right-0' : 'left-0'
              } top-full mt-1.5 w-64 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-xl py-1.5 z-50`}
            >
              <div className="px-2 pb-1.5 mb-1 border-b border-[#EFE9D4] dark:border-slate-800">
                <button
                  type="button"
                  onClick={handleSelectAllBranches}
                  className={`w-full flex items-center justify-between gap-2 px-2 py-1.5 rounded-lg text-xs font-semibold transition-colors cursor-pointer ${
                    isAllBranchChecked
                      ? 'bg-[#FAF6EF] dark:bg-amber-950/40 text-[#5C4E0E] dark:text-amber-200'
                      : 'text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF6EF] dark:hover:bg-slate-800'
                  }`}
                >
                  <span className="flex items-center gap-2 min-w-0">
                    <span
                      className={`w-4 h-4 rounded flex items-center justify-center border transition-colors shrink-0 ${
                        isAllBranchChecked
                          ? 'bg-[#7A6A22] border-[#7A6A22] dark:bg-[#F9A602] dark:border-[#F9A602] text-white'
                          : 'border-[#C9C09D] dark:border-slate-600 bg-white dark:bg-slate-800'
                      }`}
                    >
                      {isAllBranchChecked && <Check className="w-3 h-3 stroke-[2.75]" />}
                    </span>
                    <span className="truncate">{allBranchesLabel}</span>
                  </span>
                  <span className="text-[10px] font-mono-num text-[#7A6A22] dark:text-slate-400 shrink-0">
                    {selectedBranchCount}/{accessibleBranches.length}
                  </span>
                </button>
              </div>

              <div className="max-h-64 overflow-y-auto px-2 space-y-0.5">
                {accessibleBranches.map((b) => {
                  const checked = selectedBranchIdSet.has(b.id);
                  return (
                    <div
                      key={b.id}
                      className={`group flex items-center justify-between gap-1.5 rounded-lg transition-colors ${
                        checked
                          ? 'bg-[#FAF6EF]/80 dark:bg-slate-800/80'
                          : 'hover:bg-[#FAF6EF]/60 dark:hover:bg-slate-800/50'
                      }`}
                    >
                      <button
                        type="button"
                        role="option"
                        aria-selected={checked}
                        onClick={() => handleToggleBranchItem(b.id)}
                        className="flex-1 min-w-0 flex items-center gap-2 px-2 py-1.5 text-left text-xs text-[#5C4E0E] dark:text-slate-200 cursor-pointer"
                      >
                        <span
                          className={`w-4 h-4 rounded flex items-center justify-center border transition-colors shrink-0 ${
                            checked
                              ? 'bg-[#7A6A22] border-[#7A6A22] dark:bg-[#F9A602] dark:border-[#F9A602] text-white'
                              : 'border-[#C9C09D] dark:border-slate-600 bg-white dark:bg-slate-800'
                          }`}
                        >
                          {checked && <Check className="w-3 h-3 stroke-[2.75]" />}
                        </span>
                        <span
                          className={`truncate ${
                            checked ? 'font-semibold text-[#5C4E0E] dark:text-white' : 'font-medium'
                          }`}
                        >
                          {b.name}
                        </span>
                      </button>
                      <button
                        type="button"
                        onClick={() => handleSelectOnlyBranch(b.id)}
                        className="opacity-0 group-hover:opacity-100 focus:opacity-100 mr-1.5 px-1.5 py-0.5 rounded text-[10px] font-semibold text-[#7A6A22] dark:text-amber-300 hover:bg-[#EAE3CB] dark:hover:bg-slate-700 transition-opacity shrink-0 cursor-pointer"
                      >
                        {t('onlyThis')}
                      </button>
                    </div>
                  );
                })}
              </div>

              <div className="mt-1.5 pt-1.5 px-2.5 border-t border-[#EFE9D4] dark:border-slate-800 flex items-center justify-between gap-2 text-[11px]">
                <span className="text-[#7A6A22] dark:text-slate-400 truncate">
                  {isAllBranchChecked
                    ? t('allStoresActive')
                    : `${selectedBranchCount} ${t('storesSelected')}`}
                </span>
                <div className="flex items-center gap-1.5 shrink-0">
                  {!isAllBranchChecked && (
                    <button
                      type="button"
                      onClick={handleSelectAllBranches}
                      className="px-2 py-0.5 rounded font-semibold text-[#7A6A22] dark:text-amber-400 hover:bg-[#FAF6EF] dark:hover:bg-slate-800 transition-colors cursor-pointer"
                    >
                      {t('reset')}
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() => setBranchMenuOpen(false)}
                    className="px-2.5 py-0.5 rounded-md font-semibold bg-[#7A6A22] dark:bg-[#F9A602] text-white hover:opacity-90 transition-opacity cursor-pointer"
                  >
                    {t('done')}
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Unified Period Calendar Range Picker */}
      {showPeriod && (
        <SingleCalendarRangePicker
          startDate={dateBounds.startISO}
          endDate={dateBounds.endISO}
          onChangeRange={(s, e) => setCustomDateRange(s, e)}
          locale={language === 'en' ? 'en' : 'id'}
          align={align}
          buttonClassName="h-9 inline-flex items-center gap-2 pl-3 pr-2.5 rounded-xl border border-[#E8E2CC] dark:border-slate-700/90 bg-white dark:bg-slate-900 text-xs font-semibold font-mono-num text-[#5C4E0E] dark:text-slate-100 hover:border-[#C9BE98] dark:hover:border-slate-600 hover:bg-[#FDF9EC] dark:hover:bg-slate-800/90 transition-all whitespace-nowrap shadow-2xs cursor-pointer"
        />
      )}

      {/* Optional LY Basis Switch: Masehi / Hijriyah */}
      {showLySwitch && (
        <div
          className="h-9 inline-flex items-center p-0.5 rounded-xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700/90 text-xs shrink-0 shadow-2xs"
          role="group"
          aria-label="LY Calendar Basis"
        >
          <span className="inline-flex items-center gap-1 pl-2 pr-1.5 text-[11px] font-semibold text-[#7A6A22] dark:text-slate-400">
            <CalendarRange className="w-3.5 h-3.5" />
            <span>LY</span>
          </span>
          <button
            type="button"
            onClick={() => setCalendarComparisonMode('masehi')}
            className={`h-7 px-2.5 rounded-lg text-[11px] font-semibold transition-colors whitespace-nowrap cursor-pointer ${
              calendarComparisonMode === 'masehi'
                ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white shadow-2xs'
                : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FAF6EF] dark:hover:bg-slate-800'
            }`}
          >
            Masehi
          </button>
          <button
            type="button"
            onClick={() => setCalendarComparisonMode('hijriyah')}
            className={`h-7 px-2.5 rounded-lg text-[11px] font-semibold transition-colors whitespace-nowrap cursor-pointer ${
              calendarComparisonMode === 'hijriyah'
                ? 'bg-emerald-700 dark:bg-emerald-600 text-white shadow-2xs'
                : 'text-[#5C4E0E] dark:text-slate-300 hover:bg-[#FAF6EF] dark:hover:bg-slate-800'
            }`}
          >
            Hijriyah
          </button>
        </div>
      )}
    </div>
  );
};
