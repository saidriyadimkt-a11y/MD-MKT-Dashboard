import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Calendar,
  CheckCircle2,
  Copy,
  Download,
  FileSpreadsheet,
  RotateCcw,
  Save,
  ShoppingBag,
  Store,
  Target,
  Upload,
  X,
} from 'lucide-react';
import type { TargetChannel } from '../../data/erpNavigation';
import { useRetailStore } from '../../context/RetailStoreContext';
import { canUserImportData } from '../../utils/permissionUtils';
import { TableRefreshButton } from '../common/TableRefreshButton';
import { ExcelColumnFilter } from '../common/ExcelColumnFilter';
import {
  SingleCalendarRangePicker,
  extractYearMonthFromISO,
  yearToRangeISO,
} from '../common/SingleCalendarRangePicker';
import { Branch, CalendarComparisonMode, DisplayUnit } from '../../types/retail';
import { resolveActiveYearMonth } from '../../utils/currentDate';
import { DailyTargetPanel } from './DailyTargetPanel';
import { buildCanonicalDailyPerfRecords } from '../../utils/salesDedup';
import {
  ComputedTargetColumn,
  MARKETPLACE_PLATFORM_BRANCHES,
  MASTER_TARGET_UPDATED_EVENT,
  MONTH_CODES,
  MONTH_SHORT_EN,
  MasterTargetStoreData,
  MasterTargetYearData,
  MonthCode,
  MonthlyTargetCell,
  ParsedMasterTargetImport,
  TargetMetricRowKey,
  TargetScopeKey,
  aggregateAnnualColumn,
  applyMasterTargetImportToYearData,
  computeActualYearMatrix,
  computeBudgetMonthColumn,
  createEmptyYearData,
  downloadMasterTargetImportTemplateXLSX,
  getActiveRetailBranches,
  getCalendarDaysInMonth,
  getDefaultBranchMonthCell,
  hydrateMasterTargetFromApi,
  parseMasterTargetExcelFile,
  readMasterTargetStore,
  writeMasterTargetStore,
} from '../../utils/masterTargetStorage';

const AVAILABLE_YEARS = [2025, 2026, 2027, 2028, 2029];

interface RowMeta {
  key: TargetMetricRowKey;
  label: string;
  kind: 'count' | 'money-major' | 'money-spd' | 'money-apc' | 'percent';
  dividerBefore?: boolean;
  bold?: boolean;
}

const INDICATOR_ROWS: RowMeta[] = [
  { key: 'storeCount', label: '# Store', kind: 'count' },
  { key: 'hk', label: 'HK', kind: 'count' },
  { key: 'jhk', label: 'JHK', kind: 'count', bold: true },
  { key: 'struk', label: 'STRUK', kind: 'count', dividerBefore: true },
  { key: 'ns', label: 'NS', kind: 'money-major', bold: true },
  { key: 'gp', label: 'GP', kind: 'money-major' },
  { key: 'gmPct', label: 'GM%', kind: 'percent', bold: true },
  { key: 'spd', label: 'SPD', kind: 'money-spd' },
  { key: 'std', label: 'STD', kind: 'count' },
  { key: 'apc', label: 'APC', kind: 'money-apc' },
];

function getScaleDivisor(kind: RowMeta['kind'], unit: DisplayUnit): number {
  if (kind === 'money-major') {
    if (unit === 'billion') return 1_000_000_000;
    if (unit === 'million') return 1_000_000;
    return 1;
  }
  if (kind === 'money-spd') {
    if (unit === 'million') return 1_000_000;
    return 1;
  }
  return 1;
}

function formatCellValue(val: number, kind: RowMeta['kind'], unit: DisplayUnit): string {
  if (!Number.isFinite(val)) return '0';
  if (kind === 'percent') {
    return `${new Intl.NumberFormat('id-ID', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }).format(val)}%`;
  }
  const divisor = getScaleDivisor(kind, unit);
  const scaled = Math.round(val / divisor);
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 0,
  }).format(scaled);
}

function parseUserNumericInput(raw: string, isPercent: boolean): number | null {
  const trimmed = raw.trim().replace(/%/g, '').replace(/\s+/g, '');
  if (!trimmed) return 0;

  if (isPercent) {
    // Allow Indonesian comma decimal e.g. "34,22" or dot decimal "34.22"
    const normalized = trimmed.replace(',', '.');
    const n = Number(normalized);
    return Number.isFinite(n) ? n : null;
  }

  // If user enters Indonesian thousand separators like "5.127.534.144", strip dots.
  // If user enters comma decimal like "5,12" (e.g. in Milyar mode), treat comma as decimal.
  const hasComma = trimmed.includes(',');
  const dotCount = (trimmed.match(/\./g) || []).length;

  let normalized = trimmed;
  if (hasComma) {
    normalized = trimmed.replace(/\./g, '').replace(',', '.');
  } else if (dotCount > 1) {
    normalized = trimmed.replace(/\./g, '');
  } else if (dotCount === 1) {
    // e.g. "1.500" (3 digits after dot -> thousand separator) vs "5.5" (decimal)
    const parts = trimmed.split('.');
    if (parts[1] && parts[1].length === 3 && parts[0].length >= 1) {
      normalized = parts.join('');
    }
  }

  const n = Number(normalized);
  return Number.isFinite(n) ? n : null;
}

interface EditableCellProps {
  rawValue: number;
  kind: RowMeta['kind'];
  unit: DisplayUnit;
  bold?: boolean;
  isActual?: boolean;
  isOverridden?: boolean;
  onCommit: (nextRawValue: number) => void;
}

const EditableMetricCell: React.FC<EditableCellProps> = ({
  rawValue,
  kind,
  unit,
  bold,
  isActual,
  isOverridden,
  onCommit,
}) => {
  const [editing, setEditing] = useState(false);
  const [draft, setDraft] = useState('');
  const inputRef = useRef<HTMLInputElement | null>(null);

  const displayText = formatCellValue(rawValue, kind, unit);

  const startEdit = () => {
    const divisor = getScaleDivisor(kind, unit);
    if (kind === 'percent') {
      setDraft(rawValue ? rawValue.toFixed(2).replace('.', ',') : '0');
    } else {
      const scaled = Math.round(rawValue / divisor);
      setDraft(String(scaled));
    }
    setEditing(true);
  };

  useEffect(() => {
    if (editing && inputRef.current) {
      inputRef.current.focus();
      inputRef.current.select();
    }
  }, [editing]);

  const commit = () => {
    setEditing(false);
    const parsed = parseUserNumericInput(draft, kind === 'percent');
    if (parsed === null) return;
    const divisor = getScaleDivisor(kind, unit);
    const nextRaw = kind === 'percent' ? parsed : Math.round(parsed * divisor);
    if (Math.abs(nextRaw - rawValue) > 0.0001) {
      onCommit(nextRaw);
    }
  };

  if (editing) {
    return (
      <input
        ref={inputRef}
        type="text"
        value={draft}
        onChange={(e) => setDraft(e.target.value)}
        onBlur={commit}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault();
            commit();
          } else if (e.key === 'Escape') {
            e.preventDefault();
            setEditing(false);
          }
        }}
        className="w-full min-w-[78px] px-1.5 py-0.5 text-right font-mono-num text-[11px] font-semibold rounded bg-white dark:bg-slate-800 border border-[#7A6A22] dark:border-indigo-400 text-[#5C4E0E] dark:text-white outline-none shadow-xs"
      />
    );
  }

  return (
    <button
      type="button"
      onClick={startEdit}
      title={
        isActual
          ? 'Klik untuk edit manual nilai Actual'
          : 'Klik untuk edit manual nilai Budget'
      }
      className={`w-full text-right font-mono-num px-1.5 py-0.5 rounded transition-colors cursor-text ${
        bold ? 'font-bold' : 'font-medium'
      } ${
        isActual
          ? isOverridden
            ? 'text-amber-700 dark:text-amber-300 bg-amber-50/70 dark:bg-amber-950/30 hover:bg-amber-100/80 dark:hover:bg-amber-900/40'
            : 'text-[#6B5D1E] dark:text-slate-300 hover:bg-[#FAF5E4] dark:hover:bg-slate-800/80'
          : 'text-[#5C4E0E] dark:text-slate-100 hover:bg-[#FAF5E4] dark:hover:bg-indigo-950/50 hover:ring-1 hover:ring-[#DDD5B8] dark:hover:ring-indigo-500/40'
      }`}
    >
      {displayText}
    </button>
  );
};

interface TargetMatrixTableProps {
  title: string;
  badgeText?: string;
  badgeVariant?: 'all' | 'same' | 'new' | 'store';
  year: number;
  unit: DisplayUnit;
  budgetMonths: Record<MonthCode, ComputedTargetColumn>;
  budgetTotal: ComputedTargetColumn;
  actualMonths: Record<MonthCode, ComputedTargetColumn>;
  actualTotal: ComputedTargetColumn;
  actualOverriddenMonths: Set<MonthCode>;
  onEditBudgetCell: (monthCode: MonthCode, metric: TargetMetricRowKey, value: number) => void;
  onEditActualCell: (monthCode: MonthCode, metric: TargetMetricRowKey, value: number) => void;
  headerRight?: React.ReactNode;
  isMarketplace?: boolean;
  readOnlyBudget?: boolean;
  calendarMode?: CalendarComparisonMode;
}

const TargetMatrixTable: React.FC<TargetMatrixTableProps> = ({
  title,
  badgeText,
  badgeVariant = 'all',
  year,
  unit,
  budgetMonths,
  budgetTotal,
  actualMonths,
  actualTotal,
  actualOverriddenMonths,
  onEditBudgetCell,
  onEditActualCell,
  headerRight,
  isMarketplace = false,
  readOnlyBudget = false,
  calendarMode = 'masehi',
}) => {
  const prevYear = year - 1;
  const yy = String(year).slice(-2);
  const prevYy = String(prevYear).slice(-2);
  const lySuffix = calendarMode === 'hijriyah' ? ' (H)' : '';

  const badgeStyles: Record<NonNullable<TargetMatrixTableProps['badgeVariant']>, string> = {
    all: 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-indigo-950/70 dark:text-indigo-300',
    same: 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/70 dark:text-emerald-300',
    new: 'bg-amber-100 text-amber-800 dark:bg-amber-950/70 dark:text-amber-300',
    store: 'bg-sky-100 text-sky-800 dark:bg-sky-950/70 dark:text-sky-300',
  };

  return (
    <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 shadow-xs overflow-hidden">
      <div className="px-4 py-3 border-b border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/60 dark:bg-slate-900/90 flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-2.5 min-w-0">
          <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white truncate">
            {title}
          </h2>
          {badgeText && (
            <span
              className={`px-2 py-0.5 rounded-full text-[10px] font-bold uppercase tracking-wider shrink-0 ${badgeStyles[badgeVariant]}`}
            >
              {badgeText}
            </span>
          )}
        </div>
        {headerRight && <div className="flex items-center gap-2">{headerRight}</div>}
      </div>

      <div className="overflow-x-auto">
        <table className="w-full text-[11px] border-collapse">
          <thead>
            <tr className="bg-[#5C4E0E] dark:bg-slate-950 text-white">
              <th className="sticky left-0 z-20 bg-[#5C4E0E] dark:bg-slate-950 text-left px-3 py-2.5 font-bold uppercase tracking-wider border-r border-[#7A6A22]/50 dark:border-slate-800 min-w-[96px]">
                INDIKATOR
              </th>
              <th className="text-right px-2.5 py-2.5 font-bold uppercase tracking-wider whitespace-nowrap bg-[#6D5D14] dark:bg-slate-900 border-r border-[#7A6A22]/40 dark:border-slate-800 min-w-[104px]">
                ACTUAL {prevYear}{lySuffix}
              </th>
              <th className="text-right px-2.5 py-2.5 font-bold uppercase tracking-wider whitespace-nowrap bg-[#7A6A22] dark:bg-indigo-950/90 border-r-2 border-[#DDD5B8] dark:border-indigo-500/50 min-w-[108px]">
                BUDGET {year}
              </th>
              {MONTH_SHORT_EN.map((mLabel, idx) => (
                <th
                  key={`b-${MONTH_CODES[idx]}`}
                  className={`text-right px-2 py-2.5 font-bold whitespace-nowrap min-w-[92px] ${
                    idx === 11
                      ? 'border-r-2 border-[#DDD5B8] dark:border-slate-600'
                      : 'border-r border-[#7A6A22]/30 dark:border-slate-800/80'
                  }`}
                >
                  {mLabel}-{yy}
                </th>
              ))}
              {MONTH_SHORT_EN.map((mLabel, idx) => (
                <th
                  key={`a-${MONTH_CODES[idx]}`}
                  className="text-right px-2 py-2.5 font-semibold whitespace-nowrap bg-[#4B3F0B] dark:bg-slate-900/90 text-[#FAF5E4] dark:text-slate-300 border-r border-[#7A6A22]/25 dark:border-slate-800/70 min-w-[92px]"
                >
                  {mLabel}-{prevYy}{lySuffix}
                </th>
              ))}
            </tr>
          </thead>

          <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800/80">
            {INDICATOR_ROWS.map((row) => {
              const isHighlighted = row.key === 'ns' || row.key === 'gmPct';
              const rowBg = isHighlighted
                ? 'bg-[#FDF9EC]/90 dark:bg-slate-800/40'
                : 'bg-white dark:bg-slate-900';

              return (
                <React.Fragment key={row.key}>
                  {row.dividerBefore && (
                    <tr className="h-2.5 bg-[#FAF5E4]/80 dark:bg-slate-950/70">
                      <td
                        colSpan={27}
                        className="p-0 border-y border-[#E8E2CC] dark:border-slate-800"
                      />
                    </tr>
                  )}
                  <tr className={`${rowBg} hover:bg-[#FAF5E4]/50 dark:hover:bg-slate-800/60 transition-colors`}>
                    {/* Sticky Indicator Label */}
                    <td
                      className={`sticky left-0 z-10 px-3 py-1.5 whitespace-nowrap border-r border-[#E8E2CC] dark:border-slate-800 ${
                        isHighlighted
                          ? 'bg-[#FAF5E4] dark:bg-slate-800 font-bold text-[#5C4E0E] dark:text-white'
                          : 'bg-white dark:bg-slate-900 font-semibold text-[#5C4E0E] dark:text-slate-200'
                      }`}
                    >
                      {isMarketplace && row.key === 'storeCount' ? '# Platform' : row.label}
                    </td>

                    {/* ACTUAL {year-1} Annual Total */}
                    <td
                      className={`px-2.5 py-1.5 text-right font-mono-num whitespace-nowrap bg-[#FAF5E4]/35 dark:bg-slate-900/60 border-r border-[#E8E2CC] dark:border-slate-800 ${
                        row.bold
                          ? 'font-bold text-[#5C4E0E] dark:text-slate-100'
                          : 'text-[#6B5D1E] dark:text-slate-300'
                      }`}
                    >
                      {formatCellValue(actualTotal[row.key], row.kind, unit)}
                    </td>

                    {/* BUDGET {year} Annual Total */}
                    <td
                      className={`px-2.5 py-1.5 text-right font-mono-num whitespace-nowrap bg-[#FAF5E4]/75 dark:bg-indigo-950/25 border-r-2 border-[#DDD5B8] dark:border-indigo-500/40 ${
                        row.bold
                          ? 'font-bold text-[#5C4E0E] dark:text-indigo-200'
                          : 'font-semibold text-[#5C4E0E] dark:text-indigo-300'
                      }`}
                    >
                      {formatCellValue(budgetTotal[row.key], row.kind, unit)}
                    </td>

                    {/* 12 Budget Monthly Cells (Auto read-only for Marketplace All Platform, editable otherwise) */}
                    {MONTH_CODES.map((mc, idx) => (
                      <td
                        key={`b-${mc}`}
                        className={`px-1 py-1 whitespace-nowrap ${
                          idx === 11
                            ? 'border-r-2 border-[#DDD5B8] dark:border-slate-700'
                            : 'border-r border-[#EFE9D4] dark:border-slate-800/60'
                        }`}
                      >
                        {readOnlyBudget ? (
                          <div
                            title="Otomatis dari total Detail Target per Platform (Shopee + TikTok / Tokped)"
                            className={`w-full text-right font-mono-num px-1.5 py-0.5 select-none ${
                              row.bold
                                ? 'font-bold text-[#5C4E0E] dark:text-white'
                                : 'font-medium text-[#5C4E0E] dark:text-slate-200'
                            }`}
                          >
                            {formatCellValue(budgetMonths[mc][row.key], row.kind, unit)}
                          </div>
                        ) : (
                          <EditableMetricCell
                            rawValue={budgetMonths[mc][row.key]}
                            kind={row.kind}
                            unit={unit}
                            bold={row.bold}
                            onCommit={(val) => onEditBudgetCell(mc, row.key, val)}
                          />
                        )}
                      </td>
                    ))}

                    {/* 12 Actual Monthly Cells (Auto from Master Sales, also manually editable) */}
                    {MONTH_CODES.map((mc) => (
                      <td
                        key={`a-${mc}`}
                        className="px-1 py-1 whitespace-nowrap bg-[#FDF9EC]/45 dark:bg-slate-950/35 border-r border-[#EFE9D4] dark:border-slate-800/50"
                      >
                        <EditableMetricCell
                          rawValue={actualMonths[mc][row.key]}
                          kind={row.kind}
                          unit={unit}
                          bold={row.bold}
                          isActual
                          isOverridden={actualOverriddenMonths.has(mc)}
                          onCommit={(val) => onEditActualCell(mc, row.key, val)}
                        />
                      </td>
                    ))}
                  </tr>
                </React.Fragment>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
};

export interface MasterTargetViewProps {
  channel?: TargetChannel;
  initialSubMenu?: 'annual' | 'daily';
}

export const MasterTargetView: React.FC<MasterTargetViewProps> = ({
  channel = 'store',
  initialSubMenu = 'annual',
}) => {
  const {
    branches,
    dailyPerfRecords,
    transactions,
    loadedTxFromDateISO,
    currentUser,
    dateBounds,
    pushToast,
    calendarComparisonMode,
    setCalendarComparisonMode,
    hijriCalendarMap,
  } = useRetailStore();

  const canImport = canUserImportData(currentUser?.permissions);
  const isMarketplace = channel === 'marketplace';
  const channelLabel = isMarketplace ? 'Marketplace' : 'Store';

  const initialYear = resolveActiveYearMonth(dateBounds.endISO).year;
  const [activeSubMenu, setActiveSubMenu] = useState<'annual' | 'daily'>(initialSubMenu);

  useEffect(() => {
    setActiveSubMenu(initialSubMenu);
  }, [initialSubMenu]);
  const [selectedYear, setSelectedYear] = useState<number>(initialYear);
  const [displayUnit, setDisplayUnit] = useState<DisplayUnit>('full');
  const [selectedStoreFilter, setSelectedStoreFilter] = useState<string[]>([]);
  const [storeData, setStoreData] = useState<MasterTargetStoreData>(() =>
    readMasterTargetStore(channel)
  );
  const [hasUnsavedChanges, setHasUnsavedChanges] = useState(false);
  const [isSaving, setIsSaving] = useState(false);

  // Import Master Target Excel modal states
  const importFileInputRef = useRef<HTMLInputElement | null>(null);
  const [showImportModal, setShowImportModal] = useState(false);
  const [importFileName, setImportFileName] = useState('');
  const [importParsed, setImportParsed] = useState<ParsedMasterTargetImport | null>(null);
  const [importTargetYear, setImportTargetYear] = useState<number>(initialYear);
  const [importIncludeActual, setImportIncludeActual] = useState<boolean>(true);
  const [isParsingExcel, setIsParsingExcel] = useState(false);
  const [isApplyingImport, setIsApplyingImport] = useState(false);

  // Hydrate latest Master Target from PostgreSQL on mount and listen for external/cross-device syncs
  useEffect(() => {
    setStoreData(readMasterTargetStore(channel));
    setHasUnsavedChanges(false);
    void hydrateMasterTargetFromApi(channel).then(() => {
      setStoreData(readMasterTargetStore(channel));
    });
    const onUpdated = (ev: Event) => {
      const detailChannel = (ev as CustomEvent<{ channel?: TargetChannel }>)?.detail?.channel;
      if (detailChannel && detailChannel !== channel) return;
      setStoreData(readMasterTargetStore(channel));
    };
    window.addEventListener(MASTER_TARGET_UPDATED_EVENT, onUpdated);
    return () => window.removeEventListener(MASTER_TARGET_UPDATED_EVENT, onUpdated);
  }, [channel]);

  useEffect(() => {
    const syncLatestFromServer = () => {
      if (document.visibilityState !== 'visible' || hasUnsavedChanges || isSaving) return;
      void hydrateMasterTargetFromApi(channel);
    };
    window.addEventListener('focus', syncLatestFromServer);
    window.addEventListener('mdmkt:global-refresh', syncLatestFromServer);
    document.addEventListener('visibilitychange', syncLatestFromServer);
    const poll = window.setInterval(syncLatestFromServer, 30000);
    return () => {
      window.removeEventListener('focus', syncLatestFromServer);
      window.removeEventListener('mdmkt:global-refresh', syncLatestFromServer);
      document.removeEventListener('visibilitychange', syncLatestFromServer);
      window.clearInterval(poll);
    };
  }, [channel, hasUnsavedChanges, isSaving]);

  const retailBranches = useMemo(
    () =>
      isMarketplace
        ? MARKETPLACE_PLATFORM_BRANCHES
        : getActiveRetailBranches(branches).sort((a, b) => a.name.localeCompare(b.name, 'id')),
    [branches, isMarketplace]
  );

  // Canonical daily performance records for Actual (year - 1) columns
  const canonicalPerfRecords = useMemo(
    () =>
      buildCanonicalDailyPerfRecords(dailyPerfRecords, transactions, {
        loadedTxFromDateISO,
      }),
    [dailyPerfRecords, transactions, loadedTxFromDateISO]
  );

  const yearKey = String(selectedYear);
  const prevYear = selectedYear - 1;
  const currentYearData: MasterTargetYearData = useMemo(
    () => storeData.years[yearKey] ?? createEmptyYearData(),
    [storeData, yearKey]
  );

  // Build matrices for All Store / All Platform, Same Store, New Store
  const buildBudgetMatrix = useCallback(
    (scope: TargetScopeKey | { branchId: string }) => {
      const months = {} as Record<MonthCode, ComputedTargetColumn>;
      const list: ComputedTargetColumn[] = [];
      for (const mc of MONTH_CODES) {
        const col = computeBudgetMonthColumn({
          yearData: currentYearData,
          year: selectedYear,
          monthCode: mc,
          branches: retailBranches,
          scope,
          channel,
        });
        months[mc] = col;
        list.push(col);
      }
      return {
        months,
        total: aggregateAnnualColumn(list, {
          useHkForDailyMetrics: isMarketplace && scope === 'all',
        }),
      };
    },
    [currentYearData, selectedYear, retailBranches, channel, isMarketplace]
  );

  const allBudget = useMemo(() => buildBudgetMatrix('all'), [buildBudgetMatrix]);
  const sameBudget = useMemo(() => buildBudgetMatrix('same'), [buildBudgetMatrix]);
  const newBudget = useMemo(() => buildBudgetMatrix('new'), [buildBudgetMatrix]);

  const allActual = useMemo(
    () =>
      computeActualYearMatrix({
        actualYear: prevYear,
        dailyPerfRecords: canonicalPerfRecords,
        branches: retailBranches,
        scope: 'all',
        yearData: currentYearData,
        calendarMode: calendarComparisonMode,
        hijriCalendarMap,
      }),
    [prevYear, canonicalPerfRecords, retailBranches, currentYearData, calendarComparisonMode, hijriCalendarMap]
  );

  const sameActual = useMemo(
    () =>
      computeActualYearMatrix({
        actualYear: prevYear,
        dailyPerfRecords: canonicalPerfRecords,
        branches: retailBranches,
        scope: 'same',
        yearData: currentYearData,
        calendarMode: calendarComparisonMode,
        hijriCalendarMap,
      }),
    [prevYear, canonicalPerfRecords, retailBranches, currentYearData, calendarComparisonMode, hijriCalendarMap]
  );

  const newActual = useMemo(
    () =>
      computeActualYearMatrix({
        actualYear: prevYear,
        dailyPerfRecords: canonicalPerfRecords,
        branches: retailBranches,
        scope: 'new',
        yearData: currentYearData,
        calendarMode: calendarComparisonMode,
        hijriCalendarMap,
      }),
    [prevYear, canonicalPerfRecords, retailBranches, currentYearData, calendarComparisonMode, hijriCalendarMap]
  );

  const branchMatrices = useMemo(() => {
    const map = new Map<
      string,
      {
        budget: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn };
        actual: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn };
      }
    >();
    for (const b of retailBranches) {
      map.set(b.id, {
        budget: buildBudgetMatrix({ branchId: b.id }),
        actual: computeActualYearMatrix({
          actualYear: prevYear,
          dailyPerfRecords: canonicalPerfRecords,
          branches: retailBranches,
          scope: { branchId: b.id },
          yearData: currentYearData,
          calendarMode: calendarComparisonMode,
          hijriCalendarMap,
        }),
      });
    }
    return map;
  }, [retailBranches, buildBudgetMatrix, prevYear, canonicalPerfRecords, currentYearData, calendarComparisonMode, hijriCalendarMap]);

  const visibleDetailBranches = useMemo(() => {
    if (selectedStoreFilter.length === 0) return retailBranches;
    return retailBranches.filter((b) => selectedStoreFilter.includes(b.id));
  }, [retailBranches, selectedStoreFilter]);

  const cloneYearData = (yd: MasterTargetYearData | undefined): MasterTargetYearData => ({
    branches: Object.fromEntries(
      Object.entries(yd?.branches ?? {}).map(([bId, mMap]) => [
        bId,
        Object.fromEntries(Object.entries(mMap).map(([mc, cell]) => [mc, { ...cell }])),
      ])
    ),
    sameStoreExtra: Object.fromEntries(
      Object.entries(yd?.sameStoreExtra ?? {}).map(([mc, cell]) => [mc, { ...cell }])
    ),
    newStoreExtra: Object.fromEntries(
      Object.entries(yd?.newStoreExtra ?? {}).map(([mc, cell]) => [mc, { ...cell }])
    ),
    scopeOverrides: {
      all: Object.fromEntries(
        Object.entries(yd?.scopeOverrides?.all ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
      same: Object.fromEntries(
        Object.entries(yd?.scopeOverrides?.same ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
      new: Object.fromEntries(
        Object.entries(yd?.scopeOverrides?.new ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
    },
    actualOverrides: {
      all: Object.fromEntries(
        Object.entries(yd?.actualOverrides?.all ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
      same: Object.fromEntries(
        Object.entries(yd?.actualOverrides?.same ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
      new: Object.fromEntries(
        Object.entries(yd?.actualOverrides?.new ?? {}).map(([mc, ov]) => [mc, { ...ov }])
      ),
      branches: Object.fromEntries(
        Object.entries(yd?.actualOverrides?.branches ?? {}).map(([bId, mMap]) => [
          bId,
          Object.fromEntries(Object.entries(mMap).map(([mc, ov]) => [mc, { ...ov }])),
        ])
      ),
    },
    annualActualOverrides: {
      all: yd?.annualActualOverrides?.all ? { ...yd.annualActualOverrides.all } : undefined,
      same: yd?.annualActualOverrides?.same ? { ...yd.annualActualOverrides.same } : undefined,
      new: yd?.annualActualOverrides?.new ? { ...yd.annualActualOverrides.new } : undefined,
      branches: Object.fromEntries(
        Object.entries(yd?.annualActualOverrides?.branches ?? {}).map(([bId, ov]) => [
          bId,
          { ...ov },
        ])
      ),
    },
    updatedAtISO: new Date().toISOString(),
  });

  const ensureBranchCell = (
    yd: MasterTargetYearData,
    branchId: string,
    mc: MonthCode
  ): MonthlyTargetCell => {
    if (!yd.branches[branchId]) yd.branches[branchId] = {};
    if (!yd.branches[branchId][mc]) {
      yd.branches[branchId][mc] = getDefaultBranchMonthCell(selectedYear, mc);
    }
    return yd.branches[branchId][mc];
  };

  /**
   * Apply a budget edit to a single branch OR distribute cleanly across branches in an aggregate scope
   * so All Store = Same Store + New Store = Sum(Detail per Toko) remains consistent.
   */
  const handleEditBudget = useCallback(
    (
      scope: TargetScopeKey | { branchId: string },
      monthCode: MonthCode,
      metric: TargetMetricRowKey,
      value: number
    ) => {
      setStoreData((prev) => {
        const yd = cloneYearData(prev.years[yearKey]);

        // Helper to apply single-branch metric change
        if (typeof scope === 'object') {
          const cell = ensureBranchCell(yd, scope.branchId, monthCode);
          const curJhk = cell.storeCount * cell.hk;

          switch (metric) {
            case 'storeCount':
              cell.storeCount = Math.max(0, Math.round(value));
              break;
            case 'hk':
              cell.hk = Math.max(0, Math.round(value));
              break;
            case 'jhk':
              if (cell.storeCount > 0) {
                cell.hk = Math.max(0, Math.round(value / cell.storeCount));
              } else {
                cell.storeCount = value > 0 ? 1 : 0;
                cell.hk = Math.max(0, Math.round(value));
              }
              break;
            case 'struk':
              cell.struk = Math.max(0, Math.round(value));
              break;
            case 'ns':
              cell.ns = Math.max(0, Math.round(value));
              break;
            case 'gp':
              cell.gp = Math.round(value);
              break;
            case 'gmPct':
              cell.gp = Math.round(cell.ns * (value / 100));
              break;
            case 'spd':
              cell.ns = Math.max(0, Math.round(value * curJhk));
              break;
            case 'std':
              cell.struk = Math.max(0, Math.round(value * curJhk));
              break;
            case 'apc':
              if (cell.struk > 0) {
                cell.ns = Math.max(0, Math.round(value * cell.struk));
              } else if (cell.ns > 0 && value > 0) {
                cell.struk = Math.max(0, Math.round(cell.ns / value));
              }
              break;
          }

          return {
            ...prev,
            years: { ...prev.years, [yearKey]: yd },
          };
        }

        // Aggregate scope ('all' | 'same' | 'new')
        const targetBranches: Branch[] =
          scope === 'all'
            ? retailBranches
            : scope === 'same'
              ? retailBranches.filter((b) => b.storeType !== 'New Store')
              : retailBranches.filter((b) => b.storeType === 'New Store');

        const curCol = computeBudgetMonthColumn({
          yearData: yd,
          year: selectedYear,
          monthCode,
          branches: retailBranches,
          scope,
          channel,
        });

        // Structural fields (# Store, HK, JHK)
        if (metric === 'storeCount') {
          if (!yd.scopeOverrides) yd.scopeOverrides = { all: {}, same: {}, new: {} };
          if (!yd.scopeOverrides[scope]) yd.scopeOverrides[scope] = {};
          yd.scopeOverrides[scope]![monthCode] = {
            ...(yd.scopeOverrides[scope]![monthCode] ?? {}),
            storeCount: Math.max(0, Math.round(value)),
            jhk: undefined,
          };
          if (scope !== 'all' && yd.scopeOverrides.all?.[monthCode]) {
            delete yd.scopeOverrides.all[monthCode].storeCount;
            delete yd.scopeOverrides.all[monthCode].jhk;
          }
          return { ...prev, years: { ...prev.years, [yearKey]: yd } };
        }

        if (metric === 'hk') {
          const nextHk = Math.max(0, Math.round(value));
          for (const b of targetBranches) {
            const c = ensureBranchCell(yd, b.id, monthCode);
            c.hk = nextHk;
          }
          if (scope === 'new' || scope === 'all') {
            if (yd.newStoreExtra?.[monthCode]) {
              yd.newStoreExtra[monthCode].hk = nextHk;
            }
          }
          if (!yd.scopeOverrides) yd.scopeOverrides = { all: {}, same: {}, new: {} };
          if (!yd.scopeOverrides[scope]) yd.scopeOverrides[scope] = {};
          yd.scopeOverrides[scope]![monthCode] = {
            ...(yd.scopeOverrides[scope]![monthCode] ?? {}),
            hk: nextHk,
            jhk: undefined,
          };
          if (scope !== 'all' && yd.scopeOverrides.all?.[monthCode]) {
            delete yd.scopeOverrides.all[monthCode].hk;
            delete yd.scopeOverrides.all[monthCode].jhk;
          }
          return { ...prev, years: { ...prev.years, [yearKey]: yd } };
        }

        if (metric === 'jhk') {
          if (!yd.scopeOverrides) yd.scopeOverrides = { all: {}, same: {}, new: {} };
          if (!yd.scopeOverrides[scope]) yd.scopeOverrides[scope] = {};
          yd.scopeOverrides[scope]![monthCode] = {
            ...(yd.scopeOverrides[scope]![monthCode] ?? {}),
            jhk: Math.max(0, Math.round(value)),
          };
          if (scope !== 'all' && yd.scopeOverrides.all?.[monthCode]) {
            delete yd.scopeOverrides.all[monthCode].jhk;
          }
          return { ...prev, years: { ...prev.years, [yearKey]: yd } };
        }

        // Convert derived metrics into primary target field ('ns' | 'gp' | 'struk')
        let fieldToDistribute: 'ns' | 'gp' | 'struk' = 'ns';
        let totalNewValue = Math.round(value);

        if (metric === 'struk') {
          fieldToDistribute = 'struk';
          totalNewValue = Math.max(0, Math.round(value));
        } else if (metric === 'ns') {
          fieldToDistribute = 'ns';
          totalNewValue = Math.max(0, Math.round(value));
        } else if (metric === 'gp') {
          fieldToDistribute = 'gp';
          totalNewValue = Math.round(value);
        } else if (metric === 'gmPct') {
          fieldToDistribute = 'gp';
          totalNewValue = Math.round(curCol.ns * (value / 100));
        } else if (metric === 'spd') {
          fieldToDistribute = 'ns';
          totalNewValue = Math.max(0, Math.round(value * curCol.jhk));
        } else if (metric === 'std') {
          fieldToDistribute = 'struk';
          totalNewValue = Math.max(0, Math.round(value * curCol.jhk));
        } else if (metric === 'apc') {
          if (curCol.struk > 0) {
            fieldToDistribute = 'ns';
            totalNewValue = Math.max(0, Math.round(value * curCol.struk));
          } else if (curCol.ns > 0 && value > 0) {
            fieldToDistribute = 'struk';
            totalNewValue = Math.max(0, Math.round(curCol.ns / value));
          } else {
            return prev;
          }
        }

        // If editing New Store when 0 New Store branches exist in Master, store in newStoreExtra
        if (targetBranches.length === 0) {
          if (!yd.newStoreExtra) yd.newStoreExtra = {};
          const extra =
            yd.newStoreExtra[monthCode] ?? {
              storeCount: curCol.storeCount || 1,
              hk: curCol.hk || getCalendarDaysInMonth(selectedYear, Number(monthCode)),
              struk: 0,
              ns: 0,
              gp: 0,
            };
          extra[fieldToDistribute] = totalNewValue;
          yd.newStoreExtra[monthCode] = extra;
          return { ...prev, years: { ...prev.years, [yearKey]: yd } };
        }

        // Clear extra bucket if real New Store branches handle the distribution cleanly
        if (scope === 'new' && yd.newStoreExtra?.[monthCode]) {
          yd.newStoreExtra[monthCode][fieldToDistribute] = 0;
        }
        if (scope === 'all' && targetBranches.some((b) => b.storeType === 'New Store')) {
          if (yd.newStoreExtra?.[monthCode]) {
            yd.newStoreExtra[monthCode][fieldToDistribute] = 0;
          }
        }

        // Compute distribution weights:
        // 1) Existing budget values for fieldToDistribute -> 2) Existing budget NS -> 3) Actual (year-1) NS -> 4) Equal split
        const cells = targetBranches.map((b) => ({
          branch: b,
          cell: ensureBranchCell(yd, b.id, monthCode),
        }));

        let weights = cells.map((item) => Math.max(0, item.cell[fieldToDistribute]));
        let weightSum = weights.reduce((s, w) => s + w, 0);

        if (weightSum <= 0) {
          weights = cells.map((item) => Math.max(0, item.cell.ns));
          weightSum = weights.reduce((s, w) => s + w, 0);
        }

        if (weightSum <= 0) {
          weights = cells.map((item) => {
            const act = branchMatrices.get(item.branch.id)?.actual.months[monthCode];
            return Math.max(0, act?.ns ?? 0);
          });
          weightSum = weights.reduce((s, w) => s + w, 0);
        }

        if (weightSum <= 0) {
          weights = cells.map((item) => (item.cell.storeCount > 0 ? 1 : 0));
          weightSum = weights.reduce((s, w) => s + w, 0);
        }

        if (weightSum <= 0) {
          weights = cells.map(() => 1);
          weightSum = cells.length;
        }

        // Distribute with exact remainder assignment to the largest bucket so total matches 100%
        let runningSum = 0;
        let maxIdx = 0;
        for (let i = 0; i < cells.length; i++) {
          if (weights[i] > weights[maxIdx]) maxIdx = i;
          const share = Math.round((totalNewValue * weights[i]) / weightSum);
          cells[i].cell[fieldToDistribute] = share;
          runningSum += share;
        }
        const diff = totalNewValue - runningSum;
        if (diff !== 0 && cells[maxIdx]) {
          cells[maxIdx].cell[fieldToDistribute] += diff;
        }

        return {
          ...prev,
          years: { ...prev.years, [yearKey]: yd },
        };
      });
      setHasUnsavedChanges(true);
    },
    [yearKey, selectedYear, retailBranches, branchMatrices]
  );

  /**
   * Apply a manual edit on an Actual (year-1) column cell.
   */
  const handleEditActual = useCallback(
    (
      scope: TargetScopeKey | { branchId: string },
      monthCode: MonthCode,
      metric: TargetMetricRowKey,
      value: number
    ) => {
      setStoreData((prev) => {
        const yd = cloneYearData(prev.years[yearKey]);
        if (!yd.actualOverrides) {
          yd.actualOverrides = { all: {}, same: {}, new: {}, branches: {} };
        }

        const curCol =
          typeof scope === 'object'
            ? branchMatrices.get(scope.branchId)?.actual.months[monthCode]
            : scope === 'all'
              ? allActual.months[monthCode]
              : scope === 'same'
                ? sameActual.months[monthCode]
                : newActual.months[monthCode];

        const baseJhk = curCol?.jhk ?? 0;
        const baseNs = curCol?.ns ?? 0;
        const baseStruk = curCol?.struk ?? 0;

        let targetBucket: Partial<MonthlyTargetCell>;
        if (typeof scope === 'object') {
          if (!yd.actualOverrides.branches) yd.actualOverrides.branches = {};
          if (!yd.actualOverrides.branches[scope.branchId]) {
            yd.actualOverrides.branches[scope.branchId] = {};
          }
          targetBucket = {
            ...(yd.actualOverrides.branches[scope.branchId][monthCode] ?? {}),
          };
        } else {
          if (!yd.actualOverrides[scope]) yd.actualOverrides[scope] = {};
          targetBucket = { ...(yd.actualOverrides[scope]![monthCode] ?? {}) };
        }

        switch (metric) {
          case 'storeCount':
            targetBucket.storeCount = Math.max(0, Math.round(value));
            break;
          case 'hk':
            targetBucket.hk = Math.max(0, Math.round(value));
            break;
          case 'jhk': {
            const sc = targetBucket.storeCount ?? curCol?.storeCount ?? 1;
            targetBucket.storeCount = sc > 0 ? sc : 1;
            targetBucket.hk = Math.max(0, Math.round(value / targetBucket.storeCount));
            break;
          }
          case 'struk':
            targetBucket.struk = Math.max(0, Math.round(value));
            break;
          case 'ns':
            targetBucket.ns = Math.max(0, Math.round(value));
            break;
          case 'gp':
            targetBucket.gp = Math.round(value);
            break;
          case 'gmPct':
            targetBucket.gp = Math.round(baseNs * (value / 100));
            break;
          case 'spd':
            targetBucket.ns = Math.max(0, Math.round(value * baseJhk));
            break;
          case 'std':
            targetBucket.struk = Math.max(0, Math.round(value * baseJhk));
            break;
          case 'apc':
            if (baseStruk > 0) {
              targetBucket.ns = Math.max(0, Math.round(value * baseStruk));
            } else if (baseNs > 0 && value > 0) {
              targetBucket.struk = Math.max(0, Math.round(baseNs / value));
            }
            break;
        }

        if (typeof scope === 'object') {
          yd.actualOverrides.branches![scope.branchId][monthCode] = targetBucket;
        } else {
          yd.actualOverrides[scope]![monthCode] = targetBucket;
        }

        return {
          ...prev,
          years: { ...prev.years, [yearKey]: yd },
        };
      });
      setHasUnsavedChanges(true);
    },
    [yearKey, branchMatrices, allActual, sameActual, newActual]
  );

  const handleSave = async () => {
    setIsSaving(true);
    try {
      const res = await writeMasterTargetStore(storeData, channel);
      setHasUnsavedChanges(false);
      pushToast(
        res.syncedToDb
          ? `Master Target ${channelLabel} ${selectedYear} tersimpan ke database & otomatis terhubung ke Simulasi Target (${channelLabel}).`
          : `Master Target ${channelLabel} ${selectedYear} tersimpan lokal & terhubung ke Simulasi Target (${channelLabel}).`,
        'success'
      );
    } finally {
      setIsSaving(false);
    }
  };

  const openImportModal = () => {
    setImportFileName('');
    setImportParsed(null);
    setImportTargetYear(selectedYear);
    setImportIncludeActual(true);
    setShowImportModal(true);
  };

  const handleSelectImportFile = async (file: File) => {
    setIsParsingExcel(true);
    try {
      const parsed = await parseMasterTargetExcelFile(file, retailBranches, selectedYear);
      if (parsed.blocks.length === 0) {
        pushToast(
          'Tidak ditemukan blok tabel Master Target (All Store / SAME STORE / NEW STORE dengan baris INDIKATOR). Periksa format file Excel Anda.',
          'warning'
        );
        setImportParsed(null);
        return;
      }
      setImportFileName(file.name);
      setImportParsed(parsed);
      setImportTargetYear(parsed.detectedYear);
      setImportIncludeActual(parsed.hasAnnualActual || parsed.hasMonthlyActual);
    } catch (err) {
      pushToast(
        `Gagal membaca file Excel: ${err instanceof Error ? err.message : 'Format tidak valid'}`,
        'warning'
      );
      setImportParsed(null);
    } finally {
      setIsParsingExcel(false);
    }
  };

  const handleApplyExcelImport = async () => {
    if (!importParsed || importParsed.blocks.length === 0 || isApplyingImport) return;
    setIsApplyingImport(true);
    try {
      const yrKey = String(importTargetYear);
      const nextYearData = applyMasterTargetImportToYearData({
        existingYearData: storeData.years[yrKey],
        parsed: importParsed,
        targetYear: importTargetYear,
        branches: retailBranches,
        includeActualFromExcel: importIncludeActual,
      });
      const nextStoreData: MasterTargetStoreData = {
        ...storeData,
        years: {
          ...storeData.years,
          [yrKey]: nextYearData,
        },
      };
      setStoreData(nextStoreData);
      setSelectedYear(importTargetYear);
      const res = await writeMasterTargetStore(nextStoreData, channel);
      setHasUnsavedChanges(false);
      setShowImportModal(false);
      pushToast(
        res.syncedToDb
          ? `Import Master Target ${channelLabel} ${importTargetYear} (${importParsed.blocks.length} blok tabel) berhasil disimpan ke database & terhubung ke Simulasi Target.`
          : `Import Master Target ${channelLabel} ${importTargetYear} (${importParsed.blocks.length} blok tabel) berhasil diterapkan.`,
        'success'
      );
    } finally {
      setIsApplyingImport(false);
    }
  };

  const handleCopyActualToBudget = () => {
    setStoreData((prev) => {
      const yd = cloneYearData(prev.years[yearKey]);
      for (const b of retailBranches) {
        const bAct = branchMatrices.get(b.id)?.actual.months;
        if (!bAct) continue;
        if (!yd.branches[b.id]) yd.branches[b.id] = {};
        for (const mc of MONTH_CODES) {
          const a = bAct[mc];
          const defaultHk = getCalendarDaysInMonth(selectedYear, Number(mc));
          yd.branches[b.id][mc] = {
            storeCount: a.storeCount > 0 ? a.storeCount : 1,
            hk: a.hk > 0 ? a.hk : defaultHk,
            struk: Math.round(a.struk),
            ns: Math.round(a.ns),
            gp: Math.round(a.gp),
          };
        }
      }
      yd.scopeOverrides = { all: {}, same: {}, new: {} };
      return { ...prev, years: { ...prev.years, [yearKey]: yd } };
    });
    setHasUnsavedChanges(true);
    pushToast(
      `Data Actual ${prevYear} disalin ke Budget ${selectedYear}. Anda dapat mengedit angka secara manual lalu klik Simpan Target.`,
      'info'
    );
  };

  const hasAnyActualOverrides = useMemo(() => {
    const ao = currentYearData.actualOverrides;
    const aao = currentYearData.annualActualOverrides;
    const hasTop =
      Object.keys(ao?.all ?? {}).length > 0 ||
      Object.keys(ao?.same ?? {}).length > 0 ||
      Object.keys(ao?.new ?? {}).length > 0;
    const hasBranches = Object.values(ao?.branches ?? {}).some(
      (m) => Object.keys(m ?? {}).length > 0
    );
    const hasAnnual = Boolean(
      aao?.all || aao?.same || aao?.new || Object.keys(aao?.branches ?? {}).length > 0
    );
    return hasTop || hasBranches || hasAnnual;
  }, [currentYearData]);

  const handleResetActualOverrides = () => {
    setStoreData((prev) => {
      const yd = cloneYearData(prev.years[yearKey]);
      yd.actualOverrides = { all: {}, same: {}, new: {}, branches: {} };
      yd.annualActualOverrides = { all: undefined, same: undefined, new: undefined, branches: {} };
      return { ...prev, years: { ...prev.years, [yearKey]: yd } };
    });
    setHasUnsavedChanges(true);
    pushToast(`Kolom Actual ${prevYear} dikembalikan ke data live Master > Sales.`, 'info');
  };

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    const yy = String(selectedYear).slice(-2);
    const prevYy = String(prevYear).slice(-2);

    const buildSheetRows = (
      budget: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn },
      actual: { months: Record<MonthCode, ComputedTargetColumn>; total: ComputedTargetColumn }
    ) => {
      const header = [
        'INDIKATOR',
        `ACTUAL ${prevYear}`,
        `BUDGET ${selectedYear}`,
        ...MONTH_SHORT_EN.map((m) => `${m}-${yy}`),
        ...MONTH_SHORT_EN.map((m) => `${m}-${prevYy}`),
      ];
      const rows: Array<Array<string | number>> = [header];
      for (const r of INDICATOR_ROWS) {
        if (r.dividerBefore) rows.push([]);
        const toVal = (v: number) =>
          r.kind === 'percent' ? Number(v.toFixed(2)) : Math.round(v);
        rows.push([
          r.label,
          toVal(actual.total[r.key]),
          toVal(budget.total[r.key]),
          ...MONTH_CODES.map((mc) => toVal(budget.months[mc][r.key])),
          ...MONTH_CODES.map((mc) => toVal(actual.months[mc][r.key])),
        ]);
      }
      return rows;
    };

    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet(buildSheetRows(allBudget, allActual)),
      isMarketplace ? 'All Platform' : 'All Store'
    );
    if (!isMarketplace) {
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet(buildSheetRows(sameBudget, sameActual)),
        'Same Store'
      );
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet(buildSheetRows(newBudget, newActual)),
        'New Store'
      );
    }

    const detailRows: Array<Array<string | number>> = [];
    for (const b of visibleDetailBranches) {
      const mat = branchMatrices.get(b.id);
      if (!mat) continue;
      detailRows.push([isMarketplace ? `${b.name} (Platform)` : `${b.name} (${b.storeType})`]);
      detailRows.push(...buildSheetRows(mat.budget, mat.actual));
      detailRows.push([]);
    }
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet(detailRows),
      isMarketplace ? 'Detail Per Platform' : 'Detail Per Toko'
    );

    XLSX.writeFile(wb, `Master_Target_${channelLabel}_${selectedYear}.xlsx`);
    pushToast(`File Master_Target_${channelLabel}_${selectedYear}.xlsx berhasil diexport.`, 'success');
  };

  const getOverriddenSet = (scope: TargetScopeKey | { branchId: string }): Set<MonthCode> => {
    const ao = currentYearData.actualOverrides;
    if (!ao) return new Set();
    const map = typeof scope === 'object' ? ao.branches?.[scope.branchId] : ao[scope];
    return new Set(Object.keys(map ?? {}) as MonthCode[]);
  };

  return (
    <div className="space-y-5 animate-fade-in">
      {/* Header & Controls Bar */}
      <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-4 sm:p-5 shadow-xs space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div className="flex items-start gap-3">
            <div className="w-10 h-10 rounded-xl bg-[#FAF5E4] dark:bg-indigo-950/70 border border-[#E8E2CC] dark:border-indigo-800/60 flex items-center justify-center shrink-0">
              {isMarketplace ? (
                <ShoppingBag className="w-5 h-5 text-violet-700 dark:text-violet-400" />
              ) : (
                <Target className="w-5 h-5 text-[#7A6A22] dark:text-indigo-400" />
              )}
            </div>
            <div>
              <div className="flex flex-wrap items-center gap-2">
                <h1 className="font-display text-xl sm:text-2xl font-bold text-[#5C4E0E] dark:text-white tracking-tight">
                  Master Target — {channelLabel}
                </h1>
                <span
                  className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-bold border ${
                    isMarketplace
                      ? 'bg-violet-50 border-violet-200 text-violet-700 dark:bg-violet-950/60 dark:border-violet-800 dark:text-violet-300'
                      : 'bg-emerald-50 border-emerald-200 text-emerald-700 dark:bg-emerald-950/60 dark:border-emerald-800 dark:text-emerald-300'
                  }`}
                >
                  {isMarketplace ? (
                    <ShoppingBag className="w-3 h-3" />
                  ) : (
                    <Store className="w-3 h-3" />
                  )}
                  {channelLabel}
                </span>
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {/* Submenu Switcher: Target Tahunan vs Target Bulanan (Daily Target) */}
            <div className="inline-flex p-0.5 rounded-xl bg-[#FAF5E4] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700">
              <button
                type="button"
                onClick={() => setActiveSubMenu('annual')}
                className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                  activeSubMenu === 'annual'
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F59E0B] dark:text-[#0B1021] shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-300 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                Target Tahunan
              </button>
              <button
                type="button"
                onClick={() => setActiveSubMenu('daily')}
                className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                  activeSubMenu === 'daily'
                    ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F59E0B] dark:text-[#0B1021] shadow-xs'
                    : 'text-[#7A6A22] dark:text-slate-300 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                Target Bulanan (Daily)
              </button>
            </div>

            <TableRefreshButton />
            {activeSubMenu === 'annual' && (
              <>
                {canImport && (
                  <button
                    type="button"
                    onClick={openImportModal}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-violet-300 dark:border-violet-700 bg-violet-50 hover:bg-violet-100 dark:bg-violet-950/60 dark:hover:bg-violet-900/70 text-xs font-semibold text-violet-800 dark:text-violet-200 transition-colors"
                    title="Import Master Target langsung dari file Excel (format All Store / SAME STORE / NEW STORE)"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    Import Excel
                  </button>
                )}

                <button
                  type="button"
                  onClick={handleCopyActualToBudget}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors"
                  title={`Salin data Actual ${prevYear} ke Budget ${selectedYear} sebagai dasar perencanaan`}
                >
                  <Copy className="w-3.5 h-3.5" />
                  Salin Actual {prevYear} → Budget
                </button>

                {hasAnyActualOverrides && (
                  <button
                    type="button"
                    onClick={handleResetActualOverrides}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-amber-300 dark:border-amber-700 bg-amber-50 hover:bg-amber-100 dark:bg-amber-950/50 text-xs font-semibold text-amber-800 dark:text-amber-300 transition-colors"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    Reset Actual Manual
                  </button>
                )}

                <button
                  type="button"
                  onClick={handleExportExcel}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200 transition-colors"
                >
                  <Download className="w-3.5 h-3.5" />
                  Export Excel
                </button>

                <button
                  type="button"
                  onClick={() => void handleSave()}
                  disabled={isSaving}
                  className={`inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-white text-xs font-semibold transition-colors shadow-xs ${
                    hasUnsavedChanges
                      ? 'bg-emerald-600 hover:bg-emerald-700 dark:bg-emerald-600 dark:hover:bg-emerald-500'
                      : 'bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-[#F9A602] dark:hover:bg-indigo-600'
                  }`}
                >
                  <Save className="w-3.5 h-3.5" />
                  {isSaving
                    ? 'Menyimpan...'
                    : hasUnsavedChanges
                      ? 'Simpan Perubahan*'
                      : 'Simpan Target'}
                </button>
              </>
            )}
          </div>
        </div>

        {/* Filter Bar: Year-Only Period + Display Unit Toggle */}
        <div className="pt-3 border-t border-[#E8E2CC] dark:border-slate-800 flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-3">
            {/* Periode Tahun (Kalender Terpadu) — khusus Target Tahunan */}
            {activeSubMenu === 'annual' && (() => {
              const { startDate, endDate } = yearToRangeISO(selectedYear);
              return (
                <>
                  <SingleCalendarRangePicker
                    startDate={startDate}
                    endDate={endDate}
                    align="left"
                    prefixLabel="Periode Tahun:"
                    displayLabel={`${selectedYear} (Budget ${selectedYear} vs Actual ${selectedYear - 1}${calendarComparisonMode === 'hijriyah' ? ' (H)' : ''})`}
                    onChangeRange={(_, endISO) => {
                      const { year } = extractYearMonthFromISO(endISO);
                      setSelectedYear(year);
                    }}
                    buttonClassName="inline-flex items-center gap-2 px-3 py-1.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 hover:border-[#7A6A22] dark:hover:border-[#F9A602] text-xs font-bold text-[#5C4E0E] dark:text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                  />

                  <div className="inline-flex items-center gap-1.5 p-0.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700 text-xs">
                    <span className="pl-2 pr-1 text-[11px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
                      LY:
                    </span>
                    {(['masehi', 'hijriyah'] as CalendarComparisonMode[]).map((cm) => (
                      <button
                        key={cm}
                        type="button"
                        onClick={() => setCalendarComparisonMode(cm)}
                        className={`px-2.5 py-1 rounded-lg font-semibold transition-colors cursor-pointer ${
                          calendarComparisonMode === cm
                            ? 'bg-emerald-600 text-white shadow-xs'
                            : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-white'
                        }`}
                      >
                        {cm === 'masehi' ? 'Masehi' : 'Hijriyah'}
                      </button>
                    ))}
                  </div>
                </>
              );
            })()}

            {/* Pilihan Tampilan Angka: Penuh | Jutaan | Milyar */}
            <div className="inline-flex items-center gap-2">
              <span className="text-[11px] font-bold uppercase tracking-wider text-[#7A6A22] dark:text-slate-400">
                Tampilan Angka:
              </span>
              <div className="inline-flex p-0.5 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#E8E2CC] dark:border-slate-700">
                {(
                  [
                    { id: 'full', label: 'Penuh' },
                    { id: 'million', label: 'Jutaan' },
                    { id: 'billion', label: 'Milyar' },
                  ] as Array<{ id: DisplayUnit; label: string }>
                ).map((u) => (
                  <button
                    key={u.id}
                    type="button"
                    onClick={() => setDisplayUnit(u.id)}
                    className={`px-3 py-1 rounded-lg text-xs font-semibold transition-colors ${
                      displayUnit === u.id
                        ? 'bg-[#DDD5B8] text-[#5C4E0E] dark:bg-[#F9A602] dark:text-white shadow-xs'
                        : 'text-[#7A6A22] dark:text-slate-400 hover:text-[#5C4E0E] dark:hover:text-white'
                    }`}
                  >
                    {u.label}
                  </button>
                ))}
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 text-[11px] text-[#7A6A22] dark:text-slate-400">
            <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400 shrink-0" />
            <span>
              {displayUnit === 'full'
                ? 'Angka penuh tanpa desimal (GM% 2 desimal)'
                : displayUnit === 'million'
                  ? 'NS, GP, SPD dalam Jutaan Rp (tanpa desimal)'
                  : 'NS & GP dalam Milyar Rp (tanpa desimal)'}
            </span>
          </div>
        </div>
      </div>

      {activeSubMenu === 'annual' ? (
        <>
          {/* Tabel 1: ALL STORE / ALL PLATFORM */}
          <TargetMatrixTable
            title={
              isMarketplace
                ? `1. Target All Platform — Tahun ${selectedYear}`
                : `1. Target All Store — Tahun ${selectedYear}`
            }
        badgeText={
          isMarketplace ? `AUTO · TOTAL ${retailBranches.length} PLATFORM` : 'ALL STORE'
        }
        badgeVariant="all"
        year={selectedYear}
        unit={displayUnit}
        budgetMonths={allBudget.months}
        budgetTotal={allBudget.total}
        actualMonths={allActual.months}
        actualTotal={allActual.total}
        actualOverriddenMonths={getOverriddenSet('all')}
        calendarMode={calendarComparisonMode}
        onEditBudgetCell={(mc, metric, val) => handleEditBudget('all', mc, metric, val)}
        onEditActualCell={(mc, metric, val) => handleEditActual('all', mc, metric, val)}
        isMarketplace={isMarketplace}
        readOnlyBudget={isMarketplace}
      />

      {!isMarketplace && (
        <>
          {/* Tabel 2: SAME STORE */}
          <TargetMatrixTable
            title={`2. Target Same Store — Tahun ${selectedYear}`}
            badgeText={`SAME STORE (${retailBranches.filter((b) => b.storeType !== 'New Store').length} Toko)`}
            badgeVariant="same"
            year={selectedYear}
            unit={displayUnit}
            budgetMonths={sameBudget.months}
            budgetTotal={sameBudget.total}
            actualMonths={sameActual.months}
            actualTotal={sameActual.total}
            actualOverriddenMonths={getOverriddenSet('same')}
            calendarMode={calendarComparisonMode}
            onEditBudgetCell={(mc, metric, val) => handleEditBudget('same', mc, metric, val)}
            onEditActualCell={(mc, metric, val) => handleEditActual('same', mc, metric, val)}
          />

          {/* Tabel 3: NEW STORE */}
          <TargetMatrixTable
            title={`3. Target New Store — Tahun ${selectedYear}`}
            badgeText={`NEW STORE (${retailBranches.filter((b) => b.storeType === 'New Store').length} Toko)`}
            badgeVariant="new"
            year={selectedYear}
            unit={displayUnit}
            budgetMonths={newBudget.months}
            budgetTotal={newBudget.total}
            actualMonths={newActual.months}
            actualTotal={newActual.total}
            actualOverriddenMonths={getOverriddenSet('new')}
            calendarMode={calendarComparisonMode}
            onEditBudgetCell={(mc, metric, val) => handleEditBudget('new', mc, metric, val)}
            onEditActualCell={(mc, metric, val) => handleEditActual('new', mc, metric, val)}
          />
        </>
      )}

      {/* Tabel Detail per Toko / Platform */}
      <div className="space-y-4">
        <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 px-4 py-3.5 shadow-xs flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-[#FAF5E4] dark:bg-sky-950/60 border border-[#E8E2CC] dark:border-sky-800/50 flex items-center justify-center">
              <Store className="w-4 h-4 text-[#7A6A22] dark:text-sky-400" />
            </div>
            <div>
              <h2 className="font-display text-sm sm:text-base font-bold text-[#5C4E0E] dark:text-white">
                {isMarketplace
                  ? `2. Detail Target per Platform — Tahun ${selectedYear}`
                  : `4. Detail Target per Toko — Tahun ${selectedYear}`}
              </h2>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <TableRefreshButton size="xs" />
            <ExcelColumnFilter
              variant="pill"
              label={
                isMarketplace
                  ? `Platform (${retailBranches.length})`
                  : `Toko (${retailBranches.length})`
              }
              shortLabel={isMarketplace ? 'Platform' : 'Toko'}
              options={retailBranches.map((b) => ({
                value: b.id,
                label: isMarketplace ? b.name : `${b.name} (${b.storeType})`,
              }))}
              selectedValues={selectedStoreFilter}
              onApply={(vals, isAll) => {
                setSelectedStoreFilter(isAll ? [] : vals);
              }}
            />
          </div>
        </div>

        {visibleDetailBranches.length === 0 ? (
          <div className="bg-white dark:bg-slate-900 rounded-2xl border border-[#E8E2CC] dark:border-slate-800 p-8 text-center text-xs text-[#7A6A22] dark:text-slate-400">
            {isMarketplace
              ? 'Belum ada platform aktif.'
              : 'Belum ada toko aktif di Master Cabang.'}
          </div>
        ) : (
          visibleDetailBranches.map((branch) => {
            const mat = branchMatrices.get(branch.id);
            if (!mat) return null;
            return (
              <TargetMatrixTable
                key={branch.id}
                title={branch.name}
                badgeText={
                  isMarketplace
                    ? `Platform · ${branch.code}`
                    : `${branch.storeType}${branch.code ? ` · ${branch.code}` : ''}`
                }
                badgeVariant={
                  isMarketplace ? 'store' : branch.storeType === 'New Store' ? 'new' : 'store'
                }
                year={selectedYear}
                unit={displayUnit}
                budgetMonths={mat.budget.months}
                budgetTotal={mat.budget.total}
                actualMonths={mat.actual.months}
                actualTotal={mat.actual.total}
                actualOverriddenMonths={getOverriddenSet({ branchId: branch.id })}
                calendarMode={calendarComparisonMode}
                onEditBudgetCell={(mc, metric, val) =>
                  handleEditBudget({ branchId: branch.id }, mc, metric, val)
                }
                onEditActualCell={(mc, metric, val) =>
                  handleEditActual({ branchId: branch.id }, mc, metric, val)
                }
                isMarketplace={isMarketplace}
              />
            );
          })
        )}
      </div>
        </>
      ) : (
        <DailyTargetPanel
          channel={channel}
          storeData={storeData}
          onUpdateStoreData={setStoreData}
          displayUnit={displayUnit}
        />
      )}

      {/* Modal Import Excel Master Target (All Store / SAME STORE / NEW STORE) */}
      {showImportModal && (
        <div className="fixed inset-0 z-50 bg-black/55 backdrop-blur-[1px] flex items-center justify-center p-4">
          <div className="w-full max-w-4xl max-h-[90vh] overflow-y-auto rounded-2xl bg-white dark:bg-slate-900 border border-[#E8E2CC] dark:border-slate-700 shadow-2xl p-5 space-y-4">
            <div className="flex items-center justify-between gap-3 border-b border-[#E8E2CC] dark:border-slate-800 pb-3">
              <div className="flex items-center gap-2">
                <FileSpreadsheet className="w-5 h-5 text-violet-600 dark:text-violet-400" />
                <h3 className="font-display text-base font-bold text-[#5C4E0E] dark:text-white">
                  Import Excel Master Target — {channelLabel}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setShowImportModal(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {/* Upload & Template Bar */}
            <div className="rounded-xl border border-dashed border-violet-300 dark:border-violet-700 bg-violet-50/40 dark:bg-violet-950/20 p-4 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
              <div className="space-y-1">
                <div className="text-xs font-bold text-[#5C4E0E] dark:text-white">
                  Pilih File Excel / CSV Master Target (.xlsx, .xls, .csv)
                </div>
                <p className="text-[11px] text-[#7A6A22] dark:text-slate-400">
                  Kolom spasi kosong antara <code>BUDGET</code> dan <code>Jan-xx</code>, format
                  angka ribuan titik Indonesia, maupun format tanggal Excel otomatis dikenali.
                </p>
                {importFileName && (
                  <div className="text-[11px] font-semibold text-violet-700 dark:text-violet-300">
                    File dipilih: {importFileName}
                  </div>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() =>
                    void downloadMasterTargetImportTemplateXLSX({
                      year: selectedYear,
                      channel,
                      allBudget,
                      allActual,
                      sameBudget,
                      sameActual,
                      newBudget,
                      newActual,
                    })
                  }
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-white hover:bg-[#FAF5E4] dark:bg-slate-800 dark:hover:bg-slate-700 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100"
                >
                  <Download className="w-3.5 h-3.5" />
                  Unduh Template Excel
                </button>
                <input
                  ref={importFileInputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) void handleSelectImportFile(f);
                    e.target.value = '';
                  }}
                />
                <button
                  type="button"
                  disabled={isParsingExcel}
                  onClick={() => importFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-violet-600 hover:bg-violet-700 disabled:opacity-50 text-white text-xs font-semibold"
                >
                  <Upload className="w-3.5 h-3.5" />
                  {isParsingExcel ? 'Membaca File...' : 'Pilih File Excel'}
                </button>
              </div>
            </div>

            {/* Parsed Preview */}
            {importParsed && (
              <div className="space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/60 dark:bg-slate-800/50 p-3 text-xs">
                  <div className="flex flex-wrap items-center gap-3">
                    <div className="inline-flex items-center gap-2">
                      <span className="font-bold text-[#5C4E0E] dark:text-slate-200">
                        Tahun Budget Tujuan:
                      </span>
                      <select
                        value={importTargetYear}
                        onChange={(e) => setImportTargetYear(Number(e.target.value))}
                        className="px-2.5 py-1 rounded-lg border border-[#E8E2CC] dark:border-slate-700 bg-white dark:bg-slate-900 font-mono-num font-bold text-[#5C4E0E] dark:text-white"
                      >
                        {Array.from(
                          new Set([...AVAILABLE_YEARS, importParsed.detectedYear])
                        )
                          .sort((a, b) => a - b)
                          .map((y) => (
                            <option key={y} value={y}>
                              {y}
                            </option>
                          ))}
                      </select>
                    </div>
                    <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-emerald-50 dark:bg-emerald-950/50 text-emerald-700 dark:text-emerald-300 font-semibold text-[11px]">
                      <CheckCircle2 className="w-3.5 h-3.5" />
                      {importParsed.blocks.length} blok terdeteksi
                    </span>
                  </div>

                  {(importParsed.hasAnnualActual || importParsed.hasMonthlyActual) && (
                    <label className="inline-flex items-center gap-2 cursor-pointer text-[11px] font-medium text-[#5C4E0E] dark:text-slate-200">
                      <input
                        type="checkbox"
                        checked={importIncludeActual}
                        onChange={(e) => setImportIncludeActual(e.target.checked)}
                        className="accent-violet-600"
                      />
                      Sertakan kolom ACTUAL {importTargetYear - 1} dari Excel
                    </label>
                  )}
                </div>

                <div className="rounded-xl border border-[#E8E2CC] dark:border-slate-800 overflow-x-auto">
                  <table className="w-full text-[11px]">
                    <thead className="bg-[#5C4E0E] dark:bg-slate-800 text-white">
                      <tr>
                        <th className="px-3 py-2 text-left">Blok / Scope</th>
                        <th className="px-2.5 py-2 text-right"># Store</th>
                        <th className="px-2.5 py-2 text-right">HK</th>
                        <th className="px-2.5 py-2 text-right">JHK</th>
                        <th className="px-2.5 py-2 text-right">STRUK</th>
                        <th className="px-2.5 py-2 text-right">Budget NS</th>
                        <th className="px-2.5 py-2 text-right">Budget GP</th>
                        <th className="px-2.5 py-2 text-right">GM%</th>
                        <th className="px-2.5 py-2 text-right">Bulan Terisi</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#EFE9D4] dark:divide-slate-800">
                      {importParsed.blocks.map((blk, idx) => (
                        <tr key={`${blk.rawTitle}-${idx}`}>
                          <td className="px-3 py-2 font-semibold text-[#5C4E0E] dark:text-white">
                            {blk.targetScope === 'all'
                              ? 'All Store'
                              : blk.targetScope === 'same'
                                ? 'SAME STORE'
                                : blk.targetScope === 'new'
                                  ? 'NEW STORE'
                                  : blk.matchedBranchName || blk.rawTitle}
                          </td>
                          <td className="px-2.5 py-2 text-right font-mono-num">
                            {blk.annualBudgetSummary.storeCount.toLocaleString('id-ID')}
                          </td>
                          <td className="px-2.5 py-2 text-right font-mono-num">
                            {blk.annualBudgetSummary.hk.toLocaleString('id-ID')}
                          </td>
                          <td className="px-2.5 py-2 text-right font-mono-num">
                            {blk.annualBudgetSummary.jhk.toLocaleString('id-ID')}
                          </td>
                          <td className="px-2.5 py-2 text-right font-mono-num">
                            {blk.annualBudgetSummary.struk.toLocaleString('id-ID')}
                          </td>
                          <td className="px-2.5 py-2 text-right font-mono-num font-bold">
                            {blk.annualBudgetSummary.ns.toLocaleString('id-ID')}
                          </td>
                          <td className="px-2.5 py-2 text-right font-mono-num">
                            {blk.annualBudgetSummary.gp.toLocaleString('id-ID')}
                          </td>
                          <td className="px-2.5 py-2 text-right font-mono-num font-bold text-emerald-700 dark:text-emerald-400">
                            {blk.annualBudgetSummary.gmPct.toFixed(2)}%
                          </td>
                          <td className="px-2.5 py-2 text-right font-mono-num">
                            {Object.keys(blk.budgetMonths).length} / 12
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            <div className="flex items-center justify-end gap-2 pt-2 border-t border-[#E8E2CC] dark:border-slate-800">
              <button
                type="button"
                disabled={isApplyingImport}
                onClick={() => setShowImportModal(false)}
                className="px-4 py-2 rounded-xl border border-[#E8E2CC] dark:border-slate-700 bg-[#FAF5E4] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-200"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={!importParsed || importParsed.blocks.length === 0 || isApplyingImport}
                onClick={() => void handleApplyExcelImport()}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-violet-600 hover:bg-violet-700 disabled:opacity-50 disabled:cursor-not-allowed text-white text-xs font-semibold"
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                {isApplyingImport
                  ? 'Menyimpan...'
                  : `Terapkan & Simpan Master Target ${importTargetYear}`}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
