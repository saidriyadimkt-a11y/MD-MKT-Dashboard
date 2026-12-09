/**
 * Backward-compatible re-export of the centralized ExcelColumnFilter engine.
 * Every existing table using ExcelFilterPopover automatically inherits the full
 * Microsoft Excel Column Filter UX:
 * - Search input with instant Clear (×)
 * - "(Select All)" -> "(Select All Search Results)" auto-checked when searching
 * - "Add current selection to filter" checkbox (Replace vs Append/Merge mode)
 * - Indeterminate checkbox state & pending draft committed only on OK
 * - Portal fixed z-[9999] with viewport clamping & flip-above positioning
 */
export {
  ExcelColumnFilter,
  ExcelColumnFilterPopover as ExcelFilterPopover,
  type ExcelColumnFilterPopoverProps as ExcelFilterPopoverProps,
  type ExcelColumnFilterProps,
  type ExcelFilterOption,
} from './ExcelColumnFilter';
