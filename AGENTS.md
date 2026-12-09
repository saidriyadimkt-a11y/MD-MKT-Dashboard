# Project UI Rules — MD & MKT Dashboard

## Mandatory Standard for Table Filter Menus

Whenever the user requests adding, updating, or standardizing a table filter menu anywhere in this application, **always** implement it using the project's standardized Excel-style filter pattern:

1. **Filter Bar UI (Above Table Header)**:
   - Horizontal strip directly above the table with label: `<Filter className="w-3 h-3 text-[#5E5CE6]" /> Filter:`.
   - Rounded pill trigger buttons (`rounded-xl`) for each filter dimension (e.g., `Group: Semua`, `Department: Semua`, `Subdepartment: Semua`, `Category: Semua`, `Subcategory: Semua`, `Item: Semua`):
     - Default state: `border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300`
     - Active / open state: `border-[#5E5CE6] bg-indigo-50/90 dark:bg-indigo-950/60 text-[#5E5CE6] dark:text-indigo-300 font-semibold`
     - Label format: `<Label>: Semua` when empty/all, `<ShortLabel>: <Value>` when 1 selected, `<ShortLabel> (<count>)` when multiple selected.
   - Show an inline `Reset Filter` button (`text-[#5E5CE6]`) whenever any filter is active.
   - Do **not** use native HTML `<select>` dropdowns for table filter menus.

2. **Filter Popover Component (`src/components/common/ExcelFilterPopover.tsx`)**:
   - Always reuse `ExcelFilterPopover` (do not create custom ad-hoc dropdowns).
   - Structure:
     - Top full-width `Search` input box.
     - Scrollable bordered checkbox tree list with dotted guide lines and `(Select All)` at the top.
     - Bottom-right action buttons: `[ OK ]` and `[ Cancel ]` (changes commit only when clicking `OK`; `Cancel`, `Escape`, or outside click discards draft changes).
   - Rendering & Layering:
     - Always rendered via `createPortal(..., document.body)` at `position: fixed; z-index: 9999` with viewport clamping and automatic flip-above positioning so the entire popover—including `OK` and `Cancel`—stays 100% visible and unclipped even when the table has very few rows.
   - Behavior:
     - Support multi-select checkboxes and cascading child filter options (changing a parent level resets/cascades child selections cleanly).
     - Full Light Mode and Dark Mode support.

## UI Rule: Minimalist & Clean Headers (No Subtitles / Descriptions)

**UI RULE:** Jangan pernah menambahkan teks keterangan, subtitle, atau kalimat deskripsi penjelas di bawah judul halaman, judul menu, judul card, maupun judul tabel pada setiap pembuatan fitur, menu, atau tabel baru. Cukup tampilkan **Ikon**, **Judul Utama**, dan **Badge** (jika perlu) agar antarmuka tetap clean dan minimalis.

- Pastikan posisi Ikon, Judul Utama, dan Badge sejajar secara vertikal (`items-center`) dengan spacing dan padding yang rapi.

## Data Normalization Rule: Alias Cabang / Site (`Usaha Utama Bersaudara` = `UUB`)

**DATA RULE:** Nama site/cabang `PT. Usaha Utama Bersaudara`, `Usaha Utama Bersaudara`, `Usaha Utaa Bersaudara`, atau variasi singkatannya (`Usah Utam Bers`) **WAJIB** selalu dinormalisasi otomatis menjadi **`UUB`** di **seluruh menu dan seluruh parser import** (Sales, Stock, Pricing, Target, Minor-MPKM, Purchase Order, Product View, dll.).

- Jangan pernah membuat master toko/site terpisah bernama `Usaha Utama Bersaudara`. Selalu gunakan helper `canonicalizeSiteName()` dan `isUsahaUtamaBersaudaraAlias()` dari `src/utils/branchFilter.ts`.
- Jika ditemukan data lama/duplikat tersimpan atas nama `Usaha Utama Bersaudara`, gabungkan (merge) otomatis ke **`UUB`** dan hapus entri `Usaha Utama Bersaudara`.


