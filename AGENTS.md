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

## Retail Domain Rules — Istilah, Formula & Standar Operasional (Lawang Agung)

Referensi lengkap tersimpan pada skill [Retail-Domain](.agents/skills/Retail-Domain/SKILL.md) dan **WAJIB selalu diterapkan otomatis** pada setiap pengembangan fitur, laporan, perhitungan inventori, maupun analisa operasional di aplikasi **MD & MKT Dashboard** tanpa perlu memanggil `/skill`:

### 1. Hierarki Klasifikasi Produk
`DIVISI` -> `DEPARTEMEN (DEPT)` -> `SUB DEPARTEMEN (SUB DEPT)` -> `CATEGORY` -> `SUB CATEGORY` -> `PLU (Item Code / SKU + DESCRIPTION)`.

### 2. Master Tag Produk (`A`–`X`) & Lifecycle
- **Kode Aksi:** Toko (`O` Order manual ke supplier, `P` PB otomatis toko ke DC, `J` Jual, `R` Return); DC (`O` Order manual ke supplier, `P` PB otomatis ke supplier, `T` Transfer Out ke toko, `R` Return ke supplier).
- **Daftar Master Tag:**
  - `A` (Alokasi): Toko `J, R` | DC `O, T, R`
  - `B` (Baik dan Aktif): Toko `P, J, R` | DC `P, T, R`
  - `C` (Consignment): Toko `P, J, R` | DC `O, P, T, R`
  - `D` (Discontinue — segera retur ke DC & DC retur ke supplier): Toko `R` | DC `R`
  - `F` (Fast Moving — 200 item, kontribusi 60% di sub dept): Toko `P, J, R` | DC `P, T, R`
  - `G` (Return ke DC — tindak lanjut tag `H` yang tidak habis dijual di toko): Toko `R` | DC `-`
  - `H` (No Order — discontinue tidak dapat di-retur ke supplier): Toko `P, J, R` | DC `T`
  - `I` (One Shoot — import/sekali main): Toko `P, J, R` | DC `O, T, R`
  - `K` (Kirim Langsung / BKL — supplier kirim langsung ke toko): Toko `O, J, R` | DC `-`
  - `M` (Medium — 500 item di luar tag `O` dan `F`): Toko `P, J, R` | DC `P, T, R`
  - `N` (No Order — akan di-tag `D` / flush out): Toko `P, J, R` | DC `T, R`
  - `O` (One Hundred Item — 50 item sensitif harga): Toko `P, J, R` | DC `P, T, R`
  - `P` (Promosi): Toko `P, J, R` | DC `O, P, T, R`
  - `R` (Repacking): Toko `R` | DC `-`
  - `T` (Temporari — kosong sementara dari supplier): Toko `P, J, R` | DC `T, R`
  - `X` (ATK — perlengkapan barang dagangan): Toko `O, P, R` | DC `O, P, T`
- **Lifecycle Tag:**
  - Jalur Return (bisa retur ke supplier): `M / F / O / B` -> `N` (Flush Out) -> `D` (Discontinue / Segera Retur).
  - Jalur No Return (tidak bisa retur ke supplier): `M / F / O / B` -> `H` (No Order Non-Return) -> `G` (Return ke DC).

### 3. Formula Baku Inventori & Pemesanan Otomatis
- **ASQ (Average Sales Qty):** `ASQ = TOTAL SALES / (HK - OOS)`. Khusus Warehouse (`AVG. Sales QTY WH`): gabungan rata-rata sales Grosir + Qty `TO` (Transfer Out WH ke Toko).
- **Lead Time (`LT`):** `LT = (Jumlah hari pengiriman dalam seminggu / Frekuensi pengiriman dalam seminggu) + 1`.
- **Safety Stock (`SS`):** Persediaan pengaman minimum di toko.
- **Effektif Stock:** `LT + SS`.
- **Minor & `PKM` per Toko (WAJIB: JANGAN gunakan istilah `MPKM`, selalu gunakan `PKM` per toko):**
  - `PKM = (AVG. Sales Qty/Day * (LT + SS)) + Minor DC`, dengan aturan minimum `PKM >= Mindis`.
- **`N+` (Season & Promosi) & `PKM Exist`:**
  - `N+ = (ASQ * Estimasi Growth * Periode Hari Growth) + Mindis`
  - `PKM Exist = PKM + N+`
  - Prioritaskan `N+` dan `PKM Exist` bila ada agenda season (Ramadhan/Haji) atau program promosi aktif.
- **Automatic PO / Permintaan Barang (`PB`):**
  - `PB = PKM Exist - OH` (`OH` = On Hand / stok aktual), berjalan saat EOD harian.
  - Aturan `Minor`: jika `PB < Minor` -> tidak terjadi PB; jika `PB >= Minor` -> terjadi PB sesuai kelipatan `Minor`.
  - Selalu validasi hak akses **Tag Product**. Khusus Tag `K` (BKL): PO & Receipt dilakukan di toko dengan qty mengacu pada `PKM` toko tersebut.
- **DSI (Day Sales Inventory) & Turnover (`TO`):**
  - `HPP SPD = Harga Jual - (Harga Jual * Gross Margin)`
  - `DSI Harian = Total Stock / HPP SPD`
  - `DSI Perbulan = (((Saldo Awal + Saldo Akhir) / 2) / (Rp.Sales HPP - Rp.Retur)) * JHK`
  - `TO = On Hand / ASQ` (dibandingkan terhadap `TOP` / Term Of Payment supplier).
- **OOS (Out Of Stock):**
  - Report OOS dihitung **HANYA** untuk item dengan **Tag Aktif: `O`, `F`, `M`, `B`, `A`, dan `K`** (per cabang `Nm_Toko` dan per kelompok tag aktif).

### 4. Konsistensi Istilah AI Agent / Sistem
- Pertahankan singkatan baku retail (`PLU`, `ASQ`, `LT`, `SS`, `PKM`, `Minor`, `Mindis`, `PB`, `OH`, `DSI`, `TO`, `TOP`, `OOS`, `HPP`, `SPD`, `GM%`) pada antarmuka maupun laporan.
- **Jangan pernah menggunakan istilah `MPKM`** pada pengembangan fitur atau rumus baru; gunakan **`PKM` per toko**.

## Unified Retail, Pricing (GM%) & UI Standard (`retail-lawang-agung`)

Referensi lengkap tersimpan pada skill [retail-lawang-agung](.agents/skills/retail-lawang-agung/SKILL.md) dan **WAJIB selalu diterapkan otomatis** pada setiap pengembangan aplikasi **MD & MKT Dashboard** tanpa perlu memanggil `/skill`:

1. **Simulasi Pricing & GM% (Bagian II):**
   - `DPP = Harga Jual / (1 + Tarif PPN)` (default PPN `11%`, wajib configurable), `GM% = ((DPP - HPP) / DPP) × 100%`, `DPP Rekomendasi = HPP / (1 - Target GM%)`, dan `Harga Jual Rekomendasi = DPP Rekomendasi × (1 + Tarif PPN)`. Jangan pernah memakai markup sebagai pengganti GM.
   - Pembulatan hanya dilakukan pada tahap harga jual akhir, lalu hitung ulang DPP & GM% aktual beserta peringatan jika di bawah target atau bernilai negatif.
   - Hierarki Target GM% (spesifik ke umum): `Item` -> `Subcategory` -> `Category` -> `Subdept` -> `Dept` -> `Product Role` -> `Tag` -> `Default`.
2. **Standar UI Header Tabel, Sort & Excel-Style Filter (Bagian III):**
   - Gunakan `ExcelHeaderFilter` / `ExcelFilterPopover` dengan portal (`z-50` / `z-[9999]`), tombol Sort (`ArrowUpDown`) & Filter (`Filter`) di header kolom, draft state (komit hanya saat klik `OK`), search input, `(Select All Search Results)`, `Add current selection to filter`, dan footer `Terpilih X/Y`.
3. **Standar UI Global Top Navbar & Page Header Control Bar (Bagian IV):**
   - Pertahankan header dua baris yang clean, pill-shaped, dengan judul halaman ringkas, kontrol filter kiri (`Store`, `Date Range` default **H-1 / MTD tanggal 1 s.d. kemarin**, `LY Masehi / Hijriyah`), serta kontrol aksi kanan (`Unit Scale`, `Slide Show`, `Ekspor PDF`) sejajar dan terpisah rapi dari grup filter kiri.




