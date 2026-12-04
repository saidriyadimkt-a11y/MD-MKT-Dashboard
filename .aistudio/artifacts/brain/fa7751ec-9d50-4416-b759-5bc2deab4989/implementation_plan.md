# Perluasan Report Member (4 Laporan Tabel Eksekutif & Freeze Header)

Menambahkan 4 laporan tabel analisa keanggotaan sesuai format contoh pengguna tepat di bawah Filter Bar, memindahkan seluruh analitik visual & daftar member yang sudah ada ke bagian bawah, serta mengaktifkan *freeze top row* pada tabel Daftar Detail Member & Aksi Campaign.

## User Review & Critical Decisions

> [!IMPORTANT] Seluruh keputusan kunci berikut telah dikonfirmasi melalui sesi klarifikasi dan menjadi acuan utama implementasi:

- **Target Harian New Member & JML VOC**: Menggunakan nilai default otomatis yang realistis dengan **opsi edit langsung di dalam sel tabel** (nilai tersimpan otomatis secara lokal di browser agar konsisten saat halaman dibuka kembali).
- **Definisi New MBR vs. Existing MBR & Rata-Rata Harian**: **New MBR** adalah member yang memiliki `Register Date` di bulan laporan aktif (bulan akhir pada filter periode), sedangkan member yang terdaftar sebelum bulan tersebut diklasifikasikan sebagai **Existing MBR**. Metrik **STD** dan **SPD** dihitung sebagai rata-rata harian berdasarkan jumlah hari transaksi aktif dalam periode/bulan terkait.
- **Tema Visual Ke-4 Tabel Laporan Baru**: Disesuaikan harmonis dengan tema **Light Mode** (Champagne, Cream, Olive Gold) dan **Dark Mode** yang sudah berjalan di dashboard, sambil tetap mempertahankan aksen highlight **kuning lembut** pada baris `RATA-RATA/ BLN` dan **biru lembut** pada baris `ACTUAL`.

---

## 1. Overview & Core Concept

- **What It Does**: Memperkaya halaman **Marketing > Membership (Report Member)** menjadi laporan manajemen lengkap yang menyatukan 4 tabel eksekutif komparasi outlet, pertumbuhan member baru, efektivitas voucher, dan frekuensi repeat order di bagian atas, diikuti ringkasan KPI, grafik RFM, rekomendasi program marketing, dan tabel detail pelanggan di bagian bawah.
- **Target Audience / Persona**: Manajemen Marketing & Merchandising, Area Manager, dan Store Supervisor yang memantau kontribusi member terhadap omzet toko, pencapaian akuisisi harian per outlet, serta tingkat pembelian berulang (*repeat rate*).
- **Key Value**: Memberikan pembacaan angka multi-dimensi (Outlet, Bulan-ke-Bulan, Kuartal, dan Frekuensi Belanja) secara instan tanpa perlu mengolah pivot spreadsheet manual, sekaligus tetap terhubung langsung ke aksi WhatsApp Campaign per pelanggan.

---

## 2. User Experience & Visual Design

### Urutan Tata Letak Halaman (Top-to-Bottom)

1. **Page Header & Export Actions**: Judul `Report Member` serta tombol `Export Excel` dan `Export CSV` tetap bersih tanpa tombol import/upload.
2. **Global Filter Bar**: Pemilih `Outlet (Site)`, `Periode Mulai`, `Periode Akhir`, `Segmen RFM`, shortcut rentang waktu (`30H`, `90H`, `6B`, `Semua`), dan tombol `Reset`.
3. **4 Laporan Tabel Eksekutif Baru** (diletakkan tepat setelah Filter Bar):
   - **Laporan 1 — `Cont. MBR Terhadap STD & NS`**: Tabel komparasi per `OUTLET` dan baris `Total` dengan 2 grup header utama (`STD` dan `NS`), menampilkan kolom bulan berjalan, `Existing MBR`, `Cont.%`, `New MBR`, `Cont.%`, dan `Non MBR`, `Cont.%`.
   - **Laporan 2 — `Pertumbuhan New Member / OT` & `Pertumbuhan New Member by Voucher`**:
     - *Bagian Atas*: Tabel per `OUTLET` dan baris `Rata-Rata` berisi grup `New Registered Member Vs. STD` (`STD Growth`: Target, Bulan Lalu, Bulan Ini, Growth, Ach.%; `New Member Growth`: Bulan Lalu, Bulan Ini, Growth) dan grup `Vs. Target Harian` (`Target` yang dapat diedit langsung, Bulan Ini, Ach %).
     - *Bagian Bawah*: Tabel tren kuartalan + bulan berjalan (`Q3` atau 3 bulan sebelumnya, baris `RATA-RATA/ BLN` beraksen kuning, baris `ACTUAL` beraksen biru), dengan metrik `TOTAL NEW MBR`, `STD`, `MBR 1ST TRSC` (`JML`, `APC`, `Cont.%`), `MBR 2ND TRSC` (`JML`, `APC`, `Cont.%`), `APC ALL`, `NS NEW MBR`, `SPD`, serta ringkasan voucher di kanan bawah (`JML VOC` editable inline, `Growth SPD`, `NS`, `CR %`).
   - **Laporan 3 — `Frekuensi Belanja / Bulan` (3 Bulan, Tren Tahunan & Insight Otomatis)**:
     - *Tabel Atas*: Distribusi `1x Belanja` hingga `>5x Belanja` + `Grand Total` untuk 3 bulan berturut-turut, masing-masing dirinci menjadi total bulan, `Existing MBR`, `Cont.%`, `New MBR`, dan `Cont.%`.
     - *Bagian Bawah (2 Kolom)*: Kiri berupa tabel tren bulanan (`Total MBR Belanja`, `AVG Frekuensi Belanja`, `MBR Repeat (≥2x)`, `Repeat Rate`, `Growth vs Bulan Lalu` + baris `RATA-RATA` + catatan kaki `*Repeat Rate`); kanan berupa kotak narasi poin-poin insight otomatis (dominasi *One Time Buyer*, pertumbuhan kategori repeat, dan perubahan jumlah repeat member vs bulan lalu).
   - **Laporan 4 — `Frekuensi Belanja / Bulan` (Komparasi MoM & APC)**:
     - Perbandingan 2 bulan terakhir secara berdampingan (`Total MBR Belanja`, `Cont.%`, `APC` per tingkat frekuensi `1x` s/d `>5x Belanja` & `GRAND TOTAL`) disertai kolom `Growth` di sisi paling kanan.
4. **Analitik Visual & Daftar Member (Posisi Pindah ke Bawah)**:
   - 5 Kartu Executive Summary KPI.
   - Grid 2x2 Grafik Interaktif (Segmentasi RFM, Tren Member vs Non-Member, Top Department/Family, Discount Sensitivity).
   - Panel Rekomendasi Program Marketing.
   - **Tabel Daftar Detail Member & Aksi Campaign** dengan **Freeze Top Row** (`sticky top-0`) di dalam area scroll vertikal sehingga header kolom tetap menempel dan terbaca jelas saat daftar digulir ke bawah.

### Visual Identity & Styling

- **Light Mode**: Header grup tabel menggunakan nuansa Champagne/Cream lembut (`#FAF5E4` / `#EFE7CC`) dengan teks Olive Gold (`#5C4E0E`) dan garis pembatas tipis `#E8E2CC`.
- **Dark Mode**: Header grup menggunakan `slate-800` / `slate-900` dengan border `slate-700` dan teks kontras tinggi.
- **Semantic Accents**:
  - Highlight pertumbuhan positif berwarna hijau emerald, pertumbuhan negatif berwarna merah rose.
  - Baris `RATA-RATA/ BLN` memakai highlight kuning lembut (Light & Dark aware) dan baris `ACTUAL` memakai highlight biru lembut agar langsung terbaca sesuai contoh.
  - Seluruh angka finansial, kuantitas, dan persentase memakai `tabular-nums` dan rata kanan/tengah yang konsisten.

---

## 3. Key Product Decisions & Trade-Offs

- **Inline Editing dengan Fallback Otomatis untuk Target & Voucher**:
  - *Chosen Approach*: Menyediakan nilai default yang masuk akal untuk `Target STD`, `Target Harian New Member`, dan `JML VOC` pada tabel, lalu memberi input angka ringan langsung di sel terkait dengan tombol reset ke default.
  - *Why*: Menjaga tampilan tetap sederhana dan langsung tampil saat pertama kali dibuka tanpa memaksa pengguna mengisi form konfigurasi terpisah, namun tetap akurat jika tim marketing ingin memasukkan angka target atau biaya voucher aktual.
- **Pemisahan Komponen Tabel Eksekutif & Komponen Analitik Bawah**:
  - *Chosen Approach*: Mengelompokkan ke-4 laporan tabel baru ke dalam modul UI khusus yang menerima hasil agregasi ter-memoize dari engine analitik member.
  - *Why*: Menjaga keterbacaan kode, mencegah render ulang berlebih saat pengguna mencari/mengurutkan tabel Daftar Detail Member, dan memudahkan pemeliharaan tiap tabel.
- **Freeze Top Row Berbasis Kontainer Scroll**:
  - *Chosen Approach*: Membungkus tabel Daftar Detail Member dalam kontainer dengan tinggi maksimal terkontrol dan `thead th` berposisi `sticky top-0` (dengan latar solid dan bayangan batas bawah).
  - *Why*: Header kolom tetap terkunci di bagian atas area tabel tanpa bentrok dengan Top Bar aplikasi saat halaman utama di-scroll.

---

## 4. Technical Architecture & Data Strategy

```
┌──────────────────────────────────────────────────────────────────────┐
│               Master Member + Master Sales (atau Demo Multi-Bulan)   │
└──────────────────────────────────┬───────────────────────────────────┘
                                   ▼
┌──────────────────────────────────────────────────────────────────────┐
│             Memoized Member Report Aggregation Engine                │
│  • Join Customer ID & Klasifikasi (Existing MBR / New MBR / Non-MBR) │
│  • Agregasi Outlet (STD harian & NS) + MoM & 3-Month Rolling Cohort  │
│  • Agregasi Voucher (1st Trsc vs 2nd Trsc, APC All, SPD, CR%)        │
│  • Agregasi Frekuensi Bulanan + Repeat Rate & Narasi Insight Otomatis│
│  • RFM Scoring, Grafik Tren, Top Kategori & Profil Member            │
└───────┬──────────────────────────┬───────────────────────────┬───────┘
        ▼                          ▼                           ▼
┌───────────────────┐    ┌─────────────────────┐    ┌──────────────────┐
│  Filter Bar Atas  │    │  4 Laporan Tabel    │    │ Analitik Lanjutan│
│  & Inline Targets │───▶│  Eksekutif Baru     │    │ & Tabel Member   │
│  (localStorage)   │    │  (Posisi Atas)      │    │ (Freeze Top Row) │
└───────────────────┘    └─────────────────────┘    └──────────────────┘
```

### Data Model & Interactive State Mapping

- **Cakupan Data Simulasi Multi-Bulan**: Memperluas generator data simulasi agar mencakup rentang bulan historis yang cukup (minimal 6–10 bulan termasuk Q3 dan bulan berjalan) sehingga tabel tren bulanan (`Januari`–`Oktober`/`November`), kolom `1st Trsc` vs `2nd Trsc`, perbandingan MoM 2 bulan, dan cohort 3 bulan terisi data konsisten.
- **State Pengeditan Inline (`Target` & `JML VOC`)**: Disimpan per kunci periode/outlet di `localStorage` dan langsung memicu perhitungan ulang `Ach.%` dan `CR %` secara reaktif melalui `useMemo`.
- **Sinkronisasi Filter Global**: Perubahan `Outlet (Site)` atau rentang `Periode` pada Filter Bar secara dinamis memperbarui bulan acuan (`CurrMonth` & `PrevMonth`) pada keempat laporan tabel di atas sekaligus menyinkronkan grafik dan tabel detail member di bawahnya.
- **Freeze Header Tabel Detail Member**: Kontainer tabel memiliki scroll vertikal & horizontal mandiri dengan `sticky top-0` pada seluruh sel `<th>` serta penomoran latar belakang solid agar baris data yang melintas di bawah header tidak terlihat bertumpuk.
