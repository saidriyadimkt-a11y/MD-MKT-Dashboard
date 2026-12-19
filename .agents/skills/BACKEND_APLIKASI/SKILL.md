---
name: BACKEND_APLIKASI
description: Standar penyimpanan dan sinkronisasi lintas perangkat untuk MD & MKT Dashboard.
---

# SKILL: Standar Penyimpanan & Sinkronisasi Lintas Perangkat (Single Source of Truth)

Gunakan prosedur ini sebagai standar wajib setiap kali membuat, mengubah, atau memperbaiki fitur **Input, Edit, Hapus, maupun Konfigurasi** pada **seluruh menu** di **MD & MKT Dashboard** (termasuk *Budget & Finance*, *KPI*, *Promosi*, *Simulasi Harga*, *Target Planning*, *Event & Program*, dan *Master Data*).

Tujuannya adalah mencegah bug **data tampil di Device A tetapi tidak terbaca di Device B** akibat *silent local fallback*, penolakan `HTTP 403/401`, atau data yang saling menimpa.

---

## 1. Prinsip Utama (Wajib Dipatuhi)

1. **PostgreSQL sebagai Satu-Satunya Sumber Data (*Single Source of Truth*):**
   - `localStorage` / `IndexedDB` / *React State* hanya boleh dipakai sebagai **cache baca sementara**, bukan sebagai tujuan simpan utama.
2. **Dilarang *Silent Local Fallback*:**
   - Jika request `PUT` / `POST` / `DELETE` ke server gagal (`401`, `403`, `400`, `500`, atau error jaringan), fungsi penyimpanan **wajib** mengembalikan `{ ok: false, syncedToDb: false, error }`.
   - **Jangan** menampilkan notifikasi/popup *"Berhasil Disimpan"* jika `syncedToDb !== true`.
3. **Merge Sebelum Simpan (*Anti-Overwrite*):**
   - Sebelum menyimpan array/objek konfigurasi ke server, selalu **ambil data terbaru dari server** terlebih dahulu lalu gabungkan (*merge*) perubahan user berdasarkan ID unik agar input dari 2 user/device berbeda tidak saling menimpa.
4. **Satu Jalur Hak Akses Granular (`menuActions`):**
   - Semua endpoint simpan wajib mengenali izin **Edit per-menu** (`menuActions`), bukan hanya flag global lama.
5. **Sinkronisasi Global Terpadu:**
   - Setiap modul wajib menarik ulang data terbaru dari server saat halaman/submenu dibuka, saat tombol **Refresh** di topbar diklik, dan saat *auto-sync* (tab aktif / polling 45 detik) berjalan.

---

## 2. Checklist Implementasi Backend (`server/routes.ts` & `server/auth.ts`)

Saat menambah atau memperbarui endpoint penyimpanan:

- [ ] **Daftarkan Key di Allowlist:**
  - Jika memakai endpoint `/api/reports/config/:key`, pastikan `key` modul baru (misal `budget_finance_v2`, key KPI, dll.) sudah masuk di dalam **`ALLOWED_REPORT_CONFIG_KEYS`** pada `server/routes.ts`.
- [ ] **Pertahankan Field Hak Akses Granular:**
  - Pada fungsi **`sanitizePermissionsInput`** di `server/routes.ts`, pastikan properti **`menuActions`** dan seluruh scope per-modul (seperti `budgetReportScope`) tidak ikut terbuang saat disimpan ke PostgreSQL.
- [ ] **Perbarui Middleware `requireWriteAccess`:**
  - Di `server/auth.ts`, pastikan pengecekan izin tulis mengizinkan request jika user memiliki salah satu dari:
    1. Flag akses tulis global (`canImport`, `canEditMaster`, `canClearData`, `canManageUsers`), **ATAU**
    2. Izin **Edit** per-menu pada `menuActions` untuk modul yang sedang diakses.
- [ ] **Gunakan Transaksi & Upsert untuk Data Tabel Besar:**
  - Untuk proses import/simpan massal, bungkus dengan `BEGIN ... COMMIT` (dan `ROLLBACK` jika gagal) serta gunakan `UNIQUE CONSTRAINT` + `ON CONFLICT DO UPDATE` agar tidak duplikat.

---

## 3. Checklist Implementasi Storage / API Client (`src/utils/*Storage.ts`)

Setiap fungsi tulis (`write*Store`, `save*`, `submit*`) **wajib** mengikuti kontrak return berikut:

```ts
export type SyncResult<T = unknown> = {
  ok: boolean;
  syncedToDb: boolean;
  data?: T;
  error?: string;
  status?: number;
};
```

Aturan fungsi penyimpanan:
1. Kirim request (`PUT` / `POST` / `DELETE`) ke backend **terlebih dahulu**.
2. Jika respon `!res.ok` (termasuk `401 Unauthorized` atau `403 Forbidden`) atau terjadi *network error*:
   - **Jangan** menimpa cache lokal dengan data yang ditolak server.
   - Kembalikan `{ ok: false, syncedToDb: false, status: res.status, error: message }`.
3. Hanya perbarui `localStorage` / `IndexedDB` / React state **setelah** server merespons `200 OK` / `201 Created` dan mengembalikan `{ ok: true, syncedToDb: true, data }`.

---

## 4. Checklist Implementasi Frontend View (`src/components/views/*.tsx`)

Setiap handler simpan (`handleSubmit`, `handleSave`, `handleUpdate`, `handleDelete`) wajib mengikuti urutan 4 langkah ini:

1. **Tarik Data Terbaru dari Server:**
   - Panggil fungsi `hydrate*FromApi()` atau `GET /api/...` (tanpa cache stale) untuk mendapatkan kondisi database paling akhir.
2. **Merge Perubahan:**
   - Gabungkan item baru/diedit milik user ke dalam data terbaru dari server berdasarkan `id` unik (atau kunci periode/cabang).
3. **Kirim & Verifikasi `res.syncedToDb`:**
   - Panggil fungsi simpan ke server, lalu cek:
     - Jika `!res.ok || !res.syncedToDb`:
       - Tampilkan pesan error yang jelas (toast/alert merah) beserta alasan dari server (misal: *Sesi login kedaluwarsa, silakan login ulang* atau *Akses ditolak / HTTP 403*).
       - **Hentikan proses** — jangan tutup form dan jangan tampilkan popup sukses.
     - Jika `res.ok && res.syncedToDb`:
       - Perbarui state tampilan dari hasil server dan tampilkan notifikasi sukses.
4. **Tangani Error Sesi (`HTTP 401`):**
   - Jika server mengembalikan `401`, beri instruksi singkat agar user melakukan **Logout → Login ulang** (jangan membiarkan antrean data lokal menggantung diam-diam).

---

## 5. Checklist Sinkronisasi Lintas Perangkat (`RetailStoreContext.tsx` & View)

Agar perubahan dari Device A otomatis terlihat di Device B:

- [ ] Daftarkan fungsi `hydrate*FromApi()` modul ke siklus **Global Refresh** di `src/context/RetailStoreContext.tsx`:
  - Saat user mengklik tombol **Refresh** di topbar.
  - Saat event *auto-sync* berjalan (**tab kembali aktif** / `visibilitychange` dan **polling 45 detik**).
- [ ] Panggil `hydrate*FromApi()` ulang saat user berpindah submenu di dalam modul terkait.
- [ ] Nonaktifkan caching API yang agresif agar browser selalu membaca data terbaru dari server.

---

## 6. Verifikasi Wajib Sebelum Selesai

Sebelum menganggap perbaikan atau fitur baru selesai:

1. **Cek Build:** Jalankan `npm run build` dan pastikan lolos tanpa error TypeScript/Vite.
2. **Uji Izin Akun Non-Admin:** Uji simpan dengan akun *staff* (yang hanya diberi izin Edit per-menu via `Seting > Hak Akses`), pastikan request di tab Network (`F12`) berstatus **`200 OK`** (bukan `403`).
3. **Uji Lintas Device (Wajib):**
   - Input/edit data di **Device A** (atau browser Incognito).
   - Buka **Device B**, klik **Refresh** (atau tunggu maksimal 45 detik).
   - Pastikan angka dan baris data di **Device B** **identik 100%** dengan Device A.
4. **Uji Gagal Simpan:** Saat koneksi terputus atau sesi tidak valid, pastikan muncul **pesan error merah** dan tidak muncul popup sukses palsu.
