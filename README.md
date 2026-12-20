# Backend Google Apps Script — Sistem Manajemen Kas Kelas & Kegiatan OSIS

Backend REST API berbasis **Google Apps Script (V8)** dengan **Google Sheets** sebagai database relasional ringan dan **Google Drive** sebagai penyimpanan file bukti bayar, nota/struk belanja, kuitansi digital PDF, laporan bulanan PDF, serta ekspor CSV.

## File Proyek

- [Code.gs](file:///c:/Users/User/kas_kelas_osis/Code.gs) — Kode lengkap REST API modular (`doGet`, `doPost`, `LockService`, RBAC, Google Sheets, Google Drive, PDF/CSV generator, Audit Trail, Notifikasi, dan Time-Driven Trigger).
- [appsscript.json](file:///c:/Users/User/kas_kelas_osis/appsscript.json) — Manifest Apps Script (zona waktu `Asia/Jakarta`, runtime `V8`, OAuth scopes eksplisit, dan konfigurasi Web App).
- [index.html](file:///c:/Users/User/kas_kelas_osis/index.html) — Frontend Web single-file modern (Tailwind CSS + JavaScript) yang langsung terhubung ke URL `/exec` REST API menggunakan `fetch` (request `POST` memakai `Content-Type: text/plain;charset=utf-8` agar bebas CORS preflight).

### Cara Menjalankan Frontend (`index.html`)

1. Buka [index.html](file:///c:/Users/User/kas_kelas_osis/index.html) di browser atau deploy sebagai static site (GitHub Pages / Vercel / Netlify).
2. Di halaman Login, klik **Konfigurasi URL REST API (/exec)**, masukkan URL deployment Web App Google Apps Script Anda yang berakhiran `/exec`, lalu klik **Simpan URL** dan **Uji Koneksi** *(atau isi langsung konstanta `DEFAULT_API_URL` di dalam `<script>` pada `index.html`)*.
3. Login menggunakan akun yang sudah dibuat melalui `createInitialSuperAdmin()` atau oleh Super Admin.
4. Fitur tersedia otomatis sesuai peran workspace: Dashboard Ringkasan Saldo & Grafik Arus Kas, Buku Kas Terbuka + Preview Struk (Zoom/Putar), Catat Transaksi & Upload Nota Base64 (dengan kompresi gambar otomatis), Approval Pengeluaran berjenjang, Tagihan & Iuran (verifikasi non-tunai, checklist tunai massal, unggah bukti, kuitansi digital PDF), Pos Anggaran & Tutup Buku Bulanan, Audit Log, dan Notifikasi.

## Langkah Setup & Deployment

1. Buat Google Spreadsheet baru (atau gunakan yang sudah ada).
2. Buka **Extensions → Apps Script**.
3. Tampilkan file manifest (`Project Settings → Show "appsscript.json" manifest file in editor`).
4. Salin isi `appsscript.json` dan `Code.gs` ke proyek Apps Script Anda.
5. *(Opsional jika standalone script)* Tambahkan **Script Properties** di **Project Settings → Script Properties**:
   - `SPREADSHEET_ID` — ID Spreadsheet target (kosongkan bila script terikat langsung pada Spreadsheet).
   - `DRIVE_ROOT_FOLDER_ID` — ID folder root Drive (otomatis dibuat folder `KasKelasOSIS_Storage` bila kosong).
   - `SETUP_KEY` — Kunci opsional jika ingin memanggil endpoint `POST system.setup`.
   - `INITIAL_ADMIN_NAME`, `INITIAL_ADMIN_EMAIL_NIS`, `INITIAL_ADMIN_PASSWORD`, `INITIAL_ADMIN_EMAIL` *(opsional)*, `INITIAL_ADMIN_PHONE` *(opsional)* — untuk membuat akun Super Admin awal tanpa menaruh password di kode sumber.
6. Jalankan fungsi **`setupSystem()`** sekali dari editor GAS dan berikan izin akses (OAuth).
7. Jalankan fungsi **`createInitialSuperAdmin()`** dari editor GAS untuk membuat akun `SUPER_ADMIN` pertama.
8. *(Opsional)* Jalankan **`setupDailyReminderTrigger()`** untuk memasang pengingat harian otomatis tagihan **H-1** dan **jatuh tempo (H-0)** pukul **07:00 WIB**.
9. Klik **Deploy → New deployment → Web app**:
   - **Execute as**: `Me` (`USER_DEPLOYING`)
   - **Who has access**: `Anyone` (`ANYONE_ANONYMOUS`)
10. Gunakan URL Web App (`/exec`) sebagai base URL pada aplikasi Web Dashboard dan Mobile (Flutter).

## Catatan Penting Integrasi REST API di GAS

- **Autentikasi Token**: Google Apps Script tidak meneruskan HTTP header kustom (seperti `Authorization`) ke `doGet`/`doPost`. Kirim token sesi melalui:
  - Query string `GET`: `?action=auth.me&token=<TOKEN>`
  - JSON body `POST`: `{ "action": "transactions.create_expense", "token": "<TOKEN>", ... }`
- **Menghindari CORS Preflight (Browser)**: Untuk klien Web (React/Next.js), kirim `POST` menggunakan `Content-Type: text/plain;charset=utf-8` dengan body string JSON. Backend tetap mendukung `application/json` dan `application/x-www-form-urlencoded`.
- **Status HTTP**: Karena `ContentService` GAS selalu mengembalikan HTTP status `200`, kode status semantik (`200`, `201`, `400`, `401`, `403`, `404`, `405`, `409`, `413`, `423`, `500`) tersedia pada field `status` di JSON respons.

## Struktur Sheet Database

Sesuai rancangan blueprint (entitas utama + tabel pendukung):

| Sheet | Fungsi |
| :--- | :--- |
| `users` | Akun pengguna (`id`, `name`, `email_nis`, `password_hash`, `role`, `phone`, `email`, `nis`, `is_active`, ...) |
| `workspaces` | Kelas / Divisi/Event OSIS (`id`, `name`, `type`, `academic_year`, `approval_threshold`, ...) |
| `workspace_members` | Relasi anggota & peran per workspace (`TREASURER`, `ADVISOR`, `MEMBER`) |
| `budgets` | Pos anggaran / kegiatan OSIS (`id`, `workspace_id`, `title`, `allocated_amount`, `status`, ...) |
| `invoices` | Tagihan iuran (`UNPAID`, `PENDING`, `PAID`, `REJECTED`, bukti bayar, kuitansi digital) |
| `transactions` | Buku kas (`IN`/`OUT`, `APPROVED`/`PENDING_APPROVAL`/`REJECTED`, `receipt_url`, `is_locked`, soft delete) |
| `audit_logs` | Audit Trail seluruh aksi penting (`user_id`, `action`, `target_table`, `target_id`, `changes_json`, `created_at`) |
| `academic_years` | Master tahun ajaran |
| `sessions` | Token sesi login (disimpan dalam bentuk SHA-256 hash) |
| `notifications` | Notifikasi real-time (tagihan baru, H-1/H-0, verifikasi/tolak, approval, tutup buku) |
| `period_closures` | Arsip tutup buku bulanan (saldo awal/masuk/keluar/akhir, tunggakan, URL PDF) |
| `settings` | Pengaturan global sekolah & ambang batas approval default (`50000`) |

## Ringkasan Endpoint REST API

### Sistem & Autentikasi
- `GET health` — Cek status server & daftar kategori pengeluaran default.
- `POST system.setup` — Inisialisasi ulang skema DB (khusus `SUPER_ADMIN` atau `setup_key`).
- `POST auth.login` — Login menggunakan `email_nis` dan `password`.
- `POST auth.logout` — Revoke token sesi saat ini.
- `GET auth.me` — Profil user login, daftar workspace & peran, jumlah notifikasi belum dibaca.
- `POST auth.change_password` — Ganti password.
- `POST auth.register` — Registrasi akun (default hanya `SUPER_ADMIN`, dikontrol setting `allow_self_register`).

### Master Data, Users & Workspace
- `GET settings.get` / `POST settings.update`
- `GET academic_years.list` / `POST academic_years.create` / `POST academic_years.update` / `POST academic_years.delete`
- `GET users.list` / `GET users.get` / `POST users.create` / `POST users.update` / `POST users.delete`
- `POST users.import` — Import massal siswa dari array JSON `rows` atau `csv_content`.
- `GET workspaces.list` / `GET workspaces.get` / `POST workspaces.create` / `POST workspaces.update` / `POST workspaces.delete` / `POST reset_workspace` *(khusus `SUPER_ADMIN`, mengosongkan transaksi, tagihan, dan tutup buku workspace aktif tanpa menghapus akun user)*
- `GET workspace_members.list` / `POST workspace_members.add` / `POST workspace_members.create_user` *(buat user baru sekaligus masukkan ke workspace aktif dengan role `TREASURER`/`ADVISOR`/`MEMBER`)* / `POST workspace_members.update` / `POST workspace_members.remove`

### Pos Anggaran (`budgets`) & Tagihan (`invoices`)
- `GET budgets.list` / `GET budgets.get` / `POST budgets.create` / `POST budgets.update` / `POST budgets.delete`
- `GET invoices.list` / `GET invoices.get` / `GET invoices.my_summary`
- `POST invoices.create_bulk` — Generate tagihan massal otomatis + dukungan `overrides` keringanan/beasiswa.
- `POST invoices.update` / `POST invoices.delete`
- `POST invoices.upload_proof` — Unggah bukti bayar Transfer/QRIS (`proof_base64` atau `proof_url`).
- `POST invoices.verify` — Verifikasi non-tunai (`APPROVE` → lunas + transaksi `IN` + kuitansi PDF; `REJECT` → alasan).
- `POST invoices.pay_cash_bulk` — Checklist massal pembayaran tunai Bendahara.
- `GET invoices.receipt` — Kuitansi digital otomatis (tambahkan `generate_pdf=true` untuk PDF di Drive).
- `POST invoices.remind_unpaid` — Kirim Auto-Reminder massal ke tagihan `UNPAID`/`REJECTED`.

### Buku Kas (`transactions`), Dashboard, Laporan & Notifikasi
- `GET transactions.list` / `GET transactions.get` / `GET transactions.ledger` (Open Ledger + running balance)
- `POST transactions.create_income` — Catat pemasukan manual.
- `POST transactions.create_expense` — Wajib bukti foto nota; otomatis `APPROVED` bila `<= threshold`, `PENDING_APPROVAL` bila `> threshold`.
- `POST transactions.approve` — Approval pengeluaran oleh `ADVISOR` / `SUPER_ADMIN` (`APPROVE` / `REJECT`).
- `POST transactions.update` / `POST transactions.delete` (diblokir bila periode sudah ditutup buku).
- `POST files.upload` — Helper unggah base64 ke Google Drive.
- `GET dashboard.summary` — Kartu metrik, Cash Flow bulanan, perbandingan pos anggaran, pengeluaran per kategori.
- `GET dashboard.aggregate` — Agregat seluruh kelas/OSIS khusus `SUPER_ADMIN`.
- `GET audit_logs.list` — Log audit terfilter & terpaginasi.
- `GET notifications.list` / `POST notifications.mark_read`
- `GET periods.list` / `POST periods.close` — Tutup buku bulanan, kunci transaksi, generate PDF bulanan + thumbnail struk + umumkan.
- `GET reports.export_pdf` — Unduh/buat laporan PDF bulanan.
- `GET reports.export_csv` — Ekspor CSV (`type`: `transactions`, `invoices`, `unpaid`; opsi `save_to_drive=true`).

## Contoh Payload Penting

### 1. Catat Pengeluaran (Mode Cepat Mobile)
```json
{
  "action": "transactions.create_expense",
  "token": "<TOKEN>",
  "workspace_id": "WS-261219-XXXX",
  "budget_id": "BDG-261219-XXXX",
  "category": "Konsumsi",
  "amount": 75000,
  "description": "Snack panitia rapat OSIS",
  "transaction_date": "2026-12-19",
  "receipt_base64": "data:image/jpeg;base64,/9j/4AAQ...",
  "receipt_file_name": "nota_snack.jpg"
}
```
> Karena `75000 > 50000`, status otomatis menjadi `PENDING_APPROVAL` dan notifikasi dikirim ke Pembina/Wali Kelas.

### 2. Generate Tagihan Rutin dengan Keringanan
```json
{
  "action": "invoices.create_bulk",
  "token": "<TOKEN>",
  "workspace_id": "WS-261219-XXXX",
  "title": "Kas Minggu Ke-3 Desember",
  "billing_type": "WEEKLY",
  "amount": 5000,
  "due_date": "2026-12-26",
  "overrides": [
    { "user_id": "USR-261219-ABCD", "amount": 2500, "discount_note": "Keringanan 50%" }
  ]
}
```
