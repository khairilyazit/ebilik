# e-Bilik — Sistem Tempahan Bilik Mesyuarat (Google Sheets Edition)

Sistem tempahan bilik mesyuarat dalaman yang menggunakan **Google Sheets** sebagai pangkalan data, **Google Apps Script** sebagai backend API, dan **`index.html`** sebagai frontend satu halaman (single-page) yang boleh dihoskan sendiri.

> **Nota:** Versi semasa ialah **Google Sheets Edition**. Fail `schema.sql` dan `index.html.bak` dalam repo adalah sisa versi lama Supabase dan tidak digunakan lagi.

---

## Ciri-ciri Utama

- **Tempahan bilik** — jadual garis masa harian, semakan konflik slot secara langsung, paparan bilik dan senarai tempahan.
- **Tempahan berulang** — khas untuk Pentadbir, sehingga **52 sesi** (had rentang 365 hari di frontend) dalam satu siri.
- **Aliran kelulusan** — tempahan pengguna biasa bermula sebagai `pending`; Pentadbir meluluskan (`confirmed`) atau menolak (`rejected`).
- **Peranan pengguna** — `user`, `admin`, `super_admin`; hanya `super_admin` boleh mengurus akaun Pentadbir.
- **Akaun & keselamatan** — pendaftaran kendiri dengan kelulusan admin, cipta akaun oleh admin dengan kata laluan sementara automatik (dihantar melalui e-mel dan wajib ditukar semasa log masuk pertama), log masuk berbilang peranti (maksimum 5 sesi, sah 7 hari), tukar kata laluan, dan reset kata laluan melalui kod e-mel 15 minit.
- **Akaun awam / belum aktif** — hanya melihat tempahan berstatus `confirmed` dalam julat paparan awam (dari awal bulan semasa hingga hujung bulan semasa atau 30 hari dari hari ini, mana yang lebih jauh); catatan tempahan dikosongkan.
- **Notifikasi e-mel automatik** melalui `MailApp` (lihat senarai di bawah).
- **Log audit** — 500 rekod terkini dipaparkan di Dashboard Pentadbir; rekod penuh disimpan dalam tab `AuditLog`.
- **Prestasi** — cache jadual per-permintaan, cache penanda inisialisasi helaian, penulisan pukal (batch), kiraan hash di luar kunci tulis, dan bacaan ekor log audit.

---

## Seni Bina

```text
index.html (frontend statik HTTPS)
        │  POST JSON { action, token, ... }
        ▼
Code.gs (Google Apps Script Web App API)
        ├──> Google Sheets (Rooms, Bookings, Users, AuditLog)
        └──> MailApp (notifikasi e-mel)
```

- **`index.html`** — aplikasi satu halaman menggunakan Tailwind CSS (terbina dalam fail), sprite ikon Lucide terbina dalam, dan fon Inter + Barlow Condensed terbina dalam (tiada CDN, berfungsi luar talian). Antara muka menggunakan identiti **Papan Lobi** (papan tanda enamel biru, plat pintu bilik dengan status semasa, jalur navigasi lobi). URL backend boleh ditetapkan melalui `DEFAULT_GAS_URL` atau butang **Sambung Sheet** di penjuru kanan atas (disimpan dalam `localStorage` pelayar).
- **`Code.gs`** (disimpan sebagai `code.gs` dalam repo GitHub) — API JSON Apps Script. Semua tindakan menggunakan `POST` dengan medan `action` dan `token`; `GET` menyediakan semakan kesihatan mudah.
- **Google Sheets** — empat tab dicipta automatik jika belum wujud: `Rooms`, `Bookings`, `Users`, `AuditLog`. Dua bilik contoh dicipta jika `Rooms` kosong.

### Skema Helaian

Jangan ubah susunan lajur secara manual:

| Tab | Lajur |
| --- | --- |
| `Rooms` | `id`, `name`, `location`, `capacity`, `status`, `facilities`, `created_at` |
| `Bookings` | `id`, `room_id`, `date`, `start_time`, `end_time`, `title`, `organizer`, `dept`, `attendees`, `notes`, `status`, `created_by`, `series_id`, `created_at` |
| `Users` | `id`, `name`, `email`, `password_hash`, `dept`, `role`, `status`, `token`, `token_expiry`, `created_at`, `must_change_password` |
| `AuditLog` | `id`, `timestamp`, `actor`, `action`, `booking_id`, `detail` |

> Lajur `must_change_password` (`'1'` = wajib tukar kata laluan) ditambah secara automatik pada hujung tab `Users` sedia ada apabila permintaan pertama selepas kemas kini dijalankan (semakan header berlaku setiap kali cache inisialisasi tamat tempoh). Data pengguna lama tidak terjejas dan dianggap tidak wajib tukar kata laluan.

---

## Pemasangan & Persediaan

### 1. Sediakan Google Sheet & Apps Script

1. Cipta Google Spreadsheet baharu (ini akan menjadi pangkalan data).
2. Dari Spreadsheet, buka **Extensions → Apps Script**.
3. Salin kandungan `Code.gs` ke dalam fail `Code.gs` projek Apps Script, kemudian simpan.
4. Di bahagian atas `Code.gs`, tukar `SUPER_ADMIN_EMAIL` kepada alamat e-mel sebenar Super Admin:

   ```js
   const SUPER_ADMIN_EMAIL = 'superadmin@example.com'; // ganti dengan e-mel anda
   ```

### 2. Cipta Super Admin pertama

1. Dalam editor Apps Script, pilih fungsi **`setupSuperAdmin`** dan klik **Run**.
2. Benarkan (Authorize) akses kepada Google Sheets dan penghantaran e-mel (`MailApp`).
3. Kata laluan sementara (12 aksara) akan dipaparkan dalam **Execution Log**. Simpan dan gunakan untuk log masuk pertama; aplikasi akan memaksa anda menukarnya sebelum boleh meneruskan.
4. (Disyorkan) Jalankan **`testEmailPermission`** untuk mengesahkan kebenaran e-mel dan melihat baki kuota harian MailApp.
5. Menjalankan `setupSuperAdmin` semula akan menetapkan semula kata laluan Super Admin dan mengaktifkan semula akaun tersebut.

> Semua tab helaian (`Rooms`, `Bookings`, `Users`, `AuditLog`) akan dicipta secara automatik pada permintaan pertama.

### 3. Deploy backend sebagai Web App

1. Dalam editor Apps Script, buka **Deploy → New deployment**.
2. Pilih jenis **Web app**.
3. Tetapkan:
   - **Execute as:** `Me` (pemilik projek)
   - **Who has access:** `Anyone`
4. Klik **Deploy**, benarkan akses, dan salin **Web app URL** yang berakhir dengan `/exec`.
5. Uji URL tersebut di pelayar; anda sepatutnya melihat respons JSON seperti `{"ok":true,"service":"e-Bilik Google Sheets API (Email Enabled)",...}`.

> Setiap kali `Code.gs` diubah, cipta deployment/versi baharu (**Manage deployments → Edit → Version: New version**) supaya perubahan berkuat kuasa pada URL `/exec`.

### 4. Tetapkan URL backend pada frontend

Pilih salah satu:

- **Kekal dalam fail:** dalam `index.html`, kemas kini nilai `DEFAULT_GAS_URL` kepada URL Web App anda (mesti bermula dengan `https://script.google.com/` dan berakhir dengan `/exec`).

  ```js
  const DEFAULT_GAS_URL = 'https://script.google.com/macros/s/<DEPLOYMENT_ID>/exec';
  ```

- **Melalui UI:** buka `index.html`, klik butang **Sambung Sheet** di penjuru kanan atas, dan tampal URL Web App. Nilai ini disimpan dalam `localStorage` pelayar dan mengatasi `DEFAULT_GAS_URL`.

### 5. Hoskan frontend

Hoskan `index.html` pada hos statik HTTPS (contoh: GitHub Pages, Cloudflare Pages, Netlify), kemudian buka pautan aplikasi dan log masuk sebagai Super Admin.

> Jika anda mengehoskan salinan sendiri, gunakan deployment Apps Script anda sendiri dan jangan kongsi akaun Super Admin.

---

## Peraturan & Peranan

### Waktu operasi dan peraturan tempahan

- Waktu operasi: **08:00 – 18:00** (zona waktu `Asia/Kuala_Lumpur`).
- Tarikh atau masa lampau tidak dibenarkan.
- Bilik mesti berstatus `active` (bukan `maintenance`).
- Kapasiti bilik: 2 – 200 orang; bilangan peserta tempahan mestilah antara 1 hingga kapasiti bilik.
- Tajuk, penganjur dan jabatan wajib diisi (tajuk ≤ 150 aksara, penganjur/jabatan ≤ 100 aksara, catatan ≤ 500 aksara).
- Slot bertindih bagi bilik dan tarikh yang sama ditolak (`23P01`); tempahan berstatus `rejected` tidak dianggap bertindih.
- Semakan konflik dan penulisan dibuat di bawah kunci skrip (`LockService`) untuk mengelakkan tempahan serentak pada slot yang sama.

### Peranan

| Peranan / Status | Kebolehan |
| --- | --- |
| Awam / akaun belum aktif | Lihat bilik dan tempahan `confirmed` dalam julat paparan awam sahaja (tanpa catatan). |
| `user` (aktif) | Lihat semua tempahan, buat tempahan (`pending`), batalkan tempahan sendiri yang belum berlalu, tukar kata laluan. |
| `admin` (aktif) | Semua di atas, tambah: lulus/tolak/batalkan tempahan, padam rekod tempahan, cipta siri tempahan berulang, urus bilik, urus akaun pengguna biasa. |
| `super_admin` (aktif) | Semua di atas, tambah: lantik/ubah peranan atau status Pentadbir. |

- Pendaftaran kendiri (`signup`) mencipta akaun berstatus `pending`; pentadbir perlu meluluskannya di **Dashboard Pentadbir → User**.
- Pentadbir boleh mencipta akaun pengguna terus dalam keadaan aktif melalui **Tambah User**. Kata laluan sementara (12 aksara) dijana automatik oleh pelayan, dihantar ke e-mel pengguna, dan pengguna **wajib menukarnya semasa log masuk pertama**. Akaun yang dicipta melalui pendaftaran kendiri tidak ditanda untuk pertukaran paksa.
- Semasa akaun ditanda `must_change_password`, backend menyekat semua tindakan tulis (tempahan, bilik, akaun, dll.) dengan kod `PASSWORD_CHANGE_REQUIRED`; hanya `getInitData`, `changePassword`, `logout`, dan aliran log masuk/reset dibenarkan.
- Pengguna tidak boleh mengubah peranan atau status akaun sendiri.

---

## Notifikasi E-mel

Semua e-mel dihantar melalui `MailApp` **selepas kunci tulis Google Sheets dilepaskan** supaya transaksi tidak terganggu. Alamat placeholder `admin@ebilik.my` dikecualikan daripada penghantaran.

| Peristiwa | Penerima |
| --- | --- |
| Pengguna biasa membuat tempahan baharu | Semua Admin & Super Admin aktif |
| Tempahan disahkan (`confirmed`) | Pemohon |
| Tempahan ditolak (`pending → rejected`) atau dibatalkan oleh pentadbir (`confirmed → rejected`) | Pemohon |
| Siri tempahan berulang dicipta (admin) | Pemohon (ringkasan tarikh) |
| Siri tempahan dibatalkan oleh pentadbir | Pemohon (ringkasan tarikh dibatalkan) |
| Pendaftaran kendiri akaun baharu | Semua Admin & Super Admin aktif |
| Akaun dicipta oleh pentadbir | Pengguna baharu (termasuk kata laluan sementara & arahan tukar semasa log masuk pertama) |
| Akaun `pending` diluluskan & diaktifkan | Pengguna |
| Lupa kata laluan | Pemohon (kod 8 aksara, sah 15 minit) |

- Kuota harian MailApp dibaca sekali bagi setiap permintaan dan ditolak secara setempat mengikut bilangan penerima.
- Jika kuota habis atau penghantaran gagal, tindakan `EMAIL_SKIPPED` / `EMAIL_ERROR` direkodkan dalam tab `AuditLog`.

---

## Keselamatan

- **Kata laluan:** hash `v2$1000$salt$hash` menggunakan SHA-256 bergaram, 1,000 iterasi (`HASH_ITERATIONS`). Hash versi lama (`LEGACY_PASSWORD_SALT`) masih disahkan dan dinaik taraf secara automatik kepada `v2` semasa log masuk berjaya.
- **Sesi:** token sesi rawak (UUID) disimpan dalam `localStorage` pelayar; hanya hash SHA-256 token disimpan dalam lajur `token` (maksimum 5 sesi aktif, tamat tempoh 7 hari).
- **Had cubaan (`CacheService`):** log masuk (10 cubaan / 15 minit), tukar kata laluan (5 cubaan / 15 minit), reset kata laluan (5 cubaan / 15 minit), permintaan reset (1 / 15 minit), pendaftaran (30 / jam).
- **Reset kata laluan:** kod 8 aksara disimpan sebagai hash dalam cache selama 15 minit dan dipadam selepas digunakan.
- **Kata laluan sementara:** akaun yang dicipta oleh pentadbir (dan akaun Super Admin daripada `setupSuperAdmin`) menggunakan kata laluan sementara rawak 12 aksara. Kata laluan sementara dihantar sekali melalui e-mel kepada pengguna bagi akaun ciptaan pentadbir, dan pengguna wajib menukarnya semasa log masuk pertama; akaun lain tidak pernah menerima kata laluan melalui e-mel.
- **Pertukaran paksa:** penanda `must_change_password` dikosongkan selepas `changePassword` atau `resetPassword` berjaya (kata laluan baharu juga mestilah berbeza daripada kata laluan semasa). Semasa penanda aktif, frontend membuka modal tukar kata laluan secara paksa (butang Batal bertukar menjadi Log Keluar dan kekunci Escape diabaikan) dan backend menolak tindakan tulis dengan `PASSWORD_CHANGE_REQUIRED`.
- Semua input teks yang ditulis ke helaian dilindungi daripada ditafsir sebagai formula (`cellText_`), dan kandungan e-mel HTML di-escape.

---

## Prestasi & Debug

Penambahbaikan prestasi utama:

- Cache jadual per-permintaan (`readTable_`) dengan pembatalan cache automatik selepas penulisan; bacaan `fresh` digunakan untuk semakan keselamatan di dalam kunci.
- Cache penanda helaian sudah wujud dan sepadan dengan skema (`CacheService`, 6 jam) untuk mengelak semakan empat tab pada setiap permintaan; jika lajur baharu belum wujud, header dikemas kini secara automatik di bawah kunci.
- Pengesahan & hash kata laluan (termasuk naik taraf hash legacy) berlaku **di luar kunci tulis**.
- Penulisan sel yang bersebelahan digabungkan menjadi satu julat (`updateRowCells_`); batal/padam siri tempahan menggunakan tulisan pukal dan satu `deleteRows`.
- Log audit untuk Dashboard Pentadbir hanya membaca 500 baris terakhir.
- Senarai e-mel admin dikongsi melalui satu helper (`getAdminNotificationEmails_`).

Alat debug:

- Dalam `Code.gs`, tetapkan `PERF_DEBUG = true` untuk merekod masa `[perf]` dalam Execution Log (biarkan `false` di produksi).
- Jalankan fungsi **`benchmark`** dari editor Apps Script untuk mengukur masa bacaan jadual, hash/verify v2 & legacy, `updateRowCells_`, append, operasi pukal 52 baris, dan saiz payload `getInitData`. Fungsi ini menggunakan helaian sementara dan tidak mengubah data sebenar.
- Pada URL frontend, tambah `?debug=1` untuk log masa `gsCall`, `refreshData`, `renderAll`, `renderIcons`, dan `checkLiveConflict` di konsol pelayar.

---

## Struktur Fail

| Fail | Keterangan |
| --- | --- |
| `Code.gs` (`code.gs` dalam repo) | Backend Google Apps Script: API, pengesahan, tempahan, akaun, e-mel, audit, benchmark. |
| `index.html` | Frontend satu halaman untuk pengguna, tetamu dan Dashboard Pentadbir. |
| `README.md` | Dokumentasi ini. |
| `schema.sql` | Legasi versi Supabase (tidak digunakan). |
| `index.html.bak` | Sandaran legasi frontend Supabase (tidak digunakan). |

---

## Penyelesaian Masalah

| Masalah | Penyelesaian |
| --- | --- |
| "Sambungan Google Sheets belum ditetapkan" | Klik **Sambung Sheet** dan masukkan URL Web App `/exec`, atau kemas kini `DEFAULT_GAS_URL` dalam `index.html`. |
| "Gagal menghubungi Web App Google Sheets" | Pastikan deployment Web App mempunyai akses **Anyone**, URL berakhir dengan `/exec`, dan deployment terkini digunakan. |
| Perubahan `Code.gs` tidak berkesan | Cipta versi baharu dalam **Manage deployments** (atau deploy semula) supaya URL `/exec` menggunakan kod terkini. |
| E-mel tidak dihantar | Jalankan `testEmailPermission`, semak baki kuota MailApp, dan semak `AuditLog` untuk `EMAIL_SKIPPED` / `EMAIL_ERROR`. Pastikan penerima bukan `admin@ebilik.my`. |
| Lupa kata laluan Super Admin | Kemas kini `SUPER_ADMIN_EMAIL`, jalankan semula `setupSuperAdmin`, dan semak kata laluan sementara dalam Execution Log (wajib ditukar semasa log masuk pertama). |
| Tab helaian tidak dicipta semula / lajur baharu tiada | Penanda inisialisasi dicache selama 6 jam; tunggu cache tamat, kosongkan cache skrip, atau cipta/baiki tab mengikut skema di atas. |
| Tempahan ditolak `23P01` | Slot bertindih dengan tempahan aktif lain bagi bilik dan tarikh yang sama. Pilih masa lain atau batalkan tempahan bertindih terlebih dahulu. |
