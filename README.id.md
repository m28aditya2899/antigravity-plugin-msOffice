<div align="center">
  <img src="apps/addin/public/assets/antigravity-icon-80.png" alt="Antigravity for Microsoft Office" width="76" height="76" />
  <h1>Antigravity for Microsoft Office</h1>
  <p>
    <a href="README.md">English</a> &nbsp;|&nbsp; <strong>Bahasa Indonesia</strong>
  </p>
  <p>
    Add-in asisten AI untuk <strong>Microsoft Word, Excel, dan PowerPoint</strong> di Windows Desktop<br />
    yang terhubung langsung ke <strong>langganan Google resmi via Antigravity</strong>, tanpa API Key terpisah.
  </p>
  <p>
    <img src="https://img.shields.io/badge/version-v1.0.0-6378ff?style=flat-square" alt="Version v1.0.0" />
    <img src="https://img.shields.io/badge/platform-Windows%2010%2F11-0ea5e9?style=flat-square" alt="Windows 10/11" />
    <img src="https://img.shields.io/badge/hosts-Word%20%C2%B7%20Excel%20%C2%B7%20PowerPoint-38bdf8?style=flat-square" alt="Word Excel PowerPoint" />
    <img src="https://img.shields.io/badge/bahasa-EN%20%C2%B7%20ID-4c5be6?style=flat-square" alt="Bahasa EN dan ID" />
    <img src="https://img.shields.io/badge/license-MIT-8b5cf6?style=flat-square" alt="MIT License" />
  </p>
</div>

---

## Fitur Utama

- **Login Langganan Google Resmi (`agy`)**: Memakai sesi akun Google Antigravity Anda untuk mengakses model, informasi kuota, dan tingkat penalaran (`Low` sampai `Extra`) tanpa API Key tambahan.
- **Kontrol Dokumen Penuh di Office**: Antigravity menerapkan perubahan nyata langsung ke file yang sedang dibuka:
  - **Excel**: Baca seluruh sheet/workbook, tulis nilai dan rumus sekaligus, buat atau kelola sheet, atur format sel & border, buat tabel & grafik, urutkan/hapus range, dan terapkan *conditional formatting*.
  - **Word**: Baca isi dokumen, tulis ulang atau sisipkan teks/HTML dan tabel, cari & ganti teks, *Track Changes*, tambah komentar review, serta atur header/footer.
  - **PowerPoint**: Buat dan susun slide baru, edit judul & isi banyak slide sekaligus, tulis *speaker notes*, serta tambah/ubah shape dan tabel.
- **Edit Langsung, Pratinjau & Urungkan 1 Klik**: Mendukung penerapan langsung, *Track Changes* di Word, atau pratinjau sebelum diterapkan, lengkap dengan tombol **Urungkan** 1 klik.
- **Hub Lintas File (Cross-Office Hub)**: Hubungkan file Excel, Word, dan PowerPoint yang terbuka secara bersamaan, misalnya mengolah data Excel langsung menjadi laporan Word atau presentasi PowerPoint.
- **Aplikasi Desktop Windows Tanpa Jendela Tambahan (`AntigravityOffice.exe`)**:
  - Antarmuka gelap bergaya **Windows 11** dengan indikator status langsung, dialog akun Google di dalam aplikasi, dan **pengatur bahasa EN / ID**.
  - Berjalan senyap di System Tray saat latar belakang aktif tanpa membuka jendela hitam/CMD di layar.
  - Mendukung **Bahasa Inggris (default)** dan **Bahasa Indonesia** yang tersinkronisasi otomatis antara installer, aplikasi desktop, dan panel Office.

## Arsitektur Sistem

```mermaid
flowchart LR
  Office["Word / Excel / PowerPoint<br/>(Panel Task Pane Office)"] <-->|"WSS / HTTPS Lokal (127.0.0.1:3791)<br/>Origin + Token Pairing"| Bridge["Local Bridge Server<br/>(@antigravity-office/bridge)"]
  Bridge <-->|"Hub Lintas File<br/>Konteks & Aksi Jarak Jauh"| Hub["OfficeHub<br/>(Sinkronisasi Langsung)"]
  Bridge <-->|"JSON-RPC 2.0 stdio<br/>(Sandbox Khusus Office)"| Agy["Google Antigravity CLI<br/>(agy acp)"]
  Tray["AntigravityOffice.exe<br/>(Aplikasi Desktop + System Tray)"] -->|"Siklus Hidup Latar<br/>(Tanpa Jendela Konsol)"| Bridge
```

## Prasyarat

1. **Windows 10 / Windows 11 (64-bit)** dengan Microsoft WebView2 Runtime.
2. **Microsoft Word, Excel, dan/atau PowerPoint Desktop** (Microsoft 365 atau Office 2021+).
3. **Aplikasi Google Antigravity (`agy`)** terpasang di komputer (`%LOCALAPPDATA%\agy\bin\agy.exe` atau di `PATH`).

> Menggunakan **Installer Windows** tidak memerlukan instalasi **Node.js**. Mesin layanan latar (`AntigravityBridge.exe`) sudah tertanam mandiri di dalam aplikasi. Node.js 22+ hanya diperlukan jika Anda menjalankan atau membangun langsung dari source code.

## Instalasi Cepat di Windows (1 Klik)

### Opsi 1: Unduh Installer Windows (Direkomendasikan)

1. Unduh **`AntigravityOfficeSetup-1.1.0.exe`** dari [**GitHub Releases Terbaru**](https://github.com/m28aditya2899/antigravity-plugin-msOffice/releases/latest).
2. Jalankan installer, pilih bahasa (**EN** atau **ID**), lalu klik **Pasang Sekarang** / **Install Now** (tanpa perlu hak Administrator).
3. Buka Word, Excel, atau PowerPoint, masuk ke tab **Home**, lalu klik tombol **Antigravity**.
4. **Pembaruan Aplikasi**: Gunakan tombol **Cek Pembaruan** / **Check for Updates** di aplikasi desktop (atau System Tray), atau aktifkan opsi **Pembaruan otomatis** / **Automatic updates** (opsional) untuk mengunduh dan memasang versi terbaru secara otomatis.

### Opsi 2: Instalasi dari Source Code

```powershell
git clone https://github.com/m28aditya2899/antigravity-plugin-msOffice.git
cd antigravity-plugin-msOffice
.\install-antigravity-office.bat
```

Skrip [`install-antigravity-office.bat`](install-antigravity-office.bat) memeriksa Node.js dan `agy`, memasang dependensi workspace, membangun paket, menyiapkan sertifikat lokal di `CurrentUser\Root`, membangun add-in Office COM + WebView2 (`AntigravityOfficeComAddin.dll`) untuk Word, Excel, dan PowerPoint serta mendaftarkannya per-user di `HKCU`, mengompilasi [`AntigravityOffice.exe`](apps/tray-win/AntigravityOffice.cs), membuat shortcut Start Menu, dan menyalakan layanan latar.

## Cara Menggunakan

1. **Pastikan Layanan Aktif**: Pastikan **Antigravity for Office** berjalan di System Tray (atau buka dari Start Menu) dengan status **Aktif** / **Active**.
2. **Masuk Akun Google**: Klik **Login Akun Google** / **Sign in to Google** di aplikasi desktop (atau lewat menu System Tray) lalu selesaikan login di browser.
3. **Buka di Microsoft Office**:
   - Buka **Word**, **Excel**, atau **PowerPoint**.
   - Klik tombol **Antigravity** langsung di tab **Home** Ribbon (otomatis tampil permanen tanpa lewat Developer Add-ins).
4. **Ganti Bahasa Kapan Saja (`EN` / `ID`)**: Klik tombol **`EN` / `ID`** di bar bawah panel chat Office, di bagian atas aplikasi desktop, di menu System Tray, atau di installer. Default awal memakai Bahasa Inggris.
5. **Hubungkan Antar File**:
   - Buka dua atau lebih file Office dan nyalakan panel Antigravity di masing-masing file.
   - Klik ikon tautan di bar bawah chat untuk menyambungkan file dan memberi perintah lintas dokumen.

## Pengembangan & Pengujian

```powershell
# Pasang dependensi monorepo
npm install

# Bangun shared, bridge, dan antarmuka add-in
npm run build

# Pemeriksaan tipe TypeScript seluruh workspace
npm run typecheck

# Jalankan seluruh unit & integration test (Vitest)
npm run test

# Bangun executable bridge mandiri (AntigravityBridge.exe via Node.js SEA)
npm run build:sea

# Kompilasi ulang Aplikasi Desktop Windows (.NET Framework csc.exe)
powershell -NoProfile -ExecutionPolicy Bypass -File .\apps\tray-win\build-tray.ps1

# Bangun single-file Windows Installer (Output/AntigravityOfficeSetup-1.1.0.exe)
npm run build:installer
```

## Struktur Proyek

| Path | Deskripsi |
| :--- | :--- |
| [`packages/shared`](packages/shared) | Tipe protokol WebSocket/REST, skema aksi Office & Hub Lintas File, serta sanitasi XML. |
| [`apps/bridge`](apps/bridge) | Server HTTPS/WSS lokal (`127.0.0.1:3791` & `::1`), klien `agy acp`, `OfficeHub`, `SnapshotStore`, pengaturan bahasa, dan halaman `/auth-success`. |
| [`apps/addin`](apps/addin) | Antarmuka Task Pane Office (React 19 + Vite) dengan dukungan EN/ID, manifest Multi-Host (`manifest.xml`), ikon, serta adapter `Excel.run`, `Word.run`, dan `PowerPoint.run`. |
| [`apps/office-com`](apps/office-com) | Add-in COM Office per-user dengan host Microsoft Edge WebView2 (`Connect.cs`, `TaskPaneHost.cs`, `OfficeAutomationEngine.cs`) yang menampilkan tombol permanen **Antigravity** di tab **Home** Ribbon Word, Excel, dan PowerPoint. |
| [`apps/tray-win`](apps/tray-win) | Aplikasi desktop & System Tray Windows (`AntigravityOffice.cs`), installer/uninstaller GUI (`AntigravityOfficeInstaller.cs`, `build-installer.ps1`), `build-tray.ps1`, dan `setup-windows.ps1`. |
| [`README.md`](README.md) | Dokumentasi versi Bahasa Inggris (utama). |
| [`PRD.md`](PRD.md) | Dokumen spesifikasi produk & arsitektur lengkap. |
| [`CHANGELOG.md`](CHANGELOG.md) | Catatan perubahan tiap rilis. |

## Keamanan & Privasi

- **100% Loopback Lokal**: Bridge hanya mendengarkan `127.0.0.1` dan `::1` dengan TLS lokal, pemeriksaan `Origin` ketat, dan token *pairing* acak per instalasi.
- **Tanpa API Key & Tanpa Scraping**: Seluruh pemanggilan AI berjalan melalui sesi resmi `agy` milik pengguna.
- **Sandbox Khusus Office**: Sesi agen berjalan dengan `--sandbox --include-default-customizations=false` dan membungkus data dokumen dalam tag XML aman (`wrapUntrustedOfficeContext`).

## Pemecahan Masalah

| Gejala | Solusi |
| :--- | :--- |
| Add-in gagal memuat (`ADD-IN ERROR`) | Pastikan **Antigravity for Office** aktif di System Tray (**Aktif** / **Active**) dan port `3791` tidak diblokir. |
| Sertifikat HTTPS ditolak WebView2 Office | Jalankan ulang `powershell -ExecutionPolicy Bypass -File .\apps\tray-win\setup-windows.ps1 -ForceCert -StartTray`. |
| Ikon Ribbon Office masih menggunakan ikon lama | Tutup seluruh jendela Word/Excel/PowerPoint lalu buka kembali agar cache Ribbon dimuat ulang. |
| Status akun belum masuk | Klik **Login Akun Google** / **Sign in to Google** di aplikasi desktop **Antigravity for Office** lalu selesaikan masuk di browser. |

## Lisensi

Proyek ini dirilis di bawah lisensi [MIT](LICENSE).
