# Changelog

Semua perubahan penting pada proyek **Antigravity for Microsoft Office** dicatat dalam file ini.

Format mengacu pada [Keep a Changelog](https://keepachangelog.com/id/1.0.0/) dan menggunakan [Semantic Versioning](https://semver.org/).

## [1.1.0] - 2026-12-12

### Ditambahkan
- **Native Office COM Add-in + WebView2** (`apps/office-com` & `ComWebViewOfficeAdapter`): Tombol **Antigravity** menempel permanen di tab **Home** Ribbon pada Word, Excel, dan PowerPoint tanpa menu *Developer Add-ins*.
- **Centralized Versioning (`1.1.0`)**: Sinkronisasi versi terpusat dari root [`package.json`](package.json) via [`sync-version.mjs`](scripts/sync-version.mjs) dan pengecekan otomatis di CI (`npm run version:check`).
- **Auto-Update Opsional & Tombol Check for Updates**: Kartu pembaruan pada aplikasi desktop [`AntigravityOffice.cs`](apps/tray-win/AntigravityOffice.cs) dan menu System Tray dilengkapi verifikasi SHA-256 serta dukungan `--auto-update` pada installer.
- **Custom Install Folder & Node.js SEA**: Dukungan pemilihan lokasi instalasi khusus di [`AntigravityOfficeInstaller.cs`](apps/tray-win/AntigravityOfficeInstaller.cs) serta pembundelan engine mandiri `AntigravityBridge.exe` tanpa kewajiban instal Node.js.

### Diperbaiki
- Penonaktifan dialog konfirmasi `DisplayAlerts` dan `ScreenUpdating` selama eksekusi batch COM Excel, Word, dan PowerPoint agar aksi *merge cell* serta perubahan langsung tidak terhenti oleh popup Office.
- Penghapusan karakter `&` yang tertelan WinForms (`UseMnemonic = false`) dan penyempurnaan teks dwibahasa EN/ID.

## [1.0.0] - 2026-12-12

### Ditambahkan
- **Multi-Host Office Add-in** (`apps/addin`): Mendukung **Microsoft Word**, **Microsoft Excel**, dan **Microsoft PowerPoint** Desktop Windows dalam satu manifest (`Document`, `Workbook`, `Presentation`) lengkap dengan ikon Ribbon Antigravity.
- **Full Access Power Tools**:
  - **Excel**: pembacaan workbook/sheet otomatis, `excel_write_batch`, pembuatan/hapus sheet, format range & border, tabel, grafik, pengurutan, pembersihan range, dan *conditional formatting*.
  - **Word**: pembacaan dokumen aktif, penyuntingan teks/HTML, sisip tabel, *find & replace*, dukungan *Track Changes*, komentar review, dan header/footer.
  - **PowerPoint**: pembuatan slide, penyuntingan isi beberapa slide sekaligus, *speaker notes*, reorder, dan manajemen shape.
- **Mode Eksekusi Fleksibel**: Mendukung **Direct Apply** (default), **Preview Diff**, serta **1-klik Rollback** lewat `SnapshotStore`.
- **Cross-Office Hub** (`apps/bridge/src/hub.ts`): Menghubungkan beberapa file Word/Excel/PowerPoint yang terbuka secara *real-time*, menampilkan nama file asli, membaca konteks antar file, mengeksekusi aksi lintas file, dan menampilkan banner aktivitas live di panel tujuan.
- **Sesi Langganan Google Resmi (`agy` CLI)**: Integrasi protokol JSON-RPC `agy acp --stdio --sandbox --include-default-customizations=false` (Office-Only Sandbox) dengan deteksi model, *reasoning effort*, kuota akun, dan tanpa API Key terpisah.
- **Native Windows GUI & System Tray** (`apps/tray-win/AntigravityOffice.cs`):
  - Aplikasi Control Panel bertema gelap Windows 11 tanpa jendela shell/CMD saat Windows login maupun saat login akun Google.
  - Menu System Tray gelap untuk menyalakan/mematikan layanan, muat ulang, toggle Auto-Start, dan keluar sepenuhnya.
  - Halaman konfirmasi login browser `GET /auth-success` bertema Antigravity pada Bridge lokal.
- **Installer & Setup Otomatis Windows**: [`install-antigravity-office.bat`](install-antigravity-office.bat), [`AntigravityOfficeInstaller.cs`](apps/tray-win/AntigravityOfficeInstaller.cs) + [`build-installer.ps1`](apps/tray-win/build-installer.ps1) (single-file GUI installer & uninstaller `Output/AntigravityOfficeSetup-1.0.0.exe`), serta [`setup-windows.ps1`](apps/tray-win/setup-windows.ps1) (2-tier Local CA + pendaftaran `HKCU\...\WEF\Developer` + shortcut Start Menu).
