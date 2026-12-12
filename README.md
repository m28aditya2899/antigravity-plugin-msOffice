<div align="center">
  <img src="apps/addin/public/assets/antigravity-icon-80.png" alt="Antigravity for Microsoft Office" width="76" height="76" />
  <h1>Antigravity for Microsoft Office</h1>
  <p>
    Add-in resmi berbasis AI untuk <strong>Microsoft Word, Excel, dan PowerPoint</strong> di Windows Desktop<br />
    yang terhubung langsung ke <strong>sesi langganan Google resmi (<code>agy</code> CLI)</strong> — tanpa API Key Gemini terpisah dan tanpa <em>scraping</em> cookie.
  </p>
  <p>
    <img src="https://img.shields.io/badge/version-v1.0.0-6378ff?style=flat-square" alt="Version v1.0.0" />
    <img src="https://img.shields.io/badge/platform-Windows%2010%2F11-0ea5e9?style=flat-square" alt="Windows 10/11" />
    <img src="https://img.shields.io/badge/hosts-Word%20%C2%B7%20Excel%20%C2%B7%20PowerPoint-38bdf8?style=flat-square" alt="Word Excel PowerPoint" />
    <img src="https://img.shields.io/badge/node-%3E%3D22.0.0-22c55e?style=flat-square" alt="Node.js 22+" />
    <img src="https://img.shields.io/badge/license-MIT-8b5cf6?style=flat-square" alt="MIT License" />
  </p>
</div>

---

## Fitur Utama

- **Autentikasi Langganan Google Resmi (`agy` CLI)** — Menggunakan sesi akun Google resmi Anda (`agy acp` & `agy login`), langsung membaca model, tingkat kuota, dan *reasoning effort* (`Low` – `Extra`) tanpa perlu membuat API Key.
- **Full Access Power Tools di Office** — AI langsung mengeksekusi perubahan nyata di dokumen aktif:
  - **Excel**: baca seluruh sheet/workbook, tulis nilai & rumus batch, buat sheet baru, format sel/border, buat tabel/chart, sort/clear/hapus, hingga *conditional formatting*.
  - **Word**: baca struktur dokumen, edit/ganti paragraf & HTML, sisipkan tabel, *find & replace*, *Track Changes*, komentar review, dan header/footer.
  - **PowerPoint**: buat slide baru, edit judul & isi banyak slide sekaligus, atur *speaker notes*, reorder, dan tambah/hapus shape.
- **Direct Apply + Preview Diff + Rollback** — Mendukung eksekusi langsung (*Direct Apply*) atau peninjauan perubahan (*Preview Diff*), lengkap dengan tombol **Undo / Rollback** 1 klik.
- **Cross-Office Hub (Lintas File)** — Hubungkan file Excel, Word, dan PowerPoint yang sedang terbuka secara *real-time*. Misalnya: analisis data dari workbook Excel untuk langsung menulis laporan di Word atau menyusun deck presentasi di PowerPoint, dengan banner aktivitas live pada file tujuan.
- **Aplikasi Desktop GUI & System Tray Native (`AntigravityOffice.exe`)**:
  - Tampilan **Windows 11 Dark Fluent** modern dengan bahasa umum yang ramah pengguna.
  - Berjalan senyap di System Tray dan saat **Windows Startup tanpa memunculkan jendela CMD/terminal**.
  - Alur **Login Akun Google** & **Ganti/Keluar Akun** berjalan penuh di dalam aplikasi GUI dan browser, diakhiri halaman konfirmasi `https://localhost:3791/auth-success`.

## Arsitektur Sistem

```mermaid
flowchart LR
  Office["Word / Excel / PowerPoint<br/>(Office.js Task Pane)"] <-->|"WSS / HTTPS (127.0.0.1:3791)<br/>Origin + Pairing Token"| Bridge["Local Bridge Server<br/>(@antigravity-office/bridge)"]
  Bridge <-->|"Cross-Office Hub<br/>Context & Remote Actions"| Hub["OfficeHub<br/>(Live Peer Sync)"]
  Bridge <-->|"JSON-RPC 2.0 stdio<br/>(Office-Only Sandbox)"| Agy["Google Antigravity CLI<br/>(agy acp)"]
  Tray["AntigravityOffice.exe<br/>(WinForms GUI + System Tray)"] -->|"Kelola Siklus Hidup<br/>(CreateNoWindow)"| Bridge
```

## Prasyarat

1. **Windows 10 / Windows 11 (64-bit)** dengan Microsoft WebView2 Runtime.
2. **Microsoft Word, Excel, dan/atau PowerPoint Desktop** (Microsoft 365 atau Office 2021+).
3. **Node.js 22+ LTS**.
4. **Google Antigravity CLI (`agy`)** terpasang di sistem (`%LOCALAPPDATA%\agy\bin\agy.exe` atau di `PATH`).

## Instalasi Cepat (1 Klik di Windows)

### Opsi 1 — Unduh Installer Windows (Direkomendasikan)

1. Unduh **`AntigravityOfficeSetup-1.0.0.exe`** dari halaman [**GitHub Releases Terbaru**](https://github.com/m28aditya2899/antigravity-plugin-msOffice/releases/latest).
2. Jalankan installer tersebut, lalu klik **Pasang Sekarang** (tanpa perlu hak Administrator).
3. Selesai — buka Word, Excel, atau PowerPoint untuk langsung memakai Add-in.

### Opsi 2 — Instalasi dari Source Code

```powershell
git clone https://github.com/m28aditya2899/antigravity-plugin-msOffice.git
cd antigravity-plugin-msOffice
.\install-antigravity-office.bat
```

Skrip [`install-antigravity-office.bat`](install-antigravity-office.bat) akan otomatis:
1. Memeriksa Node.js & `agy` CLI.
2. Memasang dependensi workspace (`npm install`) dan membangun paket (`npm run build`).
3. Menyiapkan sertifikat HTTPS lokal 2-tier terpercaya (`Antigravity Office Local CA`) di Windows `CurrentUser\Root` agar WebView2 Office menerima `https://localhost:3791`.
4. Mendaftarkan manifest Add-in Multi-Host di `HKCU:\Software\Microsoft\Office\16.0\WEF\Developer` tanpa memerlukan hak Administrator.
5. Mengompilasi [`AntigravityOffice.exe`](apps/tray-win/AntigravityOffice.cs), membuat shortcut Start Menu **`Antigravity for Office`**, mengaktifkan *Auto-Start* senyap di System Tray, dan menjalankannya di latar belakang.

## Cara Menggunakan

1. **Jalankan Layanan**: Pastikan ikon bintang Antigravity aktif di System Tray (atau buka **Antigravity for Office** dari Start Menu) dengan status **Siap digunakan di Office**.
2. **Login Akun Google**: Jika belum masuk, klik **Login Akun Google** di Control Panel (atau lewat menu klik kanan ikon System Tray) dan selesaikan login di browser yang terbuka otomatis.
3. **Buka di Microsoft Office**:
   - Buka **Word**, **Excel**, atau **PowerPoint**.
   - Klik tombol **Antigravity** di tab **Home** Ribbon *(atau buka **Insert → My Add-ins → Developer Add-ins → Antigravity AI for Office**)*.
4. **Hubungkan Antar File (Cross-Office Hub)**:
   - Buka dua atau lebih file Office beserta panel Antigravity-nya (mis. file Excel + file Word).
   - Klik ikon tautan (**`Hub`**) di bar bawah chat untuk menyambungkan dokumen sumber/tujuan dan beri perintah lintas file secara langsung.

## Pengembangan & Pengujian

```powershell
# Pasang dependensi monorepo
npm install

# Bangun shared, bridge, dan addin UI
npm run build

# Pemeriksaan tipe TypeScript seluruh workspace
npm run typecheck

# Jalankan seluruh unit & integration test (Vitest)
npm run test

# Kompilasi ulang GUI Control Panel & System Tray Windows (.NET Framework csc.exe)
powershell -NoProfile -ExecutionPolicy Bypass -File .\apps\tray-win\build-tray.ps1

# Bangun single-file Windows Installer (Output/AntigravityOfficeSetup-1.0.0.exe)
npm run build:installer
```

## Struktur Proyek

| Path | Deskripsi |
| :--- | :--- |
| [`packages/shared`](packages/shared) | Tipe protokol WebSocket/REST, skema aksi Office & Cross-Office Hub, serta sanitasi XML anti-*prompt-injection*. |
| [`apps/bridge`](apps/bridge) | Server HTTPS/WSS lokal (`127.0.0.1:3791` & `::1`), klien JSON-RPC `agy acp`, `OfficeHub`, `SnapshotStore`, dan halaman `/auth-success`. |
| [`apps/addin`](apps/addin) | Antarmuka Task Pane Office (React 19 + Vite), manifest Multi-Host (`manifest.xml`), aset ikon, serta adapter `Excel.run`, `Word.run`, dan `PowerPoint.run`. |
| [`apps/tray-win`](apps/tray-win) | Aplikasi GUI & System Tray native Windows (`AntigravityOffice.cs`), installer GUI (`AntigravityOfficeInstaller.cs`, `build-installer.ps1`), builder `build-tray.ps1`, dan setup `setup-windows.ps1`. |
| [`PRD.md`](PRD.md) | Dokumen spesifikasi produk & arsitektur lengkap. |
| [`CHANGELOG.md`](CHANGELOG.md) | Catatan perubahan tiap rilis. |

## Keamanan & Privasi

- **100% Loopback Lokal**: Bridge hanya mendengarkan `127.0.0.1` dan `::1` dengan TLS lokal 2-tier, validasi `Origin` ketat, dan token *pairing* acak per instalasi.
- **Tanpa API Key & Tanpa Scraping**: Seluruh pemanggilan AI berjalan melalui protokol resmi `agy acp` milik pengguna.
- **Office-Only Sandbox**: Sesi agen berjalan dengan `--sandbox --include-default-customizations=false` sehingga tidak mengakses workspace kode lokal di luar instruksi Office, serta membungkus seluruh data dokumen dalam tag XML aman (`wrapUntrustedOfficeContext`).

## Pemecahan Masalah

| Gejala | Solusi |
| :--- | :--- |
| Add-in gagal memuat (`ADD-IN ERROR`) | Pastikan **Antigravity for Office** aktif di System Tray (**Aktif**) dan port `3791` tidak diblokir. |
| Sertifikat HTTPS ditolak WebView2 Office | Jalankan ulang `powershell -ExecutionPolicy Bypass -File .\apps\tray-win\setup-windows.ps1 -ForceCert -StartTray`. |
| Ikon Ribbon Office masih menggunakan ikon lama | Tutup seluruh jendela Word/Excel/PowerPoint lalu buka kembali agar cache Ribbon dimuat ulang. |
| Status akun belum login | Klik **Login Akun Google** di aplikasi Control Panel **Antigravity for Office** lalu selesaikan login di browser. |

## Lisensi

Proyek ini dirilis di bawah lisensi [MIT](LICENSE).
