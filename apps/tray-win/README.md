# Windows App & Installer

Folder ini berisi komponen native Windows untuk menjalankan dan memasang **Antigravity for Microsoft Office** secara senyap tanpa jendela CMD/PowerShell:

- [`AntigravityOffice.cs`](AntigravityOffice.cs): Aplikasi GUI Control Panel & System Tray Windows Forms (`.NET Framework 4.x`, target `winexe` tanpa jendela console) dengan status layanan langsung, deteksi akun Google (`agy login --status`), tombol **Aktifkan / Matikan Layanan**, **Muat Ulang**, switch **Aktif otomatis saat komputer nyala**, serta dialog **Akun Google** in-app tanpa terminal.
- [`AntigravityOfficeInstaller.cs`](AntigravityOfficeInstaller.cs): Aplikasi GUI **Installer & Uninstaller Windows** standalone bertema gelap Windows 11 (`Output/AntigravityOfficeSetup-1.0.0.exe`), lengkap dengan pengecekan prasyarat (`Node.js` & `agy`), opsi Auto-Start & shortcut Start Menu/Desktop, serta uninstaller bawaan (`--uninstall`).
- [`build-tray.ps1`](build-tray.ps1): Menghasilkan ikon multi-resolusi `antigravity-office.ico` dari aset `apps/addin/public/assets/` dan mengompilasi `AntigravityOffice.exe` menggunakan `csc.exe`.
- [`build-installer.ps1`](build-installer.ps1): Mengemas payload produksi minimal (`packages/shared`, `apps/bridge`, `apps/addin`, `apps/tray-win`, dependensi runtime `ws`) dan mengompilasi single-file installer `Output/AntigravityOfficeSetup-1.0.0.exe`.
- [`setup-windows.ps1`](setup-windows.ps1): Membuat sertifikat TLS localhost 2-tier terpercaya (`Antigravity Office Local CA`) di `CurrentUser\Root`, mendaftarkan manifest ke `HKCU:\Software\Microsoft\Office\16.0\WEF\Developer`, membuat shortcut Start Menu **Antigravity for Office**, dan mengatur Auto-Start tanpa shell.

## Build Lokal

Setelah menjalankan `npm run build` di root repositori:

```powershell
# Setup & jalankan langsung di mesin dev
powershell -NoProfile -ExecutionPolicy Bypass -File .\apps\tray-win\setup-windows.ps1 -StartTray -EnableAutoStart

# Bangun standalone installer (Output/AntigravityOfficeSetup-1.0.0.exe)
npm run build:installer
```
