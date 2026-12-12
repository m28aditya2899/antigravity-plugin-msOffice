# Windows Tray Companion & Installer

Folder ini berisi komponen native Windows untuk menjalankan **Antigravity for Microsoft Office** secara senyap tanpa jendela CMD/PowerShell:

- [`AntigravityOfficeTray.cs`](AntigravityOfficeTray.cs): Aplikasi GUI Control Panel & System Tray Windows Forms (`.NET Framework 4.x`, target `winexe` tanpa jendela console) dengan fitur:
  - Status layanan langsung (**Aktif** / **Menyiapkan** / **Nonaktif**) serta deteksi akun Google terhubung (`agy login --status`).
  - Tombol **Aktifkan / Matikan Layanan**, **Muat Ulang**, switch **Aktif otomatis saat komputer nyala**, dan menu System Tray tema gelap.
  - Dialog **Akun Google** in-app (`GoogleAccountDialog`) yang menjalankan `agy login` / `agy logout` di latar belakang tanpa membuka jendela CMD, lalu mengarahkan ke halaman konfirmasi `https://localhost:3791/auth-success`.
- [`build-tray.ps1`](build-tray.ps1): Menghasilkan ikon multi-resolusi `antigravity-office.ico` dari aset `apps/addin/public/assets/` dan mengompilasi `AntigravityOfficeTray.exe` menggunakan compiler bawaan Windows `csc.exe`.
- [`setup-windows.ps1`](setup-windows.ps1): Membuat sertifikat TLS localhost 2-tier terpercaya (`Antigravity Office Local CA`) di `CurrentUser\Root`, mengekspor `.crt` & `.key` ke `%LOCALAPPDATA%\AntigravityOffice\certs\`, mendaftarkan manifest ke `HKCU:\Software\Microsoft\Office\16.0\WEF\Developer`, membuat shortcut Start Menu **Antigravity for Office**, dan mendaftarkan Auto-Start tanpa shell.
- [`AntigravityOfficeTray.ps1`](AntigravityOfficeTray.ps1): Skrip tray PowerShell pendahulu (legacy fallback).
- [`installer.iss`](installer.iss): Skrip **Inno Setup** untuk mengemas distribusi installer Windows (`Output/AntigravityOfficeSetup-1.0.0.exe`).

## Build & Setup Lokal

Setelah menjalankan `npm run build` di root repositori:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\apps\tray-win\setup-windows.ps1 -StartTray -EnableAutoStart
```

Untuk hanya mengompilasi ulang `AntigravityOfficeTray.exe`:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\apps\tray-win\build-tray.ps1
```
