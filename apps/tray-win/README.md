# Windows App & Installer

This folder contains the native Windows components that install and run **Antigravity for Microsoft Office** quietly in the background with no console windows:

- [`AntigravityOffice.cs`](AntigravityOffice.cs): Windows Forms Desktop Control Panel & System Tray app (`.NET Framework 4.x`, `winexe` target) with live service status, Google account sign-in (`agy login --status`), Start / Stop / Restart controls, background auto-start switch, in-app Google Account dialog, and live **EN / ID language toggle** synced with `%LOCALAPPDATA%\AntigravityOffice\settings.json`.
- [`AntigravityOfficeInstaller.cs`](AntigravityOfficeInstaller.cs): Standalone Windows **Setup & Uninstaller GUI** (`Output/AntigravityOfficeSetup-1.0.0.exe`) with dark Windows 11 styling, Google Antigravity (`agy`) check, EN/ID language switcher, Start Menu/Desktop shortcut options, and built-in `--uninstall` support (requires no Node.js installation on user PCs).
- [`build-tray.ps1`](build-tray.ps1): Generates the multi-resolution `antigravity-office.ico` from `apps/addin/public/assets/` and compiles `AntigravityOffice.exe` with `csc.exe`.
- [`build-installer.ps1`](build-installer.ps1): Builds the standalone Node.js SEA `AntigravityBridge.exe` (`npm run build:sea`), packages it alongside `apps/addin/dist` and `apps/tray-win` (zero `node_modules` needed at runtime), and builds the single-file `Output/AntigravityOfficeSetup-1.0.0.exe`.
- [`setup-windows.ps1`](setup-windows.ps1): Sets up the trusted local 2-tier TLS certificate (`Antigravity Office Local CA`) in `CurrentUser\Root`, registers the add-in manifest under `HKCU:\Software\Microsoft\Office\16.0\WEF\Developer`, creates the Start Menu shortcut, and configures quiet background auto-start.

## Local Build

After running `npm run build` at the repository root:

```powershell
# Set up and launch directly in development
powershell -NoProfile -ExecutionPolicy Bypass -File .\apps\tray-win\setup-windows.ps1 -StartTray -EnableAutoStart

# Build standalone installer (Output/AntigravityOfficeSetup-1.0.0.exe)
npm run build:installer
```
