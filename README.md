<div align="center">
  <img src="apps/addin/public/assets/antigravity-icon-80.png" alt="Antigravity for Microsoft Office" width="76" height="76" />
  <h1>Antigravity for Microsoft Office</h1>
  <p>
    <strong>English</strong> &nbsp;|&nbsp; <a href="README.id.md">Bahasa Indonesia</a>
  </p>
  <p>
    AI assistant add-in for <strong>Microsoft Word, Excel, and PowerPoint</strong> on Windows Desktop<br />
    powered directly by your <strong>official Google subscription via Antigravity</strong>, with no separate Gemini API key required.
  </p>
  <p>
    <img src="https://img.shields.io/badge/version-v1.0.0-6378ff?style=flat-square" alt="Version v1.0.0" />
    <img src="https://img.shields.io/badge/platform-Windows%2010%2F11-0ea5e9?style=flat-square" alt="Windows 10/11" />
    <img src="https://img.shields.io/badge/hosts-Word%20%C2%B7%20Excel%20%C2%B7%20PowerPoint-38bdf8?style=flat-square" alt="Word Excel PowerPoint" />
    <img src="https://img.shields.io/badge/languages-EN%20%C2%B7%20ID-4c5be6?style=flat-square" alt="Languages EN and ID" />
    <img src="https://img.shields.io/badge/license-MIT-8b5cf6?style=flat-square" alt="MIT License" />
  </p>
</div>

---

## Key Features

- **Official Google Subscription Sign-In (`agy`)**: Uses your existing Google Antigravity subscription session to access available models, quota status, and reasoning depth (`Low` to `Extra`) without any separate API key.
- **Full Direct Document Control**: Antigravity applies edits directly inside your open files:
  - **Excel**: Read entire workbooks and sheets, write values and formulas in batch, create or organize sheets, format cells and borders, create tables and charts, sort/clear ranges, and add conditional formatting.
  - **Word**: Read full documents, rewrite or insert formatted content and tables, find & replace, track changes, add review comments, and update headers/footers.
  - **PowerPoint**: Create and reorder slides, edit titles and bullet lists across multiple slides, write speaker notes, and add or modify shapes and tables.
- **Direct Apply, Preview Changes & 1-Click Undo**: Choose whether edits apply immediately (or with Word Track Changes) or pause for preview approval, with a 1-click **Undo** button.
- **Cross-Office Hub (Multi-File Workflow)**: Link open Excel, Word, and PowerPoint files together so data from an Excel workbook can generate a Word report or PowerPoint presentation directly.
- **Quiet Windows Desktop App (`AntigravityOffice.exe`)**:
  - Clean **Windows 11 dark design** with live status, Google account sign-in dialog, and an **EN / ID language toggle**.
  - Starts quietly in the system tray in the background with no command-line windows popping up.
  - Supports **English (default)** and **Bahasa Indonesia**, automatically synced between the installer, desktop app, and Office task pane.

## System Architecture

```mermaid
flowchart LR
  Office["Word / Excel / PowerPoint<br/>(Office Task Pane)"] <-->|"Local WSS / HTTPS (127.0.0.1:3791)<br/>Origin + Pairing Token"| Bridge["Local Bridge Server<br/>(@antigravity-office/bridge)"]
  Bridge <-->|"Cross-Office Hub<br/>Context & Remote Actions"| Hub["OfficeHub<br/>(Live Peer Sync)"]
  Bridge <-->|"JSON-RPC 2.0 stdio<br/>(Office-Only Sandbox)"| Agy["Google Antigravity CLI<br/>(agy acp)"]
  Tray["AntigravityOffice.exe<br/>(Desktop App + System Tray)"] -->|"Background Lifecycle<br/>(No Console Window)"| Bridge
```

## Requirements

1. **Windows 10 or Windows 11 (64-bit)** with Microsoft WebView2 Runtime.
2. **Microsoft Word, Excel, and/or PowerPoint Desktop** (Microsoft 365 or Office 2021+).
3. **Google Antigravity (`agy`)** installed on your PC (`%LOCALAPPDATA%\agy\bin\agy.exe` or on `PATH`).

> Using the Windows Installer requires **no Node.js installation**. The background engine (`AntigravityBridge.exe`) is already bundled standalone inside the setup app. Node.js 22+ is only needed if you build or run directly from source code.

## Quick Setup on Windows (1 Click)

### Option 1: Download the Windows Installer (Recommended)

1. Download **`AntigravityOfficeSetup-1.1.0.exe`** from [**Latest GitHub Releases**](https://github.com/m28aditya2899/antigravity-plugin-msOffice/releases/latest).
2. Run the setup app, select your preferred language (**EN** or **ID**), and click **Install Now** (no Administrator rights needed).
3. Open Word, Excel, or PowerPoint, go to the **Home** tab, and click **Antigravity**.
4. **Stay Up to Date**: Use **Check for Updates** inside the **Antigravity for Office** desktop app (or tray menu), or turn on the optional **Automatic updates** toggle to check and install new versions automatically.

### Option 2: Install from Source Code

```powershell
git clone https://github.com/m28aditya2899/antigravity-plugin-msOffice.git
cd antigravity-plugin-msOffice
.\install-antigravity-office.bat
```

[`install-antigravity-office.bat`](install-antigravity-office.bat) checks Node.js and `agy`, installs dependencies, builds all packages, trusts a local HTTPS certificate in `CurrentUser\Root`, compiles the native Office COM + WebView2 add-in (`AntigravityOfficeComAddin.dll`) for Word, Excel, and PowerPoint, registers it per-user under `HKCU`, compiles [`AntigravityOffice.exe`](apps/tray-win/AntigravityOffice.cs), creates the Start Menu shortcut, enables background auto-start, and starts the app.

## Getting Started

1. **Start the Background App**: Make sure **Antigravity for Office** is running in your system tray (or launch it from the Start Menu) and shows **Active**.
2. **Sign In with Google**: Click **Sign in to Google** inside the desktop app (or from the tray menu) and finish signing in via your browser.
3. **Open in Microsoft Office**:
   - Open **Word**, **Excel**, or **PowerPoint**.
   - Click **Antigravity** directly on the **Home** Ribbon tab (no Developer Add-ins menu required).
4. **Switch Language Anytime (`EN` / `ID`)**: Use the **`EN | ID`** switcher in the bottom bar of the Office task pane, in the desktop app header, in the tray menu, or in the installer. English is the default.
5. **Connect Multiple Office Files**:
   - Open two or more Office files and launch Antigravity in each (for example, an Excel sheet and a Word report).
   - Click the link icon at the bottom of the chat panel to connect them and ask Antigravity to work across both files.

## Development & Testing

```powershell
# Install workspace dependencies
npm install

# Build shared package, local bridge, and add-in UI
npm run build

# Run TypeScript typechecks
npm run typecheck

# Run unit and integration tests (Vitest)
npm run test

# Build standalone bridge executable (AntigravityBridge.exe via Node.js SEA)
npm run build:sea

# Recompile the Windows Desktop App (.NET Framework csc.exe)
powershell -NoProfile -ExecutionPolicy Bypass -File .\apps\tray-win\build-tray.ps1

# Build standalone single-file Windows Installer (Output/AntigravityOfficeSetup-1.1.0.exe)
npm run build:installer
```

## Project Structure

| Path | Description |
| :--- | :--- |
| [`packages/shared`](packages/shared) | Shared WebSocket/REST protocol types, Office & Cross-Office Hub action schemas, and XML context sanitization. |
| [`apps/bridge`](apps/bridge) | Local HTTPS/WSS server (`127.0.0.1:3791` & `::1`), `agy acp` JSON-RPC client, `OfficeHub`, `SnapshotStore`, preferences endpoint, and `/auth-success` page. |
| [`apps/addin`](apps/addin) | Office Task Pane UI (React 19 + Vite) with EN/ID i18n, Multi-Host manifest (`manifest.xml`), icons, and `Excel.run` / `Word.run` / `PowerPoint.run` adapters. |
| [`apps/office-com`](apps/office-com) | Native per-user Office COM Add-in + Microsoft Edge WebView2 host (`Connect.cs`, `TaskPaneHost.cs`, `OfficeAutomationEngine.cs`) that adds the permanent **Antigravity** button to the Word, Excel, and PowerPoint **Home** Ribbon tab. |
| [`apps/tray-win`](apps/tray-win) | Native Windows GUI & System Tray app (`AntigravityOffice.cs`), standalone GUI Installer/Uninstaller (`AntigravityOfficeInstaller.cs`, `build-installer.ps1`), builder `build-tray.ps1`, and Windows setup script `setup-windows.ps1`. |
| [`README.id.md`](README.id.md) | Indonesian translation of this documentation. |
| [`PRD.md`](PRD.md) | Full product requirements and architecture specification. |
| [`CHANGELOG.md`](CHANGELOG.md) | Release changelog. |

## Security & Privacy

- **Loopback Only**: The local bridge only listens on `127.0.0.1` and `::1` with local TLS, strict `Origin` checks, and a per-install random pairing token.
- **No API Keys or Cookie Scraping**: Uses your official `agy` authentication session directly.
- **Office-Only Sandbox**: Agent sessions run with `--sandbox --include-default-customizations=false` so they stay focused on Office instructions and wrap document payloads in safe XML boundaries (`wrapUntrustedOfficeContext`).

## Troubleshooting

| Issue | Solution |
| :--- | :--- |
| Add-in fails to load (`ADD-IN ERROR`) | Make sure **Antigravity for Office** shows **Active** in the system tray and port `3791` is not blocked. |
| Local HTTPS certificate rejected by Office | Run `powershell -ExecutionPolicy Bypass -File .\apps\tray-win\setup-windows.ps1 -ForceCert -StartTray`. |
| Ribbon still shows an old icon | Close all Word, Excel, and PowerPoint windows and reopen Office to refresh the Ribbon cache. |
| Account shows signed out | Click **Sign in to Google** in the **Antigravity for Office** desktop app and complete browser sign-in. |

## License

Released under the [MIT](LICENSE) license.
