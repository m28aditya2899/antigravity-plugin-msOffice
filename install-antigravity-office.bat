@echo off
setlocal EnableExtensions
cd /d "%~dp0"

set "ROOT_DIR=%~dp0"
if "%ROOT_DIR:~-1%"=="\" set "ROOT_DIR=%ROOT_DIR:~0,-1%"

echo ============================================================
echo   Antigravity for Microsoft Office - Installer Windows
echo ============================================================
echo.

echo [1/5] Memeriksa Node.js...
where node >nul 2>&1
if errorlevel 1 (
  echo [ERROR] Node.js tidak ditemukan di PATH.
  echo Silakan pasang Node.js 22+ LTS dari https://nodejs.org lalu jalankan ulang file ini.
  pause
  exit /b 1
)
for /f "delims=" %%v in ('node -v') do echo       Node.js terdeteksi: %%v

echo [2/5] Memeriksa Antigravity CLI ^(agy^)...
where agy >nul 2>&1
if errorlevel 1 (
  if exist "%LOCALAPPDATA%\agy\bin\agy.exe" (
    echo       agy.exe terdeteksi di %LOCALAPPDATA%\agy\bin\agy.exe
  ) else (
    echo [PERINGATAN] Antigravity CLI ^(agy^) belum terdeteksi.
    echo              Pastikan Google Antigravity CLI sudah terpasang agar login akun Google berjalan.
  )
) else (
  echo       agy CLI terdeteksi di PATH.
)

echo [3/5] Memeriksa dependensi workspace...
if not exist "%ROOT_DIR%\node_modules" (
  echo       Menjalankan npm install...
  call npm install
  if errorlevel 1 (
    echo [ERROR] npm install gagal.
    pause
    exit /b 1
  )
) else (
  echo       node_modules sudah tersedia.
)

echo [4/5] Membangun paket shared, bridge, dan Office add-in...
call npm run build
if errorlevel 1 (
  echo [ERROR] npm run build gagal.
  pause
  exit /b 1
)

echo [5/5] Menyiapkan sertifikat HTTPS lokal, mendaftarkan Add-in Office, dan menyalakan Tray...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%ROOT_DIR%\apps\tray-win\setup-windows.ps1" -RootDir "%ROOT_DIR%" -StartTray -EnableAutoStart
if errorlevel 1 (
  echo [ERROR] Setup Windows gagal.
  pause
  exit /b 1
)

echo.
echo ============================================================
echo   INSTALASI SELESAI!
echo ============================================================
echo.
echo Cara memakai di Microsoft Word, Excel, atau PowerPoint:
echo   1. Pastikan ikon Antigravity Office Tray aktif di System Tray ^(pojok kanan bawah^).
echo   2. Buka Word / Excel / PowerPoint.
echo   3. Cek tab Home ^(tombol "Antigravity"^) atau buka:
echo      Insert -^> My Add-ins -^> Developer Add-ins -^> Antigravity AI for Office
echo.
pause
exit /b 0
