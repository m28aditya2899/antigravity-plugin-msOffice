param(
  [string]$RootDir = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)),
  [string]$Version = ''
)

$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($Version)) {
  $rootPkg = Get-Content (Join-Path $RootDir 'package.json') -Raw -Encoding UTF8 | ConvertFrom-Json
  $Version = [string]$rootPkg.version
}
$Version = $Version.TrimStart('v').Trim()
if ([string]::IsNullOrWhiteSpace($Version)) {
  throw 'Versi aplikasi tidak ditemukan pada package.json.'
}

$trayDir = $PSScriptRoot
$outputDir = Join-Path $RootDir 'Output'
$installerCs = Join-Path $trayDir 'AntigravityOfficeInstaller.cs'
$icoPath = Join-Path $trayDir 'antigravity-office.ico'
$appExe = Join-Path $trayDir 'AntigravityOffice.exe'
$installerExe = Join-Path $outputDir "AntigravityOfficeSetup-$Version.exe"

if (-not (Test-Path $installerCs)) {
  throw "Sumber C# Installer tidak ditemukan: $installerCs"
}

# Pastikan paket shared, bridge, dan addin sudah ter-build
$requiredDist = @(
  (Join-Path $RootDir 'packages\shared\dist\index.js'),
  (Join-Path $RootDir 'apps\bridge\dist\index.js'),
  (Join-Path $RootDir 'apps\addin\dist\index.html')
)
$missingDist = $requiredDist | Where-Object { -not (Test-Path $_) }
if ($missingDist) {
  Write-Host 'Menjalankan npm run build karena artefak dist belum lengkap...' -ForegroundColor Cyan
  Push-Location $RootDir
  try {
    & npm run build
    if ($LASTEXITCODE -ne 0) {
      throw 'npm run build gagal.'
    }
  } finally {
    Pop-Location
  }
}

# Pastikan AntigravityBridge.exe (Node.js SEA) terbaru dibangun sebelum pengemasan
$bridgeExeSrc = Join-Path $RootDir 'apps\bridge\dist-sea\AntigravityBridge.exe'
Write-Host 'Membangun AntigravityBridge.exe standalone (Node.js SEA)...' -ForegroundColor Cyan
Push-Location $RootDir
try {
  & npm run build:sea
  if ($LASTEXITCODE -ne 0) {
    throw 'npm run build:sea gagal.'
  }
} finally {
  Pop-Location
}
if (-not (Test-Path $bridgeExeSrc)) {
  throw "Binary SEA AntigravityBridge.exe tidak ditemukan: $bridgeExeSrc"
}

# Bangun Office COM Add-in + WebView2 wrapper
$comBuildScript = Join-Path $RootDir 'apps\office-com\build-com-addin.ps1'
Write-Host 'Membangun AntigravityOfficeComAddin.dll (COM + WebView2)...' -ForegroundColor Cyan
& $comBuildScript -RootDir $RootDir
$comDistDir = Join-Path $RootDir 'apps\office-com\dist'
if (-not (Test-Path (Join-Path $comDistDir 'AntigravityOfficeComAddin.dll'))) {
  throw "DLL COM Add-in tidak ditemukan di: $comDistDir"
}

# Pastikan AntigravityOffice.exe & antigravity-office.ico tersedia terbaru
& (Join-Path $trayDir 'build-tray.ps1') -RootDir $RootDir

New-Item -ItemType Directory -Force -Path $outputDir | Out-Null

$tempRoot = Join-Path $env:TEMP ("ag-office-pkg-" + [Guid]::NewGuid().ToString('N'))
$stageDir = Join-Path $tempRoot 'payload'
$zipPath = Join-Path $tempRoot 'AntigravityPayload.zip'

try {
  New-Item -ItemType Directory -Force -Path $stageDir | Out-Null

  $bridgeDst = Join-Path $stageDir 'apps\bridge'
  New-Item -ItemType Directory -Force -Path $bridgeDst | Out-Null
  Copy-Item $bridgeExeSrc (Join-Path $bridgeDst 'AntigravityBridge.exe') -Force

  $comDst = Join-Path $stageDir 'apps\office-com'
  New-Item -ItemType Directory -Force -Path $comDst | Out-Null
  Copy-Item (Join-Path $comDistDir '*') $comDst -Recurse -Force

  $addinDst = Join-Path $stageDir 'apps\addin'
  New-Item -ItemType Directory -Force -Path $addinDst | Out-Null
  Copy-Item (Join-Path $RootDir 'apps\addin\manifest.xml') (Join-Path $addinDst 'manifest.xml') -Force
  Copy-Item (Join-Path $RootDir 'apps\addin\dist') (Join-Path $addinDst 'dist') -Recurse -Force
  Get-ChildItem -Path (Join-Path $addinDst 'dist') -Recurse -File -Filter '*.map' | Remove-Item -Force -ErrorAction SilentlyContinue

  $trayDst = Join-Path $stageDir 'apps\tray-win'
  New-Item -ItemType Directory -Force -Path $trayDst | Out-Null
  Copy-Item $appExe (Join-Path $trayDst 'AntigravityOffice.exe') -Force
  Copy-Item $icoPath (Join-Path $trayDst 'antigravity-office.ico') -Force
  Copy-Item (Join-Path $trayDir 'setup-windows.ps1') (Join-Path $trayDst 'setup-windows.ps1') -Force

  # Hapus source map (*.map) dan __tests__ dari payload agar ukuran installer ringkas
  Get-ChildItem -Path $stageDir -Recurse -Directory -Filter '__tests__' | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
  Get-ChildItem -Path $stageDir -Recurse -File -Filter '*.map' | Remove-Item -Force -ErrorAction SilentlyContinue

  Add-Type -AssemblyName System.IO.Compression.FileSystem
  [System.IO.Compression.ZipFile]::CreateFromDirectory(
    $stageDir,
    $zipPath,
    [System.IO.Compression.CompressionLevel]::Optimal,
    $false
  )

  $cscCandidates = @(
    'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe',
    'C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe'
  )
  $cscPath = $cscCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
  if (-not $cscPath) {
    throw 'Compiler csc.exe (.NET Framework 4.x) tidak ditemukan.'
  }

  $compileArgs = @(
    '/nologo',
    '/target:winexe',
    '/optimize+',
    '/utf8output',
    "/win32icon:$icoPath",
    "/resource:$zipPath,AntigravityPayload.zip",
    '/reference:System.dll',
    '/reference:System.Drawing.dll',
    '/reference:System.Windows.Forms.dll',
    '/reference:System.Management.dll',
    '/reference:System.IO.Compression.dll',
    '/reference:System.IO.Compression.FileSystem.dll',
    "/out:$installerExe",
    $installerCs
  )

  $out = & $cscPath @compileArgs 2>&1
  $code = $LASTEXITCODE
  if ($out) {
    $out | ForEach-Object { Write-Host $_ }
  }
  if ($code -ne 0) {
    throw "Kompilasi installer gagal dengan kode keluar $code."
  }

  $info = Get-Item $installerExe
  Write-Host ("Installer standalone dibuat: {0} ({1:N0} KB)" -f $installerExe, ($info.Length / 1KB)) -ForegroundColor Green
} finally {
  if (Test-Path $tempRoot) {
    Remove-Item $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
  }
}
