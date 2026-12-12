param(
  [string]$RootDir = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)),
  [string]$Version = '1.0.0'
)

$ErrorActionPreference = 'Stop'

$trayDir = $PSScriptRoot
$outputDir = Join-Path $RootDir 'Output'
$installerCs = Join-Path $trayDir 'AntigravityOfficeInstaller.cs'
$icoPath = Join-Path $trayDir 'antigravity-office.ico'
$appExe = Join-Path $trayDir 'AntigravityOffice.exe'
$installerExe = Join-Path $outputDir "AntigravityOfficeSetup-$Version.exe"

if (-not (Test-Path $installerCs)) {
  throw "Sumber C# Installer tidak ditemukan: $installerCs"
}

# 1. Pastikan paket shared, bridge, addin sudah ter-build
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

# 2. Pastikan AntigravityOffice.exe & antigravity-office.ico tersedia terbaru
& (Join-Path $trayDir 'build-tray.ps1') -RootDir $RootDir

New-Item -ItemType Directory -Force -Path $outputDir | Out-Null

$tempRoot = Join-Path $env:TEMP ("ag-office-pkg-" + [Guid]::NewGuid().ToString('N'))
$stageDir = Join-Path $tempRoot 'payload'
$zipPath = Join-Path $tempRoot 'AntigravityPayload.zip'

try {
  New-Item -ItemType Directory -Force -Path $stageDir | Out-Null

  # Minimal root package.json agar workspace runtime resolve bersih
  $rootPkg = Get-Content (Join-Path $RootDir 'package.json') -Raw -Encoding UTF8 | ConvertFrom-Json
  @{
    name = $rootPkg.name
    version = $Version
    private = $true
    workspaces = @('packages/*', 'apps/*')
  } | ConvertTo-Json -Depth 4 | Set-Content (Join-Path $stageDir 'package.json') -Encoding UTF8

  # Copy packages/shared (tanpa __tests__)
  $sharedDst = Join-Path $stageDir 'packages\shared'
  New-Item -ItemType Directory -Force -Path $sharedDst | Out-Null
  Copy-Item (Join-Path $RootDir 'packages\shared\package.json') (Join-Path $sharedDst 'package.json') -Force
  Copy-Item (Join-Path $RootDir 'packages\shared\dist') (Join-Path $sharedDst 'dist') -Recurse -Force
  Get-ChildItem -Path (Join-Path $sharedDst 'dist') -Recurse -Directory -Filter '__tests__' | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue

  # Copy node_modules/@antigravity-office/shared sebagai file nyata (bukan symlink)
  $nmShared = Join-Path $stageDir 'node_modules\@antigravity-office\shared'
  New-Item -ItemType Directory -Force -Path $nmShared | Out-Null
  Copy-Item (Join-Path $sharedDst 'package.json') (Join-Path $nmShared 'package.json') -Force
  Copy-Item (Join-Path $sharedDst 'dist') (Join-Path $nmShared 'dist') -Recurse -Force

  # Copy runtime dependency ws (+ sub-dependencies bila ada)
  $wsSrc = Join-Path $RootDir 'node_modules\ws'
  if (-not (Test-Path $wsSrc)) {
    throw "Dependensi runtime 'ws' tidak ditemukan di $wsSrc. Jalankan npm install terlebih dahulu."
  }
  $nmWs = Join-Path $stageDir 'node_modules\ws'
  New-Item -ItemType Directory -Force -Path (Split-Path $nmWs -Parent) | Out-Null
  Copy-Item $wsSrc $nmWs -Recurse -Force

  # Copy apps/bridge (tanpa __tests__)
  $bridgeDst = Join-Path $stageDir 'apps\bridge'
  New-Item -ItemType Directory -Force -Path $bridgeDst | Out-Null
  Copy-Item (Join-Path $RootDir 'apps\bridge\package.json') (Join-Path $bridgeDst 'package.json') -Force
  Copy-Item (Join-Path $RootDir 'apps\bridge\dist') (Join-Path $bridgeDst 'dist') -Recurse -Force
  Get-ChildItem -Path (Join-Path $bridgeDst 'dist') -Recurse -Directory -Filter '__tests__' | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue

  # Copy apps/addin (tanpa source maps *.map)
  $addinDst = Join-Path $stageDir 'apps\addin'
  New-Item -ItemType Directory -Force -Path $addinDst | Out-Null
  Copy-Item (Join-Path $RootDir 'apps\addin\manifest.xml') (Join-Path $addinDst 'manifest.xml') -Force
  Copy-Item (Join-Path $RootDir 'apps\addin\dist') (Join-Path $addinDst 'dist') -Recurse -Force
  Get-ChildItem -Path (Join-Path $addinDst 'dist') -Recurse -File -Filter '*.map' | Remove-Item -Force -ErrorAction SilentlyContinue

  # Copy apps/tray-win runtime files
  $trayDst = Join-Path $stageDir 'apps\tray-win'
  New-Item -ItemType Directory -Force -Path $trayDst | Out-Null
  Copy-Item $appExe (Join-Path $trayDst 'AntigravityOffice.exe') -Force
  Copy-Item $icoPath (Join-Path $trayDst 'antigravity-office.ico') -Force
  Copy-Item (Join-Path $trayDir 'setup-windows.ps1') (Join-Path $trayDst 'setup-windows.ps1') -Force

  # Bersihkan seluruh source map (*.map) dan __tests__ dari staged payload
  Get-ChildItem -Path $stageDir -Recurse -Directory -Filter '__tests__' | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
  Get-ChildItem -Path $stageDir -Recurse -File -Filter '*.map' | Remove-Item -Force -ErrorAction SilentlyContinue

  # Kompres payload ke zip
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  [System.IO.Compression.ZipFile]::CreateFromDirectory(
    $stageDir,
    $zipPath,
    [System.IO.Compression.CompressionLevel]::Optimal,
    $false
  )

  # Cari csc.exe (.NET Framework 4.x)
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
