param(
  [string]$RootDir = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))
)

$ErrorActionPreference = 'Stop'

$trayDir = $PSScriptRoot
$assetDir = Join-Path $RootDir 'apps\addin\public\assets'
$icoPath = Join-Path $trayDir 'antigravity-office.ico'
$csPath = Join-Path $trayDir 'AntigravityOffice.cs'
$exePath = Join-Path $trayDir 'AntigravityOffice.exe'

if (-not (Test-Path $csPath)) {
  throw "Sumber C# tidak ditemukan: $csPath"
}

# Bangun antigravity-office.ico multi-resolusi (16, 32, 64) dari PNG resmi
$pngSizes = @(16, 32, 64)
$entries = @()
foreach ($sz in $pngSizes) {
  $pngPath = Join-Path $assetDir "antigravity-icon-$sz.png"
  if (-not (Test-Path $pngPath)) {
    throw "Aset ikon PNG tidak ditemukan: $pngPath"
  }
  $bytes = [System.IO.File]::ReadAllBytes($pngPath)
  $entries += [PSCustomObject]@{
    Size = $sz
    Bytes = $bytes
  }
}

$ms = New-Object System.IO.MemoryStream
$bw = New-Object System.IO.BinaryWriter($ms)
try {
  # ICONDIR header (6 bytes)
  $bw.Write([uint16]0)
  $bw.Write([uint16]1)
  $bw.Write([uint16]$entries.Count)

  $offset = 6 + (16 * $entries.Count)
  foreach ($entry in $entries) {
    $dim = if ($entry.Size -ge 256) { [byte]0 } else { [byte]$entry.Size }
    $bw.Write($dim)                          # Width
    $bw.Write($dim)                          # Height
    $bw.Write([byte]0)                       # ColorCount
    $bw.Write([byte]0)                       # Reserved
    $bw.Write([uint16]1)                     # Planes
    $bw.Write([uint16]32)                    # BitCount
    $bw.Write([uint32]$entry.Bytes.Length)   # BytesInRes
    $bw.Write([uint32]$offset)               # ImageOffset
    $offset += $entry.Bytes.Length
  }

  foreach ($entry in $entries) {
    $bw.Write($entry.Bytes)
  }

  $bw.Flush()
  [System.IO.File]::WriteAllBytes($icoPath, $ms.ToArray())
} finally {
  $bw.Dispose()
  $ms.Dispose()
}

Write-Host "Ikon Windows dibuat: $icoPath" -ForegroundColor Cyan

# Cari compiler C# (.NET Framework 4.x csc.exe)
$cscCandidates = @(
  'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe',
  'C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe'
)
$cscPath = $cscCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $cscPath) {
  throw 'Compiler csc.exe (.NET Framework 4.x) tidak ditemukan di sistem.'
}

# Target winexe menjaga aplikasi tetap berjalan di UI Windows tanpa membuka console
$compileArgs = @(
  '/nologo',
  '/target:winexe',
  '/optimize+',
  '/utf8output',
  "/win32icon:$icoPath",
  '/reference:System.dll',
  '/reference:System.Core.dll',
  '/reference:System.Drawing.dll',
  '/reference:System.Windows.Forms.dll',
  '/reference:System.Management.dll',
  '/reference:System.Web.Extensions.dll',
  "/out:$exePath",
  $csPath
)

$compileOutput = & $cscPath @compileArgs 2>&1
$exitCode = $LASTEXITCODE
if ($compileOutput) {
  $compileOutput | ForEach-Object { Write-Host $_ }
}
if ($exitCode -ne 0) {
  throw "Kompilasi AntigravityOffice.exe gagal dengan kode keluar $exitCode."
}

Write-Host "Berhasil membangun aplikasi: $exePath" -ForegroundColor Green
