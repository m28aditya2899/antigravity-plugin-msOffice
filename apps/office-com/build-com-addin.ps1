param(
  [string]$RootDir = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)),
  [string]$WebView2Version = '1.0.2903.40'
)

$ErrorActionPreference = 'Stop'

$comDir = $PSScriptRoot
$cacheDir = Join-Path $comDir '.nuget-cache'
$distDir = Join-Path $comDir 'dist'
$nupkgPath = Join-Path $cacheDir "microsoft.web.webview2.$WebView2Version.nupkg"
$iconPath = Join-Path $RootDir 'apps\addin\public\assets\antigravity-icon-64.png'

if (-not (Test-Path $iconPath)) {
  throw "Ikon add-in tidak ditemukan: $iconPath"
}

New-Item -ItemType Directory -Force -Path $cacheDir, $distDir | Out-Null

if (-not (Test-Path $nupkgPath)) {
  $url = "https://api.nuget.org/v3-flatcontainer/microsoft.web.webview2/$WebView2Version/microsoft.web.webview2.$WebView2Version.nupkg"
  Write-Host "Mengunduh Microsoft.Web.WebView2 $WebView2Version dari NuGet..." -ForegroundColor Cyan
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
  Invoke-WebRequest -Uri $url -OutFile $nupkgPath -UseBasicParsing
}

Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::OpenRead($nupkgPath)
try {
  $filesToExtract = @(
    @{ Entry = 'lib/net462/Microsoft.Web.WebView2.Core.dll'; Target = (Join-Path $distDir 'Microsoft.Web.WebView2.Core.dll') },
    @{ Entry = 'lib/net462/Microsoft.Web.WebView2.WinForms.dll'; Target = (Join-Path $distDir 'Microsoft.Web.WebView2.WinForms.dll') },
    @{ Entry = 'runtimes/win-x64/native/WebView2Loader.dll'; Target = (Join-Path $distDir 'runtimes\win-x64\native\WebView2Loader.dll') },
    @{ Entry = 'runtimes/win-x86/native/WebView2Loader.dll'; Target = (Join-Path $distDir 'runtimes\win-x86\native\WebView2Loader.dll') }
  )

  foreach ($item in $filesToExtract) {
    $entry = $zip.GetEntry($item.Entry)
    if ($null -eq $entry) {
      throw "Entri WebView2 tidak ditemukan di nupkg: $($item.Entry)"
    }
    $parent = Split-Path -Parent $item.Target
    if (-not (Test-Path $parent)) {
      New-Item -ItemType Directory -Force -Path $parent | Out-Null
    }
    $stream = $entry.Open()
    $outFs = [System.IO.File]::Open($item.Target, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
    try {
      $stream.CopyTo($outFs)
    } finally {
      $outFs.Dispose()
      $stream.Dispose()
    }
  }
} finally {
  $zip.Dispose()
}

$cscCandidates = @(
  'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe',
  'C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe'
)
$cscPath = $cscCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $cscPath) {
  throw 'Compiler csc.exe (.NET Framework 4.x) tidak ditemukan.'
}

$outDll = Join-Path $distDir 'AntigravityOfficeComAddin.dll'
$coreDll = Join-Path $distDir 'Microsoft.Web.WebView2.Core.dll'
$wfDll = Join-Path $distDir 'Microsoft.Web.WebView2.WinForms.dll'

$sources = @(
  (Join-Path $comDir 'OfficeComInterfaces.cs'),
  (Join-Path $comDir 'Connect.cs'),
  (Join-Path $comDir 'TaskPaneHost.cs'),
  (Join-Path $comDir 'OfficeAutomationEngine.cs')
)

$compileArgs = @(
  '/nologo',
  '/target:library',
  '/platform:anycpu',
  '/optimize+',
  '/utf8output',
  "/resource:$iconPath,antigravity-icon-64.png",
  '/reference:System.dll',
  '/reference:System.Core.dll',
  '/reference:System.Drawing.dll',
  '/reference:System.Windows.Forms.dll',
  '/reference:System.Web.Extensions.dll',
  '/reference:Microsoft.CSharp.dll',
  "/reference:$coreDll",
  "/reference:$wfDll",
  "/out:$outDll"
) + $sources

$out = & $cscPath @compileArgs 2>&1
$code = $LASTEXITCODE
if ($out) {
  $out | ForEach-Object { Write-Host $_ }
}
if ($code -ne 0) {
  throw "Kompilasi AntigravityOfficeComAddin.dll gagal dengan kode keluar $code."
}

Write-Host "Berhasil membangun COM Add-in: $outDll" -ForegroundColor Green
