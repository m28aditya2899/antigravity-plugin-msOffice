param(
  [string]$RootDir = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)),
  [int]$Port = 3791,
  [switch]$StartTray,
  [switch]$EnableAutoStart,
  [switch]$ForceCert,
  [switch]$SkipLoginCheck
)

$ErrorActionPreference = 'Stop'

Write-Host '=== Antigravity for Microsoft Office (Windows Setup) ===' -ForegroundColor Cyan

# Hentikan layanan lama sebelum setup agar cert & build terbaru langsung terpakai
try {
  Get-Process -Name 'AntigravityOffice','AntigravityOfficeTray','AntigravityBridge' -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
  $trayProcs = Get-CimInstance Win32_Process -Filter "Name = 'powershell.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -like '*AntigravityOfficeTray.ps1*' }
  foreach ($tp in $trayProcs) {
    Stop-Process -Id $tp.ProcessId -Force -ErrorAction SilentlyContinue
  }
  $listeners = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue
  foreach ($l in $listeners) {
    if ($l.OwningProcess -gt 0) {
      Stop-Process -Id $l.OwningProcess -Force -ErrorAction SilentlyContinue
    }
  }
} catch {}

$standaloneBridgeCandidates = @(
  (Join-Path $RootDir 'apps\bridge\AntigravityBridge.exe'),
  (Join-Path $RootDir 'apps\bridge\dist-sea\AntigravityBridge.exe')
)
$hasStandaloneBridge = [bool]($standaloneBridgeCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1)
if (-not $hasStandaloneBridge -and -not (Get-Command node -ErrorAction SilentlyContinue)) {
  throw 'Node.js 22+ atau runtime AntigravityBridge.exe tidak ditemukan. Pasang Node.js atau gunakan installer rilis terbaru.'
}

$agyExe = $null
$agyCmd = Get-Command agy -ErrorAction SilentlyContinue
if ($agyCmd) {
  $agyExe = $agyCmd.Source
} else {
  $fallbackAgy = Join-Path $env:LOCALAPPDATA 'agy\bin\agy.exe'
  if (Test-Path $fallbackAgy) {
    $agyExe = $fallbackAgy
  }
}

if ($agyExe) {
  Write-Host "agy CLI terdeteksi: $agyExe"
} else {
  Write-Warning 'Antigravity CLI (agy) belum terdeteksi. Pastikan agy CLI terpasang agar autentikasi Google dapat berjalan.'
}

# Sertifikat 2-tier (CA + leaf <=365 hari dengan SAN IP) diwajibkan oleh WebView2 Office
$appDataDir = Join-Path $env:LOCALAPPDATA 'AntigravityOffice'
$certDir = Join-Path $appDataDir 'certs'
$catalogDir = Join-Path $appDataDir 'catalog'
New-Item -ItemType Directory -Force -Path $certDir, $catalogDir | Out-Null

$crtPath = Join-Path $certDir 'localhost.crt'
$keyPath = Join-Path $certDir 'localhost.key'

$needsRegen = $ForceCert -or -not (Test-Path $crtPath) -or -not (Test-Path $keyPath)
if (-not $needsRegen) {
  try {
    $existingCert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($crtPath)
    if ($existingCert.Issuer -ne 'CN=Antigravity Office Local CA' -or $existingCert.NotAfter -lt (Get-Date).AddDays(7)) {
      $needsRegen = $true
    }
  } catch {
    $needsRegen = $true
  }
}

if ($needsRegen) {
  Write-Host 'Menyiapkan sertifikat TLS localhost 2-tier terpercaya (WebView2 compatible)...'

  # Bersihkan sertifikat self-signed lama CN=localhost yang tidak memakai Local CA
  Get-ChildItem 'Cert:\CurrentUser\Root' |
    Where-Object { $_.Subject -eq 'CN=localhost' -and $_.Issuer -eq 'CN=localhost' } |
    Remove-Item -Force -ErrorAction SilentlyContinue
  Get-ChildItem 'Cert:\CurrentUser\My' |
    Where-Object { $_.Subject -eq 'CN=localhost' } |
    Remove-Item -Force -ErrorAction SilentlyContinue

  # Gunakan CA yang sudah ada & sudah dipercaya di CurrentUser\Root jika tersedia
  $caCert = Get-ChildItem 'Cert:\CurrentUser\My' |
    Where-Object { $_.Subject -eq 'CN=Antigravity Office Local CA' -and $_.NotAfter -gt (Get-Date).AddDays(30) } |
    Select-Object -First 1

  $caInRoot = $false
  if ($caCert) {
    $caInRoot = [bool](Get-ChildItem 'Cert:\CurrentUser\Root' | Where-Object { $_.Thumbprint -eq $caCert.Thumbprint })
  }

  if (-not $caCert -or -not $caInRoot) {
    Get-ChildItem 'Cert:\CurrentUser\My' |
      Where-Object { $_.Subject -eq 'CN=Antigravity Office Local CA' } |
      Remove-Item -Force -ErrorAction SilentlyContinue

    $caCert = New-SelfSignedCertificate `
      -Subject 'CN=Antigravity Office Local CA' `
      -CertStoreLocation 'Cert:\CurrentUser\My' `
      -Provider 'Microsoft Software Key Storage Provider' `
      -KeyAlgorithm RSA `
      -KeyLength 2048 `
      -KeyUsage CertSign, CRLSign `
      -TextExtension @('2.5.29.19={critical}{text}ca=true&pathlength=0') `
      -KeyExportPolicy Exportable `
      -NotAfter (Get-Date).AddYears(5)

    $rootStore = New-Object System.Security.Cryptography.X509Certificates.X509Store('Root', 'CurrentUser')
    $rootStore.Open('ReadWrite')
    $rootStore.Add($caCert)
    $rootStore.Close()
  }

  $leafCert = New-SelfSignedCertificate `
    -Subject 'CN=localhost' `
    -Signer $caCert `
    -CertStoreLocation 'Cert:\CurrentUser\My' `
    -Provider 'Microsoft Software Key Storage Provider' `
    -KeyAlgorithm RSA `
    -KeyLength 2048 `
    -KeyUsage DigitalSignature, KeyEncipherment `
    -TextExtension @(
      '2.5.29.17={text}dns=localhost&ipaddress=127.0.0.1&ipaddress=::1',
      '2.5.29.37={text}1.3.6.1.5.5.7.3.1'
    ) `
    -KeyExportPolicy Exportable `
    -NotAfter (Get-Date).AddDays(365)

  $leafBase64 = [Convert]::ToBase64String($leafCert.RawData, [System.Base64FormattingOptions]::InsertLineBreaks)
  $caBase64 = [Convert]::ToBase64String($caCert.RawData, [System.Base64FormattingOptions]::InsertLineBreaks)
  $pemChain = "-----BEGIN CERTIFICATE-----`n$leafBase64`n-----END CERTIFICATE-----`n-----BEGIN CERTIFICATE-----`n$caBase64`n-----END CERTIFICATE-----"
  Set-Content -Path $crtPath -Value $pemChain -Encoding Ascii

  $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($leafCert)
  if ($rsa -is [System.Security.Cryptography.RSACng]) {
    $pkcs8 = $rsa.Key.Export([System.Security.Cryptography.CngKeyBlobFormat]::Pkcs8PrivateBlob)
    $keyBase64 = [Convert]::ToBase64String($pkcs8, [System.Base64FormattingOptions]::InsertLineBreaks)
    Set-Content -Path $keyPath -Value "-----BEGIN PRIVATE KEY-----`n$keyBase64`n-----END PRIVATE KEY-----" -Encoding Ascii
  } else {
    throw 'Gagal mengekspor private key RSA dalam format PKCS8.'
  }
  Write-Host "Sertifikat TLS 2-tier disimpan di: $certDir" -ForegroundColor Green
} else {
  Write-Host "Menggunakan sertifikat TLS 2-tier yang sudah ada di: $certDir" -ForegroundColor Green
}

$sourceManifest = Join-Path $RootDir 'apps\addin\manifest.xml'
$targetManifest = Join-Path $catalogDir 'antigravity-office-manifest.xml'
$xmlText = Get-Content -Path $sourceManifest -Raw -Encoding UTF8
$xmlText = $xmlText.Replace('https://localhost:3000/index.html', "https://localhost:$Port/taskpane/index.html")
$xmlText = $xmlText.Replace('https://localhost:3000/assets/', "https://localhost:$Port/taskpane/assets/")
Set-Content -Path $targetManifest -Value $xmlText -Encoding UTF8

$devRegRoot = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
if (Test-Path $devRegRoot) {
  $devProps = Get-ItemProperty -Path $devRegRoot -ErrorAction SilentlyContinue
  if ($devProps) {
    foreach ($prop in $devProps.PSObject.Properties) {
      if ($prop.Name -like 'PS*') { continue }
      $valStr = if ($null -ne $prop.Value) { $prop.Value.ToString() } else { '' }
      if ($prop.Name -like '*antigravity-office-manifest.xml*' -or
          $prop.Name -like '*e6a3c742-9c8b-4a3e-942c-6f357e1b1001*' -or
          $valStr -like '*antigravity-office-manifest.xml*' -or
          $valStr -like '*e6a3c742-9c8b-4a3e-942c-6f357e1b1001*') {
        Remove-ItemProperty -Path $devRegRoot -Name $prop.Name -ErrorAction SilentlyContinue
      }
    }
  }
}

$comDllCandidates = @(
  (Join-Path $RootDir 'apps\office-com\AntigravityOfficeComAddin.dll'),
  (Join-Path $RootDir 'apps\office-com\dist\AntigravityOfficeComAddin.dll')
)
$comDllPath = $comDllCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
$comBuildScript = Join-Path $RootDir 'apps\office-com\build-com-addin.ps1'
if (-not $comDllPath -and (Test-Path $comBuildScript)) {
  Write-Host 'Membangun Office COM Add-in (AntigravityOfficeComAddin.dll)...' -ForegroundColor Cyan
  & $comBuildScript -RootDir $RootDir
  $comDllPath = $comDllCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
}

if (-not $comDllPath) {
  throw 'AntigravityOfficeComAddin.dll tidak ditemukan untuk pendaftaran Ribbon Office.'
}

$comDllFullPath = (Resolve-Path $comDllPath).Path
$comDllUri = 'file:///' + ($comDllFullPath -replace '\\', '/')
$asmName = [System.Reflection.AssemblyName]::GetAssemblyName($comDllFullPath)
$assemblyFullName = $asmName.FullName
$assemblyVerStr = $asmName.Version.ToString()
$connectClsid = '{A7B4E2D1-8F3C-4C9A-9D5E-1F2A3B4C5D01}'
$hostClsid = '{A7B4E2D1-8F3C-4C9A-9D5E-1F2A3B4C5D02}'

$comClasses = @(
  @{ ProgId = 'AntigravityOffice.Connect'; Clsid = $connectClsid; ClassName = 'AntigravityOfficeCom.Connect'; IsActiveX = $false },
  @{ ProgId = 'AntigravityOffice.TaskPaneHost'; Clsid = $hostClsid; ClassName = 'AntigravityOfficeCom.TaskPaneHost'; IsActiveX = $true }
)

foreach ($cls in $comClasses) {
  $progKeyPath = "Software\Classes\$($cls.ProgId)"
  foreach ($view in @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32)) {
    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
    try {
      $progKey = $hkcu.CreateSubKey($progKeyPath)
      $progKey.SetValue('', $cls.ClassName)
      $progClsidKey = $progKey.CreateSubKey('CLSID')
      $progClsidKey.SetValue('', $cls.Clsid)
      $progClsidKey.Close()
      $progKey.Close()

      $clsidKey = $hkcu.CreateSubKey("Software\Classes\CLSID\$($cls.Clsid)")
      $clsidKey.SetValue('', $cls.ClassName)

      $inproc = $clsidKey.CreateSubKey('InprocServer32')
      $inproc.SetValue('', 'mscoree.dll')
      $inproc.SetValue('ThreadingModel', 'Both')
      $inproc.SetValue('Class', $cls.ClassName)
      $inproc.SetValue('Assembly', $assemblyFullName)
      $inproc.SetValue('RuntimeVersion', 'v4.0.30319')
      $inproc.SetValue('CodeBase', $comDllUri)
      foreach ($existingSub in $inproc.GetSubKeyNames()) {
        if ($existingSub -ne $assemblyVerStr) {
          try { $inproc.DeleteSubKeyTree($existingSub, $false) } catch {}
        }
      }
      $inprocVer = $inproc.CreateSubKey($assemblyVerStr)
      $inprocVer.SetValue('Class', $cls.ClassName)
      $inprocVer.SetValue('Assembly', $assemblyFullName)
      $inprocVer.SetValue('RuntimeVersion', 'v4.0.30319')
      $inprocVer.SetValue('CodeBase', $comDllUri)
      $inprocVer.Close()
      $inproc.Close()

      $pidKey = $clsidKey.CreateSubKey('ProgId')
      $pidKey.SetValue('', $cls.ProgId)
      $pidKey.Close()

      $catKey = $clsidKey.CreateSubKey('Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}')
      $catKey.Close()

      if ($cls.IsActiveX) {
        $ctrlKey = $clsidKey.CreateSubKey('Control')
        $ctrlKey.Close()
        $progAbleKey = $clsidKey.CreateSubKey('Programmable')
        $progAbleKey.Close()
        $miscKey = $clsidKey.CreateSubKey('MiscStatus')
        $miscKey.SetValue('', '0')
        $miscKey.Close()
      }

      $clsidKey.Close()
    } finally {
      $hkcu.Dispose()
    }
  }
}

foreach ($officeApp in @('Word', 'Excel', 'PowerPoint')) {
  $addinReg = "HKCU:\Software\Microsoft\Office\$officeApp\Addins\AntigravityOffice.Connect"
  New-Item -Path $addinReg -Force | Out-Null
  Set-ItemProperty -Path $addinReg -Name 'FriendlyName' -Value 'Antigravity for Office' -Type String
  Set-ItemProperty -Path $addinReg -Name 'Description' -Value 'Google Antigravity AI Assistant for Word, Excel, and PowerPoint' -Type String
  Set-ItemProperty -Path $addinReg -Name 'LoadBehavior' -Value 3 -Type DWord

  $resilReg = "HKCU:\Software\Microsoft\Office\16.0\$officeApp\Resiliency\DoNotDisableAddinList"
  New-Item -Path $resilReg -Force | Out-Null
  Set-ItemProperty -Path $resilReg -Name 'AntigravityOffice.Connect' -Value 1 -Type DWord
}

Write-Host "Office COM Add-in terdaftar permanen untuk Word, Excel, dan PowerPoint: $comDllPath" -ForegroundColor Green

# Target winexe menjaga aplikasi dan Start Menu shortcut berjalan tanpa jendela console
$trayExe = Join-Path $PSScriptRoot 'AntigravityOffice.exe'
$buildTrayScript = Join-Path $PSScriptRoot 'build-tray.ps1'
if (Test-Path $buildTrayScript) {
  & $buildTrayScript -RootDir $RootDir
}
if (-not (Test-Path $trayExe)) {
  throw "Aplikasi GUI tidak ditemukan setelah build: $trayExe"
}

try {
  $startMenuDir = Join-Path ([Environment]::GetFolderPath('Programs')) 'Antigravity for Office'
  New-Item -ItemType Directory -Force -Path $startMenuDir | Out-Null
  $shortcutPath = Join-Path $startMenuDir 'Antigravity for Office.lnk'
  $wsh = New-Object -ComObject WScript.Shell
  $lnk = $wsh.CreateShortcut($shortcutPath)
  $lnk.TargetPath = $trayExe
  $lnk.Arguments = "--root `"$RootDir`" --port $Port"
  $lnk.WorkingDirectory = $RootDir
  $lnk.IconLocation = "$trayExe,0"
  $lnk.Description = 'Kontrol Layanan Antigravity for Microsoft Office'
  $lnk.Save()
  Write-Host "Shortcut Start Menu dibuat: $shortcutPath" -ForegroundColor Green
} catch {
  Write-Warning "Gagal membuat shortcut Start Menu: $($_.Exception.Message)"
}

if ($EnableAutoStart) {
  $runRegPath = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
  New-Item -Path $runRegPath -Force | Out-Null
  Remove-ItemProperty -Path $runRegPath -Name 'AntigravityOfficeTray' -ErrorAction SilentlyContinue
  $runCmd = "`"$trayExe`" --root `"$RootDir`" --port $Port --minimized"
  Set-ItemProperty -Path $runRegPath -Name 'AntigravityOffice' -Value $runCmd -Type String
  Write-Host 'Auto-Start Windows untuk AntigravityOffice.exe diaktifkan (tanpa jendela shell).' -ForegroundColor Green
}

# Dilewati saat dipanggil GUI Installer agar instalasi tidak tertahan prompt login
if ($agyExe -and -not $SkipLoginCheck) {
  Write-Host 'Memeriksa sesi login langganan Google (agy)...'
  $loggedIn = $false
  try {
    $usageOut = & $agyExe usage --json 2>$null
    if ($LASTEXITCODE -eq 0 -and $usageOut) {
      $usageObj = $usageOut | ConvertFrom-Json
      if ($usageObj.status -eq 'SUCCESS') {
        $loggedIn = $true
      }
    }
  } catch {
    $loggedIn = $false
  }

  if ($loggedIn) {
    Write-Host 'Sesi langganan Google sudah aktif dan siap digunakan.' -ForegroundColor Green
  } else {
    Write-Host 'Sesi Google belum aktif. Membuka login Google resmi di browser...' -ForegroundColor Yellow
    Start-Process -FilePath $agyExe -ArgumentList 'login' -WindowStyle Hidden -Wait
  }
}

if ($StartTray) {
  Start-Process -FilePath $trayExe -ArgumentList "--root `"$RootDir`" --port $Port --minimized" -WorkingDirectory $RootDir
  Write-Host 'Antigravity Office System Tray GUI dijalankan di background.' -ForegroundColor Green
}
