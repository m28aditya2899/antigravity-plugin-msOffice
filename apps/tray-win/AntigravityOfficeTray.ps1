param(
  [string]$RootDir = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)),
  [int]$Port = 3791
)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$ErrorActionPreference = 'Stop'

$bridgeEntry = Join-Path $RootDir 'apps\bridge\dist\index.js'
if (-not (Test-Path $bridgeEntry)) {
  [System.Windows.Forms.MessageBox]::Show(
    "Bridge belum di-build ($bridgeEntry). Jalankan 'npm run build' terlebih dahulu.",
    'Antigravity Office Tray',
    [System.Windows.Forms.MessageBoxButtons]::OK,
    [System.Windows.Forms.MessageBoxIcon]::Error
  ) | Out-Null
  exit 1
}

$logDir = Join-Path $env:LOCALAPPDATA 'AntigravityOffice\logs'
New-Item -ItemType Directory -Force -Path $logDir | Out-Null
$stdoutLog = Join-Path $logDir 'bridge-stdout.log'
$stderrLog = Join-Path $logDir 'bridge-stderr.log'

$script:bridgeProc = $null

function Start-BridgeProcess {
  if ($script:bridgeProc -and -not $script:bridgeProc.HasExited) {
    return
  }
  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = 'node'
  $psi.Arguments = "`"$bridgeEntry`""
  $psi.WorkingDirectory = $RootDir
  $psi.UseShellExecute = $false
  $psi.CreateNoWindow = $true
  $psi.RedirectStandardOutput = $true
  $psi.RedirectStandardError = $true

  $proc = [System.Diagnostics.Process]::Start($psi)
  $proc.BeginOutputReadLine()
  $proc.BeginErrorReadLine()
  Register-ObjectEvent -InputObject $proc -EventName OutputDataReceived -Action {
    if ($EventArgs.Data) {
      Add-Content -Path $using:stdoutLog -Value $EventArgs.Data
    }
  } | Out-Null
  Register-ObjectEvent -InputObject $proc -EventName ErrorDataReceived -Action {
    if ($EventArgs.Data) {
      Add-Content -Path $using:stderrLog -Value $EventArgs.Data
    }
  } | Out-Null
  $script:bridgeProc = $proc
}

function Stop-BridgeProcess {
  if ($script:bridgeProc -and -not $script:bridgeProc.HasExited) {
    try {
      $script:bridgeProc.Kill()
      $script:bridgeProc.WaitForExit(3000) | Out-Null
    } catch {}
  }
  $script:bridgeProc = $null
}

$runRegPath = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$runRegName = 'AntigravityOfficeTray'

function Test-AutoStartEnabled {
  try {
    $val = Get-ItemProperty -Path $runRegPath -Name $runRegName -ErrorAction Stop
    return [bool]$val.$runRegName
  } catch {
    return $false
  }
}

function Set-AutoStart([bool]$enable) {
  if ($enable) {
    $cmd = "powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$PSCommandPath`" -RootDir `"$RootDir`" -Port $Port"
    Set-ItemProperty -Path $runRegPath -Name $runRegName -Value $cmd
  } else {
    Remove-ItemProperty -Path $runRegPath -Name $runRegName -ErrorAction SilentlyContinue
  }
}

Start-BridgeProcess

$trayIcon = [System.Drawing.SystemIcons]::Application
foreach ($iconCandidate in @(
  (Join-Path $RootDir 'apps\addin\dist\assets\antigravity-icon-32.png'),
  (Join-Path $RootDir 'apps\addin\public\assets\antigravity-icon-32.png')
)) {
  if (Test-Path $iconCandidate) {
    try {
      $iconBmp = [System.Drawing.Bitmap]::FromFile($iconCandidate)
      $trayIcon = [System.Drawing.Icon]::FromHandle($iconBmp.GetHicon())
      break
    } catch {}
  }
}

$notifyIcon = New-Object System.Windows.Forms.NotifyIcon
$notifyIcon.Icon = $trayIcon
$notifyIcon.Text = "Antigravity for MS Office (localhost:$Port)"
$notifyIcon.Visible = $true

$menu = New-Object System.Windows.Forms.ContextMenuStrip
$statusItem = $menu.Items.Add('Status: Memulai Bridge...')
$statusItem.Enabled = $false
$menu.Items.Add('-') | Out-Null

$loginItem = $menu.Items.Add('Login dengan Akun Google (agy)')
$loginItem.add_Click({
  Start-Process -FilePath 'agy.exe' -ArgumentList 'acp', '--login'
})

$previewItem = $menu.Items.Add('Buka Task Pane Preview (Browser)')
$previewItem.add_Click({
  Start-Process "https://localhost:$Port/taskpane/"
})

$restartItem = $menu.Items.Add('Restart Local Bridge')
$restartItem.add_Click({
  Stop-BridgeProcess
  Start-BridgeProcess
  $notifyIcon.ShowBalloonTip(2000, 'Antigravity Office', 'Local Bridge di-restart.', [System.Windows.Forms.ToolTipIcon]::Info)
})

$autoStartItem = New-Object System.Windows.Forms.ToolStripMenuItem('Jalankan Otomatis saat Windows Mulai')
$autoStartItem.Checked = Test-AutoStartEnabled
$autoStartItem.add_Click({
  $next = -not $autoStartItem.Checked
  Set-AutoStart $next
  $autoStartItem.Checked = $next
})
$menu.Items.Add($autoStartItem) | Out-Null

$logItem = $menu.Items.Add('Buka Folder Log')
$logItem.add_Click({
  Start-Process 'explorer.exe' $logDir
})

$menu.Items.Add('-') | Out-Null
$exitItem = $menu.Items.Add('Keluar')
$exitItem.add_Click({
  $notifyIcon.Visible = $false
  Stop-BridgeProcess
  [System.Windows.Forms.Application]::Exit()
})

$notifyIcon.ContextMenuStrip = $menu

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 3000
$timer.add_Tick({
  $running = $script:bridgeProc -and -not $script:bridgeProc.HasExited
  if ($running) {
    $statusItem.Text = "Status: Aktif di 127.0.0.1:$Port"
  } else {
    $statusItem.Text = 'Status: Bridge Berhenti (Restarting...)'
    Start-BridgeProcess
  }
})
$timer.Start()

[System.Windows.Forms.Application]::Run()
