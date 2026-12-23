param(
  [string]$Root = $null,
  [switch]$KeepUv
)
$ErrorActionPreference = "Continue"

if ([string]::IsNullOrWhiteSpace($Root)) {
  Add-Type -AssemblyName System.Windows.Forms
  $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
  $dlg.Description = "Select the ZagruzkaNakladnoy installation folder to remove (or its parent folder)."
  $dlg.ShowNewFolderButton = $false
  $initial = "C:\1C\ZagruzkaNakladnoy"
  if (-not (Test-Path -LiteralPath $initial)) { $initial = [Environment]::GetFolderPath("Desktop") }
  $dlg.SelectedPath = $initial
  if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
    Write-Host "Uninstall cancelled by user."
    exit 1
  }
  $selected = $dlg.SelectedPath
  if ((Split-Path -Leaf $selected) -eq "ZagruzkaNakladnoy" -or (Test-Path -LiteralPath (Join-Path $selected "pipeline\watcher.py")) -or (Test-Path -LiteralPath (Join-Path $selected "watcher.py"))) {
    $Root = $selected
  } else {
    $Root = Join-Path $selected "ZagruzkaNakladnoy"
  }
}
Write-Host "=== ZagruzkaNakladnoy uninstall ==="
Write-Host "Installation folder: $Root"

# Safety: never delete a git working copy or an arbitrary folder.
if (Test-Path -LiteralPath (Join-Path $Root ".git")) {
  Write-Host "Refusing to delete: $Root looks like a git repository (.git found). Pick the installed folder instead."
  exit 1
}
$looksLikeInstall = (Test-Path -LiteralPath (Join-Path $Root "pipeline\watcher.py")) -or
                     (Test-Path -LiteralPath (Join-Path $Root "watcher.py")) -or
                     (Test-Path -LiteralPath (Join-Path $Root "xlsx\zagruzka_nakladnoy\zagruzka_nakladnoy.ert")) -or
                     (Test-Path -LiteralPath (Join-Path $Root "trusted\zagruzka_nakladnoy\zagruzka_nakladnoy.ert"))
if ((Test-Path -LiteralPath $Root) -and -not $looksLikeInstall) {
  Write-Host "Refusing to delete: $Root does not look like a ZagruzkaNakladnoy installation (no pipeline\watcher.py)."
  exit 1
}

Write-Host "Stopping scheduled task..."
Stop-ScheduledTask -TaskName "ZagruzkaNakladnoyWatcher" -ErrorAction SilentlyContinue
Unregister-ScheduledTask -TaskName "ZagruzkaNakladnoyWatcher" -Confirm:$false -ErrorAction SilentlyContinue

Write-Host "Stopping watcher processes from this installation..."
$rootEsc = [regex]::Escape($Root)
Get-CimInstance Win32_Process | Where-Object {
  $_.Name -like "pythonw*" -and $_.CommandLine -match $rootEsc -and $_.CommandLine -like "*watcher.py*"
} | ForEach-Object {
  Write-Host "killing pid=$($_.ProcessId)"
  Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue
}
Start-Sleep -Seconds 2

Write-Host "Removing Excel trusted locations for this installation..."
$base = "HKCU:\Software\Microsoft\Office\16.0\Excel\Security\Trusted Locations"
Get-ChildItem -LiteralPath $base -ErrorAction SilentlyContinue | ForEach-Object {
  $p = (Get-ItemProperty -LiteralPath $_.PSPath -ErrorAction SilentlyContinue).Path
  if ($p -and ($p.StartsWith($Root))) {
    Remove-Item -LiteralPath $_.PSPath -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host "removed trusted location $($_.PSChildName) ($p)"
  }
}

Write-Host "Clearing proxy variables set by older installer versions (user level)..."
foreach ($n in @("HTTPS_PROXY","https_proxy","HTTP_PROXY","http_proxy","ALL_PROXY","all_proxy")) {
  [Environment]::SetEnvironmentVariable($n, $null, "User")
}

if (Test-Path -LiteralPath $Root) {
  Remove-Item -LiteralPath $Root -Recurse -Force
  Write-Host "removed $Root"
} else {
  Write-Host "installation folder already absent: $Root"
}
$parent = Split-Path -Parent $Root
if ((Test-Path -LiteralPath $parent) -and -not (Get-ChildItem -LiteralPath $parent -Force)) {
  Remove-Item -LiteralPath $parent -Force -ErrorAction SilentlyContinue
  Write-Host "removed empty parent $parent"
}

if (-not $KeepUv) {
  Write-Host "Removing uv (installed by this installer)..."
  foreach ($f in @("$env:USERPROFILE\.local\bin\uv.exe","$env:USERPROFILE\.local\bin\uvx.exe","$env:USERPROFILE\.local\bin\uvw.exe")) {
    if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue }
  }
  foreach ($d in @("$env:APPDATA\uv","$env:LOCALAPPDATA\uv")) {
    if (Test-Path -LiteralPath $d) { Remove-Item -LiteralPath $d -Recurse -Force -ErrorAction SilentlyContinue }
  }
} else {
  Write-Host "Keeping uv (-KeepUv)."
}

Write-Host "=== DONE ==="
Write-Host "Removed: watcher task, trusted location, user proxy vars, installation folder$($(if (-not $KeepUv) { ', uv' }))."
Write-Host "Note: Tailscale and Excel/1C themselves are NOT removed."
