param(
  [string]$Root = $null,
  [string]$ProxyUrl = $null
)

function Read-EnvValue([string]$Path, [string]$Key) {
  if (-not (Test-Path -LiteralPath $Path)) { return $null }
  foreach ($line in (Get-Content -LiteralPath $Path -Encoding UTF8)) {
    $t = $line.Trim()
    if ($t -and -not $t.StartsWith("#") -and $t.StartsWith("$Key=")) {
      return $t.Substring($Key.Length + 1).Trim().Trim('"').Trim("'")
    }
  }
  return $null
}
$ErrorActionPreference = "Continue"
$Pkg = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($Root)) {
  Add-Type -AssemblyName System.Windows.Forms
  $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
  $dlg.Description = "Select parent folder for installation. Folder ZagruzkaNakladnoy will be created inside it (or select existing ZagruzkaNakladnoy folder)."
  $dlg.ShowNewFolderButton = $true
  $initial = "C:\1C"
  if (-not (Test-Path -LiteralPath $initial)) { $initial = [Environment]::GetFolderPath("Desktop") }
  $dlg.SelectedPath = $initial
  if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
    Write-Host "Installation cancelled by user."
    exit 1
  }
  $selected = $dlg.SelectedPath
  if ((Split-Path -Leaf $selected) -eq "ZagruzkaNakladnoy") { $Root = $selected } else { $Root = Join-Path $selected "ZagruzkaNakladnoy" }
  Write-Host "Selected installation folder: $Root"
}
# Source layout detection:
# - package/zip layout: <source>\pipeline\watcher.py + <source>\trusted\...
# - git repo layout:    <source>\watcher.py + <source>\1c\... (installer\install.ps1)
$SourceRoot = Split-Path -Parent $Pkg
$PipelineSource = $null
if (Test-Path -LiteralPath (Join-Path $SourceRoot "pipeline\watcher.py")) { $PipelineSource = Join-Path $SourceRoot "pipeline" }
elseif (Test-Path -LiteralPath (Join-Path $SourceRoot "watcher.py")) { $PipelineSource = $SourceRoot }
$TrustedSource = $null
if (Test-Path -LiteralPath (Join-Path $SourceRoot "trusted\zagruzka_nakladnoy")) { $TrustedSource = Join-Path $SourceRoot "trusted\zagruzka_nakladnoy" }
elseif (Test-Path -LiteralPath (Join-Path $SourceRoot "1c\zagruzka_nakladnoy.ert")) { $TrustedSource = Join-Path $SourceRoot "1c" }
if (-not $PipelineSource) { throw "Cannot find pipeline sources (watcher.py) relative to $Pkg" }

$InPlace = ($PipelineSource -eq $Root)
if ($InPlace) { $Pipeline = $Root } else { $Pipeline = Join-Path $Root "pipeline" }
$Assets = Join-Path $Root "assets"
$Trusted = Join-Path $Root "trusted\zagruzka_nakladnoy"
Write-Host "=== ZagruzkaNakladnoy installer ==="
Write-Host "Root: $Root"
Write-Host "Pipeline source: $PipelineSource (in-place: $InPlace)"
Write-Host "Trusted folder: $Trusted"
# Proxy resolution: explicit param > PROXY_URL env var > .env next to sources. Empty = direct.
if ([string]::IsNullOrWhiteSpace($ProxyUrl)) { $ProxyUrl = $env:PROXY_URL }
if ([string]::IsNullOrWhiteSpace($ProxyUrl)) { $ProxyUrl = Read-EnvValue (Join-Path $PipelineSource ".env") "PROXY_URL" }
Write-Host "Proxy for OpenRouter: $(if ([string]::IsNullOrWhiteSpace($ProxyUrl)) { '<none, direct>' } else { $ProxyUrl })"

foreach ($d in @($Pipeline, $Assets, $Trusted, (Join-Path $Pipeline "results"))) {
  New-Item -ItemType Directory -Force -Path $d | Out-Null
}
if (-not $InPlace) {
  Get-ChildItem -LiteralPath $PipelineSource -Force |
    Where-Object { $_.Name -notin @(".venv","results","assets","__pycache__","watcher_state.json","watcher.log","proxy.txt",".env") } |
    ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $Pipeline -Recurse -Force }
}
if ($TrustedSource -and ((Join-Path $TrustedSource "zagruzka_nakladnoy.ert") -ne (Join-Path $Trusted "zagruzka_nakladnoy.ert"))) {
  Copy-Item -Path (Join-Path $TrustedSource "*") -Destination $Trusted -Force
}
Write-Host "Files copied."

# Local config: fill from template only if missing (never overwrite real .env).
$envDest = Join-Path $Pipeline ".env"
$envExample = Join-Path $PipelineSource ".env.example"
if ((-not (Test-Path -LiteralPath $envDest)) -and (Test-Path -LiteralPath $envExample)) {
  Copy-Item -LiteralPath $envExample -Destination $envDest -Force
  Write-Host ".env created from .env.example (fill in OPENROUTER_API_KEY, RECEIVER_*, PROXY_URL)."
}
if (-not [string]::IsNullOrWhiteSpace($ProxyUrl)) {
  Set-Content -LiteralPath (Join-Path $Pipeline "proxy.txt") -Value $ProxyUrl -Encoding ASCII
  Write-Host "proxy.txt written."
} else {
  $oldProxy = Join-Path $Pipeline "proxy.txt"
  if (Test-Path -LiteralPath $oldProxy) { Remove-Item -LiteralPath $oldProxy -Force }
  Write-Host "No proxy configured (direct connection)."
}

if (-not (Get-Command uv -ErrorAction SilentlyContinue)) {
  Write-Host "Installing uv (user scope)..."
  Invoke-RestMethod -Uri "https://astral.sh/uv/install.ps1" | Invoke-Expression
  $env:Path = $env:Path + ";$env:USERPROFILE\.local\bin"
}
$uv = Get-Command uv -ErrorAction SilentlyContinue
if (-not $uv) { $uvPath = Join-Path $env:USERPROFILE ".local\bin\uv.exe" } else { $uvPath = $uv.Source }
Write-Host "uv: $uvPath"
Push-Location $Pipeline
& $uvPath sync
$syncCode = $LASTEXITCODE
Write-Host "uv sync exit=$syncCode"
Pop-Location
if ($syncCode -ne 0) { throw "uv sync failed with exit code $syncCode" }

$excelBase = "HKCU:\Software\Microsoft\Office\16.0\Excel\Security\Trusted Locations"
New-Item -Path $excelBase -Force | Out-Null
$idx = 0
while (Test-Path -LiteralPath "$excelBase\Location$idx") { $idx++ }
$locKey = "$excelBase\Location$idx"
New-Item -Path $locKey -Force | Out-Null
$trustedPath = $Trusted
if (-not $trustedPath.EndsWith("\")) { $trustedPath = $trustedPath + "\" }
New-ItemProperty -Path $locKey -Name "Path" -Value $trustedPath -PropertyType String -Force | Out-Null
New-ItemProperty -Path $locKey -Name "AllowSubfolders" -Value 1 -PropertyType DWord -Force | Out-Null
New-ItemProperty -Path $locKey -Name "Description" -Value "Invoices for 1C loading" -PropertyType String -Force | Out-Null
Write-Host "Excel trusted location registered: $trustedPath"

# Proxy is scoped to watcher via pipeline\proxy.txt / .env only.
# Do NOT persist HTTPS_PROXY in user environment: it leaks into every
# user process and breaks all traffic if the proxy host is down.
if (-not [string]::IsNullOrWhiteSpace($ProxyUrl)) {
  $env:HTTPS_PROXY = $ProxyUrl
  $env:https_proxy = $ProxyUrl
  Write-Host "Proxy set for this installer process only (not persisted)."
}

$pythonw = Join-Path $Pipeline ".venv\Scripts\pythonw.exe"
if (-not (Test-Path -LiteralPath $pythonw)) { throw "pythonw.exe not found after uv sync: $pythonw" }
$action = New-ScheduledTaskAction -Execute $pythonw -Argument "watcher.py --inbox `"$Assets`" --trusted-dir `"$Trusted`"" -WorkingDirectory $Pipeline
$trigger = New-ScheduledTaskTrigger -AtLogon -User $env:USERNAME
$settings = New-ScheduledTaskSettingsSet -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1) -ExecutionTimeLimit (New-TimeSpan -Seconds 0) -MultipleInstances IgnoreNew -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
Register-ScheduledTask -TaskName "ZagruzkaNakladnoyWatcher" -Action $action -Trigger $trigger -Settings $settings -Description "Watcher: PDF invoices -> OCR -> canonical XLSX to trusted folder" -Force | Out-Null
Start-ScheduledTask -TaskName "ZagruzkaNakladnoyWatcher"
Start-Sleep -Seconds 5
$task = Get-ScheduledTask -TaskName "ZagruzkaNakladnoyWatcher"
Write-Host "Task state: $($task.State)"
Write-Host "=== DONE ==="
Write-Host "PDF inbox: $Assets"
Write-Host "Ready XLSX + 1C processing: $Trusted"
Write-Host "Open there: zagruzka_nakladnoy.ert via 1C File > Open"
Write-Host "Log: $Pipeline\watcher.log"
Write-Host "NOTE: sign in to Tailscale (same account as Mac) and keep Mac tinyproxy running during processing."
