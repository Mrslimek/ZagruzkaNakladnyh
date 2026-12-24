param(
  [string]$Root = $null,
  [string]$ProxyUrl = $null,
  [string]$EnvFile = $null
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
# - package/zip layout: <source>\pipeline\watcher.py + <source>\xlsx\...
# - git repo layout:    <source>\watcher.py + <source>\1c\... (installer\install.ps1)
$SourceRoot = Split-Path -Parent $Pkg
$PipelineSource = $null
if (Test-Path -LiteralPath (Join-Path $SourceRoot "pipeline\watcher.py")) { $PipelineSource = Join-Path $SourceRoot "pipeline" }
elseif (Test-Path -LiteralPath (Join-Path $SourceRoot "watcher.py")) { $PipelineSource = $SourceRoot }
$TrustedSource = $null
if (Test-Path -LiteralPath (Join-Path $SourceRoot "xlsx\zagruzka_nakladnoy")) { $TrustedSource = Join-Path $SourceRoot "xlsx\zagruzka_nakladnoy" }
elseif (Test-Path -LiteralPath (Join-Path $SourceRoot "1c\zagruzka_nakladnoy.ert")) { $TrustedSource = Join-Path $SourceRoot "1c" }
if (-not $PipelineSource) { throw "Cannot find pipeline sources (watcher.py) relative to $Pkg" }

# Optional: pick the local .env file now, before the watcher is first started.
# If the user picks one, it is copied into the installation as-is and the watcher
# reads it on first start - no manual editing and no task restart afterwards.
# Cancel = continue with a template .env (fill it in later, then restart the task).
if ([string]::IsNullOrWhiteSpace($EnvFile)) {
  Add-Type -AssemblyName System.Windows.Forms
  $fd = New-Object System.Windows.Forms.OpenFileDialog
  $fd.Title = "Select .env file (API key, proxy, receiver requisites). Cancel to create an empty template."
  $fd.Filter = "All files (*.*)|*.*"
  $fd.FileName = ".env"
  $fd.InitialDirectory = $PipelineSource
  if ($fd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
    $EnvFile = $fd.FileName
    Write-Host "Selected .env file: $EnvFile"
  } else {
    Write-Host "No .env file selected - a template will be created; fill it in and restart the watcher task afterwards."
  }
} elseif (-not (Test-Path -LiteralPath $EnvFile)) {
  throw "EnvFile not found: $EnvFile"
}

$InPlace = ($PipelineSource -eq $Root)
if ($InPlace) { $Pipeline = $Root } else { $Pipeline = Join-Path $Root "pipeline" }
$PdfInbox = Join-Path $Root "pdf"
$Trusted = Join-Path $Root "xlsx\zagruzka_nakladnoy"
Write-Host "=== ZagruzkaNakladnoy installer ==="
Write-Host "Root: $Root"
Write-Host "Pipeline source: $PipelineSource (in-place: $InPlace)"
Write-Host "Trusted folder: $Trusted"
# Proxy resolution: explicit param > PROXY_URL env var > selected .env > .env next to sources.
if ([string]::IsNullOrWhiteSpace($ProxyUrl)) { $ProxyUrl = $env:PROXY_URL }
if ([string]::IsNullOrWhiteSpace($ProxyUrl) -and $EnvFile) { $ProxyUrl = Read-EnvValue $EnvFile "PROXY_URL" }
if ([string]::IsNullOrWhiteSpace($ProxyUrl)) { $ProxyUrl = Read-EnvValue (Join-Path $PipelineSource ".env") "PROXY_URL" }
Write-Host "Proxy for OpenRouter: $(if ([string]::IsNullOrWhiteSpace($ProxyUrl)) { '<none, direct>' } else { $ProxyUrl })"

foreach ($d in @($Pipeline, $PdfInbox, $Trusted, (Join-Path $Pipeline "results"))) {
  New-Item -ItemType Directory -Force -Path $d | Out-Null
}
if (-not $InPlace) {
  Get-ChildItem -LiteralPath $PipelineSource -Force |
    Where-Object { $_.Name -notin @(".venv","results","assets","pdf","__pycache__","watcher_state.json","watcher.log","proxy.txt",".env") } |
    ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $Pipeline -Recurse -Force }
}
if ($TrustedSource -and ((Join-Path $TrustedSource "zagruzka_nakladnoy.ert") -ne (Join-Path $Trusted "zagruzka_nakladnoy.ert"))) {
  Copy-Item -Path (Join-Path $TrustedSource "*") -Destination $Trusted -Force
}
Write-Host "Files copied."

# Local config: an explicitly selected .env wins; otherwise fill from template only if missing.
$envDest = Join-Path $Pipeline ".env"
$envExample = Join-Path $PipelineSource ".env.example"
if ($EnvFile -and ((Resolve-Path -LiteralPath $EnvFile).Path -ne $envDest)) {
  Copy-Item -LiteralPath $EnvFile -Destination $envDest -Force
  Write-Host ".env installed from selected file: $EnvFile"
} elseif (-not (Test-Path -LiteralPath $envDest)) {
  if (Test-Path -LiteralPath $envExample) {
    Copy-Item -LiteralPath $envExample -Destination $envDest -Force
    Write-Host ".env created from .env.example (fill in OPENROUTER_API_KEY, RECEIVER_*, PROXY_URL, then restart the watcher task)."
  }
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
$trustedPath = $Trusted
if (-not $trustedPath.EndsWith("\")) { $trustedPath = $trustedPath + "\" }
$alreadyTrusted = $false
Get-ChildItem -LiteralPath $excelBase -ErrorAction SilentlyContinue | ForEach-Object {
  $existing = (Get-ItemProperty -LiteralPath $_.PSPath -ErrorAction SilentlyContinue).Path
  if ($existing -and ($existing.TrimEnd("\") -eq $Trusted.TrimEnd("\"))) { $alreadyTrusted = $true }
}
if ($alreadyTrusted) {
  Write-Host "Excel trusted location already registered: $trustedPath"
} else {
  $idx = 0
  while (Test-Path -LiteralPath "$excelBase\Location$idx") { $idx++ }
  $locKey = "$excelBase\Location$idx"
  New-Item -Path $locKey -Force | Out-Null
  New-ItemProperty -Path $locKey -Name "Path" -Value $trustedPath -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $locKey -Name "AllowSubfolders" -Value 1 -PropertyType DWord -Force | Out-Null
  New-ItemProperty -Path $locKey -Name "Description" -Value "Invoices for 1C loading" -PropertyType String -Force | Out-Null
  Write-Host "Excel trusted location registered: $trustedPath"
}

# Remember the trusted xlsx folder for the 1C processing: on open it prefills
# the batch folder field and starts the folder picker there.
$regBase = "HKCU:\Software\ZagruzkaNakladnoy"
New-Item -Path $regBase -Force | Out-Null
New-ItemProperty -Path $regBase -Name "XlsxDir" -Value $Trusted -PropertyType String -Force | Out-Null
Write-Host "Default xlsx folder for 1C processing registered: $Trusted"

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
$action = New-ScheduledTaskAction -Execute $pythonw -Argument "watcher.py --inbox `"$PdfInbox`" --xlsx-dir `"$Trusted`"" -WorkingDirectory $Pipeline
$trigger = New-ScheduledTaskTrigger -AtLogon -User $env:USERNAME
$settings = New-ScheduledTaskSettingsSet -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1) -ExecutionTimeLimit (New-TimeSpan -Seconds 0) -MultipleInstances IgnoreNew -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
Register-ScheduledTask -TaskName "ZagruzkaNakladnoyWatcher" -Action $action -Trigger $trigger -Settings $settings -Description "Watcher: PDF invoices -> OCR -> canonical XLSX to trusted folder" -Force | Out-Null
Start-ScheduledTask -TaskName "ZagruzkaNakladnoyWatcher"
Start-Sleep -Seconds 5
$task = Get-ScheduledTask -TaskName "ZagruzkaNakladnoyWatcher"
Write-Host "Task state: $($task.State)"
Write-Host "=== DONE ==="
Write-Host "PDF inbox: $PdfInbox"
Write-Host "Ready XLSX + 1C processing: $Trusted"
Write-Host "Open there: zagruzka_nakladnoy.ert via 1C File > Open"
Write-Host "Log: $Pipeline\watcher.log"
Write-Host "NOTE: sign in to Tailscale (same account as Mac) and keep Mac tinyproxy running during processing."
