<#
.SYNOPSIS
  One-command installer (uv-style):
    irm https://raw.githubusercontent.com/Mrslimek/ZagruzkaNakladnyh/main/bootstrap.ps1 | iex
  Downloads the repository archive (no git needed), overlays it onto the
  destination folder (existing .env, pdf\, results\ and xlsx\ are preserved),
  then runs installer\install.ps1 in-place.
.PARAMETER Method
  "Zip" (default): download GitHub archive of the branch. No git required.
  "Git": clone/pull with git (installs Git on Windows via winget if missing).
.PARAMETER RepoUrl
  GitHub repository URL (used by both methods; Zip URL is derived from it).
.PARAMETER Branch
  Branch to install. Default: main.
.PARAMETER ZipUrl
  Explicit archive URL. Default: derived from RepoUrl + Branch (codeload).
.PARAMETER Dest
  Installation folder. Default $null: a folder picker dialog is shown
  (parent folder; ZagruzkaNakladnoy is created inside it, or select an
  existing ZagruzkaNakladnoy folder itself).
.PARAMETER ProxyUrl
  OpenRouter proxy override. Default $null: read from PROXY_URL in .env.
.PARAMETER EnvFile
  Path to a ready .env file to install. Default $null: installer asks interactively.
.PARAMETER DryRun
  Print the plan and exit without changing anything.
#>
param(
  [ValidateSet("Zip","Git")][string]$Method = "Zip",
  [string]$RepoUrl = "https://github.com/Mrslimek/ZagruzkaNakladnyh.git",
  [string]$Branch = "main",
  [string]$ZipUrl = $null,
  [string]$Dest = $null,
  [string]$ProxyUrl = $null,
  [string]$EnvFile = $null,
  [switch]$DryRun
)
$ErrorActionPreference = "Continue"

function Step($msg) { Write-Host "[bootstrap] $msg" }

if ([string]::IsNullOrWhiteSpace($ZipUrl)) {
  $zipBase = $RepoUrl -replace '^https://github\.com/', 'https://codeload.github.com/' -replace '\.git$', ''
  $ZipUrl = "$zipBase/zip/refs/heads/$Branch"
}

Step "Method: $Method"
Step "Repo: $RepoUrl (branch $Branch)"
if ($Method -eq "Zip") { Step "Archive: $ZipUrl" }
Step "Destination: $(if ([string]::IsNullOrWhiteSpace($Dest)) { '<choose in dialog>' } else { $Dest })"

# Folder choice happens BEFORE downloading anything, so a cancelled dialog
# changes nothing on disk. DryRun never shows the dialog.
if ($DryRun) {
  if ([string]::IsNullOrWhiteSpace($Dest)) { $Dest = "C:\1C\ZagruzkaNakladnoy" }
} elseif ([string]::IsNullOrWhiteSpace($Dest)) {
  Add-Type -AssemblyName System.Windows.Forms
  $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
  $dlg.Description = "Select parent folder for installation. Folder ZagruzkaNakladnoy will be created inside it (or select existing ZagruzkaNakladnoy folder)."
  $dlg.ShowNewFolderButton = $true
  $initial = "C:\1C"
  if (-not (Test-Path -LiteralPath $initial)) { $initial = [Environment]::GetFolderPath("Desktop") }
  $dlg.SelectedPath = $initial
  if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
    Step "Installation cancelled by user."
    exit 1
  }
  $selected = $dlg.SelectedPath
  if ((Split-Path -Leaf $selected) -eq "ZagruzkaNakladnoy") { $Dest = $selected } else { $Dest = Join-Path $selected "ZagruzkaNakladnoy" }
  Step "Selected installation folder: $Dest"
}
Step "Proxy: $(if ([string]::IsNullOrWhiteSpace($ProxyUrl)) { '<from .env PROXY_URL>' } else { $ProxyUrl })"

$installer = Join-Path $Dest "installer\install.ps1"

if ($Method -eq "Git") {
  # git: install via winget if missing
  if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
    Step "git not found, installing Git.Git via winget..."
    if ($DryRun) { Step "DRY-RUN: winget install --id Git.Git -e" }
    else {
      winget install --id Git.Git -e --accept-package-agreements --accept-source-agreements --silent
      if ($LASTEXITCODE -ne 0) { throw "winget install Git.Git failed with exit code $LASTEXITCODE" }
    }
  } else {
    Step "git found: $((Get-Command git).Source)"
  }

  $gitDir = Join-Path $Dest ".git"
  if (Test-Path -LiteralPath $gitDir) {
    Step "Existing clone found, updating (git pull --ff-only)..."
    if ($DryRun) { Step "DRY-RUN: git -C `"$Dest`" pull --ff-only" }
    else {
      git -C $Dest pull --ff-only
      if ($LASTEXITCODE -ne 0) { throw "git pull failed with exit code $LASTEXITCODE" }
    }
  } else {
    Step "Cloning repository..."
    if ($DryRun) { Step "DRY-RUN: git clone --branch $Branch `"$RepoUrl`" `"$Dest`"" }
    else {
      $parent = Split-Path -Parent $Dest
      New-Item -ItemType Directory -Force -Path $parent | Out-Null
      git clone --branch $Branch $RepoUrl $Dest
      if ($LASTEXITCODE -ne 0) { throw "git clone failed with exit code $LASTEXITCODE" }
    }
  }
} else {
  # Zip: download archive, expand, overlay onto Dest (no mirror delete:
  # existing .env, pdf\, results\, xlsx\ and .venv are preserved).
  if ($DryRun) {
    Step "DRY-RUN: Invoke-WebRequest $ZipUrl -> <temp>\repo.zip"
    Step "DRY-RUN: Expand-Archive -> <temp>\extracted"
    Step "DRY-RUN: robocopy <extracted>\ZagruzkaNakladnyh-$Branch `"$Dest`" /E (no mirror)"
  } else {
    $tmpRoot = Join-Path $env:TEMP ("zagruzka_bootstrap_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
    New-Item -ItemType Directory -Force -Path $tmpRoot | Out-Null
    try {
      $zipFile = Join-Path $tmpRoot "repo.zip"
      Step "Downloading archive..."
      Invoke-WebRequest -Uri $ZipUrl -OutFile $zipFile -UseBasicParsing
      $extractDir = Join-Path $tmpRoot "extracted"
      Expand-Archive -LiteralPath $zipFile -DestinationPath $extractDir -Force
      $inner = Get-ChildItem -LiteralPath $extractDir -Directory | Select-Object -First 1
      if (-not $inner -or -not (Test-Path -LiteralPath (Join-Path $inner.FullName "installer\install.ps1"))) {
        throw "Downloaded archive does not contain installer\install.ps1"
      }
      New-Item -ItemType Directory -Force -Path $Dest | Out-Null
      Step "Copying files to $Dest (existing .env/pdf/results/xlsx preserved)..."
      robocopy $inner.FullName $Dest /E /R:2 /W:1 /NFL /NDL /NJH /NJS | Out-Null
      if ($LASTEXITCODE -gt 7) { throw "robocopy failed with exit code $LASTEXITCODE" }
    } finally {
      Remove-Item -LiteralPath $tmpRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
  }
}

if ($DryRun) {
  $proxyArg = if ([string]::IsNullOrWhiteSpace($ProxyUrl)) { "" } else { " -ProxyUrl `"$ProxyUrl`"" }
  $envArg = if ([string]::IsNullOrWhiteSpace($EnvFile)) { "" } else { " -EnvFile `"$EnvFile`"" }
  Step "DRY-RUN: powershell -File `"$installer`" -Root `"$Dest`"$proxyArg$envArg"
  Step "Done (dry run)."
  return
}

if (-not (Test-Path -LiteralPath $installer)) { throw "installer not found after download/clone: $installer" }
Step "Running installer..."
$installerArgs = @("-NoProfile","-ExecutionPolicy","Bypass","-File",$installer,"-Root",$Dest)
if (-not [string]::IsNullOrWhiteSpace($ProxyUrl)) { $installerArgs += @("-ProxyUrl",$ProxyUrl) }
if (-not [string]::IsNullOrWhiteSpace($EnvFile)) { $installerArgs += @("-EnvFile",$EnvFile) }
& powershell @installerArgs
if ($LASTEXITCODE -ne 0) { throw "installer failed with exit code $LASTEXITCODE" }
Step "Done. PDFs go to: $(Join-Path $Dest 'pdf')"
Step "Ready XLSX + 1C processing (.ert): $(Join-Path $Dest 'xlsx\zagruzka_nakladnoy')"
