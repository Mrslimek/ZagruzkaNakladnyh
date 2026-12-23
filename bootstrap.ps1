<#
.SYNOPSIS
  One-command installer (uv-style):
    irm https://raw.githubusercontent.com/viktorr9546/zagruzka-nakladnoy/main/bootstrap.ps1 | iex
  Clones or updates this repository, then runs installer\install.ps1 in-place.
.PARAMETER RepoUrl
  Git repository URL. Default assumes GitHub account "viktorr9546" — adjust if different.
.PARAMETER Dest
  Installation folder (the clone itself). Default: picked interactively? No — default C:\1C\ZagruzkaNakladnoy.
.PARAMETER ProxyUrl
  OpenRouter proxy override (e.g. tinyproxy on a Mac over Tailscale).
  Default $null: value is read from PROXY_URL in the clone's .env (see .env.example).
.PARAMETER DryRun
  Print the plan and exit without changing anything.
#>
param(
  [string]$RepoUrl = "https://github.com/viktorr9546/zagruzka-nakladnoy.git",
  [string]$Dest = "C:\1C\ZagruzkaNakladnoy",
  [string]$ProxyUrl = $null,
  [switch]$DryRun
)
$ErrorActionPreference = "Continue"

function Step($msg) { Write-Host "[bootstrap] $msg" }

Step "Repo: $RepoUrl"
Step "Destination: $Dest"
Step "Proxy: $(if ([string]::IsNullOrWhiteSpace($ProxyUrl)) { '<from .env PROXY_URL>' } else { $ProxyUrl })"

# 1) git: install via winget if missing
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

# 2) clone or update
$gitDir = Join-Path $Dest ".git"
$installer = Join-Path $Dest "installer\install.ps1"
if (Test-Path -LiteralPath $gitDir) {
  Step "Existing clone found, updating (git pull --ff-only)..."
  if ($DryRun) { Step "DRY-RUN: git -C `"$Dest`" pull --ff-only" }
  else {
    git -C $Dest pull --ff-only
    if ($LASTEXITCODE -ne 0) { throw "git pull failed with exit code $LASTEXITCODE" }
  }
} else {
  Step "Cloning repository..."
  if ($DryRun) { Step "DRY-RUN: git clone `"$RepoUrl`" `"$Dest`"" }
  else {
    $parent = Split-Path -Parent $Dest
    New-Item -ItemType Directory -Force -Path $parent | Out-Null
    git clone $RepoUrl $Dest
    if ($LASTEXITCODE -ne 0) { throw "git clone failed with exit code $LASTEXITCODE" }
  }
}

if ($DryRun) {
  $proxyArg = if ([string]::IsNullOrWhiteSpace($ProxyUrl)) { "" } else { " -ProxyUrl `"$ProxyUrl`"" }
  Step "DRY-RUN: powershell -File `"$installer`" -Root `"$Dest`"$proxyArg"
  Step "Done (dry run)."
  return
}

if (-not (Test-Path -LiteralPath $installer)) { throw "installer not found after clone: $installer" }
Step "Running installer from clone..."
$installerArgs = @("-NoProfile","-ExecutionPolicy","Bypass","-File",$installer,"-Root",$Dest)
if (-not [string]::IsNullOrWhiteSpace($ProxyUrl)) { $installerArgs += @("-ProxyUrl",$ProxyUrl) }
& powershell @installerArgs
if ($LASTEXITCODE -ne 0) { throw "installer failed with exit code $LASTEXITCODE" }
Step "Done. PDFs go to: $(Join-Path $Dest 'assets')"
Step "Ready XLSX + 1C processing (.ert): $(Join-Path $Dest 'trusted\zagruzka_nakladnoy')"
