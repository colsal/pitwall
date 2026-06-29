<#
.SYNOPSIS
  One-shot installer for the Pitwall bridge. Builds both halves and registers the
  Excel add-in with the CORRECT bitness, so Excel loads it cleanly - no "file format
  and extension don't match" error, no sheet of encoded cells, no #NAME?.

.DESCRIPTION
  Why this exists: the build produces BOTH a 32-bit (Pitwall.Addin-packed.xll) and a
  64-bit (Pitwall.Addin64-packed.xll) add-in. Loading the wrong one into Excel is the
  single most common failure (64-bit Excel can't load the 32-bit .xll - it tries to
  OPEN it as a workbook instead, hence the garbage cells). This script detects Excel's
  bitness and installs the matching file, so a novice never has to choose.

  What it does:
   1. Builds the Excel add-in (Release) and copies the bitness-matched .xll to a stable,
      findable home:  Documents\Pitwall\Addin\Pitwall.Addin.xll
   2. Registers it with Excel (HKCU Options OPEN), first removing any old Pitwall entry
      so a stale 32-bit registration can't shadow the new one. Takes effect next Excel start.
   3. Builds the HH plugin (it auto-deploys to Documents\HH Timing\Plugins\JournalBridge),
      unless HH Timing is running (it locks the DLL) - then it tells you to close HH and skips.

.PARAMETER Uninstall
  Remove the Pitwall add-in registration from Excel. Leaves the copied files in place.

.PARAMETER NoRegister
  Build and copy the .xll but don't touch the registry. You'd then add it once via
  File > Options > Add-ins > Manage: Excel Add-ins > Go > Browse to the path it prints.

.PARAMETER NoPlugin
  Only (re)install the Excel add-in; skip building/deploying the HH plugin.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File Install-Pitwall.ps1
.EXAMPLE
  powershell -ExecutionPolicy Bypass -File Install-Pitwall.ps1 -Uninstall
#>
[CmdletBinding()]
param(
  [switch] $Uninstall,
  [switch] $NoRegister,
  [switch] $NoPlugin,
  [switch] $NoBuild,        # install from the last build (e.g. a machine with no .NET SDK)
  [switch] $NoShortcut      # don't drop a "Pitwall Setup" shortcut on the Desktop
)

$ErrorActionPreference = 'Stop'

# --- Layout ------------------------------------------------------------------
$winDir      = Split-Path -Parent $PSScriptRoot               # ...\src\windows
$addinProj   = Join-Path $winDir 'Pitwall.Addin\Pitwall.Addin.csproj'
$pluginProj  = Join-Path $winDir 'HHTiming.JournalPlugin\HHTiming.JournalPlugin.csproj'
$addinHome   = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Pitwall\Addin'
$installedXll = Join-Path $addinHome 'Pitwall.Addin.xll'

function Get-ExcelOptionsKey {
  # Newest Office version present under HKCU (16.0 = 2016/2019/2021/365).
  $base = 'HKCU:\Software\Microsoft\Office'
  if (-not (Test-Path $base)) { return 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options' }
  $ver = Get-ChildItem $base |
         Where-Object { $_.PSChildName -match '^\d+\.\d+$' -and (Test-Path (Join-Path $_.PSPath 'Excel')) } |
         Sort-Object { [double]$_.PSChildName } -Descending |
         Select-Object -First 1
  if ($ver) { return (Join-Path $ver.PSPath 'Excel\Options') }
  return 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
}

function Get-ExcelIs64 {
  # Prefer ClickToRun (modern Office). Fall back to Outlook bitness, then OS bitness.
  try {
    $p = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction Stop).Platform
    if ($p) { return ($p -eq 'x64') }
  } catch { }
  try {
    $b = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\16.0\Outlook' -ErrorAction Stop).Bitness
    if ($b) { return ($b -eq 'x64') }
  } catch { }
  return [Environment]::Is64BitOperatingSystem
}

function New-SetupShortcut {
  # Drop a double-clickable "Pitwall Setup" shortcut on the Desktop so the operator
  # never has to find the script under src\windows\tools. Best-effort; never fatal.
  try {
    $cmd = Join-Path $PSScriptRoot 'Install-Pitwall.cmd'
    if (-not (Test-Path $cmd)) { return }
    $desktop = [Environment]::GetFolderPath('Desktop')
    $lnk = Join-Path $desktop 'Pitwall Setup.lnk'
    $sh = New-Object -ComObject WScript.Shell
    $s = $sh.CreateShortcut($lnk)
    $s.TargetPath = $cmd
    $s.WorkingDirectory = $PSScriptRoot
    $s.Description = 'Install / update the Pitwall race bridge'
    $s.Save()
    Write-Host "Desktop shortcut: $lnk"
  } catch { }
}

function Set-RollForward {
  # THE fix for the ".NET Desktop Runtime 6.0.2 not found" load error. The packed .xll
  # (ExcelDna 1.8.0) hard-codes a request for Microsoft.WindowsDesktop.App 6.0.2 and does
  # NOT bake a roll-forward value, so on a machine that only has a newer runtime (e.g. .NET
  # 10) the host can't resolve it. Setting DOTNET_ROLL_FORWARD=Major tells the .NET host to
  # roll that request forward onto any newer major that IS installed. Proven against a
  # WindowsDesktop 6.0.2 request rolling onto .NET 10. User-scoped and reversible.
  param([switch] $Remove)
  $val = $null; if (-not $Remove) { $val = 'Major' }
  [Environment]::SetEnvironmentVariable('DOTNET_ROLL_FORWARD', $val, 'User')
}

function Test-CompatibleRuntime {
  # With DOTNET_ROLL_FORWARD=Major the host rolls its 6.0.2 request forward, so ANY
  # WindowsDesktop runtime >= 6 satisfies it. Check the shared install dir directly (works
  # even when the `dotnet` CLI isn't on PATH). Returns $true if a usable runtime exists.
  $root = Join-Path $env:ProgramFiles 'dotnet\shared\Microsoft.WindowsDesktop.App'
  if (Test-Path $root) {
    foreach ($d in Get-ChildItem $root -Directory -ErrorAction SilentlyContinue) {
      if ($d.Name -match '^(\d+)\.' -and [int]$Matches[1] -ge 6) { return $true }
    }
  }
  return $false
}

function Confirm-DotnetRuntime {
  # Don't let the operator discover a missing runtime as a cryptic Excel error on load.
  # Catch it here with a clear message and, if winget is available, install it.
  if (Test-CompatibleRuntime) { return }
  Write-Host ""
  Write-Host "No .NET Desktop Runtime (x64) was found - the add-in needs one to run."
  $wg = Get-Command winget -ErrorAction SilentlyContinue
  if ($wg) {
    Write-Host "Installing the .NET 8 Desktop Runtime via winget (a UAC prompt may appear)..."
    winget install --id Microsoft.DotNet.DesktopRuntime.8 -e --silent `
      --accept-source-agreements --accept-package-agreements
    if (-not (Test-CompatibleRuntime)) {
      Write-Host "Automatic install didn't complete. Install manually (see link below)."
    }
  }
  if (-not (Test-CompatibleRuntime)) {
    Write-Host "Download: https://dotnet.microsoft.com/download/dotnet/8.0/runtime"
    Write-Host "  -> choose '.NET Desktop Runtime 8.x' x64, then restart Excel."
  }
}

function Set-PitwallRegistration {
  param([string] $XllPath, [switch] $Remove)
  $optKey = Get-ExcelOptionsKey
  if (-not (Test-Path $optKey)) { New-Item -Path $optKey -Force | Out-Null }

  # Read existing OPEN* entries; keep everyone else's add-ins, drop any prior Pitwall.
  $keep = @()
  foreach ($prop in (Get-ItemProperty $optKey).PSObject.Properties) {
    if ($prop.Name -match '^OPEN\d*$') {
      if ($prop.Value -notmatch 'Pitwall\.Addin') { $keep += [string]$prop.Value }
      Remove-ItemProperty -Path $optKey -Name $prop.Name -ErrorAction SilentlyContinue
    }
  }
  if (-not $Remove) { $keep += ('/R "{0}"' -f $XllPath) }

  # Excel reads OPEN, OPEN1, OPEN2... and STOPS at the first gap - rewrite contiguously.
  for ($i = 0; $i -lt $keep.Count; $i++) {
    $name = if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }
    New-ItemProperty -Path $optKey -Name $name -Value $keep[$i] -PropertyType String -Force | Out-Null
  }
  return $optKey
}

# --- Uninstall ---------------------------------------------------------------
if ($Uninstall) {
  $k = Set-PitwallRegistration -Remove
  Set-RollForward -Remove
  Write-Host "Removed Pitwall add-in registration from $k"
  Write-Host "Removed the DOTNET_ROLL_FORWARD user environment variable."
  Write-Host "Restart Excel for it to take effect. (Files under $addinHome were left in place.)"
  return
}

# --- Build the add-in --------------------------------------------------------
$haveDotnet = [bool](Get-Command dotnet -ErrorAction SilentlyContinue)
if ($NoBuild -or -not $haveDotnet) {
  if (-not $haveDotnet) { Write-Host "No .NET SDK found - installing from the last build (no rebuild)." }
  else { Write-Host "Skipping build (-NoBuild) - installing from the last build." }
} else {
  Write-Host "Building Excel add-in (Release)..."
  dotnet build $addinProj -c Release --nologo
  if ($LASTEXITCODE -ne 0) { throw "Add-in build failed. If Excel is open with the add-in loaded, close Excel and re-run (it locks the .xll)." }
}

# Pick the file that matches THIS machine's Excel.
$is64 = Get-ExcelIs64
$packedName = if ($is64) { 'Pitwall.Addin64-packed.xll' } else { 'Pitwall.Addin-packed.xll' }
Write-Host ("Excel is {0}; installing {1}" -f $(if ($is64) {'64-bit'} else {'32-bit'}), $packedName)

$built = Get-ChildItem -Path (Join-Path $winDir 'Pitwall.Addin\bin') -Recurse -Filter $packedName -ErrorAction SilentlyContinue |
         Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1
if (-not $built) { throw "Could not find $packedName under the build output. Run once on a machine with the .NET SDK (without -NoBuild) to produce it." }

New-Item -ItemType Directory -Force -Path $addinHome | Out-Null
try {
  Copy-Item $built.FullName $installedXll -Force
} catch {
  throw "Couldn't copy the add-in to $installedXll - it's probably loaded in a running Excel. Close Excel and re-run."
}
Write-Host "Installed add-in -> $installedXll"

# --- Register with Excel -----------------------------------------------------
if ($NoRegister) {
  Write-Host "Skipped registration (-NoRegister). Add it once in Excel:"
  Write-Host "  File > Options > Add-ins > Manage: Excel Add-ins > Go > Browse > $installedXll"
} else {
  $k = Set-PitwallRegistration -XllPath $installedXll
  Write-Host "Registered with Excel at $k (effective next Excel start)."
}

# --- Build/deploy the HH plugin ---------------------------------------------
if (-not $NoPlugin -and $haveDotnet -and -not $NoBuild) {
  $hh = Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -like 'HH*Tim*' -or $_.ProcessName -eq 'HH Timing' }
  if ($hh) {
    Write-Host ""
    Write-Host "HH Timing is running - it locks the loaded plugin DLL, so I'm skipping the plugin build."
    Write-Host "Close HH Timing and re-run, or run: dotnet build `"$pluginProj`" -c Release"
  } else {
    Write-Host ""
    Write-Host "Building HH plugin (auto-deploys to Documents\HH Timing\Plugins\JournalBridge)..."
    dotnet build $pluginProj -c Release --nologo
    if ($LASTEXITCODE -ne 0) { Write-Host "Plugin build failed - see output above." }
    else { Write-Host "Plugin deployed." }
  }
}

Set-RollForward
Write-Host "Set DOTNET_ROLL_FORWARD=Major (lets the add-in run on any installed .NET 6+ runtime)."
Confirm-DotnetRuntime

if (-not $NoShortcut) { New-SetupShortcut }

Write-Host ""
Write-Host "Done. FULLY CLOSE Excel and reopen it (so it picks up DOTNET_ROLL_FORWARD),"
Write-Host "then in any cell type  =PW.Diag()  - it should return 'Pitwall <version> | ...'."
Write-Host "If it shows #NAME?, check File > Options > Add-ins > Manage: Disabled Items."
