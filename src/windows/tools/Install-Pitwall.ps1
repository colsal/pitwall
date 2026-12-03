<#
.SYNOPSIS
  Developer install: build Pitwall from source and install it on this PC.

.DESCRIPTION
  1. Makes sure a .NET Desktop Runtime (8 or newer, x64) is present, installing it with
     winget if not. Pitwall.exe and the Excel add-in both run on it.
  2. Builds the app folder (Build-Pitwall.ps1 -> dist\Pitwall).
  3. Runs dist\Pitwall\Pitwall.exe --setup, which does the actual install: copies itself to
     %LOCALAPPDATA%\Programs\Pitwall, installs and registers the add-in, the HH plugin and
     the workbook, and puts a Pitwall icon on the Desktop and in the Start menu.

  After that, the Pitwall icon is all anyone needs: every launch re-checks the setup and
  repairs what's missing before opening the workbook. On a PC without the source, copy
  dist\Pitwall (or the zip from Build-Pitwall.ps1 -Zip) and run Pitwall.exe.

.PARAMETER Uninstall
  Remove the Excel registration, the .NET setting and the shortcuts (files are kept).

.PARAMETER NoBuild
  Install the existing dist\Pitwall without rebuilding.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File src\windows\tools\Install-Pitwall.ps1
#>
[CmdletBinding()]
param(
  [switch] $Uninstall,
  [switch] $NoBuild
)

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))
$dist = Join-Path $repo 'dist\Pitwall'
$installed = Join-Path $env:LOCALAPPDATA 'Programs\Pitwall\Pitwall.exe'

function Invoke-Pitwall([string] $exe, [string] $arg) {
  # Pitwall.exe is a windowed app; -Wait -NoNewWindow lets it print into this console.
  $p = Start-Process -FilePath $exe -ArgumentList $arg -Wait -NoNewWindow -PassThru
  return $p.ExitCode
}

function Test-DesktopRuntime {
  $root = Join-Path $env:ProgramFiles 'dotnet\shared\Microsoft.WindowsDesktop.App'
  if (-not (Test-Path $root)) { return $false }
  foreach ($d in Get-ChildItem $root -Directory -ErrorAction SilentlyContinue) {
    if ($d.Name -match '^(\d+)\.' -and [int]$Matches[1] -ge 8) { return $true }
  }
  return $false
}

if ($Uninstall) {
  $exe = @($installed, (Join-Path $dist 'Pitwall.exe')) | Where-Object { Test-Path $_ } | Select-Object -First 1
  if (-not $exe) { Write-Host "Pitwall isn't installed."; return }
  exit (Invoke-Pitwall $exe '--uninstall')
}

if (-not (Test-DesktopRuntime)) {
  Write-Host "No .NET Desktop Runtime 8+ (x64) found - Pitwall needs one."
  if (Get-Command winget -ErrorAction SilentlyContinue) {
    Write-Host "Installing .NET 8 Desktop Runtime with winget (a UAC prompt may appear)..."
    winget install --id Microsoft.DotNet.DesktopRuntime.8 -e --silent --accept-source-agreements --accept-package-agreements
  }
  if (-not (Test-DesktopRuntime)) {
    throw "Install '.NET Desktop Runtime 8.x (x64)' from https://dotnet.microsoft.com/download/dotnet/8.0 and re-run."
  }
}

if (-not $NoBuild) { & (Join-Path $PSScriptRoot 'Build-Pitwall.ps1') -Out $dist }
if (-not (Test-Path (Join-Path $dist 'Pitwall.exe'))) { throw "No build at $dist. Run without -NoBuild." }

# The old setup put a "Pitwall Setup" icon on the Desktop; Pitwall now repairs itself.
Remove-Item (Join-Path ([Environment]::GetFolderPath('Desktop')) 'Pitwall Setup.lnk') -ErrorAction SilentlyContinue

$code = Invoke-Pitwall (Join-Path $dist 'Pitwall.exe') '--setup'
Write-Host ""
if ($code -eq 0) { Write-Host "Installed. Double-click 'Pitwall' on the Desktop to open the race workbook." }
exit $code
