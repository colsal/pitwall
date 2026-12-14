<#
.SYNOPSIS
  Build the Pitwall app folder: Pitwall.exe plus everything it installs.

.DESCRIPTION
  Produces (default) <repo>\dist\Pitwall:

    Pitwall.exe                     the launcher (self-contained single file: runs with no .NET installed,
                                    and installs the runtime the Excel add-in needs if it's missing)
    addin\Pitwall.Addin64.xll       Excel add-in, 64-bit Excel
    addin\Pitwall.Addin32.xll       Excel add-in, 32-bit Excel
    plugin\...                      HH Timing plugin (DLL, PluginInfo.json, channels.jsonc)
    workbook\Pitwall.xlsx           the race workbook (the committed src\workbook\Pitwall.xlsx)

  Copy that folder to any Windows PC with Excel and run Pitwall.exe: it installs itself to
  %LOCALAPPDATA%\Programs\Pitwall, sets everything up and opens the workbook.

  The HH plugin compiles against HH Timing's own DLLs, so it's only built on a PC with HH
  installed (otherwise it's left out, and Pitwall.exe skips that step).

.PARAMETER Out
  Output folder. Default: <repo>\dist\Pitwall.

.PARAMETER Zip
  Also write <Out>.zip for handing to another PC.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File src\windows\tools\Build-Pitwall.ps1 -Zip
#>
[CmdletBinding()]
param(
  [string] $Out,
  [switch] $Zip
)

$ErrorActionPreference = 'Stop'
$winDir  = Split-Path -Parent $PSScriptRoot                 # ...\src\windows
$repo    = Split-Path -Parent (Split-Path -Parent $winDir)
if (-not $Out) { $Out = Join-Path $repo 'dist\Pitwall' }

function Invoke-Dotnet {
  & dotnet @args --nologo -v quiet
  if ($LASTEXITCODE -ne 0) { throw "dotnet $($args[0]) failed (exit $LASTEXITCODE)." }
}

if (-not (Get-Command dotnet -ErrorAction SilentlyContinue)) {
  throw "The .NET SDK is needed to build Pitwall: https://dotnet.microsoft.com/download"
}

Write-Host "Building Pitwall -> $Out"
if (Test-Path $Out) { Remove-Item $Out -Recurse -Force }
New-Item -ItemType Directory -Force -Path $Out | Out-Null

# --- launcher ----------------------------------------------------------------
Write-Host "  launcher"
Invoke-Dotnet publish (Join-Path $winDir 'Pitwall.App\Pitwall.App.csproj') -c Release -r win-x64 `
  --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true `
  -p:EnableCompressionInSingleFile=true -p:DebugType=none -o $Out

# --- Excel add-in --------------------------------------------------------------
Write-Host "  Excel add-in"
$addinProj = Join-Path $winDir 'Pitwall.Addin\Pitwall.Addin.csproj'
Invoke-Dotnet build $addinProj -c Release
$publish = Join-Path $winDir 'Pitwall.Addin\bin\Release\net8.0-windows\publish'
New-Item -ItemType Directory -Force -Path (Join-Path $Out 'addin') | Out-Null
Copy-Item (Join-Path $publish 'Pitwall.Addin64-packed.xll') (Join-Path $Out 'addin\Pitwall.Addin64.xll')
Copy-Item (Join-Path $publish 'Pitwall.Addin-packed.xll')   (Join-Path $Out 'addin\Pitwall.Addin32.xll')

# --- HH plugin -------------------------------------------------------------------
$hhDir = if ($env:HHTimingDir) { $env:HHTimingDir } else { 'C:\Program Files\HH Development\HH Timing' }
if (Test-Path (Join-Path $hhDir 'HHTiming.Core.Definitions.dll')) {
  Write-Host "  HH plugin"
  $pluginProj = Join-Path $winDir 'HHTiming.JournalPlugin\HHTiming.JournalPlugin.csproj'
  Invoke-Dotnet build $pluginProj -c Release -p:SkipHHDeploy=true "-p:HHTimingDir=$hhDir"
  $pluginBin = Join-Path $winDir 'HHTiming.JournalPlugin\bin\Release\net9.0-windows'
  $pluginOut = Join-Path $Out 'plugin'
  New-Item -ItemType Directory -Force -Path $pluginOut | Out-Null
  Get-ChildItem $pluginBin -File | Where-Object { $_.Extension -ne '.pdb' } |
    Copy-Item -Destination $pluginOut
} else {
  Write-Warning "HH Timing not found at $hhDir - the HH plugin is left out of this build."
}

# --- workbook ----------------------------------------------------------------------
Write-Host "  workbook"
New-Item -ItemType Directory -Force -Path (Join-Path $Out 'workbook') | Out-Null
Copy-Item (Join-Path $repo 'src\workbook\Pitwall.xlsx') (Join-Path $Out 'workbook\Pitwall.xlsx')

if ($Zip) {
  $zipPath = "$Out.zip"
  if (Test-Path $zipPath) { Remove-Item $zipPath -Force }
  Compress-Archive -Path (Join-Path $Out '*') -DestinationPath $zipPath
  Write-Host "Zipped -> $zipPath"
}

Write-Host "Done: $Out"
