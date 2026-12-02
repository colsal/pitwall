<#
.SYNOPSIS
  Race-day launcher behind the "Pitwall" Desktop icon: check the setup, then open the
  Pitwall workbook in Excel. Runs hidden; problems are shown in a message box.

.DESCRIPTION
  1. Checks the Excel add-in is installed and registered, and that DOTNET_ROLL_FORWARD is
     set. If anything is missing it repairs it by running Install-Pitwall.ps1 from the last
     build (-NoBuild: no compiler needed, nothing is rebuilt).
  2. Makes sure the strategist's workbook exists at Documents\Pitwall\Pitwall.xlsx,
     creating it from the installed template if needed. An existing workbook is never
     overwritten here (updates happen in Pitwall Setup, which archives the old copy first).
  3. Opens it. Excel loads the add-in automatically, so live cells start ticking as soon as
     HH Timing is running.

  Log: Documents\Pitwall\launcher.log
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

$docs        = [Environment]::GetFolderPath('MyDocuments')
$home_       = Join-Path $docs 'Pitwall'
$workbook    = Join-Path $home_ 'Pitwall.xlsx'
$template    = Join-Path $home_ 'Template\Pitwall.xlsx'
$repoTemplate = Join-Path $PSScriptRoot '..\..\workbook\Pitwall.xlsx'
$xll         = Join-Path $home_ 'Addin\Pitwall.Addin.xll'
$installer   = Join-Path $PSScriptRoot 'Install-Pitwall.ps1'
$log         = Join-Path $home_ 'launcher.log'

function Write-Log([string] $msg) {
  try {
    New-Item -ItemType Directory -Force -Path $home_ | Out-Null
    if ((Test-Path $log) -and (Get-Item $log).Length -gt 256KB) { Remove-Item $log -Force }
    Add-Content -Path $log -Value ("{0:u}  {1}" -f (Get-Date), $msg) -Encoding UTF8
  } catch { }
}

function Show-Message([string] $text, [int] $icon = 16) {
  # 16 = error, 48 = warning, 64 = info. Hidden launcher, so this is the only UI.
  try { (New-Object -ComObject WScript.Shell).Popup($text, 0, 'Pitwall', $icon) | Out-Null } catch { }
}

function Test-AddinRegistered {
  $base = 'HKCU:\Software\Microsoft\Office'
  if (-not (Test-Path $base)) { return $false }
  foreach ($ver in Get-ChildItem $base -ErrorAction SilentlyContinue) {
    $opt = Join-Path $ver.PSPath 'Excel\Options'
    if (-not (Test-Path $opt)) { continue }
    foreach ($p in (Get-ItemProperty $opt).PSObject.Properties) {
      if ($p.Name -match '^OPEN\d*$' -and [string]$p.Value -match 'Pitwall\.Addin\.xll') { return $true }
    }
  }
  return $false
}

try {
  Write-Log 'launch'

  # --- 1. Setup check / repair ------------------------------------------------
  $problems = @()
  if (-not (Test-Path $xll))         { $problems += 'add-in file missing' }
  if (-not (Test-AddinRegistered))   { $problems += 'add-in not registered with Excel' }
  if ([Environment]::GetEnvironmentVariable('DOTNET_ROLL_FORWARD', 'User') -ne 'Major') {
    $problems += 'DOTNET_ROLL_FORWARD not set'
  }
  if ($problems) {
    Write-Log ('repairing: ' + ($problems -join '; '))
    $out = & powershell -NoProfile -ExecutionPolicy Bypass -File $installer -NoBuild -NoPlugin -NoShortcut 2>&1
    Write-Log ($out -join "`n")
    if (-not (Test-Path $xll) -or -not (Test-AddinRegistered)) {
      Show-Message ("Pitwall couldn't set up the Excel add-in (" + ($problems -join '; ') +
                    ").`n`nRun 'Pitwall Setup' from the Desktop, then try again.`n`nDetails: $log")
      exit 1
    }
  }
  # Excel started from here inherits this, even if the user-level value was only just set.
  $env:DOTNET_ROLL_FORWARD = 'Major'

  # --- 2. Workbook --------------------------------------------------------------
  if (-not (Test-Path $workbook)) {
    $src = @($template, $repoTemplate) | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $src) {
      Show-Message "The Pitwall workbook is missing and no template was found.`n`nRun 'Pitwall Setup' from the Desktop."
      exit 1
    }
    New-Item -ItemType Directory -Force -Path $home_ | Out-Null
    Copy-Item $src $workbook
    Write-Log "created workbook from $src"
  }

  # --- 3. Open it -----------------------------------------------------------------
  Start-Process -FilePath $workbook
  Write-Log "opened $workbook"
} catch {
  Write-Log ("ERROR: " + $_)
  Show-Message ("Pitwall couldn't start:`n`n" + $_.Exception.Message + "`n`nDetails: $log")
  exit 1
}
