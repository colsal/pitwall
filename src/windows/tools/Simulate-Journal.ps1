<#
.SYNOPSIS
  Writes a fake race journal exactly like the HH plugin would, so you can test the
  Excel add-in (PW.Live / PW.Status / PW.Age) and the workbook wiring WITHOUT HH.

  It mirrors Shared/BridgePaths.cs: writes under Documents\Pitwall\Journals (honouring
  an optional config.json "journalRoot"), drops a current.txt pointer, emits ticking
  value rows for a few cars, and a plugin_heartbeat every 5 s.

.PARAMETER Cars
  Car numbers to simulate. Default: 96, 97, 7.

.PARAMETER Seconds
  How long to run. Default: 1800 (30 min). Ctrl-C stops early (that's how you test
  STALE -> OFFLINE: stop the heartbeats and watch the cells blank).

.PARAMETER RollAfter
  If > 0, start a NEW session folder every this-many seconds (and flip current.txt).
  Use it to test the new-race contingency: the add-in should follow the pointer and
  drop the previous race's cars. Default: 0 (single session).

.PARAMETER NoHeartbeat
  Don't write heartbeats. Use it to test that the feed is reported OFFLINE / cells
  blank even while values are still being written (a heartbeat-only liveness check).

.PARAMETER EnergyPerLap
  MJ burned per lap, per car (self-test of the energy estimate). Default 25.

.PARAMETER StintEnergy
  MJ allowed in a full stint (self-test of the energy estimate). Default 900.
  The car "pits" (stint_start_lap resets) when the stint energy runs out.

  These two drive a realistic, moving energy picture so you can validate
  PW.EnergyEst (the model) AND PW.Live("car","energy_remaining_mj") (raw rows)
  against a believable race WITHOUT HH or live telemetry. Match them to your
  BoP sheet to rehearse the real event.

.PARAMETER TelemetryAfter
  Seconds before MEASURED energy rows (energy_remaining_mj / _pct) start being written -
  i.e. when "telemetry connects". Before this, only the estimate inputs flow, so
  PW.EnergySource reads "EST" and PW.Energy shows the model; at/after it the measured rows
  flow and PW.Energy switches to them (PW.EnergySource -> "HH"), rehearsing the seamless swap.
  Default 0 = telemetry from the start (measured all along, like a telemetry-ON feed).
  Set it LARGER than -Seconds to simulate a pure no-telemetry replay (estimate only, forever).

.EXAMPLE
  pwsh -File Simulate-Journal.ps1
.EXAMPLE
  pwsh -File Simulate-Journal.ps1 -RollAfter 30 -Seconds 120
.EXAMPLE
  # rehearse the energy estimate: in Excel =PW.EnergyEst("96",25,900) should track this
  pwsh -File Simulate-Journal.ps1 -EnergyPerLap 25 -StintEnergy 900
#>
[CmdletBinding()]
param(
  [string[]] $Cars = @('96','97','7'),
  [int]      $Seconds = 1800,
  [int]      $RollAfter = 0,
  [switch]   $NoHeartbeat,
  [double]   $EnergyPerLap = 25,
  [double]   $StintEnergy = 900,
  [int]      $TelemetryAfter = 0
)

$ErrorActionPreference = 'Stop'
$utf8 = New-Object System.Text.UTF8Encoding($false)   # no BOM, matches the plugin

# --- Resolve the Pitwall paths the same way BridgePaths.cs does ----------------
$pitwallHome = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Pitwall'
$journalRoot = Join-Path $pitwallHome 'Journals'
$configFile = Join-Path $pitwallHome 'config.json'
if (Test-Path $configFile) {
  try {
    $cfg = Get-Content -Raw $configFile | ConvertFrom-Json
    if ($cfg.journalRoot) { $journalRoot = $cfg.journalRoot }
  } catch { }   # malformed config -> defaults, exactly like the bridge
}

function New-Session {
  $folder = Join-Path $journalRoot (Get-Date -Format 'yyyy-MM-dd_HHmmss')
  New-Item -ItemType Directory -Force -Path $folder | Out-Null
  $journal = Join-Path $folder 'journal.csv'
  [System.IO.File]::WriteAllText($journal, "seq,ts_utc,source,car,channel,value`r`n", $utf8)
  # Pointer the add-in reads to find the live journal.
  New-Item -ItemType Directory -Force -Path $journalRoot | Out-Null
  [System.IO.File]::WriteAllText((Join-Path $journalRoot 'current.txt'), $journal, $utf8)
  Write-Host "New session -> $journal"
  return $journal
}

$script:seq = 0
function Write-Row($journal, $car, $channel, $value) {
  $script:seq++
  $ts = [DateTime]::UtcNow.ToString('o')
  $line = "$($script:seq),$ts,hh,$car,$channel,$value"
  [System.IO.File]::AppendAllText($journal, $line + "`r`n", $utf8)
}

# --- Run -----------------------------------------------------------------------
$journal = New-Session
$start = Get-Date
$lastRoll = $start
$lap = @{}; foreach ($c in $Cars) { $lap[$c] = 1 }

# Per-car stint state for the energy self-test. Stagger the starting lap a little so the
# cars don't all pit on the same lap - looks more like a real field.
$stintStart = @{}; $i = 0
foreach ($c in $Cars) { $stintStart[$c] = 1 - ($i++ % 4) * 5 }   # e.g. 1, -4, -9, -14
$raceSeconds = 2 * 60 * 60        # pretend it's a 2h race for the countdown

Write-Host "Simulating cars $($Cars -join ', '). Ctrl-C to stop (then watch STALE -> OFFLINE)."

for ($t = 0; $t -lt $Seconds; $t++) {
  $now = Get-Date

  # Optional session roll (tests the new-race contingency).
  if ($RollAfter -gt 0 -and ($now - $lastRoll).TotalSeconds -ge $RollAfter) {
    $journal = New-Session
    $script:seq = 0
    $lastRoll = $now
  }

  # Session-wide rows ("*").
  $remaining = [Math]::Max(0, $raceSeconds - $t)
  Write-Row $journal '*' 'session_time' ([TimeSpan]::FromSeconds($t).ToString())
  Write-Row $journal '*' 'time_remaining' ([TimeSpan]::FromSeconds($remaining).ToString())
  Write-Row $journal '*' 'flag' 'Green'

  # Per-car rows. Lap ticks every ~5 s; last_lap_s wiggles around 95 s.
  foreach ($c in $Cars) {
    if ($t -gt 0 -and $t % 5 -eq 0) { $lap[$c]++ }
    Write-Row $journal $c 'lap' $lap[$c]
    Write-Row $journal $c 'last_lap_s' ('{0:0.000}' -f (95 + (Get-Random -Minimum -150 -Maximum 150) / 100))

    # Energy self-test: derive laps-this-stint, burn the stint down, "pit" (reset the
    # stint anchor) when it's spent. We emit the SAME signals the real pipe uses:
    #   - stint_start_lap : the HH stint anchor (what PW.EnergyEst reads to model rivals)
    #   - energy_remaining_mj / _pct : raw rows (what PW.Live shows when telemetry exists)
    # so a dry run exercises BOTH paths with believable, moving numbers.
    $stintLap = $lap[$c] - $stintStart[$c] + 1
    if ($stintLap * $EnergyPerLap -ge $StintEnergy) {   # stint energy spent -> pit
      $stintStart[$c] = $lap[$c]
      $stintLap = 1
    }
    $used   = [Math]::Min($stintLap * $EnergyPerLap, $StintEnergy)
    $remain = $StintEnergy - $used
    Write-Row $journal $c 'stint_start_lap'    $stintStart[$c]
    # MEASURED energy telemetry. Absent on a no-telemetry replay (PW.EnergySource -> "EST",
    # PW.Energy shows the model); once it flows PW.Energy switches to it (-> "HH").
    # -TelemetryAfter gates when it "connects" so a dry run can rehearse that seamless swap.
    if ($t -ge $TelemetryAfter) {
      Write-Row $journal $c 'energy_remaining_mj'  ('{0:0.0}'  -f $remain)
      Write-Row $journal $c 'energy_remaining_pct' ('{0:0.000}' -f ($remain / $StintEnergy))
    }
    Write-Row $journal $c 'power_mode' 300
  }

  # Heartbeat every 5 s (this is what drives LIVE/STALE/OFFLINE).
  if (-not $NoHeartbeat -and $t % 5 -eq 0) {
    Write-Row $journal '*' 'plugin_heartbeat' ([DateTime]::UtcNow.ToString('o'))
  }

  Start-Sleep -Seconds 1
}

Write-Host "Done. (Heartbeats stopped -> the add-in will go STALE then OFFLINE.)"
