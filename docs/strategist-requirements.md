# Strategist requirements — must-haves backlog

_Started 2026-12-01. Hard requirements from the user/strategist. **Captured, not yet
implemented** — build only when told to. Add new items at the bottom; keep the wording
close to how it was asked._

> **Precedence (user, 2026-12-01):** everything in this doc **overrides** earlier plans and docs
> (`analytics-engine.md`, `live-strategy-architecture.md`, the old workbook plan, past
> conversations). Where they conflict, this doc wins. The existing code (bridge, add-in, `PW.*`
> functions, workbook prototype) is still the foundation we **build on**; only the direction set
> here changes.

Status key: 📝 captured · 🛠 in progress · ✅ built

## Standing rules (apply to every requirement)

- **Always show both: the lap a car can reach AND the time it can run.** ("We always need what lap
  and the time they can go.")
- **Laps are whole completed laps, rounded down** (1.5 → 1, 11.5 → 11).
- **Distance is not wanted.** ("Distance is never really important.")
- **Green-flag running only** for mileage/consumption; yellow (FCY) laps are excluded from averages.
- **Rolling average window = 4 laps** by default, kept as an adjustable setting.
- **Manual beats live:** wherever a live average feeds a number, the strategist can type his own.

---

## R0 — The workbook itself (shapes every other requirement) 🛠

**Built so far (2026-12-02):** bare minimum. Double-clicking **Pitwall** on the Desktop checks the
setup and opens `Documents\Pitwall\Pitwall.xlsx`, which has a GT tab and a GS tab with live
essentials, plus a hidden Config tab. R1 and R2 go onto these tabs when we build them. The old
six-sheet prototype is archived in `src/workbook/archive/`.
Asked: "I want the strategist to just click on pitwall and have it open up the correct excel
workbook and do everything else it was doing already… archive the old version and just keep a
bare minimum for now."

**As asked (2026-12-01):** "This whole project is also not going to replace his old one. It's going
to be a totally new Excel workbook all of our calcs will pull into. One tab for GT, one for GS."

- The strategist's **existing workbook stays as-is**. We don't replace it, port it, or wire into it.
- We build a **new, separate workbook**. Every one of our calculations lands there.
- **Layout: one tab for GT, one tab for GS.** Each requirement (R1, …) appears as a section on
  the tab for the car it applies to.
- Supersedes: the "Pass 2" plan to port his reference sheets (Race Strategy, Stint Plans, Points,
  Pit Comm, Pit Lane Loss) into `pitwall_race.xlsx`, and the architecture doc's line that live
  values land "in his existing formulas". The current `pitwall_race.xlsx` (Energy Window GT / Fuel
  Window GS / Dashboard / Config) is a prototype to fold into the two-tab layout when building starts.
- **Hidden helper tabs are fine** (confirmed): Config/constants and the raw `_Feed` can sit hidden
  behind the two visible GT and GS tabs.

---

## R1 — Our car: fuel-mileage table ("what if we run at X?") 🛠

**Built (2026-12-05):** "Mileage spread" section on **both** tabs (`sections.mileage_spread`):
13 rows −15% … +15% mileage, columns per lap / whole laps / pit-by lap / time. GT starts from
the live energy left, reserve and burn (override → 4-lap green average → starting estimate), so
its 0% row equals "To the pit stop". GS has no fuel telemetry: new blue inputs **Fuel left**,
**Fuel per lap**, **Reserve** (any unit, as long as both match), plus "To the pit stop" on GS.
Time = laps × today's green pace on every row (lap-time cost of saving still open, below).

**As asked (2026-12-01), in order:**
1. "Energy per lap. If, for example, we have 10% fuel left and we're running 1% per lap, I want to
   see — if I run at 0.9% per lap — the time and distance we can run, and same for other
   percentages. A spread of outcomes for everything."
2. "It will be +15% fuel mileage, −15% mileage, and increments between these, by time and number of
   completed laps (1.5 laps doesn't work, rounds down to 1)."
3. "2.5% increments, this should show for green flag laps only (for full course yellow fuel mileage
   is bad), typically use a 3-4 lap average mileage, and want to be able to override the average
   fuel coming through because the strategist knows what it will be, so some option to do that too."
4. "Let's say 4 laps for now but keep it as a variable. Distance is never really important, the
   number of full laps that can be completed (rounds down to biggest whole num) and the amount of
   time they can run are important."

**Spec as it stands:**
- On **both** the GT tab (energy, %) and the GS tab (fuel) — see open question.
- Inputs: fuel/energy left; baseline mileage = **rolling 4-lap green-flag average** (window is a
  setting); **manual override** of the baseline.
- **13 rows:** mileage −15% to +15% of baseline in **2.5% steps** (−15, −12.5, … 0 … +12.5, +15).
  Mileage = laps per unit of fuel, so +15% mileage → burn = baseline ÷ 1.15.
- Per row: **full laps completed** (rounded down), **the lap number reached** (current lap + those
  laps), and **time** those laps take.
- Example: 10% left at 1%/lap → −15% mileage = 8 laps, 0% = 10 laps, +15% = 11 laps.

**Open questions:**
- Lap time when saving: running +15% mileage usually means lifting, which makes laps slower, so
  time ≠ laps × today's lap time. Use current lap time for every row, or add a "seconds lost per
  lap when saving" setting? Ask the strategist.
- GS: our GS fuel is entered by hand (no telemetry in GS) — confirm the same table on the GS tab.
- Earlier draft talked about "safe / expected / stretch" (a statistical cautious/middle/best-case
  band). **Ignore for now** (user, 2026-12-01): the ±mileage rows are the range. Parked as a possible
  later "more analytical" layer.

**Parked draft:** `workbooks/build_pitwall_workbook.burn-spread-draft.py` (local, gitignored) —
written before the clarifications above (has distance and a statistical band); reuse its formula
plumbing only.

---

## R2 — Competitors: how far can every other car go? 🛠

**Built (2026-12-05), GT tab, "Rivals in class":** inputs **Class** (default `GTD`) and
**Mileage range ±** (default 15%, same meaning as R1). One row per class place P1–P25 via
`PW.ClassCar`: car, lap, energy left, green burn, green pace, then **last lap before they pit**
and **time they can still run**, each at −range / as now / +range, and **"+1 lap needs"** = the
mileage gain that buys one more full lap (orange when it's inside the range — the "visual").
Our car's row is bold. Blank for any car without energy data, so it can't be checked on the
recorded replays (no energy in them) — still needs the live/energy-bearing session test below.

**As asked (2026-12-01):** "We want to know how far other cars can go to, what lap they can go to
AND how much time they can last (we always need what lap and the time they can go). He should be
able to look at the car number alongside the current place and those numbers. Also a bound around
this, a similar kind of range of how far they could go if they burn a little more or a little
less. Some kind of a visual actually would be helpful (for example if competitor cars could burn
slightly more to make it more laps, we'd want to know that)."

**Spec as it stands:**
- A **table of competitor cars**, one row per car: **car number, current position (place)**,
  **lap they can run to**, **time they can last**.
- A **range** on each car: the lap/time if they burn **a little more** and **a little less** than
  their current estimated rate.
- A **visual** showing that range per car, so you can see at a glance which cars could reach
  more laps by changing their burn (cars on the edge of an extra lap).
- Same standing rules: whole laps rounded down, always lap + time, green-flag averages.

**Scope (user, 2026-12-01): GT cars only.** "GS cars is not what we're talking about here." R2 lives
on the GT tab.

**What we already have / what's missing:**
- **Rivals' energy should be available live for every GT car** (user was told this, 2026-12-01).
  This corrects an assumption in the July code/docs that rivals' energy is always *modelled*
  (`EnergyModel.cs` comment, `channels.jsonc`). Not yet verified: the recorded replays carry no
  energy at all, so it can only be confirmed on a live/telemetry-bearing session (bridge task T7).
- The plumbing already fits: `EnergyReader.cs` reads **every car** in HH's `ListOfCars` and writes
  `energy_remaining_mj` per car number; `PW.Energy` / `PW.EnergySource` pick real telemetry per car
  and fall back to the estimate (`PW.EnergyEst`, laps since last stop × class burn) only if it's
  missing. So live rival energy = primary source, estimate = backup.
- To confirm at the rig: whether HH exposes it as **MJ or %** of the BoP stint energy, and that the
  per-car values really fill for rivals, not just our car.
- **Must work in race recordings** (user, 2026-12-01) — testing with a recording comes before any
  building. Checked 2026-12-01: all 5 local recordings (public/portal IMSA replays: Detroit, WGI
  2024 + 2026, Long Beach GTP, WGI MPC) decode to the plain timing feed only (`$A $COMP $G $H $J $F
  $L $C $E $B $T $I` records) — **no energy for any car**. Position *is* there (`$G`). User believes
  public replays strip energy and is sourcing **replays that include energy**. Next step when one
  arrives: open it in HH, find where HH holds the per-car energy, confirm our plugin captures it for
  every GT car. (The July energy reader also never located HH's scoreboard — "live scoreboard NOT
  found" in `energy-probe.log` — so that lookup needs fixing as part of the test.)
- **Current position is not captured yet** (user: "position will likely be a good thing to have" —
  keep it in the plan). Needs a new `position` channel in the HH plugin's
  `channels.jsonc` (config change, no recompile). HH does send it: `discovery-iwtc.log` shows
  `PositionUIUpdateMessage.Position` with a `PosType` field (`Overall` seen; check whether an
  in-class type is also sent, since in-class place is what matters per tab).
- Per-car lap times are captured (`last_lap_s`), so time = laps × each car's own recent lap time.

**Open questions:**
- How big is "a little more / a little less"? (e.g. ±2.5%, ±5% — or reuse R1's steps?)
- Which GT cars: only our class (e.g. GTD), or every car that carries energy data?
- The example "burn slightly more to make it more laps" — read as: flag cars where a **small change
  in burn** (likely a small *save*) **gets them one more full lap**. Confirm that's the intent.
- Sort order: by position, or by who has to pit soonest?

---

<!-- next requirement: R3 -->
