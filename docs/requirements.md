# Requirements: the strategist's must-haves

_Started 2026-12-01. Hard requirements from the strategist, passed on by the user. Each item
keeps the request close to how it was asked, then the spec as it stands. **New items are
captured first and built only when the user says so.** Add new items at the bottom._

> **Precedence (user, 2026-12-01):** everything in this doc **overrides** earlier plans and docs
> (the archived [`analytics-engine.md`](archive/analytics-engine.md) and
> [`live-strategy-architecture.md`](archive/live-strategy-architecture.md), the old workbook
> plan, past conversations). Where they conflict, this doc wins. The existing code (bridge, add-in, `PW.*`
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

## R0 — The workbook itself (shapes every other requirement) ✅

**Built so far (2026-12-02):** bare minimum. Double-clicking **Pitwall** on the Desktop checks the
setup and opens `Pitwall.xlsx` (now in `%LOCALAPPDATA%\Pitwall`), which has a GT tab and a GS tab with live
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

## R1 — Our car: fuel-mileage table ("what if we run at X?") ✅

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

## R2 — Competitors: how far can every other car go? ✅

**Rebuilt (2026-12-13), GT tab, "Rivals in class":** one row per car with energy left, the
lap it must pit by with its range (burning the range more or less), the time it can still run,
the save that buys one more lap (orange when it's at most a typed threshold, 3% by default;
the old "+1 lap needs"), and a 28-lap pit-window strip. Burn and pace columns were dropped to
keep it readable. Checked against the Indy replay, which carries every GT car's energy.

**Built (2026-12-05), GT tab, "Rivals in class":** inputs **Class** (default `GTD`) and
**Mileage range ±** (default 15%, same meaning as R1). One row per class place P1–P25 via
`PW.ClassCar`: car, lap, energy left, green burn, green pace, then **last lap before they pit**
and **time they can still run**, each at −range / as now / +range, and **"+1 lap needs"** = the
mileage gain that buys one more full lap (orange when it's inside the range — the "visual").
Our car's row is bold. Blank for any car without energy data. Until 2026-12-13 no replay we
had carried energy, so the board has never been checked with real numbers. Now that the Indy
replay gives energy for every GT car (with HH's telemetry option on, see
[hh-timing.md](hh-timing.md#telemetry-energy)), that check is next ([status](status.md)).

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

**Where the data comes from (as of 2026-12-13):**
- Every GT car's energy comes from IMSA's car telemetry through HH, as % of tank per stint. It's
  the same source as our own car's, so rivals' energy is measured, not modelled.
- Place in class is captured (`class_position`), as is each car's lap time (`last_lap_s`), so time
  = laps × that car's own recent green pace.
- **Must work in race recordings** (user, 2026-12-01). The Indy 2026 replay is the first
  recording with energy; the older public replays have none.

**Open questions:**
- How big is "a little more / a little less"? (e.g. ±2.5%, ±5% — or reuse R1's steps?)
- Which GT cars: only our class (e.g. GTD), or every car that carries energy data?
- The example "burn slightly more to make it more laps" — read as: flag cars where a **small change
  in burn** (likely a small *save*) **gets them one more full lap**. Confirm that's the intent.
- Sort order: by position, or by who has to pit soonest?

---

## R3 — Lap times: green laps only, and show the yellow 🛠

**As asked (2026-12-08, after the strategist tried workbook v1; paraphrased from his email):**
a lap-time feed alongside the fuel numbers, using **green laps only**. Never project anything
from yellow laps or yellow fuel. Show clearly when a full-course yellow (FCY) is on.

**Built on assumptions (2026-12-13), GT tab:** the flag tile turns yellow, red or green; pace
and burn use green laps only. The recent-laps table waits for his answer.

**Spec as it stands:** mostly a rule on top of what exists. Pace on both tabs already uses green
laps (4-lap window). New: a visible FCY indicator, and a lap-time section (see the open
question).

**Open question (sent back 2026-12-08, no answer yet):** the sheet already has last lap,
average of the last 4 green laps, and the flag. Does he want an updating table of recent laps
(say the last 10: time, energy used, other info), sector times, or something else?

---

## R4 — Project from average lap time, not the last lap 📝

**As asked (2026-12-08, paraphrased):** projections (time we can run, time to the stop) should
come from an average lap time, not just the last lap.

**Spec as it stands:** the GT and GS tabs already use the 4-lap green average for time. Confirm
that's what's wanted, or whether a longer or weighted average is needed.

**Open question (sent 2026-12-08):** how does he project lap times today? Options offered:
average or median green pace over the last N laps; a trend or regression that allows for fuel
burn-off and tire wear; something more involved using telemetry.

---

## R5 — During a yellow: how long can we run once it goes green? 🛠

**As asked (2026-12-08, paraphrased):** during an FCY, show how long the car can run **after the
race goes green again**, net of the fuel the remaining yellow laps will burn.

**Built on assumptions (2026-12-13), GT tab:** "If the yellow ends in…" lists 1–6 more yellow
laps, each with the green laps we can then run, the pit-by lap and the run time. Yellow burn is
HH's yellow average this stint, else a typed ratio of green burn (35% by default).

**Spec as it stands:** needs an expected number of yellow laps left (typed by the strategist)
and a yellow burn rate (HH gives `energy_avg_yellow_lap`; GS is typed). Green running =
(energy left − yellow laps left × yellow burn − reserve) ÷ green burn, rounded down, plus the
time at green pace.

**Open question (sent 2026-12-08):** the burn and pace maths is simple; the real unknown is how
many yellow laps are left. Offered: a table of possibilities, e.g. "FCY ends in 1 lap → can run
50 laps + 55 minutes; in 2 laps → 53 laps + 53 minutes", and so on.

---

## R6 — Stops to the finish 🛠

**As asked (2026-12-08, paraphrased):** a sheet that backs into the number of fuel stops needed
to reach the end, assuming no more FCYs, from the time and laps left, fuel per stint and lap
time.

**Built on assumptions (2026-12-13), GT tab:**
- A "Stops to finish" tile.
- A stops-left column on every mileage row; the smallest save that drops a stop turns green.
- "If we pit this lap" shows:
  - whether the window is open (stopping now adds no stop)
  - the lap it opens
  - the fill to the finish in % and MJ
  - the fuel time at the BoP rate
  - the tire time beyond the fuel
- Every class car gets a pit-window strip.
- The finish rule is confirmed: the flag falls when the overall leader crosses after time
  expires (2026 Sporting Regulations, Art. 49).

**Spec as it stands:** from time remaining and green pace, the laps left in the race; from a
full stint's laps (tank ÷ green burn), the stops needed = ⌈(laps left − laps in this tank) ÷
laps per full stint⌉. Show the laps per stint too.

**Open question (sent 2026-12-08):** what's most useful to see? Offered: the lap the
final-stop window opens; total laps left ÷ laps on a full tank; fuel windows for a few strategy
options; the % of fuel we'd need to save to skip a stop.

---

## R7 — The user's review of the GT tab (2026-12-14) 🛠

The user went through the live GT tab block by block. Kept close to how it was said; status on
each line.

**Done (2026-12-14):**
- ✅ "The option to change the number of laps … for burn per lap or pace … between 3 and 5." →
  input **Laps to average (green)**, 4 by default, 2–10 allowed; it drives our burn and pace
  and every rival's.
- ✅ "Window open … very unclear what this is even saying." / "If we pit this lap … doesn't mean
  anything." → the block is **Pit window**, one line: "Laps 52–74 · opens in 6 laps", "Open now
  · pit by lap 74" (green) or "No stop needed to the finish".
- ✅ "What we want to see is the full loss from pitting in a certain lap … the time in the pit
  lane … slowing down … speeding up." → **Time lost** = the drive-through loss (typed, green or
  yellow by the flag: pit lane plus slowing in and speeding out) + the fuel time. Tires add and
  the tire change input are gone.
- ✅ "Say per lap burn on yellow instead of just yellow burn." → **Burn/lap under yellow**,
  measured from our yellow laps (HH's yellow average, else ours); 35% of green burn only until a
  yellow lap is seen. The "Yellow burn vs green" input is gone.
- ✅ "No save inside 15% drops a stop … trust me bro." → the one-line answer is gone; the table
  (save %, per lap, laps, pit by, time, stops) stays.
- ✅ "If the yellow ends in … always appears whether or not there's a yellow." → the title says
  which story it tells: "If a yellow came out now…" under green, "This yellow: if it lasts…"
  under yellow; columns Yellow laps / Then green / Pit by / Run time.
- ✅ "BoP 2026 Rolex … we're only looking at the 27 season." → tank energy and refuel rate start
  blank (fill MJ and fuel time stay blank until they're typed).
- ✅ "Stretch 1 lap orange at ≤ … no one using this will know." → the input is gone; the column
  is **Save for +1 lap** ("3%": the save that buys that car one more lap; orange at 3% or less).
- ✅ "Change the title to just rivals in class." / "You put us as the position … change that
  back." → our car shows in its own class place, bold on a pale band; no "Us" row.
- ✅ "Positions are all swapping around." → bug: HH sends a car's class position only when it
  crosses the line, so after a pass two cars claimed one place. The add-in now builds the class
  order with each car once (newest claim first).
- ✅ "The labels for that are just far lower than the graphs." → the strip's key sits on the
  heading line.

**Second pass (2026-12-14), done:**
- ✅ "Change the title to energy or something cleaner. Pit by lap should be … the max number of
  laps we can run before we run out of fuel." → **Energy**; **Range** (37 laps · to lap 49 ·
  time); "Full tank" → **Full-tank range**; the burn note reads "4-lap green average".
- ✅ "If we pit now, fill … not super obvious." → **Fuel to add now**.
- ✅ "What if we save … title something like energy change, and instead of save, write something
  like energy delta … these are very smart analytical people." → **Energy change**, column
  **Energy Δ**, now a true per-lap change: energy per lap = burn × (1 + Δ), −10% is a save.
  (Before, +10% meant "10% more laps", burn ÷ 1.10; R1's own example still holds: 10 left at
  1 a lap gives 11 / 10 / 8 laps at −15% / 0 / +15%.)
- ✅ "If a yellow came out now … something a professional would want to see." → **If FCY now** /
  **FCY in progress**, columns FCY laps / Green after / Max lap / Run time.
- ✅ "I don't get what the last 3 is … the adds a stop." → strip key: before window, in window,
  final 3 laps, out of energy.
- ✅ "Save for +1 lap … put it next to runs." → **+1 lap at Δ** ("−3%"), beside Runs.
- ✅ "Fuel isn't the only thing … tires, driver changes … undercut … speak more in absolutes …
  maximum stops or minimum stops." → everything is labelled as an energy limit: **Min stops**,
  **Min-stop window** ("Open now · last lap 74", "Finishes on this tank"), **Max lap** in every
  table; [gt-tab.md](gt-tab.md) says so up front.
- Kept as the user asked: drive-through loss green/yellow, tank energy and refuel rate (the
  strategist has the numbers).

**Open, to decide with the user:**
- The strip: "I don't really get what it's saying … half the lines are just gray … not sure this
  is really what we want to be showing." Grey means stopping on that lap adds a stop (true for
  most cars until their final window), so it reads as broken.
- What if we save: "if we did show that, we would want to show the different strategies in some
  kind of form."
- Reserve at the stop: "I don't really know why we have the reserve … more about the time saved."
- Inputs that survive: "If I exit out of the Excel spreadsheet and I save it, will it actually
  save the numbers … we don't want him changing multiple times within the same race week … maybe
  a reset for the new week … some kind of settings." Today a save keeps them, but a new workbook
  version starts from blank inputs (the old copy is in Archive).
- More than one car: "For GS … they usually run 2 cars. Currently, nothing we do handles that."
- Time lost could later come from data (HH pit-lane times) instead of a typed drive-through loss.

---

## R8 — Strategy tools beyond energy (2026-12-14) 🛠

**Asked:** "Think higher level, like what an F1 team might do if they had all this data
available, what the machine learning guy would do for them, what the strategists would want to
see." Fuel isn't the only reason to stop: "tires, driver changes … some kind of undercut." Build
on a development branch, highest value first; WinDarab later.

**Built on `dev/strategy-tools`, in priority order:**
1. **Measured pit loss.** Every car's stops from HH: pit-lane time, stationary time, fuel only
   or not, flag. Loss = in-lap + out-lap − 2 × the car's green pace; the drive-through part is
   that minus the stationary time. "Time lost" uses ours, or the class median before our first
   stop. Typed values still win.
2. **Pit exit.** "Box now: rejoin P5 · 2.1 s behind #57 · 3 cars within 2 s." Gaps come from
   each car's race time at the line, so cars laps down are handled exactly.
3. **FCY odds.** The chance of a yellow in the next 15 / 30 minutes, and before our max lap,
   from IMSA's flag history at this track and this point in the race.
4. **Tires.** Lap-time trend this stint for every car, tire age (a fuel-only stop keeps the old
   set), tire-change time from the field's stops, and what skipping tires gains or costs.
5. **Drivers.** Each driver's time in the car, and time until their minimum and maximum.
6. **Rival intent.** For each rival: tires last stop, tire age, pace trend, and whether its burn
   says it's saving.
7. **Projected lap:** HH's own projection of the lap in progress.

**Later:** the race simulator (Monte Carlo over the above), the automatic debrief, our car's
WinDarab telemetry.

---

## R9 — Live weather, and odds over a span of race (2026-12-14) 📝

**Asked:** "add a real feed of weather to everything. Maybe a little breakdown for the
strategist. And it can feed into some of this other stuff too … if whatever API is getting
weather is predicting this location has a 40% chance of rain within an hour, we kind of feed
that in somehow. Same for historical stuff … consider how a race is inherently a span of
time, not an instance."

**Captured, not built.** Proposed shape:

1. **Feed.** A forecast for the track's coordinates (already in `fcy.TRACKS`), every 5
   minutes: 15-minute precipitation probability and amount for the next 2–4 hours, hourly
   to the flag, air temperature, wind. Candidates: Open-Meteo (worldwide, no key; free only
   for non-commercial use, so a team needs its paid plan) or the US National Weather Service
   (free, hourly only, US only: no CTMP). Every fetched forecast is kept, so a debrief can see
   what was predicted when.
2. **Breakdown on the sheet.** P(rain starts before our max lap), P(rain before the flag),
   the next 2 hours in 15-minute steps, and the forecast's track record: how often its
   probabilities came true (calibration).
3. **Into the FCY odds, as a span.** A forecast gives p(t), the chance of rain in each
   15-minute step. That is not the chance it rains at some point in a window. Rain
   persists once it starts, so the chance it has started by time t is close to the running
   maximum C(t) of p, not their sum (and at most 1 − ∏(1 − p), if the steps were
   independent). The odds then mix whole paths, not rates:

   P(no FCY in [0, H]) = (1 − C(H))·e^(−Λdry(0,H)) + Σ_k ΔC_k·e^(−Λdry(0,t_k) − Λwet(t_k,H))

   where ΔC_k is the chance rain starts in step k. Averaging the rate instead
   (1 − e^(−E[Λ])) overstates the odds, because e^(−Λ) is convex. The same mixture gives
   E[cautions to the flag] and the count distribution P(n ≥ k) over the remaining race,
   which is what stops-to-finish needs.
4. **One definition of wet.** The model's "wet" is the field running 8%+ off its dry pace,
   not "rain in the forecast". Live, the same test runs on the class's green laps, and the
   forecast's p is mapped to P(the track goes wet), calibrated on history: archived
   forecasts or reanalysis rain against the races the pace test flags as wet.
5. **Elsewhere.** Wet laps burn less energy per lap and run longer, so the stint range in time
   changes; pace and the skip-tires call change with it. Captions say when the weather moved a
   number.

**Open:** which provider (licence), whether the add-in or the HH plugin fetches (the plugin
would put the forecast in the journal, so replays carry it, but must never block HH), and how
much of the breakdown fits on the Strategy tab.

---

<!-- next requirement: R10 -->
