# Strategy tools (R8)

What the Strategy tab computes, how, and where each number breaks. Code: the live tools are
in `src/windows/Pitwall.Addin/Strategy.cs` (pure, unit-tested) and `RaceView.cs` (joins it to
the journal); the FCY model is in `src/imsa_api/fcy.py` and `src/pitwall_workbook/history.py`.
Requirement: [requirements.md](requirements.md) → R8.

Conventions: times in seconds unless marked; medians, not means, wherever one bad stop or
lap would move a mean; every median reports its n.

## Stop cost

**Definition.** Cost of a stop = in-lap + out-lap − 2 × green pace, where pace is the car's
median green lap within ±6 laps of the stop, excluding in- and out-laps. A stop under yellow
is priced against the car's yellow laps instead (a yellow stop costs less because everyone
is slow). Drive-through = cost − stationary time; stationary comes from HH (`pit_stop_s`).

**Routine stops only.** A stop with over 120 s stationary or 300 s total is a repair and
stays out of every median. A resent stop (HH repeats messages) replaces itself: stops are
keyed by in-lap.

**Which number the tab uses** (`st_cost`), first available: the typed override; our median
under the current flag; the class median under the current flag; GT's typed drive-through
loss + fuel time. The line under the tiles says which one and its n.

**Checked against** the Indy replay (2025 Indy, GTD, car 96, lap 27 stop): 66.0 s, class
green median 66.0 s; a 406 s repair (car 36) excluded.

**Limits.** In-lap and out-lap include traffic and any pit-lane speeding penalty; the median
over n ≥ 3 absorbs one bad lap, n = 1 does not. A stop on the last lap of a stint before a
yellow mixes regimes; it is classed by the flag HH reports for the stop.

## Box now: rejoin position

**Method.** For each class car, the gap to us at the latest lap both completed, from race
time at the line (`elapsed_s`); exact for cars laps down because it compares the same lap's
crossing. We rejoin behind every class car whose gap behind us is less than the stop cost.
Class position after = 1 + those cars + the cars already ahead.

**Traffic.** Any car (any class) whose road position after the stop falls within ±window
(default 2 s) of ours: its last crossing offset by the stop cost, wrapped modulo our lap
time. Cars that have not crossed the line in 3 of our laps (retired, in the garage) are left
out.

**Sensitivity.** The tab shows the stop cost, −10 s and +10 s: if the position changes
across that band, the rejoin is marginal and the cost estimate matters.

**Checked against** HH's class positions on the Indy replay at lap 28: the gap model put
car 96 at P9 (HH: P9); at 30 / 60 / 90 s it rejoins P10 / P12 / P12.

**Limits.** Gaps are as of the last line crossing; on a long lap with a close car the
answer can lag a sector. The gap model assumes the cars around us keep their pace through
our stop (they do not pit in the same window); look at the class stints table for who is due.

## FCY odds

**Model.** A caution's start is a Poisson process whose rate per green hour depends on the
track, race phase, conditions and field. Fitted on every WeatherTech and Michelin race since
2018: see [fcy-model.md](fcy-model.md) for data, method, selection and every number.

**In the workbook.** Expected cautions over the next h minutes = Σ over 5-minute steps of
rate(step) × minutes / 60; P(at least one) = 1 − e^(−expected). The rate at each step carries
the start, final-hour, restart and night multipliers where the model kept them, so a
horizon that runs into the last hour or into darkness is priced that way. Conditions (dry /
wet) and the track are typed; field size is live (`PW.Field`), overridable.

**90% range.** E[n] is proportional to the track's rate, so the range is P(≥1) at the ends
of the track rate's 90% interval. It is the uncertainty in the track; the multipliers are
held at their estimates, so the true range is somewhat wider.

**Under a caution** the horizons still count from now, though no caution can start until
the restart: the odds overstate by the caution's remaining length (a typical caution runs
7–20 minutes, by track; see the track line). The sheet says so on the inputs line.

**Window probability.** P(FCY between the lap our min-stop window opens and our max lap),
the probability that a caution arrives while a stop under it would not add a stop. **Value
of a yellow stop** = that probability × (class green stop cost − class yellow stop cost):
an expected saving in seconds, before track position. It ignores that the whole field
gains the same yellow; it values the stop, not the race position.

**What the history says** (the full tables are in fcy-model.md; every term below was a
candidate, and a term enters only if it improves the fit on a held-out season):

| Factor | Effect on the FCY rate | In the workbook |
|---|---|---|
| Track | WeatherTech 0.59 FCY per green hour (Lime Rock) to 1.78 (Long Beach); Daytona 0.74, Sebring 1.03. Michelin 0.79–1.78 | the track input |
| Wet | 3.3× (95% CI 2.4–4.7) | the Conditions input |
| First 10 minutes | 2.0× (1.5–2.7) | from session time |
| 10 green minutes after a restart | 1.4× (1.2–1.8) | from `PW.Restart()` |
| Field size | +6% per +10% cars (2–10%) | live `PW.Field`, overridable |
| Final hour | 0.79× (0.64–0.97), but it did not improve held-out fit once the rest was in | not used |
| Night, track temperature, season trend, GTP era | none: intervals straddle 1 | not used |
| Balance of performance (how tight a class runs) | 1.28× per point of spread, CI 0.88–1.87 | not used |
| Class speed gap | none | not used |

The era question: WeatherTech FCYs per race rose from about 4 to 5.5–6 from 2023. That is
the field (median 30–34 cars to 2022, 43–48 since): with field size in the model, neither
a 2023 step nor a drift by year remains. The three move together in this data, so read
the field effect as "bigger fields since 2023", not as a law for any field.

**Limits.** Poisson assumes cautions start independently given the covariates; a wet spell
or a stretch of contact clusters them, which shows up as dispersion > 1 (the standard
errors carry it). Before 2021 cautions are detected from pace, which misses some (recall
in fcy-model.md). Track rates for tracks with few races lean on their group (street or
permanent circuit).

## Tires

**Stint trend.** Theil–Sen slope of the stint's green laps (lap time against lap number):
the median of all pairwise slopes, so a lap in traffic or a lap behind a slower car does not
move it. Ours is used with 8+ green laps; before that, the class median over cars with 6+.

**Tire age.** Laps since the last stop that changed tires; a fuel-only stop keeps the set.
Unknown (blank) when the last stop's tires are unknown.

**Tire-change time.** Median stationary time of the class's tire stops − its fuel-only
stops, green only, 2+ of each.

**The skip-tires call.** Keeping tires aged A for a stint of L laps costs, under linear
degradation d s/lap, d × A per lap, so d × A × L over the stint. d = trend + fuel gain: the
observed trend is tire loss minus the gain from burning fuel, so the fuel gain is added back
(typed, s/lap per lap of fuel; blank = 0). Skip = change time − max(0, d) × A × L. Positive:
skipping gains that many seconds over the stint. It leaves out the out-lap on cold new
tires, which favours skipping by a second or two.

## Drivers

Per driver from HH: time in the car, time still owed to the event's minimum, time left to
its maximum, category. Most time first; ◀ marks the driver in the car. Channels are per
driver by name (`drive_s:<name>`), so a third or fourth driver appears when HH reports them.

## Class stints

Each class car: laps into the stint, tire age, last stop (tires / fuel only), stint trend,
median green pace and its difference to ours, last stop's cost and stationary time, stops
so far. **Burn 3-lap** = mean energy of the last 3 green laps ÷ HH's stint average − 1: a
car at −3% or below is saving (or held up behind someone), shown amber: a hint it is
stretching to a later stop.
