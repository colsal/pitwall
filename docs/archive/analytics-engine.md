# Analytics & Engine Plan — pitwall

> 📐 **Earlier design vision (mid-2026) — kept for the thinking, not a description of what runs.**
> Most of this is unbuilt. Where it conflicts with [`strategist-requirements.md`](../strategist-requirements.md),
> the requirements win. What actually runs today: [`bridge-status.md`](../bridge-status.md) and the
> [doc map](../README.md). Names here predate the code (`HHJournal` → `HHTiming.JournalPlugin`,
> `pitwall.xll` → `Pitwall.Addin`).

**Status:** Design spec. No code yet.
**Purpose:** The single source of truth for the analytics plane — the modeling philosophy,
the lap-time spine, where every parameter comes from, the engine's module decomposition, and
the pit-decision game. It is the analytics-side companion to
[`live-strategy-architecture.md`](live-strategy-architecture.md), which owns the system spine
(the journal contract, the C#/Python partition, the workstreams). This file **supersedes and
consolidates** the earlier `analytics-plan.md`, `pitwall-engine.md`, and `pit-stop-ev.md` —
same content, stripped to signal, with weather promoted to a first-class variable and a
game-theoretic pit layer added.

Two constraints carry through every section: **information, never instructions** (distributions,
hazards, intervals, breakeven odds — never "pit / don't pit") and **accuracy before
complexity** (a simple model fit on the *right* data beats a complex model fit on pooled wrong
data).

---

## 1. Philosophy — accurate before complex

**The data problem.** Direct race-outcome data is thin (~5 seasons, a handful of events per
track) and **non-stationary** — drivers, cars, BoP, and tires change yearly, so seasons don't
pool cleanly. Forecasting outcomes straight off that history overfits. The way through is to
count the right unit and lean on structure + live updating, not on historical outcomes.

**Count the right unit.** "Five thin seasons" is the wrong count. The useful counts are large:
`laps.csv` holds *every car, every lap* (~3,000+ pace/deg/traffic observations per race, six
figures across both series); `flags.csv` gives every FCY onset; `pit_stops.csv` gives a
stop-time distribution per crew. What is genuinely scarce is **per-entry, per-event outcome**
(this car, this driver, this track, this BoP) — structurally scarce, not fixable by scraping.

**Three commitments.**
1. **Train offline (wide), infer online (sharp).** Fitting is batch, midweek, latency-irrelevant,
   emitting small versioned artifacts. Serving loads artifacts and conditions on live state,
   sub-second. **No model is fitted on race day.** The historical prior is weak *by necessity*;
   the in-race likelihood (practice + the first ~15–20 green laps) is the workhorse.
2. **Partial pooling everywhere it's sparse.** A track with 3 races of FCY history gets a
   random effect shrunk toward the series mean, not a free-floating rate. Same for deg slopes
   and crew stop times. This is what lets a thin track show a number with *honest, wide bands*
   instead of overfitting.
3. **Physics beats free fits where the rulebook or physics is known.** Fuel/energy burn,
   pit-loss, BoP caps are physics + IMSA bulletins. The workbook already encodes the physics
   (MJ/lap, restrictor diameters, fill rates, the ⅓ yellow-burn factor). Calibrate a structural
   model's few parameters rather than relearning the curve — fewer parameters, less overfit, and
   it extrapolates to an unseen track.

**What accuracy actually requires.** Not more terms — **the right data and honest uncertainty.**
The accuracy levers are: (a) *segment* by the few discrete variables that dominate (driver-in-seat,
tire/BoP regime, dry/wet surface, fuel-vs-tire regime); (b) take *today's levels* from practice,
*shapes* from history; (c) *gate out* stale-regime data and *widen the band* when a regime shifts;
(d) carry *fat-tailed* uncertainty and prove it with a calibration scorecard. The model stays
simple; the discipline is in what data is admissible and how wide the bands are (§4).

---

## 2. The lap-time spine

Everything hangs on one model, with **every term indexed by the variable that actually moves it**:

```
t_i(ℓ) = t0(car·driver, track_temp, surface)        clean-air pace
       + c_w · fuel_i(ℓ)                              fuel/energy mass effect (≈linear)
       + d(compound, surface, track_temp) · age       degradation (≈linear …
       + γ · (age − θ)₊                                 … plus a cliff past age θ)
       + traffic(live multi-class field, position)     structural, not noise
       + ε(driver, conditions)                         fat-tailed, heteroskedastic
```

Two structural facts that shape every downstream choice:

- **The objective is positional/points, not time** — zero-sum against specific rivals and
  *nonlinear* in time. A 15 s gain that doesn't change position is worth nothing; a 0.5 s gain
  that flips a position is worth everything. So **variance preference depends on championship
  "stack"**: the leader defends (minimize variance — cover threats, safe stop); the car with
  nothing to lose gambles (maximize variance — offset stints, play the caution lottery). Chip
  leader vs. short stack.
- **Your opponent set is small.** At any moment you're playing 1–3 cars in strategic range.
  Everything else is *traffic* — an environmental cost, not a player. This is the line between
  single-agent EV (§7, D1) and the game solve (§6, D3).

Term provenance: `c_w`, capacities, burn, fill, pit-loss are deterministic physics (C1);
`(d, θ)` and `t0` are filtered live from a prior (C2/F2); `traffic` is conditioned on the live
field; `ε` is driver/condition-specific (§4).

---

## 3. Three calibration sources

Each parameter has a definite source. **History gives shapes; practice gives this weekend's
levels; the live race sharpens.**

| Stable across years → from **history** (shapes) | Volatile per-entry → estimate **live** (levels) |
|---|---|
| Track FCY propensity, pit-lane loss, overtaking difficulty, sector character | This car·driver's clean-air pace `t0` |
| Class pace hierarchy; two-compound & drive-time rules | This stint's deg slope `d` and cliff `θ` |
| Crew stop-time distribution *shape*; energy/fuel BoP (deterministic) | Today's fuel burn, traffic, rival plans |
| Typical compound deg *shape*; deg/pace sensitivity to track temp | Today's tire warm-up, surface, weather evolution |

### 3.1 Practice is session-0 of the live estimator *(first-class)*

The two practice sessions are the **strongest pre-race data that exists** — same car, driver,
track, tires, BoP, and conditions. They are not a separate "practice mode": **run the live
F-tier filters (F1/F2/F3) on the practice journal**, and let their output replace the bare
C-tier prior as the race's warm-start (module **S0**, §7). Same pipeline, run first — which also
*validates the live pipeline hours before it counts.*

What practice yields, ranked:
1. **Per-driver `t0`** — both drivers run, so you get the *driver delta* (>1 s/lap in Pro-Am;
   the single most important number, §4.1).
2. **Deg slope `d` per set** from any long/race-sim run. The **cliff `θ` is usually not reached**
   in practice → stays a wide prior, updated live.
3. **Fuel coefficient `c_w` measured, not assumed** — fit from the in-stint lap-time trend rather
   than taking a literature value; a wrong `c_w` corrupts every fuel-correction downstream.
4. **Burn rate `b`** for this weekend (GT MJ/lap from telemetry; GS L/lap from fill records) —
   replacing the workbook's fixed-constant guess.
5. **Out-lap / tire warm-up penalty** — make-or-break for undercut math (O1/D3).
6. **Pit-lane loss measured today** — upgrades C1 from a historical table to a same-day number.
7. **Track-evolution rate** (P1 → P2 → quali) — the track rubbers in; P1 pace is *not* race pace.
8. **Per-driver scatter `σ`** — decides whether an undercut is even feasible.

**Traps (where practice accuracy dies):**
- **Sandbagging.** Teams hide pace (heavy fuel, old tires, no push). **Your own car is truth**
  (you know the fuel/tire/effort behind every lap); **a rival's practice pace is a noisy lower
  bound only** — don't fit a rival `t0` from it, only *collapse their range* ("they ran a
  14-lap race-sim → a real stint-length constraint").
- **Setup vs. pace runs.** Most laps are unrepresentative. Without **run metadata** (driver, fuel,
  tire set, run purpose) the fit is noise — make that metadata a first-class logged input.
- **Conditions mismatch.** Practice temp/time-of-day ≠ race (a night race *inverts* the trend).
  Condition on track temp (§5); never copy a level across conditions.
- **Tiny samples.** One race-sim run is one deg observation → wide band, partial-pooled to shape.

**Trust gate.** The race engineer already computes fuel-corrected pace and deg by hand from
these runs. **pitwall's practice readout must reproduce the engineer's own numbers**; if it
doesn't, the model is wrong and is not trusted live. This reconciliation is the acceptance
test — it speaks the engineers' language and earns the trust the product depends on.

---

## 4. Implicit variables made explicit — data admissibility

These are the lurking variables in §2's equation. The accurate move is almost never "add a
term" — it's **index the term by the right discrete variable, and gate out data from a different
regime.** Ranked by accuracy impact:

1. **Driver-in-seat (Pro-Am) — the biggest.** A driver change is a **discrete jump** (>1 s/lap),
   with its own `d` (Am is harder on tires) and `σ` (less consistent, more incident-prone, loses
   more in traffic) — *not* random-walk drift. Key pace/deg/noise by **(car · driver)** and switch
   state on driver change (journal driver-change detection / pit driver fields). Strategy
   interactions fall out: Am laps under yellow are "cheap," drive-time rules constrain lineups,
   and timing the Pro's stint is a lever.
2. **Stale regime — BoP era + tire spec.** Cross-era history is valid for *shapes* (deg curvature,
   FCY propensity, pit-loss, traffic difficulty) but **invalid as levels** (absolute pace, fuel
   window); a new tire construction can invalidate the *shape* too. Tag every historical lap with
   `(bop_regime, tire_spec)`; take **levels only from this weekend**. An **admissibility gate**
   down-weights or excludes prior levels when the regime changed and widens the band — *a new
   tire means the deg prior is essentially practice-only.*
3. **Fuel-limited vs. tire-limited — which binds?** In IMSA endurance the stint is often
   *fuel-limited* (you pit for fuel before the tires die), so deg barely drives stop *timing* and
   the pit-EV logic changes character. Compute `S` (fuel stint) vs. the tire-life estimate; the
   shorter binds; **surface which regime we're in** — it tells the strategist which lever matters.
4. **Multi-class traffic — structure, not noise.** IMSA runs 2–3 classes at once; traffic is a
   position-and-time-dependent loss of tenths-to-seconds, predictable from the live multi-class
   order. Model it as a term conditioned on the field, validated against `laps.csv` deltas — don't
   bury it in `ε` (that biases pace *and* understates variance).
5. **Pit service content.** A "stop" is not one number — fuel-only vs. fuel+4+driver-change swings
   it 10–30 s (the workbook lists "17 sec / 0 tires" … "28 sec / 4 tires"). Pit loss is a function
   of service content (a choice), not the constant `L_pit`.
6. **Fuel-save / lift-and-coast is a lever, not a constant.** Burn is *controllable*; "laps
   remaining" depends on the save target the strategist sets (P4's required-save is that dial).
7. **IMSA caution procedure** — wave-bys, pits open/closed, full-field freeze. The *positional
   value* of a yellow is procedure-dependent; encode IMSA's actual rules in D2, not a generic
   SC discount.
8. **Fat-tailed, heteroskedastic `ε`.** Noise is larger for Am / traffic / changing conditions and
   has fat tails (offs, lockups). Constant-Gaussian `ε` understates undercut failure and strategic
   unraveling → it must be driver/condition-specific and fat-tailed (sets the fan width and CVaR).

---

## 5. Weather — first-class

Weather is not implicit and not a backlog hook: it **drives `t0`, `d`, warm-up, and grip
directly, is the dominant FCY multiplier, and changes *within a single race* (day→night, rain
arriving).** It gets its own offline artifact and live input, and it enters the §2 spine
explicitly through `track_temp` and `surface`.

**Three things to model:**
1. **Track-temperature trajectory.** Deg slope, tire warm-up, and grip all move with track temp
   over a 2h40–4h race; a night race *inverts* the usual within-stint trend (falling temp → grip
   up, deg down). Condition `d` and `t0` on a temp path — do **not** assume constant conditions.
2. **Surface-state regime (dry / damp / wet / drying / wetting).** Each is a different tire (slick
   vs. wet) and a different grip/deg regime — a *regime switch*, not a parameter nudge. The
   **slick↔wet crossover** is a breakeven on track wetness/temp; surface the workbook's existing
   rain plans ("65 min/tank") at the crossover.
3. **Rain as the largest FCY multiplier** → a covariate into the hazard model (C3).

**Sources.** *Offline:* a weather-sensitivity artifact (C5) — deg/pace vs. track temp fit from
the full field across conditions; climatology priors from `weather.csv`. *Live:* observed
conditions **plus a forecast feed** (rain probability/timing + track-temp trajectory), which turns
the crossover and hazard pieces from *reactive* to *anticipatory* — the highest-payoff new data
acquisition. Weather conditions F2 (pace/deg), C3 (hazard), and the fuel-vs-tire binding (§4.3).

---

## 6. Pit strategy as a game — toward GTO

For the field at large, single-agent risk-weighted EV (D1) is correct — they're environment. But
for the **1–3 cars whose outcome is correlated with ours, a rival who is also optimizing can
exploit a best-response-to-a-fixed-plan.** That is a game, and it needs a game's solution.

**The game.** A stochastic (Markov) game with incomplete information: players = the contenders;
state = (gaps, tire ages, fuel, **tire inventory**, laps remaining, FCY state); each lap, actions
= {stay, pit(service)}; a **shared random board** (FCY arrivals); payoff = finishing
position/points (§2), zero-sum in the pairwise battle, general-sum against the field.

**Which game you're in is set by the sign of the one-lap undercut delta**
`U = (rival's old-tire lap) − (our out-lap)`; we jump when gap `G < U`:
- **`U > 0` → preemption game.** Both want to pit first → strategic *unraveling*, stops pulled
  earlier than either car's solo optimum. The car ahead defends by **covering** (pit the moment
  the gap enters the undercut window and the rival has a stop available) — but covering costs the
  SC option and risks traffic, so optimal covering is *probabilistic*.
- **`U < 0` → war of attrition.** Both extend; whoever's tires cliff first blinks; the overcut
  also wins when the rival would rejoin into traffic while we bank clean-air laps.

**Why it's mixed-strategy (the poker part, made concrete).** Because of the one-lap reaction lag,
there are *tells* (a rival's sudden purple sectors = priming an undercut) and *bluffs* (dummy
stops, crew over the wall). If we cover every threat, the rival bluffs profitably (we waste our
stop/option); if we never cover, they undercut for real. The unexploitable answer is a **covering
frequency that makes the rival indifferent between bluffing and committing** — a bluff-catch
frequency. The equilibrium strategy is therefore a *distribution over our stop lap*, not a single
lap.

**Before solving, collapse ranges.** Each rival's strategy range is constrained by tire inventory
(compounds/ages left), the two-compound rule, drive-time, and fuel. A car with one set of hards
left literally cannot play a two-stop line — collapse the range first (this is the opponent board,
§7), which shrinks the game to something small and solvable.

**Solution concept & computation (bounded, on top of work we already do):**
1. Reduce to the contending pair (or trio); the rest is environment.
2. Build a small payoff matrix over candidate stop-laps: rows = our `{L₁…Lₖ}`, cols = the rival's,
   each entry = our expected points for that `(our-lap, their-lap)` pair, scored by the **same D1
   Monte-Carlo rollouts** (integrating the FCY board, stop-time tails, rival range).
3. **Solve the matrix for the equilibrium** — a zero-sum LP for the pairwise positional duel, a
   small-matrix Nash when both also race the field. Output is the (possibly mixed) equilibrium.
4. **Receding horizon:** re-solve the small game each lap with updated beliefs. This is the
   `pit-stop-ev` "best-response branches" upgraded from a hand-wave to an actual equilibrium, and
   it's cheap — a handful of laps × 1–3 rivals, an LP on top of rollouts that already run.

**Output (information, never instructions):** the equilibrium **stop-lap distribution**, the
**indifference (breakeven) frequency**, our **exploitability** if we deviate, and the two live
branches — *"the 28 must respond within X laps; if they cover → A, if they stay → B."*

**GTO vs. exploit — and we report both.** Against a rival who is *also* optimizing, play the
robust (unexploitable) equilibrium — the **defend** posture. Against a rival running a *predictable
fixed* plan, the **max-exploit** line (best response to their observed behavior) beats GTO — the
**attack** posture. Surface both lines plus the edge of each; the strategist picks posture, tied
to championship context via the Points matrix (defend → protect the floor, CVaR; attack → chase the
upside, upper quantile). Two more levers ride here: **strategy flexibility has option value**
(an "SC-convertible" plan that a cheap caution upgrades is worth a small raw-time premium — implied
odds), and **offset stints** are the variance-seeking play (a different caution-timing lottery than
the rival's).

---

## 7. Engine modules — the build contract

Partitioned along four seams; every module sits at a definite point on all four and that is the
design: **(1)** offline calibration vs. online serving; **(2)** state-estimation (stateful
*filters*) vs. *projection* (deterministic, every event) vs. *pricing* (stochastic, gated);
**(3)** cheap-deterministic vs. expensive-stochastic; **(4)** one-way dependency
(artifacts → filters → projections → pricing → output; every non-filter module a pure function of
(artifacts, live state), so the engine is replayable and unit-testable). All serving modules live
in the Python plane, off the race-critical path; they read the journal / SQLite read model and
write `source=derived` rows; if the plane dies, the workbook is untouched.

**Notation:** `N,ℓ,R=N−ℓ` laps/remaining · `b` burn/lap · `S=⌊fuel/b⌋` max stint · `f` laps of
fuel aboard · `c_w` fuel mass effect · `t0` clean-air pace · `(d,θ)` deg slope/cliff · `L_pit`,
`L_pit^SC` green/caution pit loss · `m` stops remaining · `λ(u|x)` FCY hazard · `U` undercut delta.

### Tier C — offline calibration (batch → `src/pitwall/artifacts/`)
| Mod | Method | Inputs | Output | Degradation |
|---|---|---|---|---|
| **C1** physical & pit-loss | known physics; robust median+IQR for `L_pit`/`L_pit^SC` | BoP bulletins, workbook constants, `pit_stops`, `flags` | per-(series,track,class) `b,S,c_w,L_pit,L_pit^SC`, fill rate | unmeasured track → series-median, flagged |
| **C2** deg prior | hierarchical Bayes `t_corr=t0+d·age+γ(age−θ)₊`, pooled on (class,compound,track,**tire_spec**) | `laps` full field both series, fuel-corrected | priors for `(d,θ)` + shrinkage variance | unseen cell → class pool, wide |
| **C3** FCY hazard | non-homogeneous Poisson `λ(u|x)=λ0(u)e^{βᵀx}`, **rain/temp** + night + field-size + restart covariates, track/series frailty | `flags`, `weather`, results | callable `λ`, `P(FCY≤k)=1−e^{−∫λ}` | thin track → series baseline, CI surfaced |
| **C4** pit service-time | per-crew lognormal + heavy-tail (botch) mixture, shrunk | `pit_stops`, journal pit events (W6) | per-crew sampling dist | unknown crew → class pool |
| **C5** weather sensitivity *(new)* | regression of deg/pace on track temp & surface; climatology prior | `laps` × `weather`, full field | `d(·,temp,surface)`, warm-up(temp), grip(temp); crossover breakeven | sparse → series sensitivity, wide |
| **S0** practice warm-start *(new)* | run F1/F2/F3 on the **practice journal**; own car = truth, rivals = range-only | practice journal + run metadata; C1/C2/C5 priors | per-(car·driver) starting posterior for the race; practice readout vs. engineer numbers | no practice data → fall back to C-tier prior, wide |

### Tier F — online filters (stateful; one posterior per car)
| Mod | Method | Output | Degradation |
|---|---|---|---|
| **F1** fuel/energy | state-space filter, **flag-aware burn** (green vs ⅓ caution). GT: telemetry→tight Kalman; GS: manual entries→Kalman w/ missing obs (band widens between, collapses on each); rivals: pit fill-time→truncated-likelihood, wide | posterior `f_i` ± band | missing telemetry → inference regime, wider band; never fabricates a point |
| **F2** tyre/pace | online Bayesian regression on the deg line from C2/**C5**, **keyed by (car·driver)** with a **discrete state-switch on driver change** (not drift); conditioned on **track_temp/surface**; robust gating of in/out/traffic laps | posterior `(t0,d,θ)` ± band per car·driver | pre-green → C2/S0 prior dominates, honest band |
| **F3** stint & stops | changepoint segmentation + fuel-floor `m=⌈(R−f)/S⌉`; plan classification (min-stops vs +1) | `stops_remaining` + revealed stint; **opponent range collapse** (inventory/drive-time/fuel) | pre-first-stop → fuel floor only |

### Tier P — online projections (deterministic, every event, pure)
| Mod | Output |
|---|---|
| **P1** pit-window | `[earliest, latest]` ± band per car → the MUST-PIT column |
| **P2** net-position | `T_i=elapsed+R·pace+m·L_pit`, ranked **within class**, parametric CI |
| **P3** stop-count | preferred skeleton over `m∈{m_min,m_min+1}`, breakeven `d*`, light MC over `(d,θ)` |
| **P4** make-it / fuel-save | `P_make=Φ((f−R)/σ_f)`; required save (s/lap) to hit a target / delete a stop — the fuel-save lever (§4.6) |

### Tier D — online pricing (stochastic, event-gated)
| Mod | Method · trigger |
|---|---|
| **D1** race Monte-Carlo / EV | receding-horizon, vectorized full-field rollouts; samples FCY (C3, live-conditioned), stop times (C4), lap noise, rival next-stop (F3); scores **points**, risk-weighted by champ context (EV / CVaR-defend / quantile-attack). *Gated: stop-window-open ∨ flag transition ∨ request.* |
| **D2** caution-now ("if FCY now") | deterministic field-compression at current lap under `L_pit^SC` + small post-restart MC, with **IMSA caution procedure** (§4.7). *Always-on, every lap — the contingency pre-exists the yellow.* |
| **D3** pit-timing equilibrium *(new)* | reduce to contenders → payoff matrix over candidate stop-laps (entries from D1) → LP/Nash for the **mixed equilibrium** + max-exploit line + exploitability (§6). *Gated: a rival in strategic range.* |

### Tier O — output
- **O1 undercut components** — deterministic geometric `U` (gap vs. pit-loss only) + confounder
  *flags* (driver change, traffic suppression). Never blends pace into one number.
- **O2 derived-row serializer** — whitelisted keys → `source=derived` journal rows, surfaced by
  the add-in via `PW.Derived(key)`. Each `IFERROR`s to blank if the plane is down.

**Cadence.** Event-driven off the journal tail; cost rises strictly down the tiers. New lap →
F2,F3 → P1,P2,P4,O1 + D2 (light). Pit in/out → F1,F3 → P1,P2 + D1/D3 if our window open. Flag
transition → F1 burn, C3 conditioning → D1,D2,P3 (heavy, gated). Manual fuel (ours) → F1 → P4,P2.
Midweek → C1–C5 refit; **pre-session → S0 warm-start.** The deterministic spine
(C1→F1/F3→P1/P2/P4) is always current; the stochastic path (D1/D3) is gated to decision moments;
D2 is the one always-on stochastic element, kept cheap by construction.

---

## 8. The strategist's board

Four blocks. Every figure is a hard number in his units; the engine (§5–7) computes them and is
never shown raw. The board carries no verdicts — it tracks the field's hidden fuel/tire/driver state
he can't keep across 30+ cars, and leaves the call to him. Block 2 is the core.

### Block 1 — Our fuel (the anchor)

| Field | Definition | Source |
|---|---|---|
| **Fuel left** | Laps remaining at current burn. GT: from energy telemetry. GS: last radio entry, decremented flag-aware (yellow laps at ⅓ green burn). | F1 |
| **Must-pit lap** | Current lap + Fuel left — the lap the tank runs dry. | F1 |
| **Make-it** | Fuel left − laps to finish. ≥ 0 → reaches the flag without another stop. | P4 |
| **To make it** | Shown only when Make-it < 0: the lift-and-coast (s/lap) *or* the splash (liters / added pit-seconds) that closes the deficit. | P4 |

### Block 2 — Opponent windows (full field, sorted must-pit-soonest, his battle pinned)

One row per car. Only **Last stop** and **Tire age** are observed; everything else is inferred — no
team sees a rival's fuel, so each estimate is anchored to the stop he watched and the class burn, and
tightens the moment that car pits next.

| Column | Definition |
|---|---|
| **Net** | On-track position adjusted for stops still owed. Sort/scan context only. |
| **Last stop** | Observed pit-in lap. The hard fact anchoring the whole row. |
| **Fuel left** | Laps of fuel = max stint − laps since Last stop, flag-aware. Max stint = tank ÷ class burn (BoP); revised down if a short-fill is inferred (see Pace). |
| **Must-pit** | Window [earliest, latest]. *Latest* = Last stop + max stint (tank dry). *Earliest* = soonest lap a stop still fits their stint count. Collapses toward one lap as fuel or drive-time binds. |
| **Committed** | **Yes** = another stop is forced (Fuel left < laps to finish) or a drive-time swap is due; **Flex** = can pit now or extend. The instant read of who's trapped when a yellow flies. |
| **Pace** | Recent green laps vs the car's own stint baseline. Slower = lifting/saving (often a short-fill → earlier window); flat/faster = pushing. Live correction to the fuel estimate. |
| **Tire age** | Laps on the current set. Raw age, not a deg forecast. |
| **Driver** | Driver in seat + drive-time left; if a min/max rule forces a change, shows **swap by Lxx** — a pit trigger independent of fuel, and one he otherwise can't see. |

### Block 3 — Pit loss (this track, measured this weekend)

Green and yellow **net pit loss in seconds**, from observed in/out deltas (C1/S0) — *e.g. green 26 s,
yellow 12 s*. The constant every undercut, cover, and yellow-stop judgment runs on; fed, not carried
from old notes.

### Block 4 — The squeeze

Fires for a car in direct contention when *our* candidate stop forces the rival into a reply where
both options cost him. Output = the trigger, his two branches each resolved to a hard position/gap,
and the read:

> **Squeeze — 28 · if we pit L42**
> • covers L43 → rejoins **P5**, behind the 5 (4 laps fresher)
> • stays out → we clear him by **+1.8 s** on the undercut
> → both branches cost him track position.

No squeeze is shown unless both branches lose him something — silence means no edge, not a missing
readout. Rejoin traffic is given as the cars he'd slot between, never a time penalty (projecting the
exact slot through a full cycle is the least reliable number we have): *between the 12 (GTD, +2.0 s)
and the 7 (GS, −1.5 s); 4-car GTD pack in ~3 laps.* → O1/D3.

---

The **yellow decision** is not its own block — it's this board read through the **Committed** column
and the yellow pit-loss number, so the answer is already on screen when the flag flies. Everything in
§5–7 (deg, hazard, Monte Carlo, equilibrium, priced EV) feeds these four blocks and is never shown
raw. Data that sharpens them, ranked: pool both series at shared tracks → HH bulk export (W6) → live
weather feed → BoP/circuit reference tables.

---

## 9. The pre-race pack

An auto-generated document — a spreadsheet, or a print-clean PDF of the same tables (numbers, no
graphs, per §8). It is the **human-readable face of the offline C-tier artifacts** (C1–C5): the
priors, printed. It matters for two reasons beyond convenience. It is the **bottom failure rung** —
if every live system dies on Sunday, the pack alone still sharpens the call (it realizes W7 Stage A
of the architecture doc). And it forces the priors to be stated *honestly* before the weekend: every
figure is labeled with its sample size and whether it's pooled across the two series, and every
track-level number is flagged a **prior** until practice overwrites it with this-weekend levels
(§3.1).

Built per event from `data/processed/` (both series, pooled at the track) + the BoP/energy bulletin
+ the workbook constants. **Two audiences, two sheets:** the strategist plans with distributions; the
driver wants targets. Same underlying facts, recut.

### 9.1 Strategist sheet — what the plan is built around

Ranked by how much it moves the plan:

1. **Caution profile, this track** *(the most valuable page)*. From `flags.csv`, pooled at the track:
   FCYs per race as a **distribution** (not a mean), **timing by race-fraction** (early/mid/late
   propensity), and **duration** → laps lost and fuel saved at the ⅓ rate. The one big unknown the
   whole race plans around, and history is the only source. Labeled "*N races here + M cross-series.*"
2. **Fuel / stint skeleton at this BoP.** Stint length, stop count, and the fuel math at predicted
   pace — the workbook calc auto-filled from the energy/fuel cap and a pace prior. Plan-A baseline;
   practice replaces the pace prior.
3. **Pit loss — green and yellow**, seconds, this track (C1). The constant every stop decision uses.
4. **Pit-stop times.** Our crew's distribution (median / spread / botch rate) and the key rivals'
   (C4) — sets undercut and cover feasibility before the green.
5. **Stop-count history.** What won here (1- vs 2- vs 3-stop) and whether off-sequence or yellow-timed
   strategies paid, from `laps` + `pit_stops` + results.
6. **Points scenarios.** The championship swing for the finishes in play — the workbook Points matrix,
   pre-filled with current standings.
7. **Track-position stickiness.** How much position moves on track vs only through the pits here
   (passing rate from `laps`) and restart volatility — i.e. whether track position or strategy wins
   this race.

Secondary, include only where the data supports it: grid→finish conversion (does qualifying matter
here); weather climatology for the date (elevated only if rain is plausible, §5).

### 9.2 Driver sheet — targets and what to expect

- **Pace targets by class** — pole, fast race lap, representative green stint pace. What "good" is.
- **Fuel-save number** — the s/lap of lift-and-coast that changes the stop count, so the ask is known
  before it comes over the radio.
- **Tire drop-off** — expected pace loss across a stint here and roughly when the tire goes off, so he
  paces it (deg shape, C2/C5).
- **Traffic** — faster-class lap-time delta (closing speed) and where passes happen / where he gets
  passed: the defining feature of a multi-class stint.
- **Pit lane** — speed limit, lane length, stationary time vs total pit loss: the stakes of a clean
  stop.
- **Caution timing** — when yellows tend to fall here, so the fuel-save or push window isn't a
  surprise.
- **His stints + drive-time** — lineup, his windows, swap obligations.

---

## 10. Discipline (non-negotiable)

- **Calibration scorecard.** Two loops. *In-race, strategist-facing:* the window board self-checks
  every time a car pits — *"called the 28 must-pit L41–44; he pitted L43"* — so trust accrues
  visibly within a single race. *Post-race, builder/internal:* Brier / log-loss, reliability
  diagrams, window-error distributions — drift detection, never shown to him as charts. The first
  loop is how a non-technical expert learns to weight the board; the second is how we catch the model
  going wrong.
- **Glass-box throughout, via §8's trust model.** Every board figure is a **chain** he can audit
  (the windows trace to a stop he saw + a defensible burn); the few engine-derived items carry a
  one-line **because** in laps/seconds — never a chart on the live surface. Race-pack and board share
  the same engines (golden-tested against the workbook), so Excel and pitwall can't silently disagree.
- **Information, never instructions.** Distributions, hazards, intervals, breakeven odds — never
  "pit / don't pit."
- **Traps to actively avoid:** false precision (a point estimate where the honest answer is a wide
  band); overfitting thin per-track data instead of pooling; drift toward recommendations
  (destroys trust with a non-technical user faster than being slow ever could). Wide-but-honest
  beats precise-but-wrong.

---

## 11. Build order

Each tier is testable in isolation; the deterministic spine ships first.
1. **C-tier** on the historical tables — fit and validate against held-out races offline.
2. **F-tier** via the replay rig (synthesized journals from `laps`+`flags`, W1) — filters
   exercised end-to-end without HH; **S0** validated on any recorded practice session.
3. **P-tier** as pure functions — golden-state unit tests (frozen filter state → asserted numbers).
4. **D-tier** — seed-fixed Monte Carlo (D1) and small hand-worked equilibria (D3); assert moments
   and breakevens.
5. **O-tier** — schema-lint derived rows against the journal validator.

The minimum shippable board is the deterministic spine (C1 → F1/F3 → P1/P4): **fuel to the end
(ours)** + the **opponent window board (full field)** + **measured pit loss** — board blocks 1–3,
no Monte Carlo. D3 (the squeeze) and D1/D2 layer on once the spine is trusted.

**Immediate next step — the coverage audit.** Before any modeling, count car-laps, flag segments,
and stop samples per track across both series (and now: which sessions carry energy telemetry and
usable weather), so we know which track-level models stand alone and which must lean on the pool.
One table; it de-risks every choice above.
