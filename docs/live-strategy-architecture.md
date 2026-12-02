# Live Race Strategy Platform — Architecture & Plan (v4)

> ⚠️ **FUTURE / ASPIRATIONAL — vision, not current state.** This is the full-platform target
> (planes, `RaceDay.exe`, cloud seam, workstreams W0–W8). Most of it is **unbuilt**. What
> actually runs today is the Phase-1 bridge — see [`bridge-status.md`](bridge-status.md) and
> the [doc map](README.md). Names here predate the code (`HHJournal`→`HHTiming.JournalPlugin`,
> `pitwall.xll`→`Pitwall.Addin`); see the doc map's naming table. Keep for direction; don't
> trust it for what exists.

**Status:** Plan only — nothing implemented yet. Target platform is Windows (move pending).
**Scope:** (1) A bulletproof live bridge from HH Timing into the strategist's fuel/strategy
workbook. (2) **pitwall** — a decision-support suite (hazards, sims, intervals,
under/overcut) on the same data spine. (3) Bulk export of the historical data inside
HH Timing (GT energy etc.) into this repo's tidy-table ecosystem.

**v3 changes:** All executable code on the Windows side moves to **C#** — the HH plugin
(unchanged from v2) plus an **Excel-DNA add-in with RTD functions replaces every line of
VBA**. The strategist workbook becomes a plain `.xlsx` containing only formulas: no macros,
no "Enable Macros" prompt, nothing ever writes into it. RaceDay.exe also becomes C# (one
toolchain; avoids PyInstaller's antivirus false-positive problem). The roadmap is re-cut
into workstreams with step-level implementation detail and per-piece user experience.
Pitwall gains concepts from adjacent fields: always-on caution repricing, opponent
fuel-window boards (game theory), breakeven-odds framing and calibration scorecards
(betting models), traffic-aware rejoin simulation.

**v4 changes (data & ML architecture settled):** Articulates the whole system as an
**event-sourced log with projections** (new §5.3–5.5). The **Excel bridge stays C#**
(Excel-DNA RTD) — confirmed, not reopened — because the journal is a language-agnostic
text seam, which makes "C# on the critical path, Python in the analytics plane" the correct
partition rather than a compromise. Adds: a Python **shipper** projecting the journal into a
**disposable SQLite read model**; **one data vocabulary** across the live journal and the
historical tables (`data/processed/`), giving **train/serve symmetry**; a **train-offline /
infer-online** split; and **local-first compute with the cloud as a swappable backend behind
a journal-relay seam** (supersedes the bare W8 sketch). Also states plainly that the HH
plugin is a **passive subscriber to HH's active session** — it never selects a race.

---

## 1. The finished product (a race-weekend narrative)

**Friday night.** The strategist prints the auto-generated **race pack**: one page of
track-specific priors — historical FCY count/timing heatmap for this event, pit-lane loss,
expected fuel windows at predicted pace, rival pit-crew stop-time distributions. Even if
every live system failed on Sunday, this alone improves decisions.

**Race morning.** He double-clicks **Race Day** on the desktop. HH Timing opens with the
right project, Excel opens his workbook (the same sheets he's used for years), the pitwall
dashboard fills the second monitor. A small tray window shows three green lights. Nobody
typed a path, enabled a macro, or saw a dialog.

**Green flag.** The workbook's clock, flag state, lap counts, gaps, and (for the 96 in GT)
live energy numbers tick over by themselves — big fonts, high contrast, readable in pit-box
glare. GS fuel he still enters by hand on the radio call, exactly as today; the moment he
types it, the fuel-remaining table and pitwall's estimator both update. On the second
monitor, pitwall keeps an **always-current contingency table**: *if a caution flies this
lap* — pit vs stay, position distributions for each, already computed.

**Lap 61, full course yellow.** No scrambling. The contingency table he's been glancing at
all stint is the answer; pitwall flips to the caution view: rejoin-position forecast into
the actual queue, fuel-to-end intervals for short fill vs full fill, the opponent board
showing which rivals are pit-committed. The strategist — not the software — makes the call
and radios it inside ten seconds.

**Checkered flag.** One click archives the session. The journal — every timing message,
every manual fuel entry, every model output — appends to the historical store. Next morning
there's a **scorecard**: what the models predicted vs what happened, calibration tracked
race over race. Next event's priors are automatically sharper.

**When something breaks** (and something always breaks): a light turns yellow or red, the
live cells go blank, and the workbook is simply the manual workbook he's always trusted.
One button — **Fix it** — restarts the support processes. The race never waits on software.

---

## 2. Design principles

1. **Race day is boring.** The race-critical path is HH Timing + a ~250-line plugin that
   appends to a local file + Excel reading that file through a compiled add-in. No
   databases, no network, no Python, no VBA on the critical path.
2. **Every layer degrades to the layer below; the bottom layer is today's workbook.**
   Each rung is a complete, working race tool.
3. **One contract: the race journal.** A single append-only CSV is the only interface
   between producer and all consumers. Feed + human entries + model outputs in one file =
   the complete flight recording; debuggable in Notepad; replayable. Being a plain text
   file, it is also the **language boundary**: C# writes it, Python reads it and appends
   `derived` rows, and neither side ever links the other.
4. **Wrap inside, not around.** HH Timing is extended only via its official plugin API.
5. **Code lives in compiled, tested C# and Python — Excel holds only formulas.** No VBA:
   no macro security prompts, no un-versionable code in binaries, no silent `On Error`
   swallowing. Nothing ever *writes* into the strategist's workbook — it only pulls values
   through add-in functions.
6. **The strategist's math stays in Excel.** Live values land in cells his existing
   formulas reference. pitwall adds independent, clearly-labeled context.
7. **Information, never instructions.** Distributions, hazards, intervals, breakeven odds —
   never "pit" / "don't pit".
8. **Live never overwrites manual.** Manual entry always beats the live value
   (effective-value pattern); GS fuel is manual by rule (telemetry banned).
9. **Trust is the product.** Calibration scorecards, glass-box numbers (every figure
   traceable to inputs), and plain-English annotations — a non-technical expert must be
   able to see *why* before he'll lean on it.
10. **One data vocabulary; train/serve symmetry.** Live journal channels and the historical
    tidy tables in `data/processed/` share one dictionary of names and units, so a model
    fitted on history consumes live state with no translation — and because each race is
    recorded as a journal byte-identical to what models serve against, training and serving
    data are the same shape. No train/serve skew.

---

## 3. What exists today

### 3.1 The workbook — `data/workbooks/Fuel Calcs During Race.xls`

Legacy `.xls`, 8 sheets — the institutional-knowledge inventory that must survive intact:

| Sheet | What it encodes |
|---|---|
| **Race Strategy** | The physics core. GT (GTD, car 96): tank in **MJ**, MJ/lap burn, per-event IMSA energy-capacity BoP table (2025: Daytona 872 MJ … Indy 876), MJ↔kg↔liters conversions (0.0817 MJ/kg, 1.351 kg/L, 0.11041 MJ→L), fill-rate models (≈2.46 L/s; 21.88 MJ/s). GS (95/96): tank in **liters** (81–83 by track), L/lap burn, per-track **restrictor diameters per car**, true-capacity measurements, **yellow-flag burn = ⅓ of green**, fill ≈1.688 L/s. Tribal notes: *flow slows last ~10 s (air bubble)*; *car on ground fuels 2–3 s faster*; *alarm at 75.4*. |
| **Fuel Window Strategy GTD / GS 95 / GS 96** | Stint planners, Plans A–F: stint lengths, driver per stint, service notes ("28 sec fuel / 2 tires"), totals vs max race time, rain and early-yellow variants. Preserve layout exactly. |
| **GS Laps Fuel Remaining** | Manual-fuel table: (avg lap, L/lap, fuel remaining) → laps & minutes remaining. |
| **Points Possibilities** | IMSA points swing matrix: our finish × rival finish → delta. |
| **Pit Comm** | Radio urgency protocol 1–4. |
| **Pit lane loss** | Per-track pit-loss decomposition (Sebring only today; net 26 s). |

Fuel regimes: **GT** energy (MJ) is in HH's live data (IMSA GTD telemetry: Energy
Remaining, Energy % Consumed Last Lap, Energy Refill Time — verified). **GS** fuel is
always manual (telemetry banned); the live layer supplies everything else.

### 3.2 This repository

`data/processed/` holds tidy history for both series (`laps`, `pit_stops`, `flags`,
`weather`, results, standings, drivers) — pitwall's priors. `src/app/` (Streamlit) is
pitwall's shell.

### 3.3 HH Timing — verified integration surfaces (June 2026)

1. **Plugin framework** ([docs](https://help.hhtiming.com/plugins/making-your-own-plugin/)):
   C#/VB.Net (`net9.0-windows`), implement `IHHTimingPlugin`; live processed data via
   `IUIUpdateControl`/`IUIUpdateMessage`; project DB readable via Entity Framework; zip
   into `Documents\HH Timing\Plugins`, auto-loaded. Open-source example:
   [drive-time plugin](https://github.com/hh-development/hhtiming-drive-time-plugin).
   HH's own DMI plugin streams live data to a web API — in-plugin relay is a supported pattern.
   The plugin is a **passive subscriber to HH's currently-live session** — it never selects an
   event. Whatever the operator has live in HH is what streams; the plugin names a journal
   folder from HH's session metadata and logs all cars. A `.hhreplay` played back in HH
   re-emits these messages to the plugin, so it is fully testable from a recorded session.
2. **Live Excel export** ([docs](https://help.hhtiming.com/excel-exports/live-excel-export/)):
   event-driven workbook writes, VBA-macro calling, rich per-lap/pit fields. Vendor caveats:
   no OneDrive targets; non-English Excel locales corrupt times. **Fallback producer only.**
3. **Session export** ([docs](https://help.hhtiming.com/timing-data-management/export-session/)):
   per-session CSV/JSON/`.hhreplay`; **Auto Replay Export** per session; **no CLI** → bulk
   export goes through the plugin.
4. **IMSA energy telemetry** ([docs](https://help.hhtiming.com/series-specific-info/imsa/)):
   GTD/GTP energy channels when *Enable Telemetry Reading* is on.

---

## 4. The C# decision (settled)

**Is the HH plugin worthwhile and simple enough? Yes.** It is a message subscriber plus a
buffered file appender — ~250 lines against a documented interface with an open-source
reference implementation. It replaces the entire fickle live-Excel-link surface, and the
same codebase carries the bulk historical exporter. The only real cost is .NET toolchain
setup and version coupling to HH releases (managed by pinning HH versions on race weekends).

**Does VBA survive anywhere? No.** The v2 design had VBA in the workbook reader, the
manual-entry capture, and the fallback receiver. All three move into one **Excel-DNA
add-in** (`pitwall.xll`) — the same mechanism market-data terminals use to stream into Excel:

| | VBA (`OnTime` loop in .xlsm) | Excel-DNA add-in (RTD) |
|---|---|---|
| Update mechanism | Timer polling, fights the calc engine | **RTD** — Excel's native push channel; updates queue while the user edits and apply when idle |
| Macro security | "Enable Macros" prompt every open — a non-technical user *will* one day click Disable | None. Workbook is a plain `.xlsx` |
| Error handling | `On Error` patterns, silent failure | Real exceptions, logging, watchdog heartbeat |
| Testing/versioning | Code trapped in a binary workbook | Normal C# project: unit tests, git, CI |
| Failure surface | Macros can corrupt workbook state | Add-in **never writes to the workbook** — read-only presence |
| Dev cost | Lower upfront | Higher upfront, shared toolchain with the HH plugin |

The workbook ends up containing **zero code**. Live values arrive via formulas like
`=IFERROR(PW.Live("96","energy_remaining_mj"), "")` — if the add-in is missing or dead, the
cell is blank, the status formula shows OFFLINE, and the workbook is the manual workbook.
Manual-entry capture (GS fuel) happens via the add-in's application-level `SheetChange`
hook on whitelisted named ranges → journaled as `source=manual`; the workbook itself is
never mutated. The fallback producer also loses its VBA: if the plugin route is ever
blocked, HH's native live Excel export writes into a receiver workbook in a second Excel
instance, where the *same add-in* (producer mode) journals the changes.

**RaceDay.exe is also C#** (tray app, single-file publish, code-signed). Three Windows-side
artifacts, one language, one solution. Python remains where it earns its keep: pitwall
analytics, replay/synthesis tooling, ingest — the data-science side.

Practical reliability items this surfaces (rarely planned, often fatal for non-technical
users): **code-sign** the .xll and .exe (SmartScreen/AV false positives), install the
add-in via a **trusted location** managed by RaceDay, pin **Windows locale to English (US)**
(vendor-documented Excel bug), journals on **local disk never OneDrive** (vendor-documented),
and have RaceDay verify add-in health via the add-in's own heartbeat rows in the journal.

---

## 5. Architecture

```
        RACE-CRITICAL PATH — HH + plugin + flat file + Excel add-in
┌──────────────────────────────────┐
│ HH Timing (operator-managed)      │
│  ┌─────────────────────────────┐ │  append, 1 s batches   ┌────────────────────┐
│  │ HHJournal plugin (C#)        │ │ ─────────────────────▶ │   RACE JOURNAL      │
│  │ ~250 LoC, official API       │ │                        │   journal.csv       │
│  └─────────────────────────────┘ │                        │   append-only       │
└──────────────────────────────────┘                        └─────────┬──────────┘
                                                   tail (FileSystemWatcher + offset)
                                                                       ▼
                                                     ┌───────────────────────────────┐
                                                     │ pitwall.xll (Excel-DNA, C#)    │
                                                     │  RTD: =PW.Live(car,channel)    │
                                                     │  =PW.Status()  =PW.Age()       │
                                                     │  SheetChange → manual rows     │
                                                     │  reader heartbeat → journal    │
                                                     └──────────────┬────────────────┘
                                                                    ▼  (formulas only)
                                                     ┌───────────────────────────────┐
                                                     │ Strategist workbook (.xlsx)    │
                                                     │ same sheets · status light ·   │
                                                     │ effective-value cells ·        │
                                                     │ Pitwall headline block         │
                                                     └───────────────────────────────┘
        SUPPORT PATH — optional, never load-bearing
┌──────────────┐   ┌────────────────────────────────────────────────────┐
│ RaceDay.exe  │   │ pitwall (Python/Streamlit, 2nd monitor)             │
│ (C# tray)    │   │  shipper: journal → pitwall.db (SQLite, local)      │
│ lights +     │   │  models: hazard · Monte Carlo · opponent board ·    │
│ Fix-it       │   │  caution repricing · calibration                    │
└──────────────┘   │  headline `derived` rows → appended to journal      │
                   │  (Phase: cloud seam — relay → cloud sims, deferred) │
                   └────────────────────────────────────────────────────┘
```

### 5.1 The race journal (unchanged contract, one addition)

`data/journals/<yyyy-mm-dd>_<event>_<session>/journal.csv` — append-only, ASCII, comma,
CRLF, no BOM. Long shape: `seq, ts_utc, source, car, channel, value`;
`source ∈ hh | manual | derived | addin | replay` (v3 adds `addin` for reader heartbeats —
full observability of every component through the one file). `seq` monotonic → gap audits.
A few MB per race; consumers re-read fully on open, tail incrementally after. Local disk;
`robocopy /MON` mirror for backup.

### 5.2 Failure-mode ladder

| Failure | Effect | Recovery | Strategist sees |
|---|---|---|---|
| HH feed hiccup | Rows pause; plugin heartbeats continue | HH reconnects itself | 🟡 values age; math still works |
| Plugin errors | Caught + sidecar-logged; worst case journal stalls | Restart HH; or flip to fallback producer | 🟡 → 🟢 |
| HH update breaks plugin | Won't load (pre-weekend; versions pinned) | Rebuild; race on fallback meanwhile | Nothing, if discipline holds |
| Add-in dead / disabled by Excel | Live cells blank via `IFERROR`; no heartbeat rows | RaceDay flags it; reopen Excel / re-enable; **workbook fully usable manually** | 🔴 manual mode |
| File-lock blip | One append/read fails | Retry/backoff both ends; appends batched | Nothing |
| Workbook closed/crashed | — | Reopen → RTD repopulates from full journal re-read | Seconds |
| pitwall/shipper dies | No sims/derived rows | RaceDay **Fix it** | Stale pitwall block; race path untouched |
| Laptop dies | Everything | Spare laptop + journal mirror; reopen = state restored | Minutes |
| Everything down | — | — | The old manual workbook |

### 5.3 The three planes (event-sourced log + projections)

The system is **one append-only event log (the journal) with independent consumers**, each
projecting it into the shape it needs — the pattern of an event-sourced system, or a Kafka
topic feeding stream processors. "Where does the ML get its data?" has one answer: it is
**another consumer of the log** (plus the historical store); it never reaches into HH, the
plugin, or Excel.

| Plane | Language | On critical path? | Reads | Writes |
|---|---|---|---|---|
| **Producer** | C# — HH plugin | yes | HH live messages | journal (`source=hh`) |
| **Race-critical consumer** | C# — Excel-DNA `.xll` | yes | journal (direct tail) | nothing to the workbook (RTD push only); `source=manual` rows for GS fuel; `addin` heartbeats |
| **Analytics / ML** | Python | no | journal + `data/processed/` | `source=derived` rows back to the journal |

**Dependency direction is strict and one-way:** the analytics plane depends on the journal;
the journal and the race-critical path never depend on the analytics plane. Kill all of
Python and the workbook still ticks — the only loss is the Pitwall block (its cells
`IFERROR` to blank). Because the sole interface is a text file, the journal is also the
**language boundary**: C# and Python never link, so either side can be rebuilt without
touching the other.

### 5.4 The data & ML plane

**Two sources.** Models consume (a) **live race state** from the journal and (b)
**priors / training data** from `data/processed/` (+ the `hh_*` bulk export, W6). They share
one vocabulary (principle 10), so a model fitted on history reads live state untouched.

**Shipper + disposable projection.** A Python **shipper** is the analytics plane's single
ingestion point: it tails the journal (FileSystemWatcher + byte offset, the add-in's
mechanism) and projects it into **`data/pitwall.db` (SQLite)** — a raw-events table,
latest-value-per-`(car,channel)` views for the live boards, and per-lap / per-stint feature
tables for the models. The DB is a **cache, not a source of truth**: deletable and fully
rebuildable by replaying the journal. Models and the dashboard read SQLite; only the shipper
touches the journal. (Pure inference can tail the journal directly; the DB earns its place
once the dashboard needs relational/aggregate queries.)

**Train offline, infer online.** Fitting — FCY hazard, per-team pit-stop and energy/fuel
burn distributions — is batch and latency-irrelevant, run **offline**; output is small,
versioned **artifacts** (`src/pitwall/artifacts/`). Serving — Monte Carlo on the live field,
always-on caution repricing — loads those artifacts and conditions on live state, and must
be **sub-second**. **No model is fitted on race day.**

**Closing the loop.** Model outputs are never special-cased into Excel: whitelisted
headlines are appended as `source=derived` rows and surfaced by the add-in via
`PW.Derived(key)`. Predictions ride the one contract and degrade gracefully — if the
analytics plane is down, those cells blank out like any other live cell.

### 5.5 Compute placement — local-first, cloud as a swappable backend

**Local-first.** The MVP is entirely local: shipper + SQLite + vectorized-NumPy Monte Carlo
(40-car field, thousands of rollouts in seconds) on the race laptop or a dedicated second
machine on the pit-wall network. Inference is local for three reasons — **latency** (a
caution needs an answer in seconds), **reliability** (track connectivity is hostile), and
**critical-path purity** (nothing race-critical waits on a network).

**Cloud only behind the relay seam.** Add cloud only if local sims hit a wall, or to hold
league-wide cross-event history/training. Then a **relay** ships journal rows up (HH's DMI
proves the pattern), the cloud computes, and **results return as `derived` rows** — the same
mechanism as local outputs. Design the model runner to consume an abstract *journal source*
(local tail **or** relay stream) and emit to an abstract *derived sink* (local append **or**
relay-back), so local↔cloud is a deployment flag, not a rewrite. Cloud is never on the
critical path. (This concretizes the W8 sketch below.)

---

## 6. Workstreams — implementation steps, UX, acceptance

Dependency graph: **W0 ∥ W1 → W2 ∥ W3 → W4 → W5 (go-live gate) → W6 ∥ W7 → W8?**

### W0 — Workbook port & golden model (~1–2 wks)
1. Convert `.xls` → **`.xlsx`** (no macros needed anymore).
2. Write `docs/workbook-map.md`: per-cell inventory of every formula/constant, flagging
   which inputs become live-fed, which stay manual, which are per-event BoP tables.
3. Build the **golden model**: `src/pitwall/fuelmodel.py` re-implementing each sheet's math;
   pytest parity tests against the workbook's cached values. (Doubles as pitwall's fuel
   engine later — write once, verify against the strategist's own numbers.)
4. Add **named ranges** for every system-touched cell (live inputs, manual-entry cells,
   Pitwall block) — the workbook⇄add-in contract, robust to row/column drift.
5. Review session with the strategist; lock layout.

*UX:* nothing visibly changes; the macro prompt he's seen for years disappears.
*Accept:* he runs one race on the ported file and notices no difference.

### W1 — Journal spec + replay rig (~3–5 days, parallel with W0)
1. `docs/journal-channels.md`: channel dictionary (names, units, types, source, cadence).
2. `src/race_bridge/journal.py`: reference writer/reader + validator (seq gaps, schema lint).
3. `replay.py`: replay a recorded journal at 1×–60×; synthesize journals from
   `data/processed/laps.csv` + `flags.csv` for any historical race.
4. Commit golden sample journals as test fixtures.

*UX (developer):* the entire downstream stack is demo-able on the Mac, today, without HH.
*Accept:* validator passes goldens; synthesized 2025 race replays cleanly.

### W2 — `HHJournal` plugin, C# (~1–2 wks incl. bench time on the Windows box)
1. Clone HH's example plugin; build against HH DLLs; confirm it loads and receives messages
   while playing a `.hhreplay`. **Enable Auto Replay Export on the team rig now** so every
   session from here forward is captured for testing and history.
2. Spike: enumerate actual `IUIUpdateMessage` types during an IMSA replay; confirm flags,
   clock, gaps, pit events, **GTD energy** arrive as messages (open question — if some data
   is DB-only, the plugin reads it via EF on a slow timer).
3. Implement: message→channel map; `ConcurrentQueue` buffer; 1 s flush (append, retry-on-IO,
   rows survive failed flush); 5 s heartbeat; sidecar error log; per-session journal folder.
4. Config: log **all cars** (pitwall needs the field, not just 95/96).
5. Soak: 8 h replay, zero `seq` gaps; kill/restart HH mid-replay; malformed-message fuzzing.

*UX (operator):* install = drop one zip in a folder; HH shows a ribbon tab with a path
picker and a green dot. Nothing else to learn.
*Gate:* if the plugin route is blocked (license tier, API gaps) → fallback producer
(HH live Excel export + add-in producer mode), same journal, no downstream change.

### W3 — `pitwall.xll` Excel add-in, Excel-DNA (~2 wks, parallel with W2 once W1 done)
1. Excel-DNA skeleton; packed single .xll (32/64-bit); signed; loaded from a RaceDay-managed
   trusted location.
2. Journal tailer class (FileSystemWatcher + byte offset; full re-read on open) — shared,
   unit-tested against W1 goldens.
3. RTD UDFs: `PW.Live(car, channel)`, `PW.Status()`, `PW.Age()`, `PW.Derived(key)`.
4. `SheetChange` capture on whitelisted named ranges → `source=manual` rows (non-blocking,
   retry, never mutates the workbook).
5. Add-in heartbeat rows (`source=addin`) → observability via the journal.
6. Wire workbook: effective-value cells (`=IF(override<>"",override,IFERROR(PW.Live(...),""))`),
   status light + conditional formatting, Pitwall headline block.
7. Chaos tests: delete/lock journal mid-session, kill Excel, reopen, add-in disabled-items
   recovery, locale checks.

*UX (strategist):* open the workbook like any file; numbers tick; typing is never
interrupted (RTD queues during edits); worst case cells go blank and the light goes red.
*Accept:* replay-driven race runs end-to-end with workbook numbers matching the golden
model lap-for-lap.

### W4 — `RaceDay.exe`, C# tray (~1 wk)
1. Session-start: create journal folder; stamp config; open workbook; verify .xll loaded
   (and re-enable if Excel disabled it); optionally launch HH with the project file.
2. Lights from journal heartbeat ages: *Feed* (hh), *Reader* (addin), *pitwall* (derived).
3. **Fix it**: restarts support-path processes only.
4. Single-file signed exe; `docs/raceday-checklist.md` (locale, OneDrive, start order, what
   each light means, who to call).

*UX:* one icon, three lights, one button. The checklist is one laminated page.
*Accept:* a non-technical user cold-starts everything and recovers a killed process unaided.

### W5 — Shadow weekends (go-live gate)
Run v3 alongside the old workbook at 1–2 real races; the old sheet drives.
*Accept:* 🟢 ≥ 99 % of green-flag time; strategist signs off nothing got harder; then the
new workbook becomes primary.

### W6 — Track H: historical bulk export (~1–2 wks, anytime after W2 step 1)
1. EF spike: enumerate HH project-DB schema (laps, stints, fuel/energy, flags).
2. **Coverage audit**: which past sessions actually carry energy telemetry.
3. Plugin "Bulk Export" button → tidy CSVs (`hh_laps`, `hh_stints`, `hh_flags`,
   `hh_pitstops`) keyed `season, series, event, session` to match `data/processed/`.
4. `hh_ingest.py` normalizer; priors notebooks (GT energy burn distributions, stint lengths).

*UX:* one button in HH, then it's queryable next to the scraped tables.
*Accept:* GT energy history reconciles against known race fuel numbers from the workbook.

### W7 — pitwall (Python/Streamlit; staged, each stage shippable)
**Stage A — Race pack (offline; ship first, zero live risk):** auto-generated pre-event
one-pager from `data/processed/` + W6: FCY count/timing distributions for this track,
pit-loss stats, fuel windows at predicted pace, rival stop-time distributions, points
scenarios. *UX: a PDF he can print and trust even if everything else fails.*

**Stage B — Live state (read-only):** shipper (journal → `pitwall.db` SQLite — the
disposable projection of §5.4, support-path only) + dashboard: running order, stint board,
gap evolution, **opponent fuel-window board** (below).

**Stage C — Models:** concepts in §7; data plane in §5.4. FCY hazard, GS fuel estimator,
Monte Carlo engine, always-on caution repricing, under/overcut with traffic-aware rejoin,
live points swing. Fitted offline into versioned artifacts; serving loads artifacts and
conditions on live state (no race-day fitting).

**Stage D — Closing the loop:** whitelisted headline `derived` rows → workbook Pitwall
block; post-race **calibration scorecards**; race-pack auto-refresh from each new journal.

*Accept (per stage):* strategist uses it unprompted at a race; scorecards show calibrated
probabilities (Stage D).

### W8 — Cloud seam (deferred; build only if local sims hit a wall — seam in §5.5)
Small cloud instance for heavier full-field sims; fed by a shipper relay (HH's DMI proves
the pattern) or by ingesting IMSA's public live feed directly (laptop-independent); results
return as `derived` rows; cloud Postgres for league-wide history. Local Monte Carlo
(vectorized NumPy, 40-car field, thousands of rollouts in seconds) makes this unnecessary
for the MVP. Nothing race-critical ever waits on it.

---

## 7. pitwall concepts — borrowed from strategy tools, betting, and game theory

The reference points: F1 pit-wall systems (RaceWatch-style), in-play sports-betting models,
poker range reasoning, and options pricing. What they share: **pre-computed answers to
predictable emergencies, probabilities that are kept honest, and explicit opponent models.**

1. **Always-on caution repricing (the "caution button", but with no button).** The highest-
   value live feature. Every lap, recompute the contingency table *"if FCY starts now: pit
   vs stay → position/fuel distributions"* so the answer pre-exists the emergency. When the
   yellow actually flies, the strategist is reading, not waiting. (F1 teams' tools center on
   exactly this; cautions are where races are won and software latency is intolerable.)
2. **Breakeven-odds framing (options pricing for the yellow gamble).** Short-filling early
   to bet on a caution is buying an option. Frame it that way: *"stopping 5 laps early costs
   ~8 s green; pays ~25 s if an FCY lands in the window; breakeven P(FCY) = 32 %; model:
   41 % (CI 30–52 %)"*. Pure context — but it converts a gut call into priced risk.
3. **FCY hazard model.** Per-track/series interval hazard over race time fitted from
   `flags.csv` + HH flag segments (empirical first, parametric later), live-conditioned
   (e.g. hazard elevation early in stints, late-race). Feeds 1 and 2.
4. **Opponent fuel-window board (game theory, level 0).** Poker-style range thinking: for
   every rival, maintain a *revealed-constraints range* — laps since last stop, estimated
   window (their stint history + class-typical burn), **pit-committed vs flexible**, drive-
   time obligations. Turns abstract sims into *"the 28 must stop within 6 laps; stopping now
   jumps them."*
5. **Best-response branches (game theory, level 1).** For our candidate stop laps, show the
   rival's best response and the outcome distribution under each branch ("if they cover us
   next lap → X; if they stay out → Y"). Two branches, not a tree — context, not a solver.
6. **Traffic-aware rejoin simulation.** A pit decision is also a rejoin decision. Sims must
   drop the car into the *actual* live running order and model time lost in traffic/clean
   air, not just add pit loss to total time. ("Pit now → rejoin in a 4-car GS train; +3 laps
   → clear air.") Uses live gaps; validated against `laps.csv` traffic-pace deltas.
7. **GS fuel state estimator (Kalman-style, honoring the telemetry ban).** Prior = fill
   quantity + flag-aware burn model (the journal knows which laps ran yellow; apply the
   workbook's ⅓ factor automatically). Measurements = manual radio entries, fuel-light/alarm
   events. Output = **fuel remaining as a credible interval that widens between updates and
   collapses on each entry.** The strategist keeps entering exactly what he enters today;
   the system honestly represents what's known. (GT gets the same treatment with live MJ —
   tight intervals from telemetry.)
8. **Calibration scorecards (betting-model discipline).** After every race: predicted
   probabilities vs outcomes (Brier score, reliability plots), sim position fans vs actual.
   Shown to the strategist in plain English ("when pitwall said ~30 %, it happened 31 % of
   the time"). This is how a non-technical expert learns to weight the numbers — and how we
   catch model drift. Trust compounds race over race.
9. **Drive-time & lineup tracking.** Series-rule drive-time constraints per driver as live
   counters with sims conditioned on lineup choices (HH's own example plugin is literally a
   drive-time plugin — reuse its logic as reference). Pro/Am timing of the fast driver's
   stint is a strategy lever the sims should expose.
10. **Per-team pit-stop distributions.** Sims draw stop times from *our crew's* measured
    distribution (`pit_stops.csv` + journal), not a constant — and rivals from theirs.
    Extends the Sebring-only Pit lane loss sheet to every track, empirically.
11. **Weather hooks** (backlog): `weather.csv` priors + live conditions; rain plans already
    exist in the workbook ("65 min/tank") — surface them when conditions trigger.
12. **Glass-box UX throughout:** every headline number expands to its inputs and
    assumptions; race-pack and dashboard share the same engines (`fuelmodel.py` golden-
    tested against the workbook), so Excel and pitwall can never silently disagree.

---

## 8. Repository layout (target)

```
src/
  imsa_scraper/            # existing: scraper + aggregator
  app/                     # existing: historical dashboard (absorbed into pitwall later)
  windows/                 # one C# solution, three projects:
    HHTiming.JournalPlugin/  #   W2 — plugin + Track-H bulk export
    Pitwall.Addin/           #   W3 — Excel-DNA .xll (RTD reader, manual capture)
    RaceDay/                 #   W4 — tray launcher/watchdog
  race_bridge/             # journal.py, replay.py, hh_ingest.py (Python tooling)
  pitwall/                 # W7 — fuelmodel.py (golden model), shipper, models, artifacts/,
                           #      Streamlit UI (+ relay client if the cloud seam is built, §5.5)
data/
  workbooks/               # .xls original kept; .xlsx v3 versioned here
  journals/                # per-session journals (gitignored; archived post-race)
  pitwall.db               # SQLite projection — disposable, rebuilt from journals (gitignored)
  processed/               # existing tables + hh_* tables (W6)
docs/
  live-strategy-architecture.md   # this document
  workbook-map.md                 # W0 · journal-channels.md  # W1
  raceday-checklist.md            # W4
```

## 9. Open questions (W2 bench session / HH support)

1. Which data arrives as live `IUIUpdateMessage`s vs project-DB-only — specifically flag
   state, session clock, and **GTD energy** channels.
2. EF project-DB schema for stints/fuel; stability across HH versions (Track H).
3. Plugin API availability in the team's HH license tier; distribution terms.
4. `.hhreplay` fidelity: do replays re-emit telemetry/energy to plugins?
5. (Fallback only) does the live Excel export tolerate a target workbook in a second
   Excel instance?

## 10. Explicit non-goals

- No UI automation of HH Timing; official plugin API only.
- No VBA anywhere; no code inside the strategist's workbook; nothing ever writes to it.
- No database, network call, or Python on the race-critical path.
- No pit/no-pit recommendations — ever. Context, distributions, intervals, odds only.

## 11. Sources

- [HH Timing](https://hh-dev.com/HHTiming) · [Help](https://help.hhtiming.com/) ·
  [Plugin docs](https://help.hhtiming.com/plugins/making-your-own-plugin/) ·
  [Example plugin](https://github.com/hh-development/hhtiming-drive-time-plugin)
- [Live Excel export](https://help.hhtiming.com/excel-exports/live-excel-export/) ·
  [Session export](https://help.hhtiming.com/timing-data-management/export-session/) ·
  [IMSA energy telemetry](https://help.hhtiming.com/series-specific-info/imsa/) ·
  [HH DM integration](https://help.hh-dm.com/dmi/using-the-dmi)
- [Excel-DNA](https://excel-dna.net/) — .NET Excel add-in framework (RTD, packed .xll)
