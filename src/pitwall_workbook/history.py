"""FCY odds from IMSA's history: fit the model, write what the workbook reads, report it.

    uv run pitwall-history   # data/processed -> pitwall_workbook/data/*.csv, docs/fcy-model.md

The hazard of a full-course yellow starting, per hour of green running, is modelled as

    rate = track rate x start x final hour x restart x wet x night x field^b x ...

a Poisson regression on 5-minute bins of every race (imsa_api.fcy), with the exposure being
green time only: a caution cannot start during one. Track rates are shrunk toward their
group (series, street or permanent circuit) by empirical Bayes, so a track with three races
does not get a rate from three races alone. The committed CSVs are aggregate statistics of
public timing data; the workbook reads them from a hidden History sheet.
"""

from __future__ import annotations

import math
from pathlib import Path

import numpy as np
import pandas as pd

from imsa_api import fcy, poisson

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
TRACKS_CSV = DATA / "fcy_tracks.csv"
EFFECTS_CSV = DATA / "fcy_effects.csv"
REPORT = HERE.parents[1] / "docs" / "fcy-model.md"

GTP_ERA = 2023  # WeatherTech's GTP class (LMDh) from 2023; DPi before
# Candidate drivers of the rate. Each must earn its place out of sample (`select`).
CANDIDATES = [
    "start",  # the first 10 minutes: lap-one contact, a full field bunched
    "final",  # the last hour: nothing to save the car for
    "restart",  # 10 green minutes after a restart: the field bunched again
    "wet",  # the field lapping 8%+ off its dry pace (no rain sensor in the timing data)
    "night",  # sun 6 degrees below the horizon (civil twilight)
    "log_field",  # cars that started, log; b is the elasticity: +10% cars -> +b x 10% rate
    "closeness",  # within-class pace spread, %: BoP leaving a class closer or further apart
    "speed_gap",  # slowest class's reference lap over the fastest's, % slower: closing speeds
    "gtp_era",  # WeatherTech 2023 on: GTP cars, GTD PRO, no LMP3 after 2024
    "track_temp",  # track temperature, per +10 °F (missing readings at the median)
    "season",  # a steady drift by year, whatever its cause (field, BoP, rules, driver mix)
]
ALWAYS = ["detected"]  # measurement, not cause: seasons before 2021 use the pace detector
LAMBDAS = [0.5, 1, 2, 4, 8, 16, 32]  # track-effect penalties tried; 1/sqrt = prior sd
MIN_GAIN = 1.0  # held-out log-likelihood a covariate must add to be kept
SMALL = 1e-6
# covariates: a weak prior (sd ~3 on the log rate) so a term with no events in some fold
# stays finite; with real data its information is in the tens to hundreds, so it is negligible
COV_RIDGE = 0.1


# ---- design ------------------------------------------------------------------------------


def group_of(series: str, track: str) -> str:
    return f"{series}|{'street' if fcy.BY_KEY[track].street else 'road'}"


def design(
    bins: pd.DataFrame, centres: dict[str, float] | None = None
) -> tuple[pd.DataFrame, dict]:
    """Model matrix: a level per group (series x street/permanent), a deviation per track
    (penalised: a random effect), then every candidate covariate, continuous ones centred
    (on `centres` when given, so held-out data uses the training fit's)."""
    d = pd.DataFrame(index=bins.index)
    group = [group_of(s, t) for s, t in zip(bins["series"], bins["track"], strict=True)]
    group = pd.Series(group, index=bins.index)
    for g in sorted(group.unique()):
        d[f"group:{g}"] = (group == g).astype(float)
    key = bins["series"] + "|" + bins["track"]
    for k in sorted(key.unique()):
        d[f"track:{k}"] = (key == k).astype(float)
    for c in ("start", "final", "restart", "wet", "night"):
        d[c] = bins[c].fillna(0).astype(float)
    raw = {
        "log_field": np.log(bins["field"].astype(float)),
        "closeness": 100 * bins["closeness"].astype(float),  # percentage points
        "speed_gap": 100 * (bins["speed_ratio"].astype(float) - 1),  # % slower, slowest class
        "track_temp": bins["track_temp"].astype(float) / 10,  # per 10 °F
        "season": bins["season"].astype(float),
    }
    if centres is None:
        centres = {k: float(np.nanmedian(v)) for k, v in raw.items()}
    for k, v in raw.items():
        d[k] = (v - centres[k]).fillna(0.0)
    d["gtp_era"] = ((bins["series"] == "wsc") & (bins["season"] >= GTP_ERA)).astype(float)
    d["detected"] = (bins["source"] == "pace").astype(float)
    return d, centres


MIN_GREEN_S = 1.0  # exposure floor: a caution can start a second into a bin


def counted(bins: pd.DataFrame) -> pd.Series:
    """Bins in the fit: any with green running, and any where a caution starts (even one
    that starts in the bin's first second, leaving it no green time)."""
    return (bins["green_s"] > MIN_GREEN_S) | (bins["fcy"] > 0)


def hours(bins: pd.DataFrame) -> np.ndarray:
    return np.maximum(bins["green_s"].to_numpy(), MIN_GREEN_S) / 3600


def _race_ids(bins: pd.DataFrame) -> np.ndarray:
    return (
        bins["season"].astype(str) + bins["series"] + bins["event"] + bins["session"]
    ).to_numpy()


def fit_model(bins: pd.DataFrame, covs: list[str], lam: float):
    """Fit with track deviations penalised by `lam`; `covs` chosen covariates."""
    X, centres = design(bins)
    keep = counted(bins).to_numpy()
    # a covariate that never varies in these seasons (no wet laps, no flag-era race) says
    # nothing and would only ride on the ridge: leave it out of this fit
    varies = [c for c in covs + ALWAYS if X.loc[keep, c].nunique() > 1]
    cols = [c for c in X.columns if c.startswith(("group:", "track:"))] + varies
    X = X[cols]
    ridge = np.array(
        [
            lam if c.startswith("track:") else (SMALL if c.startswith("group:") else COV_RIDGE)
            for c in cols
        ]
    )
    f = poisson.fit(
        X[keep],
        bins.loc[keep, "fcy"].to_numpy(),
        hours(bins.loc[keep]),
        ridge=ridge,
        groups=_race_ids(bins)[keep],
    )
    return f, centres


def _predict(f: poisson.Fit, centres: dict, test: pd.DataFrame) -> np.ndarray:
    X, _ = design(test, centres)
    for c in f.names:
        if c not in X:
            X[c] = 0.0  # a track or group the training seasons never saw: its group's rate
    return poisson.predict(f, X, hours(test))


def cv_loglik(bins: pd.DataFrame, covs: list[str], lam: float) -> float:
    """Leave-one-season-out Poisson log-likelihood of the held-out seasons' bins."""
    total = 0.0
    for season in sorted(bins["season"].unique()):
        train = bins[bins["season"] != season]
        test = bins[(bins["season"] == season) & counted(bins)]
        f, centres = fit_model(train, covs, lam)
        total += poisson.poisson_loglik(test["fcy"].to_numpy(), _predict(f, centres, test))
    return total


def constant_cv(bins: pd.DataFrame) -> float:
    """The benchmark: one rate per series, fitted on the other seasons."""
    total = 0.0
    for season in sorted(bins["season"].unique()):
        train = bins[bins["season"] != season]
        test = bins[(bins["season"] == season) & counted(bins)]
        rate = train.groupby("series")["fcy"].sum() / (
            train.groupby("series")["green_s"].sum() / 3600
        )
        mu = test["series"].map(rate).to_numpy() * hours(test)
        total += poisson.poisson_loglik(test["fcy"].to_numpy(), mu)
    return total


def select(bins: pd.DataFrame) -> dict:
    """Penalty first (tracks only), then forward selection: add the covariate that most
    improves the held-out log-likelihood, while it adds at least MIN_GAIN; then re-tune the
    penalty. Every step is kept for the report."""
    steps = [{"model": "one rate per series", "cv_loglik": constant_cv(bins)}]
    by_lam = {lam: cv_loglik(bins, [], lam) for lam in LAMBDAS}
    lam = max(by_lam, key=by_lam.get)
    best = by_lam[lam]
    steps.append({"model": f"+ track rates (penalty {lam:g})", "cv_loglik": best})
    covs: list[str] = []
    while True:
        trials = {c: cv_loglik(bins, covs + [c], lam) for c in CANDIDATES if c not in covs}
        if not trials:
            break
        c = max(trials, key=trials.get)
        if trials[c] - best < MIN_GAIN:
            steps.append(
                {
                    "model": f"(best next: + {c}, {trials[c] - best:+.1f}: not kept)",
                    "cv_loglik": trials[c],
                }
            )
            break
        covs.append(c)
        best = trials[c]
        steps.append({"model": f"+ {c}", "cv_loglik": best})
    by_lam = {x: cv_loglik(bins, covs, x) for x in LAMBDAS}
    lam = max(by_lam, key=by_lam.get)
    steps.append({"model": f"penalty re-tuned: {lam:g}", "cv_loglik": by_lam[lam]})
    table = pd.DataFrame(steps)
    table["vs_constant"] = table["cv_loglik"] - table["cv_loglik"].iloc[0]
    return {"covs": covs, "lam": lam, "steps": table}


def calibration(bins: pd.DataFrame, f: poisson.Fit, centres: dict) -> pd.DataFrame:
    """In-sample, per race: expected FCYs against observed, in quintiles of expected."""
    b = bins[counted(bins)].copy()
    b["expected"] = _predict(f, centres, b)
    per_race = b.groupby(["season", "series", "event", "session"]).agg(
        expected=("expected", "sum"), observed=("fcy", "sum")
    )
    per_race["bucket"] = pd.qcut(per_race["expected"], 5, labels=False, duplicates="drop")
    out = per_race.groupby("bucket").agg(
        races=("expected", "size"), expected=("expected", "mean"), observed=("observed", "mean")
    )
    return out.reset_index(drop=True)


# ---- what the workbook reads -------------------------------------------------------------


def reference_x(f: poisson.Fit, centres: dict, series: str, track: str, latest: dict) -> np.ndarray:
    """The model row for a track at reference conditions: mid-race, dry, daylight, no recent
    restart, the latest race's field, the current era, flag-era measurement."""
    x = np.zeros(len(f.names))
    for i, name in enumerate(f.names):
        if name == f"group:{group_of(series, track)}" or name == f"track:{series}|{track}":
            x[i] = 1.0
        elif name == "log_field":
            x[i] = math.log(latest["field"]) - centres["log_field"]
        elif name == "gtp_era":
            x[i] = float(series == "wsc")
        elif name == "season":  # the latest season's level: no extrapolation
            x[i] = LATEST - centres["season"]
    return x


LATEST = 0  # set by run(): the newest season in the data


def track_table(race_list: list[dict], bins: pd.DataFrame, f: poisson.Fit, centres: dict):
    """Per series|track: the model's rate at reference conditions with a 90% interval, the
    raw record behind it, and how long its cautions run (flag-era races only)."""
    rows = []
    for (series, track), b in bins.groupby(["series", "track"]):
        rs = [r for r in race_list if r["series"] == series and r["track"] == track]
        latest = max(rs, key=lambda r: (r["season"], str(r["session_timestamp"])))
        x = reference_x(f, centres, series, track, latest)
        lin, se = float(x @ f.coef), float(np.sqrt(x @ f.cov @ x))
        flagged = [r["flagged"] for r in rs if r["flagged"] is not None and len(r["flagged"])]
        cautions = pd.concat(flagged) if flagged else None
        tr = fcy.BY_KEY[track]
        sunset, sunrise = _sun_times(tr, latest["start_local"])
        hours = b["green_s"].sum() / 3600
        rows.append(
            {
                "key": f"{series}|{tr.name}",
                "series": series,
                "track": tr.name,
                "street": tr.street,
                "races": len(rs),
                "first": min(r["season"] for r in rs),
                "last": max(r["season"] for r in rs),
                "fcy": int(b["fcy"].sum()),
                "green_h": round(hours, 1),
                "fcy_per_race": round(b["fcy"].sum() / len(rs), 2),
                "raw_rate_h": round(b["fcy"].sum() / hours, 3) if hours else None,
                "rate_h": round(math.exp(lin), 4),
                "rate_lo": round(math.exp(lin - 1.645 * se), 4),
                "rate_hi": round(math.exp(lin + 1.645 * se), 4),
                "ref_field": latest["field"],
                "ref_length_h": round(latest["length_s"] / 3600, 2),
                "n_lengths": 0 if cautions is None else len(cautions),
                "median_min": None
                if cautions is None
                else round(float(cautions["minutes"].median()), 1),
                "q1_min": None
                if cautions is None
                else round(float(cautions["minutes"].quantile(0.25)), 1),
                "q3_min": None
                if cautions is None
                else round(float(cautions["minutes"].quantile(0.75)), 1),
                "median_laps": None if cautions is None else float(cautions["laps"].median()),
                "sunset": sunset,
                "sunrise": sunrise,
            }
        )
    return pd.DataFrame(rows).sort_values(["series", "track"], ignore_index=True)


def _sun_times(track: fcy.Track, start) -> tuple[float | None, float | None]:
    """Clock times (fraction of a day) when the sun goes below / comes back above the night
    line on the race date, scanning in 5-minute steps; None without a start time."""
    if start is None or pd.isna(start):
        return None, None
    day = start.normalize()
    steps = [day + pd.Timedelta(minutes=5 * i) for i in range(2 * 288)]
    up = [fcy.sun_elevation(track, s) >= fcy.NIGHT_BELOW_DEG for s in steps]
    sunset = next((steps[i] for i in range(1, 288) if up[i - 1] and not up[i]), None)
    sunrise = next((steps[i] for i in range(289, 2 * 288) if not up[i - 1] and up[i]), None)

    def frac(s):
        return None if s is None else round((s - s.normalize()).total_seconds() / 86400, 4)

    return frac(sunset), frac(sunrise)


def effects_table(f: poisson.Fit, bins: pd.DataFrame, chosen: list[str]) -> pd.DataFrame:
    """Rate ratios with 95% intervals for every non-track term, whether the selection kept
    it, and the green hours that inform it."""
    t = f.table()
    t = t[~t["term"].str.startswith(("track:", "group:"))].copy()
    X, _ = design(bins)
    binary = {"start", "final", "restart", "wet", "night", "gtp_era", "detected"}
    t["exposure_h"] = [
        round(float((bins["green_s"] * ((X[c] != 0) | (c not in binary))).sum() / 3600), 1)
        for c in t["term"]
    ]
    t["kept"] = t["term"].isin(chosen)
    return t.round(4).reset_index(drop=True)


def merged_effects(selected: pd.DataFrame, full: pd.DataFrame) -> pd.DataFrame:
    """One row per candidate: the selected model's estimate for the terms it kept (what the
    workbook uses), the all-candidates fit's for the rest (reported, not used)."""
    sel, out = selected.set_index("term"), full.set_index("term").copy()
    kept = [term for term in out.index if out.loc[term, "kept"] and term in sel.index]
    out.loc[kept, sel.columns] = sel.loc[kept]
    out["source"] = np.where(out["kept"], "selected", "all-candidates fit")
    return out.reset_index()


def group_table(f: poisson.Fit) -> pd.DataFrame:
    t = f.table()
    return t[t["term"].str.startswith("group:")].round(4).reset_index(drop=True)


# ---- the run -----------------------------------------------------------------------------


def load_race_laps(store) -> pd.DataFrame:
    import pyarrow.parquet as pq

    path = store.laps_parquet()
    have = set(pq.read_schema(path).names)
    cols = [c for c in fcy.LAP_FIELDS if c in have]
    return pd.read_parquet(path, columns=cols, filters=[("session_type", "=", "race")])


def run(laps: pd.DataFrame, weather: pd.DataFrame | None = None) -> dict:
    global LATEST
    race_list = fcy.races(laps)
    LATEST = max(r["season"] for r in race_list)
    bins = fcy.dataset(race_list, weather)
    chosen = select(bins)
    f, centres = fit_model(bins, chosen["covs"], chosen["lam"])
    full, _ = fit_model(bins, CANDIDATES, chosen["lam"])  # every candidate, for the report
    pairs = [(r["flagged"], r["detected"]) for r in race_list if r["flagged"] is not None]
    return {
        "races": race_list,
        "bins": bins,
        "fit": f,
        "centres": centres,
        "selection": chosen,
        "tracks": track_table(race_list, bins, f, centres),
        "effects": effects_table(f, bins, chosen["covs"]),
        "effects_all": effects_table(full, bins, chosen["covs"]),
        "effects_report": merged_effects(
            effects_table(f, bins, chosen["covs"]), effects_table(full, bins, chosen["covs"])
        ),
        "groups": group_table(f),
        "detector": fcy.score_detector(pairs),
        "calibration": calibration(bins, f, centres),
    }


# ---- files ---------------------------------------------------------------------------------

TRACK_COLUMNS = [
    "key", "series", "track", "street", "races", "first", "last", "fcy", "green_h",
    "fcy_per_race", "raw_rate_h", "rate_h", "rate_lo", "rate_hi", "ref_field", "ref_length_h",
    "n_lengths", "median_min", "q1_min", "q3_min", "median_laps", "sunset", "sunrise",
]  # fmt: skip


def write(res: dict, data_dir: Path = DATA, report: Path = REPORT) -> None:
    data_dir.mkdir(parents=True, exist_ok=True)
    res["tracks"][TRACK_COLUMNS].to_csv(data_dir / TRACKS_CSV.name, index=False)
    res["effects_report"].to_csv(data_dir / EFFECTS_CSV.name, index=False)
    report.write_text(render_report(res), encoding="utf-8")


def _md(df: pd.DataFrame, fmt: dict | None = None) -> str:
    fmt = fmt or {}
    cols = list(df.columns)
    lines = ["| " + " | ".join(cols) + " |", "|" + "|".join("---" for _ in cols) + "|"]
    for _, row in df.iterrows():
        cells = []
        for c in cols:
            v = row[c]
            if v is None or (isinstance(v, float) and math.isnan(v)):
                cells.append("")
            elif c in fmt:
                cells.append(fmt[c].format(v))
            else:
                cells.append(str(v))
        lines.append("| " + " | ".join(cells) + " |")
    return "\n".join(lines)


TERM_TEXT = {
    "start": "First 10 minutes",
    "final": "Final hour",
    "restart": "10 green minutes after a restart",
    "wet": "Wet (field 8%+ off dry pace)",
    "night": "Night (sun below −6°)",
    "log_field": "Field size, per +10% cars",
    "closeness": "Within-class pace spread (BoP proxy), per +1 pp",
    "speed_gap": "Slowest class's pace deficit to the fastest, per +1 pp",
    "gtp_era": "WeatherTech GTP era (2023 on)",
    "track_temp": "Track temperature, per +10 °F",
    "season": "Season, per year",
    "detected": "Pace-detected seasons (2018–20) vs flagged",
}


TWO = "{:.2f}"
EFFECT_FORMATS = {
    "rate_ratio": TWO,
    "rr_lo": TWO,
    "rr_hi": TWO,
    "exposure_h": "{:,.0f}",
}
TRACK_FORMATS = {"raw_rate_h": TWO, "rate_h": TWO, "rate_lo": TWO, "rate_hi": TWO}


def render_report(res: dict) -> str:
    races = res["races"]
    bins = res["bins"]
    det = res["detector"]
    sel = res["selection"]
    seasons = sorted({r["season"] for r in races})
    n_fcy = int(bins["fcy"].sum())
    green_h = bins["green_s"].sum() / 3600
    src = res["effects_report"]
    eff = src.copy()
    eff["term"] = eff["term"].map(lambda t: TERM_TEXT.get(t, t))
    eff["kept"] = [
        "control" if term in ALWAYS else ("yes" if k else "")
        for term, k in zip(src["term"], src["kept"], strict=True)
    ]
    field = src["term"] == "log_field"
    scale = math.log(1.1)
    for col, sign in (("rate_ratio", 0), ("rr_lo", -1.96), ("rr_hi", 1.96)):
        eff.loc[field, col] = np.exp((src.loc[field, "coef"] + sign * src.loc[field, "se"]) * scale)
    eff["p"] = ["<0.001" if p < 0.001 else f"{p:.3f}" for p in src["p"]]
    eff = eff[["term", "rate_ratio", "rr_lo", "rr_hi", "p", "exposure_h", "kept"]]
    tracks = res["tracks"][
        ["series", "track", "races", "first", "last", "fcy_per_race", "raw_rate_h", "rate_h",
         "rate_lo", "rate_hi", "median_min", "q1_min", "q3_min", "n_lengths"]
    ]  # fmt: skip
    per_race = bins.groupby(["series", "season", "event", "session"]).agg(
        fcy=("fcy", "sum"),
        green_s=("green_s", "sum"),
        field=("field", "first"),
        source=("source", "first"),
    )
    by_season = (
        per_race.groupby(["series", "season"])
        .agg(
            races=("fcy", "size"),
            fcy=("fcy", "sum"),
            green_h=("green_s", lambda s: s.sum() / 3600),
            field=("field", "median"),
            source=("source", "first"),
        )
        .reset_index()
    )
    by_season["fcy_per_race"] = by_season["fcy"] / by_season["races"]
    by_season["per_green_h"] = by_season["fcy"] / by_season["green_h"]
    by_season = by_season[
        ["series", "season", "races", "field", "fcy", "fcy_per_race", "per_green_h", "source"]
    ]
    wet = (
        bins.groupby(["season", "series", "event", "session"])
        .apply(
            lambda g: (g["wet"] * g["t1"].sub(g["t0"])).sum() / g["t1"].sub(g["t0"]).sum(),
            include_groups=False,
        )
        .rename("wet_share")
        .reset_index()
    )
    wet = wet[wet["wet_share"] > 0.05].sort_values(["season", "series", "event"])
    return f"""# FCY model

Generated by `uv run pitwall-history` from IMSA's public timing data; do not edit by hand.
What it is for and how the workbook uses it: [strategy-tools.md](strategy-tools.md).

**Data.** {len(races)} races, seasons {seasons[0]}–{seasons[-1]}, WeatherTech (`wsc`) and
Michelin Pilot Challenge (`mpc`): {n_fcy} full-course yellows over {green_h:,.0f} hours of
green running. A caution starts at the first line crossing under FCY or red flag and ends at
the first green crossing after it.

**Before 2021 the time cards carry no flag**, so cautions there are detected from pace: the
field's rolling median lap, over 1.5 reference laps, running 15% or more off each car's own
reference, dated two reference laps earlier. Scored on the {det["flagged"]} flagged cautions of
2021 on: recall {det["recall"]:.0%}, precision {det["precision"]:.0%}, start error median
{det["start_error_median_s"]:+.0f} s (IQR {det["start_error_iqr_s"]:.0f} s). Detected
cautions run long (median {det["minutes_error_median"]:+.1f} min), so caution lengths below come
from flagged races only. A `detected` term in the model absorbs any level difference.

## Model

Poisson regression of FCY starts on 5-minute bins, exposure = green hours in the bin (a
caution cannot start while one is out). Log rate = group (series × street/permanent) + track
deviation (ridge-penalised: a random effect, so a track with few races borrows from its
group) + covariates. Standard errors are scaled by the Pearson dispersion of race totals
({res["fit"].dispersion:.2f}).

Covariates had to earn their place: forward selection by leave-one-season-out
log-likelihood, keeping a term only if it improves the held-out fit by at least {MIN_GAIN:g}.
Higher is better; the first row is one rate per series.

{_md(sel["steps"], {"cv_loglik": "{:.1f}", "vs_constant": "{:+.1f}"})}

### Effects

Rate ratios with 95% intervals: the factor on the FCY rate when the condition holds, or per
the unit named. Kept terms are the selected model's estimates (the ones the workbook uses);
the rest come from a fit with every candidate and are reported, not used. `exposure_h`:
green hours where the term is non-zero (all hours, for continuous terms).

{_md(eff, EFFECT_FORMATS)}

**Read field size, era and season together.** Fields grew when the GTP class arrived
(WeatherTech median 30–34 cars to 2022, 43–48 since), so the three move as one in this
data. Selection kept field size, the best of them out of sample; with all three in one
fit, none is individually clear. What the data does say: there is no drift by year once
track mix and field are held, and no step at 2023 beyond what the bigger fields carry.

What the candidates stand for:

- **Balance of performance** works inside a class, so its footprint is how close the class
  runs: `closeness` is each class's median car reference lap over its best, minus 1,
  averaged by class size. A tighter class means more cars fighting for the same piece of
  road.
- **Field size**: cars that took the start. The coefficient is an elasticity.
- **Class mix**: the slowest class's reference lap over the fastest's: closing speeds in
  traffic. The GTP-era term covers the rest of what changed in 2023.
- **Weather**: the timing data's rain channel is empty (−1 throughout), so wet is inferred:
  the field's median green lap at least 8% slower than its class family's dry reference at
  that track (25th percentile across seasons; class families map DPi/P/GTP and GTLM/GTD PRO
  together).
- **Night**: solar elevation below −6° at the track, from each race's start time.

### Calibration (in sample)

Races in quintiles of expected FCYs; mean expected against mean observed.

{_md(res["calibration"], {"races": "{:.0f}", "expected": "{:.2f}", "observed": "{:.2f}"})}

## By season

The raw record, for the era question: FCYs per race and per green hour, median field.
`pace` seasons are detector counts (about 90% recall, so expect them a little low); the
model's `detected` term absorbs that level. Track mix differs by season (2020's calendar
was rebuilt), which the per-hour rate does not adjust for; the model does.

{_md(by_season, {"field": "{:.0f}", "fcy_per_race": "{:.1f}", "per_green_h": "{:.2f}"})}

## Tracks

`rate_h`: FCY starts per green hour at reference conditions (mid-race, dry, daylight, the
latest race's field) with a 90% interval; `raw_rate_h` is the plain count over green hours.
Lengths in minutes, flagged races only (`n_lengths` cautions).

{_md(tracks, TRACK_FORMATS)}

## Wet races found

Races with more than 5% of their time wet by the pace rule, for a sanity check against what
is known about them.

{_md(wet, {"wet_share": "{:.0%}"})}
"""


def main() -> None:
    from imsa_api.store import Store

    store = Store()
    weather = store.table("weather")
    res = run(load_race_laps(store), weather[weather["session_type"] == "race"])
    write(res)
    print(f"wrote {TRACKS_CSV}, {EFFECTS_CSV}, {REPORT}")
    print(res["selection"]["steps"].to_string(index=False))


if __name__ == "__main__":
    main()
