"""Full-course yellows in IMSA's history: when they start, how long they run, and what moves
the rate. Pure functions over the processed tables; `pitwall_workbook.history` fits the model
and writes what the workbook needs.

A race is a sequence of line crossings (one per car per lap) in race time. A caution is a run
of crossings under FCY or a red flag:

    start   the first crossing under caution. Every car that crosses after the call shows FCY,
            and some car crosses every few seconds, so this is the call time within seconds.
    end     the first green crossing after it: the restart.

Time cards carry the flag at the line from 2021 on. Before that, cautions are detected from
pace: the whole field slows at once (`detect_cautions`), calibrated and scored against the
seasons where both exist (`score_detector`).
"""

from __future__ import annotations

from dataclasses import dataclass

import numpy as np
import pandas as pd

CAUTION = ("FCY", "RF")
SESSION_KEY = ["season", "series", "event", "session_timestamp"]


def crossings(laps: pd.DataFrame) -> pd.DataFrame:
    """One race session's laps as line crossings in race-time order, with the pit flag
    (in-lap or out-lap) and each car's green reference lap (its 20th-percentile lap away from
    the pits)."""
    df = laps.dropna(subset=["elapsed_seconds", "lap_time_seconds"]).copy()
    df = df[df["lap_time_seconds"] > 0]
    df = df.sort_values(["number", "lap_number"])
    in_lap = df["crossing_finish_line_in_pit"].notna()
    out_lap = df["pit_time_seconds"].notna()
    df["pit"] = in_lap | out_lap | in_lap.groupby(df["number"]).shift(1, fill_value=False)
    clean = df.loc[~df["pit"]]
    ref = clean.groupby("number")["lap_time_seconds"].quantile(0.2)
    df["ref"] = df["number"].map(ref)
    df["ratio"] = np.where(df["pit"], np.nan, df["lap_time_seconds"] / df["ref"])
    return df.sort_values("elapsed_seconds", kind="stable", ignore_index=True)


def _runs(times: np.ndarray, on: np.ndarray, laps_of: np.ndarray, *, join: float, min_len: float):
    """(start, end) of runs where `on` holds, in crossing order. Runs closer than `join`
    seconds merge; runs shorter than `min_len` seconds drop. `end` is the first crossing
    after the run (the restart), or the last crossing when the race ends under caution."""
    out: list[list[float]] = []
    i, n = 0, len(on)
    while i < n:
        if not on[i]:
            i += 1
            continue
        j = i
        while j + 1 < n and on[j + 1]:
            j += 1
        start = times[i]
        end = times[j + 1] if j + 1 < n else times[j]
        if out and start - out[-1][1] < join:
            out[-1][1] = end
        else:
            out.append([start, end])
        i = j + 1
    return [(a, b) for a, b in out if b - a >= min_len]


@dataclass(frozen=True)
class Detector:
    """Pace detector settings. `ratio`: the field's median lap / reference lap that means
    caution; `window_laps`: rolling window in reference laps; `lag_laps`: how far the slow
    laps trail the call (a lap is timed at its end), subtracted from the detected start."""

    ratio: float = 1.15
    window_laps: float = 1.5
    lag_laps: float = 2.0
    min_laps: float = 2.0


def flagged_cautions(cx: pd.DataFrame) -> pd.DataFrame:
    """Cautions from the flag at the line (2021 on). Empty when the session has no flags."""
    flags = cx["flag_at_fl"]
    if flags.isna().all():
        return _periods([], cx)
    on = flags.isin(CAUTION).to_numpy()
    t = cx["elapsed_seconds"].to_numpy()
    lap = float(np.nanmedian(cx["ref"])) if cx["ref"].notna().any() else 100.0
    runs = _runs(t, on, None, join=0.0, min_len=0.5 * lap)
    red = [bool((flags[(t >= a) & (t <= b)] == "RF").any()) for a, b in runs]
    return _periods(runs, cx, red, source="flag")


def detect_cautions(cx: pd.DataFrame, d: Detector = Detector()) -> pd.DataFrame:
    """Cautions from pace alone: the rolling median of lap / reference over the field
    crosses `d.ratio`."""
    lap = float(np.nanmedian(cx["ref"]))
    t = cx["elapsed_seconds"].to_numpy()
    s = pd.Series(cx["ratio"].to_numpy(), index=pd.to_datetime(t, unit="s"))
    med = s.rolling(f"{max(1, int(d.window_laps * lap))}s", min_periods=3).median().to_numpy()
    on = np.nan_to_num(med, nan=0.0) > d.ratio
    runs = _runs(t, on, None, join=1.0 * lap, min_len=d.min_laps * lap)
    runs = [(max(0.0, a - d.lag_laps * lap), b) for a, b in runs]
    return _periods(runs, cx, source="pace")


def _periods(runs, cx: pd.DataFrame, red=None, source: str = "") -> pd.DataFrame:
    rows = []
    for k, (a, b) in enumerate(runs):
        inside = cx[(cx["elapsed_seconds"] > a) & (cx["elapsed_seconds"] <= b)]
        laps = int(inside.groupby("number").size().max()) if len(inside) else 0
        rows.append(
            {
                "start_s": round(float(a), 1),
                "end_s": round(float(b), 1),
                "minutes": round((b - a) / 60, 2),
                "laps": laps,
                "red": bool(red[k]) if red else False,
                "source": source,
            }
        )
    return pd.DataFrame(rows, columns=["start_s", "end_s", "minutes", "laps", "red", "source"])


def score_detector(
    pairs: list[tuple[pd.DataFrame, pd.DataFrame]], tolerance_s: float = 180
) -> dict:
    """Detected vs flagged cautions over many races: recall, precision, and the start and
    duration errors of the matched ones."""
    hits, n_true, n_found, starts, mins = 0, 0, 0, [], []
    for truth, found in pairs:
        n_true += len(truth)
        n_found += len(found)
        used: set[int] = set()
        for _, t in truth.iterrows():
            d = (found["start_s"] - t["start_s"]).abs()
            d = d[~d.index.isin(used)]
            if len(d) and d.min() <= tolerance_s:
                k = int(d.idxmin())
                used.add(k)
                hits += 1
                starts.append(found.loc[k, "start_s"] - t["start_s"])
                mins.append(found.loc[k, "minutes"] - t["minutes"])
    return {
        "flagged": n_true,
        "detected": n_found,
        "matched": hits,
        "recall": hits / n_true if n_true else float("nan"),
        "precision": hits / n_found if n_found else float("nan"),
        "start_error_median_s": float(np.median(starts)) if starts else float("nan"),
        "start_error_iqr_s": float(np.subtract(*np.percentile(starts, [75, 25])))
        if starts
        else float("nan"),
        "minutes_error_median": float(np.median(mins)) if mins else float("nan"),
    }


# ---- tracks ------------------------------------------------------------------------------


@dataclass(frozen=True)
class Track:
    key: str
    name: str
    lat: float
    lon: float
    tz: str
    km: float
    street: bool = False


TRACKS = [
    Track("daytona", "Daytona", 29.185, -81.070, "America/New_York", 5.73),
    Track("sebring", "Sebring", 27.454, -81.348, "America/New_York", 6.02),
    Track("long_beach", "Long Beach", 33.765, -118.193, "America/Los_Angeles", 3.17, True),
    Track("laguna_seca", "Laguna Seca", 36.584, -121.753, "America/Los_Angeles", 3.60),
    Track("mid_ohio", "Mid-Ohio", 40.689, -82.636, "America/New_York", 3.64),
    Track("belle_isle", "Belle Isle", 42.340, -82.987, "America/Detroit", 3.78, True),
    Track("detroit", "Detroit", 42.329, -83.043, "America/Detroit", 2.66, True),
    Track("watkins_glen", "Watkins Glen", 42.337, -76.927, "America/New_York", 5.43),
    Track("ctmp", "CTMP", 44.050, -78.676, "America/Toronto", 3.96),
    Track("lime_rock", "Lime Rock", 41.928, -73.383, "America/New_York", 2.46),
    Track("road_america", "Road America", 43.797, -87.990, "America/Chicago", 6.51),
    Track("vir", "VIR", 36.568, -79.206, "America/New_York", 5.26),
    Track("road_atlanta", "Road Atlanta", 34.146, -83.817, "America/New_York", 4.09),
    Track("indianapolis", "Indianapolis", 39.795, -86.235, "America/Indiana/Indianapolis", 3.92),
    Track("charlotte", "Charlotte Roval", 35.352, -80.683, "America/New_York", 3.61),
    Track("cota", "COTA", 30.133, -97.641, "America/Chicago", 5.51),
]
BY_KEY = {t.key: t for t in TRACKS}
# event-name fragments (lower case) -> track key; first match wins, so Belle Isle before Detroit
EVENT_TRACK = [
    ("roar", None),  # the January test and its qualifying race: not a race
    ("rolex 24", "daytona"),
    ("daytona", "daytona"),
    ("sebring", "sebring"),
    ("long beach", "long_beach"),
    ("laguna", "laguna_seca"),
    ("monterey", "laguna_seca"),
    ("mid-ohio", "mid_ohio"),
    ("belle isle", "belle_isle"),
    ("detroit", "detroit"),
    ("watkins", "watkins_glen"),
    ("the glen", "watkins_glen"),
    ("canadian tire", "ctmp"),
    ("mosport", "ctmp"),
    ("lime rock", "lime_rock"),
    ("road america", "road_america"),
    ("elkhart", "road_america"),
    ("virginia", "vir"),
    ("road atlanta", "road_atlanta"),
    ("petit le mans", "road_atlanta"),
    ("indianapolis", "indianapolis"),
    ("bricks", "indianapolis"),
    ("charlotte", "charlotte"),
    ("americas", "cota"),
    ("austin", "cota"),
]


def track_of(event: str) -> str | None:
    """Track key for an event name, or None for a non-race event or an unknown track."""
    e = event.lower()
    for fragment, key in EVENT_TRACK:
        if fragment in e:
            return key
    return None


def sun_elevation(track: Track, local: pd.Timestamp) -> float:
    """Solar elevation, degrees, at a track's local clock time (NOAA's low-precision
    formulas, good to a fraction of a degree: plenty to call day or night)."""
    from zoneinfo import ZoneInfo

    t = local.tz_localize(ZoneInfo(track.tz), ambiguous=True, nonexistent="shift_forward")
    utc = t.tz_convert("UTC")
    day = utc.dayofyear
    hour = utc.hour + utc.minute / 60 + utc.second / 3600
    g = 2 * np.pi / 365 * (day - 1 + (hour - 12) / 24)
    decl = (
        0.006918
        - 0.399912 * np.cos(g)
        + 0.070257 * np.sin(g)
        - 0.006758 * np.cos(2 * g)
        + 0.000907 * np.sin(2 * g)
        - 0.002697 * np.cos(3 * g)
        + 0.00148 * np.sin(3 * g)
    )
    eqtime = 229.18 * (
        0.000075
        + 0.001868 * np.cos(g)
        - 0.032077 * np.sin(g)
        - 0.014615 * np.cos(2 * g)
        - 0.040849 * np.sin(2 * g)
    )
    solar_min = hour * 60 + eqtime + 4 * track.lon
    ha = np.radians(solar_min / 4 - 180)
    lat = np.radians(track.lat)
    cos_zen = np.sin(lat) * np.sin(decl) + np.cos(lat) * np.cos(decl) * np.cos(ha)
    return float(90 - np.degrees(np.arccos(np.clip(cos_zen, -1, 1))))


NIGHT_BELOW_DEG = -6.0  # civil twilight: below this the circuit runs on lights


# ---- one race ----------------------------------------------------------------------------

BIN_S = 300  # exposure bins, s
START_S = 600  # the opening 10 minutes: lap-one and first-lap-traffic incidents
FINAL_S = 3600  # the final hour
RESTART_S = 600  # 10 green minutes after a restart
WET_RATIO = 1.08  # field pace this much slower than the class's dry reference: wet


def race_summary(cx: pd.DataFrame) -> dict:
    """Race-level facts: length, field, classes, the class speed spread and how close each
    class runs (the balance-of-performance proxy)."""
    cars = cx.groupby("number").agg(cls=("class", "first"), ref=("ref", "first"))
    cars = cars.dropna(subset=["ref"])
    by_class = cars.groupby("cls")["ref"]
    class_ref = by_class.median()
    # closeness: within each class, the median car's reference lap over the best car's, -1;
    # weighted by class size. A tighter class (BoP doing its job) is closer to 0.
    spread = (by_class.median() / by_class.min() - 1).fillna(0)
    weights = by_class.size()
    closeness = float((spread * weights).sum() / weights.sum()) if len(weights) else np.nan
    return {
        "length_s": float(cx["elapsed_seconds"].max()),
        "field": int(cx["number"].nunique()),
        "classes": int(class_ref.size),
        "speed_ratio": float(class_ref.max() / class_ref.min()) if class_ref.size else np.nan,
        "closeness": closeness,
        "ref_lap_s": float(np.nanmedian(cars["ref"])) if len(cars) else np.nan,
    }


def exposure(
    cx: pd.DataFrame,
    cautions: pd.DataFrame,
    *,
    class_dry_ref: dict[str, float] | None = None,
    track: Track | None = None,
    start_local: pd.Timestamp | None = None,
) -> pd.DataFrame:
    """The race cut into BIN_S bins: green seconds in each (time under caution can't start a
    caution), cautions that start in it, and the bin's time-varying covariates."""
    length = float(cx["elapsed_seconds"].max())
    edges = np.arange(0, length + BIN_S, BIN_S)
    starts = cautions["start_s"].to_numpy()
    spans = list(zip(cautions["start_s"], cautions["end_s"], strict=True))
    ends = cautions["end_s"].to_numpy()
    t = cx["elapsed_seconds"].to_numpy()
    green_cx = cx["ratio"].notna().to_numpy()
    if class_dry_ref:
        dry = cx["class"].map(family).map(class_dry_ref).to_numpy(dtype=float)
        pace = cx["lap_time_seconds"].to_numpy() / dry
    else:
        pace = np.full(len(cx), np.nan)
    # laps under caution, and the lap after a restart, say nothing about grip
    in_caution = np.zeros(len(t), bool)
    for s, e in spans:
        in_caution |= (t > s) & (t <= e + 60)
    rows = []
    last_wet = 0
    for a, b in zip(edges[:-1], edges[1:], strict=True):
        b = min(b, length)
        if b <= a:
            continue
        under = sum(max(0.0, min(b, e) - max(a, s)) for s, e in spans)
        green = (b - a) - under
        mid = (a + b) / 2
        before = ends[ends <= mid]
        since_restart = mid - before.max() if len(before) else np.inf
        inside = (t > a) & (t <= b) & green_cx
        sample = pace[inside & ~in_caution]
        sample = sample[np.isfinite(sample)]
        if len(sample) >= 5:
            last_wet = int(np.median(sample) >= WET_RATIO)
        night = np.nan
        if track is not None and start_local is not None:
            night = int(
                sun_elevation(track, start_local + pd.Timedelta(seconds=mid)) < NIGHT_BELOW_DEG
            )
        rows.append(
            {
                "t0": a,
                "t1": b,
                "green_s": green,
                "fcy": int(((starts >= a) & (starts < b)).sum()),
                "start": int(mid < START_S),
                "final": int(length - mid < FINAL_S),
                "restart": int(since_restart < RESTART_S),
                "wet": last_wet,  # carried forward through cautions and sparse bins
                "night": night,
            }
        )
    return pd.DataFrame(rows)


# ---- every race --------------------------------------------------------------------------

LAP_FIELDS = [
    "season",
    "series",
    "event",
    "session",
    "session_timestamp",
    "number",
    "lap_number",
    "lap_time_seconds",
    "elapsed_seconds",
    "hour_of_day_seconds",
    "flag_at_fl",
    "class",
    "crossing_finish_line_in_pit",
    "pit_time_seconds",
]
MIN_RACE_S = 1800


def _start_local(cx: pd.DataFrame, timestamp: str) -> pd.Timestamp | None:
    """Local wall-clock time of the start: the first crossing's time of day minus its race
    time, on the session's date."""
    first = cx.dropna(subset=["hour_of_day_seconds"]).head(1)
    try:
        day = pd.Timestamp(str(timestamp)[:8])
    except ValueError:
        return None
    if first.empty:
        return pd.Timestamp(str(timestamp)) if len(str(timestamp)) >= 12 else None
    clock = float(first["hour_of_day_seconds"].iloc[0] - first["elapsed_seconds"].iloc[0])
    return day + pd.Timedelta(seconds=clock % 86400)


def races(laps: pd.DataFrame) -> list[dict]:
    """Every race session as {key..., track, cx, flagged cautions, detected cautions,
    summary}. `laps` is the laps table, race sessions only."""
    out = []
    for key, g in laps.groupby([*SESSION_KEY, "session"], sort=True):
        season, series, event, stamp, session = key
        track = track_of(str(event))
        if track is None:
            continue
        cx = crossings(g)
        if cx.empty or cx["elapsed_seconds"].max() < MIN_RACE_S or cx["ref"].isna().all():
            continue
        flagged = flagged_cautions(cx)
        has_flags = g["flag_at_fl"].notna().mean() > 0.5
        out.append(
            {
                "season": int(season),
                "series": series,
                "event": event,
                "session": session,
                "session_timestamp": stamp,
                "track": track,
                "cx": cx,
                "flagged": flagged if has_flags else None,
                "detected": detect_cautions(cx),
                "start_local": _start_local(cx, stamp),
                **race_summary(cx),
            }
        )
    return out


# Class names change with the rules; the pace of the role barely does (DPi to GTP is within
# about a percent at most tracks). Wet detection compares like with like across seasons.
CLASS_FAMILY = {
    "P": "proto",
    "DPI": "proto",
    "GTP": "proto",
    "GTLM": "gt_pro",
    "GTDPRO": "gt_pro",
    "GTD PRO": "gt_pro",
}


def family(cls) -> str:
    c = str(cls).strip().upper()
    return CLASS_FAMILY.get(c, c)


def class_dry_refs(race_list: list[dict]) -> dict[tuple[str, str, str], float]:
    """(series, track, class family) -> dry reference lap: the 25th percentile over that
    track's races of the family's median car reference. Most races are dry, so it is a dry
    lap; a family seen at a track only once, and then in the wet, is the blind spot."""
    rows = []
    for r in race_list:
        cars = r["cx"].groupby("number").agg(cls=("class", "first"), ref=("ref", "first"))
        cars["cls"] = cars["cls"].map(family)
        for cls, ref in cars.groupby("cls")["ref"].median().items():
            rows.append((r["series"], r["track"], cls, ref))
    df = pd.DataFrame(rows, columns=["series", "track", "cls", "ref"])
    q = df.groupby(["series", "track", "cls"])["ref"].quantile(0.25)
    return q.to_dict()


TRACK_TEMP_F = (40.0, 160.0)  # outside this the sensor is off (32 = 0 °C default, -1766)


def track_temp(bins: pd.DataFrame, r: dict, weather: pd.DataFrame | None) -> pd.Series:
    """Track temperature, °F, at each bin's midpoint: the nearest weather sample within 15
    minutes. NaN where the session has no usable reading."""
    out = pd.Series(np.nan, index=bins.index)
    track = BY_KEY.get(r["track"])
    if weather is None or track is None or r["start_local"] is None:
        return out
    w = weather[
        (weather["season"] == r["season"])
        & (weather["series"] == r["series"])
        & (weather["event"] == r["event"])
        & (weather["session_timestamp"].astype(str) == str(r["session_timestamp"]))
    ]
    w = w[w["track_temp"].between(*TRACK_TEMP_F)].sort_values("time_utc_seconds")
    if w.empty:
        return out
    from zoneinfo import ZoneInfo

    start = r["start_local"].tz_localize(
        ZoneInfo(track.tz), ambiguous=True, nonexistent="shift_forward"
    )
    mid = start.timestamp() + (bins["t0"] + bins["t1"]) / 2
    left = pd.DataFrame({"utc": mid.to_numpy(), "i": bins.index}).sort_values("utc")
    m = pd.merge_asof(
        left,
        w[["time_utc_seconds", "track_temp"]].astype(float),
        left_on="utc",
        right_on="time_utc_seconds",
        direction="nearest",
        tolerance=900.0,
    )
    return pd.Series(m["track_temp"].to_numpy(), index=m["i"]).reindex(bins.index)


def dataset(race_list: list[dict], weather: pd.DataFrame | None = None) -> pd.DataFrame:
    """Exposure bins of every race, with race-level covariates alongside; track temperature
    from `weather` (the weather table, race sessions) when given."""
    dry = class_dry_refs(race_list)
    frames = []
    for r in race_list:
        cautions = r["flagged"] if r["flagged"] is not None else r["detected"]
        refs = {c: v for (s, t, c), v in dry.items() if s == r["series"] and t == r["track"]}
        bins = exposure(
            r["cx"],
            cautions,
            class_dry_ref=refs,
            track=BY_KEY.get(r["track"]),
            start_local=r["start_local"],
        )
        for k in (
            "season",
            "series",
            "event",
            "session",
            "track",
            "length_s",
            "field",
            "classes",
            "speed_ratio",
            "closeness",
        ):
            bins[k] = r[k]
        bins["source"] = "flag" if r["flagged"] is not None else "pace"
        bins["track_temp"] = track_temp(bins, r, weather)
        frames.append(bins)
    return pd.concat(frames, ignore_index=True)
