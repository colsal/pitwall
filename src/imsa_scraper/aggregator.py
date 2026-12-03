"""Aggregate scraped IMSA results under data/raw/Results into tidy CSVs.

Walks the mirrored file tree, picks the most authoritative copy of each
file (Amended/Revised > Official > Provisional > Unofficial), parses each
file family into a flat table keyed by season/series/event/session, and
writes one CSV per table to data/processed/.

Raw timing strings are kept verbatim, but every time-like column gets a
derived numeric/datetime companion ready for modeling and plotting:
durations and wall-clock times become float seconds (`<col>_seconds`),
gaps become seconds plus a laps-down count (`<col>_seconds`, `<col>_laps`),
and `session_timestamp` becomes a `session_datetime`.

    uv run imsa-aggregate                       # data/raw/Results -> data/processed
    uv run imsa-aggregate --raw X --out Y
"""

import argparse
import gzip
import json
import re
from collections import defaultdict
from pathlib import Path
from typing import NamedTuple

import pandas as pd

# paths
RAW_DIR = Path("data/raw/Results")
OUT_DIR = Path("data/processed")

# championship directory names -> normalized series id (match by name, the
# numeric prefixes drift across seasons; Continental Tire was renamed
# Michelin Pilot Challenge in 2019 but is the same series)
SERIES = {
    "imsa weathertech sportscar championship": "wsc",
    "imsa michelin pilot challenge": "mpc",
    "imsa continental tire sportscar challenge": "mpc",
}

# pick exactly one file per (session, family, hour); unstatused legacy files
# rank alongside provisional
STATUS_RANK = {"amended": 4, "revised": 4, "official": 3, "provisional": 2, "unofficial": 1}
DEFAULT_RANK = 2

# RMonitor timing replays (2016/2017 Daytona) are a third raw format
# lap data is redundant with the cumulative hour-dir time cards
SKIP_DIRS = ("rmon csv and replay", "csv and replay")

KEY_COLUMNS = [
    "season",
    "series",
    "event",
    "session",
    "session_type",
    "session_timestamp",
    "source_status",
]

DRIVER_FIELDS = {
    "FIRSTNAME": "firstname",
    "SECONDNAME": "lastname",
    "LICENSE": "license",
    "IMSA_DriverRatingLong": "rating",
    "HOMETOWN": "hometown",
    "COUNTRY": "country",
    "IMSA_DriverId": "imsa_driverid",
}

# header-spelling drift in 2016/17 results files; values for old and new
# spellings never coexist in one file, so renaming unifies the columns
RESULTS_RENAMES = {
    "pos": "position",
    "tyres": "tires",
    "imsacarid": "imsa_carid",
    "imsateamid": "imsa_teamid",
    "imsacarclassid": "imsa_classid",
    "imsacartypeid": "imsa_cartypeid",
    "imsamanufacturerid": "imsa_manufacturerid",
    "imsa_manufactureid": "imsa_manufacturerid",
    "imsatiresid": "imsa_tireid",
    "imsasponsorid": "imsa_sponsorid",
    "imsaevententryid": "imsa_evententryid",
}

problems: list[str] = []


# helpers


def strip_index_prefix(name):
    """Convert '01_IMSA Weathertech....' -> 'IMSA WeatherTech...'"""
    head, _, tail = name.partition("_")
    return tail if head.isdigit() and tail else name


def slug(text):
    """Convert 'Qualifying DPi-GTLM' -> 'qualifying_dpi_gtlm'"""
    return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_")


def read_csv(path, **kwargs):
    """Alkamel CSVs: semicolon-delimited, BOM, trailing ';', padded headers."""
    df = pd.read_csv(path, sep=";", encoding="utf-8-sig", dtype=str, compression="gzip", **kwargs)
    df.columns = [c.strip() for c in df.columns]
    df = df.loc[:, [c for c in df.columns if c and not c.startswith("Unnamed")]]
    df = df.apply(lambda s: s.str.strip() if s.dtype == "object" else s)
    return df.replace("", pd.NA)


def read_json(path):
    with gzip.open(path) as fh:
        return json.loads(fh.read().decode("utf-8-sig"))


def normalize_columns(df):
    df.columns = [c.lower().replace(" ", "_") for c in df.columns]


# time preprocessing — raw strings stay, numeric companions are added


def parse_duration(value):
    """'46.279', '1:35.446', "1:00'27.736", '2:40:11.281' -> float seconds.

    Minutes are delimited by ':' or "'" depending on the export era; the
    same logic reads wall-clock 'hh:mm:ss.fff' as seconds since midnight.
    Returns NaN for '-', empty, or unrecognized values.
    """
    if pd.isna(value):
        return float("nan")
    parts = str(value).strip().replace("'", ":").split(":")
    if len(parts) > 3:
        return float("nan")
    try:
        numbers = [float(part) for part in parts]
    except ValueError:
        return float("nan")
    seconds = 0.0
    for number in numbers:
        seconds = seconds * 60 + number
    return round(seconds, 3)  # source data is millisecond-precision


LAP_GAP_RE = re.compile(r"^([+-]?\d+)\s*laps?$", re.IGNORECASE)


def lap_gap_to_seconds(laps_behind, last_lap_seconds):
    """Estimated seconds-equivalent of an 'N Laps' gap (vectorized).

    Policy lives here so it can change: currently laps down x the car's own
    last completed lap time — a rough proxy, since a lap gap has no exact
    time value. Rows without a matching lap stay NaN.
    """
    return (laps_behind * last_lap_seconds).round(3)


def parse_gap(value):
    """Gap string -> (seconds, laps_down).

    '-' marks the leader -> (0.0, 0); '+3.658' / '1:02.345' -> (seconds, 0);
    '+2 Laps' -> (NaN, 2) — seconds get estimated afterwards in
    add_time_columns via lap_gap_to_seconds.
    """
    if pd.isna(value):
        return float("nan"), float("nan")
    text = str(value).strip()
    if text in ("-", ""):
        return 0.0, 0
    match = LAP_GAP_RE.match(text)
    if match:
        return float("nan"), int(match.group(1))
    return parse_duration(text.lstrip("+")), 0


# session durations (lap/sector/pit/elapsed/total times) -> <col>_seconds
DURATION_COLUMNS = {
    "laps": ["lap_time", "s1", "s2", "s3", "elapsed", "pit_time"],
    "race_results": ["total_time", "fl_time"],
    "qualifying_results": ["time"],
    "hourly_standings": ["total_time", "fl_time"],
    "pit_stops": ["pit_time", "total_pit_time"],
    "flags": ["elapsed", "flag_time", "accum_time"],
}

# wall-clock 'hh:mm:ss.fff' -> <col>_seconds since midnight (local track time)
TIME_OF_DAY_COLUMNS = {
    "laps": ["hour_of_day"],
    "flags": ["time_of_day"],
    "pit_stops": ["in_time", "out_time"],
}

# '+3.658' / '+2 Laps' / '-' -> <col>_seconds + <col>_laps
GAP_COLUMNS = {
    "race_results": ["gap_first", "gap_previous"],
    "qualifying_results": ["gap_first", "gap_previous"],
    "hourly_standings": ["gap_first", "gap_previous"],
}

# keys aligning a results row with the same car in the laps table
# (source_status can differ between the two source files, so it's excluded)
LAP_MATCH_KEYS = ["season", "series", "event", "session", "session_timestamp", "number"]


def insert_after(df, anchor, column, values):
    df.insert(df.columns.get_loc(anchor) + 1, column, values)


def last_lap_seconds(df, lap_times):
    """Each row's last completed lap time: the laps-table lap whose
    lap_number equals the row's `laps` count (cumulative, so this also
    works for mid-race hourly standings)."""
    if lap_times is None or "laps" not in df.columns:
        return float("nan")
    return df.merge(
        lap_times,
        how="left",
        left_on=LAP_MATCH_KEYS + ["laps"],
        right_on=LAP_MATCH_KEYS + ["lap_number"],
    )["lap_time_seconds"]


def add_time_columns(name, df, lap_times=None):
    """Add numeric/datetime companions next to each raw time-like column."""
    for column in DURATION_COLUMNS.get(name, []) + TIME_OF_DAY_COLUMNS.get(name, []):
        if column in df.columns:
            insert_after(df, column, f"{column}_seconds", df[column].map(parse_duration))
    for column in GAP_COLUMNS.get(name, []):
        if column in df.columns:
            parsed = df[column].map(parse_gap)
            seconds = pd.to_numeric(parsed.str[0])
            laps_down = pd.to_numeric(parsed.str[1])
            lapped = seconds.isna() & (laps_down > 0)
            if lapped.any():
                estimate = lap_gap_to_seconds(laps_down, last_lap_seconds(df, lap_times))
                seconds = seconds.mask(lapped, estimate)
            insert_after(df, column, f"{column}_laps", laps_down.astype("Int64"))
            insert_after(df, column, f"{column}_seconds", seconds)
    if "session_timestamp" in df.columns:
        insert_after(
            df,
            "session_timestamp",
            "session_datetime",
            pd.to_datetime(df["session_timestamp"], format="%Y%m%d%H%M", errors="coerce"),
        )
    if "time_utc_seconds" in df.columns:
        insert_after(
            df,
            "time_utc_seconds",
            "time_utc",
            pd.to_datetime(
                pd.to_numeric(df["time_utc_seconds"], errors="coerce"), unit="s", errors="coerce"
            ),
        )
    return df


# discovery & selection


class FileInfo(NamedTuple):
    path: Path
    family: str
    status: str
    rank: int
    hour: int | None
    session_dir: Path
    meta: dict
    session_type: str


def classify(filename):
    """Map a filename (without .gz) to a parser family, or None to skip."""
    stem, _, ext = filename.rpartition(".")
    name = strip_index_prefix(stem).lower()
    is_csv = ext.lower() == "csv"
    if "not available" in name:
        return None
    if "results by hour" in name:
        return "hourly" if is_csv else None
    if "flagsanalysis" in name:
        return "flags" if is_csv else None
    if "tracklimits" in name:
        return None  # too sparse to be useful (a handful of 2025 sessions)
    if "pit stops" in name:
        return "pit_stops" if ext.lower() == "json" else None
    if "time card" in name or name.startswith("analysis"):
        return "laps" if is_csv else None
    if "weather" in name:
        return "weather" if is_csv else None
    if "grid" in name:
        return None  # redundant with qualifying results
    if "results by class" in name:
        return None
    if "results" in name:
        return "results" if is_csv else None
    return None


def file_status(filename):
    matches = [t for t in re.findall(r"[a-z]+", filename.lower()) if t in STATUS_RANK]
    if not matches:
        return "", DEFAULT_RANK
    status = max(matches, key=STATUS_RANK.get)
    return status, STATUS_RANK[status]


def session_meta(relative_path):
    """Key-column values from Results/<season>/<event>/<championship>/<session>/..."""
    season_dir, event_dir, championship_dir, session_dir = relative_path.parts[:4]
    championship = strip_index_prefix(championship_dir).lower()
    series = next((sid for name, sid in SERIES.items() if name in championship), None)
    if series is None:
        return None, ""
    head, _, tail = session_dir.partition("_")
    timestamp, label = (head, tail) if head.isdigit() and tail else ("", session_dir)
    meta = {
        "season": int(season_dir.partition("_")[2]),
        "series": series,
        "event": strip_index_prefix(event_dir),
        "session": slug(label),
        "session_timestamp": timestamp,
    }
    return meta, ("qualifying" if "qualifying" in label.lower() else "race")


def hour_of(relative_path):
    """Hour number from any 'Hour N' path component (prefix is unreliable)."""
    for part in relative_path.parts[4:-1]:
        match = re.search(r"hour\s+(\d+)$", part.lower())
        if match:
            return int(match.group(1))
    return None


def discover(raw_dir=RAW_DIR):
    infos = []
    for path in sorted(raw_dir.rglob("*.gz")):
        rel = path.relative_to(raw_dir)
        if len(rel.parts) < 5 or any(p.lower() in SKIP_DIRS for p in rel.parts):
            continue
        family = classify(path.name[: -len(".gz")])
        if family is None:
            continue
        meta, session_type = session_meta(rel)
        if meta is None:
            problems.append(f"{rel}: unrecognized championship directory")
            continue
        status, rank = file_status(path.name)
        infos.append(
            FileInfo(
                path, family, status, rank, hour_of(rel), Path(*rel.parts[:4]), meta, session_type
            )
        )
    return infos


def select_files(infos):
    """One file per (session, family, hour): best status, shallowest path.

    Time cards need one extra rule: long races without a session-root time
    card have cumulative per-hour copies, so the max-hour file holds all laps.
    """
    groups = defaultdict(list)
    for info in infos:
        groups[(info.session_dir, info.family, info.hour)].append(info)
    best = [
        min(g, key=lambda i: (-i.rank, len(i.path.parts), i.path.name)) for g in groups.values()
    ]

    selected, laps_by_session = [], defaultdict(list)
    for info in best:
        if info.family == "laps":
            laps_by_session[info.session_dir].append(info)
        else:
            selected.append(info)
    for group in laps_by_session.values():
        root = [i for i in group if i.hour is None]
        selected.append(root[0] if root else max(group, key=lambda i: i.hour))
    return sorted(selected, key=lambda i: i.path)


def add_keys(df, info, session_type=None):
    values = {
        **info.meta,
        "session_type": session_type or info.session_type,
        "source_status": info.status,
    }
    for position, column in enumerate(KEY_COLUMNS):
        df.insert(position, column, values[column])


def extract_drivers(df):
    """Melt wide DRIVER1_*..DRIVER6_* columns into one row per driver slot."""
    base = df[KEY_COLUMNS + ["NUMBER"]].rename(columns={"NUMBER": "number"})
    frames = []
    for spot in range(1, 7):
        columns = {
            f"DRIVER{spot}_{src}": dst
            for src, dst in DRIVER_FIELDS.items()
            if f"DRIVER{spot}_{src}" in df.columns
        }
        if not columns:
            continue
        drivers = pd.concat([base, df[list(columns)].rename(columns=columns)], axis=1)
        drivers.insert(len(base.columns), "driver_slot", spot)
        frames.append(drivers.dropna(subset=["firstname", "lastname"], how="all"))
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


def drop_columns(df, pattern):
    df.drop(columns=[c for c in df.columns if re.fullmatch(pattern, c)], inplace=True)


def parse_results(info):
    df = read_csv(info.path)
    if df.empty:
        return {}
    # qualifying sheets have a TIME (best lap) column; race sheets TOTAL_TIME
    qualifying = "TIME" in df.columns
    add_keys(df, info, "qualifying" if qualifying else "race")
    drivers = extract_drivers(df)
    drop_columns(df, r"DRIVER\d.*|DRIVER_\d|\*Extra.*|GROUP|DIVISION")
    normalize_columns(df)
    df.rename(
        columns={
            old: new
            for old, new in RESULTS_RENAMES.items()
            if old in df.columns and new not in df.columns
        },
        inplace=True,
    )
    table = "qualifying_results" if qualifying else "race_results"
    return {table: df, "drivers": drivers}


def parse_laps(info):
    df = read_csv(info.path)
    if df.empty:
        return {}
    add_keys(df, info)
    drop_columns(df, r".*IMPROVEMENT|S\d_LARGE|GROUP")
    normalize_columns(df)
    df.rename(columns={"hour": "hour_of_day"}, inplace=True)
    return {"laps": df}


def parse_weather(info):
    df = read_csv(info.path)
    if df.empty:
        return {}
    add_keys(df, info)
    normalize_columns(df)
    return {"weather": df}


def parse_hourly(info):
    df = read_csv(info.path)
    if df.empty:
        return {}
    add_keys(df, info)
    df.insert(len(KEY_COLUMNS), "hour", info.hour)
    drop_columns(df, r"DRIVER_\d|GROUP|DIVISION")
    normalize_columns(df)
    df.rename(columns={"tyres": "tires"}, inplace=True)
    return {"hourly_standings": df}


def parse_pit_stops(info):
    rows = []
    for entry in read_json(info.path).get("pit_stop_analysis", []):
        for stop in entry.get("pit_stops", []):
            rows.append(
                {
                    "number": str(entry.get("number", "")),
                    "team": entry.get("team"),
                    "class": entry.get("class"),
                    "vehicle": entry.get("vehicle"),
                    "manufacturer": entry.get("manufacturer"),
                    "pit_number": stop.get("pit_number"),
                    "in_time": stop.get("in_time"),
                    "out_time": stop.get("out_time"),
                    "in_driver_firstname": stop.get("in_driver_firstname"),
                    "in_driver_surname": stop.get("in_driver_surname"),
                    "in_driver_number": stop.get("in_driver_number"),
                    "out_driver_firstname": stop.get("out_driver_firstname"),
                    "out_driver_surname": stop.get("out_driver_surname"),
                    "out_driver_number": stop.get("out_driver_number"),
                    "pit_time": stop.get("pit_time"),
                    "total_pit_time": stop.get("total_pit_time"),
                }
            )
    if not rows:
        return {}
    df = pd.DataFrame(rows)
    add_keys(df, info)
    return {"pit_stops": df}


def fix_flags_line(parts):
    """Re-join unescaped ';' inside MESSAGE, field 6 of 9 (TIME;ELAPSED;
    REC_TYPE;FLAG;SECTOR;MESSAGE;FLAG_TIME;ACCUM_TIME;LAP)."""
    return parts[:5] + [";".join(parts[5:-3])] + parts[-3:]


def parse_flags(info):
    df = read_csv(info.path, engine="python", on_bad_lines=fix_flags_line)
    if df.empty:
        return {}
    add_keys(df, info)
    normalize_columns(df)
    df.rename(columns={"time": "time_of_day"}, inplace=True)
    return {"flags": df}


# parsers — all return {table_name: DataFrame}

PARSERS = {
    "results": parse_results,
    "laps": parse_laps,
    "weather": parse_weather,
    "hourly": parse_hourly,
    "pit_stops": parse_pit_stops,
    "flags": parse_flags,
}

# weather repeats across hour-dir slices; lap dedupe
DEDUPE_KEYS = {
    "weather": KEY_COLUMNS + ["time_utc_seconds"],
    "laps": KEY_COLUMNS + ["number", "lap_number"],
}

UNIQUE_KEYS = {
    "race_results": KEY_COLUMNS + ["number"],
    "qualifying_results": KEY_COLUMNS + ["number"],
    "laps": KEY_COLUMNS + ["number", "lap_number"],
}


def aggregate(raw_dir=RAW_DIR, out_dir=OUT_DIR):
    """Parse every selected file under `raw_dir` and write one CSV per table to `out_dir`.
    Returns the tables written (name -> DataFrame)."""
    problems.clear()
    selected = select_files(discover(raw_dir))
    print(f"Parsing {len(selected)} files from {raw_dir}/")

    tables = defaultdict(list)
    for info in selected:
        try:
            for name, df in PARSERS[info.family](info).items():
                if not df.empty:
                    tables[name].append(df)
        except Exception as err:
            problems.append(f"{info.path.relative_to(raw_dir)}: {err}")

    merged = {}
    for name, frames in tables.items():
        df = pd.concat(frames, ignore_index=True)
        if name in DEDUPE_KEYS:
            df = df.drop_duplicates(subset=DEDUPE_KEYS[name]).reset_index(drop=True)
        if name in UNIQUE_KEYS:
            duplicates = df.duplicated(subset=UNIQUE_KEYS[name]).sum()
            if duplicates:
                problems.append(f"{name}: {duplicates} duplicate rows on {UNIQUE_KEYS[name]}")
        merged[name] = df

    # laps go first: lap-gap estimates in the other tables need its lap times
    lap_times = None
    if "laps" in merged:
        merged["laps"] = add_time_columns("laps", merged["laps"])
        lap_times = merged["laps"][
            LAP_MATCH_KEYS + ["lap_number", "lap_time_seconds"]
        ].drop_duplicates(subset=LAP_MATCH_KEYS + ["lap_number"])

    out_dir.mkdir(parents=True, exist_ok=True)
    print()
    for name, df in sorted(merged.items()):
        if name != "laps":
            df = add_time_columns(name, df, lap_times)
            merged[name] = df
        df.to_csv(out_dir / f"{name}.csv", index=False)
        print(
            f"  {name + '.csv':24} {len(df):>9,} rows   "
            f"seasons {df['season'].min()}-{df['season'].max()}"
        )

    if problems:
        print(f"\n{len(problems)} problem(s) flagged:")
        for note in problems:
            print(f"  - {note}")

    return merged


def main(argv=None):
    parser = argparse.ArgumentParser(description="Build tidy CSVs from the mirrored results.")
    parser.add_argument(
        "--raw",
        type=Path,
        default=RAW_DIR,
        help="mirrored Results folder (default data/raw/Results)",
    )
    parser.add_argument(
        "--out", type=Path, default=OUT_DIR, help="output folder (default data/processed)"
    )
    args = parser.parse_args(argv)
    aggregate(args.raw, args.out)
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())
