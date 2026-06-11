"""Cached data access for the dashboard.

All loaders read from data/processed/ (the aggregator's output). laps.csv is
too large to scan per request, so it is mirrored once into a column-pruned
parquet file under data/cache/ and served from there with filter pushdown.
"""

from pathlib import Path

import pandas as pd
import streamlit as st

DATA_DIR = Path(__file__).resolve().parents[3] / "data" / "processed"
CACHE_DIR = DATA_DIR.parent / "cache"  # app-owned; the aggregator owns data/processed

# Only the columns the dashboard uses; keeps the parquet cache small.
LAP_COLS = [
    "season", "series", "event", "session", "session_type", "session_timestamp",
    "number", "lap_number", "lap_time_seconds",
    "crossing_finish_line_in_pit", "pit_time_seconds",
    "driver_name", "team", "class", "flag_at_fl",
]

# Car numbers must stay strings: '01' != '1'.
STR_DTYPES = {"number": "string", "driver_number": "string"}

SERIES_LABELS = {
    "wsc": "IMSA WeatherTech SportsCar Championship",
    "mpc": "IMSA Michelin Pilot Challenge",
}

AGGREGATOR_HINT = (
    "Run `PYTHONPATH=src uv run python -m imsa_scraper.aggregator` to generate it."
)


def _require(path: Path) -> Path:
    if not path.exists():
        st.error(f"Missing `{path}`. {AGGREGATOR_HINT}")
        st.stop()
    return path


@st.cache_data
def race_index() -> pd.DataFrame:
    """Unique (season, series, event) combinations that have a race session."""
    path = _require(DATA_DIR / "race_results.csv")
    df = pd.read_csv(path, usecols=["season", "series", "event", "session_type"])
    races = df.loc[df["session_type"] == "race", ["season", "series", "event"]]
    return races.drop_duplicates().sort_values(
        ["season", "event", "series"], ascending=[False, True, True], ignore_index=True
    )


def _laps_parquet() -> Path:
    """Parquet mirror of laps.csv, rebuilt if missing or older than the CSV."""
    csv_path = _require(DATA_DIR / "laps.csv")
    pq_path = CACHE_DIR / "laps.parquet"
    if not pq_path.exists() or pq_path.stat().st_mtime < csv_path.stat().st_mtime:
        CACHE_DIR.mkdir(parents=True, exist_ok=True)
        with st.spinner("Building lap cache from laps.csv (one-time)..."):
            laps = pd.read_csv(
                csv_path, usecols=LAP_COLS, dtype=STR_DTYPES, engine="pyarrow"
            )
            laps.to_parquet(pq_path, index=False)
    return pq_path


@st.cache_data(max_entries=4)
def load_race_laps(season: int, series: str, event: str) -> pd.DataFrame:
    """All race laps for one event, sorted by session/car/lap."""
    laps = pd.read_parquet(
        _laps_parquet(),
        filters=[
            ("season", "=", season),
            ("series", "=", series),
            ("event", "=", event),
            ("session_type", "=", "race"),
        ],
    )
    return laps.sort_values(
        ["session_timestamp", "number", "lap_number"], ignore_index=True
    )


def flag_bands(laps: pd.DataFrame) -> pd.DataFrame:
    """Contiguous caution/red-flag lap ranges for the given laps.

    Pass only the laps of the cars being displayed: lap numbers diverge
    between cars over a race (traffic, class pace), so bands computed across
    the whole field smear each caution over many laps. A lap counts as
    FCY/RF if any of the given cars crossed the line under that flag.
    Returns columns (start, end, flag) in lap-number units, half-lap padded
    so band edges sit between laps; empty when flag data is absent (pre-2021).
    """
    flagged = laps.dropna(subset=["flag_at_fl"])
    if flagged.empty:
        return pd.DataFrame(columns=["start", "end", "flag"])

    def worst(flags: pd.Series) -> str:
        if (flags == "RF").any():
            return "RF"
        if (flags == "FCY").any():
            return "FCY"
        return "GF"

    per_lap = (
        flagged.groupby("lap_number")["flag_at_fl"].agg(worst).sort_index()
    )
    bands: list[dict] = []
    current: dict | None = None
    for lap, flag in per_lap.items():
        if flag in ("FCY", "RF"):
            if current and current["flag"] == flag and lap == current["end"] + 1:
                current["end"] = lap
            else:
                if current:
                    bands.append(current)
                current = {"flag": flag, "start": lap, "end": lap}
        elif current:
            bands.append(current)
            current = None
    if current:
        bands.append(current)
    return pd.DataFrame(
        [
            {"start": b["start"] - 0.5, "end": b["end"] + 0.5, "flag": b["flag"]}
            for b in bands
        ]
    )
