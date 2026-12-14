"""Read access to the aggregator's tables in data/processed/.

Small tables are read whole and kept in memory; laps.csv (millions of rows for the full
archive) is mirrored once into a column-pruned parquet file under data/cache/ and read per
event with filter pushdown. The Streamlit dashboard and the HTTP API both use this module.

The data folder defaults to <repo>/data/processed; IMSA_DATA_DIR overrides it.
"""

from __future__ import annotations

import os
from functools import cache
from pathlib import Path

import pandas as pd
import pyarrow as pa
import pyarrow.csv as pacsv
import pyarrow.parquet as pq

REPO = Path(__file__).resolve().parents[2]

SERIES_LABELS = {
    "wsc": "IMSA WeatherTech SportsCar Championship",
    "mpc": "IMSA Michelin Pilot Challenge",
}

# Car numbers must stay strings: '01' != '1'.
STR_DTYPES = {"number": "string", "driver_number": "string"}

# Columns the lap consumers use; keeps the parquet cache small.
LAP_COLUMNS = [
    "season",
    "series",
    "event",
    "session",
    "session_type",
    "session_timestamp",
    "number",
    "driver_number",
    "lap_number",
    "lap_time",
    "lap_time_seconds",
    "elapsed_seconds",
    "hour_of_day_seconds",
    "crossing_finish_line_in_pit",
    "pit_time_seconds",
    "driver_name",
    "team",
    "class",
    "manufacturer",
    "flag_at_fl",
]

# Bump when the parquet cache's contents change (columns, types, null handling): a cache
# written by older code is then rebuilt instead of silently served.
LAPS_CACHE_VERSION = 3

TABLES = (
    "race_results",
    "qualifying_results",
    "drivers",
    "laps",
    "weather",
    "hourly_standings",
    "pit_stops",
    "flags",
)


class MissingData(FileNotFoundError):
    """A processed table isn't there yet: run the aggregator."""


def default_data_dir() -> Path:
    return Path(os.environ.get("IMSA_DATA_DIR") or REPO / "data" / "processed")


class Store:
    """Tables of one processed-data folder."""

    def __init__(self, data_dir: Path | None = None) -> None:
        self.data_dir = Path(data_dir) if data_dir else default_data_dir()
        self.cache_dir = self.data_dir.parent / "cache"

    def path(self, table: str) -> Path:
        return self.data_dir / f"{table}.csv"

    def available(self) -> list[str]:
        return [t for t in TABLES if self.path(t).exists()]

    def _require(self, table: str) -> Path:
        p = self.path(table)
        if not p.exists():
            raise MissingData(
                f"{p} not found. Run `uv run imsa-aggregate` (after `uv run imsa-scrape`)."
            )
        return p

    @cache  # noqa: B019 - one Store per process; the cache is meant to live as long
    def table(self, name: str) -> pd.DataFrame:
        """A whole small table (not laps)."""
        return pd.read_csv(self._require(name), dtype=STR_DTYPES, low_memory=False)

    def races(self) -> pd.DataFrame:
        """One row per (season, series, event) with a race session, newest season first."""
        df = self.table("race_results")
        races = df.loc[df["session_type"] == "race", ["season", "series", "event"]]
        return races.drop_duplicates().sort_values(
            ["season", "event", "series"], ascending=[False, True, True], ignore_index=True
        )

    def event_rows(self, table: str, season: int, series: str, event: str) -> pd.DataFrame:
        df = self.table(table)
        mask = (df["season"] == season) & (df["series"] == series) & (df["event"] == event)
        return df.loc[mask].reset_index(drop=True)

    def laps_parquet(self) -> Path:
        """Parquet mirror of laps.csv, rebuilt when missing, older than the CSV, or written
        by an older LAPS_CACHE_VERSION."""
        csv_path = self._require("laps")
        pq_path = self.cache_dir / f"laps-v{LAPS_CACHE_VERSION}.parquet"
        if not pq_path.exists() or pq_path.stat().st_mtime < csv_path.stat().st_mtime:
            self.cache_dir.mkdir(parents=True, exist_ok=True)
            for old in self.cache_dir.glob("laps*.parquet"):
                old.unlink(missing_ok=True)
            header = pd.read_csv(csv_path, nrows=0).columns
            # Types go to the parser itself: casting after parsing would turn '021' into '21'.
            # Empty fields must read as null, as pandas.read_csv does: pyarrow's default keeps
            # them as "" in string columns, and then `.isna()` checks (pit laps) match nothing.
            options = pacsv.ConvertOptions(
                strings_can_be_null=True,
                include_columns=[c for c in LAP_COLUMNS if c in header],
                column_types={c: pa.string() for c in STR_DTYPES if c in header},
            )
            pq.write_table(pacsv.read_csv(csv_path, convert_options=options), pq_path)
        return pq_path

    def laps(
        self, season: int, series: str, event: str, session_type: str = "race"
    ) -> pd.DataFrame:
        """All laps of one event's sessions of a type, sorted by session, car, lap."""
        laps = pd.read_parquet(
            self.laps_parquet(),
            filters=[
                ("season", "=", season),
                ("series", "=", series),
                ("event", "=", event),
                ("session_type", "=", session_type),
            ],
        )
        return laps.sort_values(["session_timestamp", "number", "lap_number"], ignore_index=True)


def records(df: pd.DataFrame) -> list[dict]:
    """DataFrame -> JSON-safe list of dicts (NaN/NA -> None)."""
    return df.astype(object).where(df.notna(), None).to_dict(orient="records")
