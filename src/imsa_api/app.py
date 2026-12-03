"""IMSA data API: historical results (from the aggregator) and the live Pitwall feed.

    uv run imsa-api                    # http://127.0.0.1:8000, docs at /docs

Historical endpoints read data/processed/ (IMSA_DATA_DIR overrides); every event is
addressed as /races/{season}/{series}/{event}, where series is "wsc" (WeatherTech) or "mpc"
(Michelin Pilot Challenge) and event is the name /races lists. Live endpoints read the
journal the HH plugin is writing (the same data the Excel add-in shows).
"""

from __future__ import annotations

from datetime import UTC, datetime
from pathlib import Path
from typing import Annotated, Literal

from fastapi import FastAPI, HTTPException, Query, Request
from fastapi.responses import JSONResponse
from pydantic import BaseModel

from . import analysis
from .live import LiveFeed
from .store import SERIES_LABELS, MissingData, Store, records

Series = Literal["wsc", "mpc"]
SessionType = Literal["race", "qualifying"]

RESULT_COLUMNS = [
    "session",
    "session_timestamp",
    "source_status",
    "position",
    "number",
    "class",
    "team",
    "vehicle",
    "status",
    "laps",
    "total_time",
    "total_time_seconds",
    "gap_first",
    "gap_first_seconds",
    "gap_first_laps",
    "fl_time",
    "fl_time_seconds",
    "time",
    "time_seconds",
]
PIT_COLUMNS = [
    "session",
    "number",
    "team",
    "class",
    "pit_number",
    "in_time",
    "out_time",
    "pit_time",
    "pit_time_seconds",
    "total_pit_time_seconds",
    "in_driver_surname",
    "out_driver_surname",
]


class Health(BaseModel):
    status: Literal["ok", "no data"]
    data_dir: str
    tables: list[str]


class Race(BaseModel):
    season: int
    series: Series
    series_name: str
    event: str


class LiveStatus(BaseModel):
    status: Literal["LIVE", "STALE", "OFFLINE"]
    heartbeat_age_s: float | None
    journal: str | None
    cars: int


class LiveCar(BaseModel):
    car: str
    updated_utc: datetime | None
    values: dict[str, str]


def _pick(rows, columns):
    return rows[[c for c in columns if c in rows.columns]]


def create_app(data_dir: Path | None = None, journal_root: Path | None = None) -> FastAPI:
    store = Store(data_dir)
    feed = LiveFeed(journal_root)

    app = FastAPI(
        title="IMSA data API",
        version="1.0.0",
        description=__doc__,
        openapi_tags=[
            {"name": "races", "description": "Historical results from the IMSA archive."},
            {"name": "live", "description": "The live Pitwall race journal."},
        ],
    )

    @app.exception_handler(MissingData)
    async def missing_data(_: Request, exc: MissingData):
        return JSONResponse(status_code=503, content={"detail": str(exc)})

    def event_laps(season: int, series: str, event: str, session_type: str = "race"):
        laps = store.laps(season, series, event, session_type)
        if laps.empty:
            raise HTTPException(404, f"No {session_type} laps for {season}/{series}/{event}")
        return laps

    @app.get("/health", response_model=Health, tags=["races"])
    def health():
        """Which processed tables exist. "no data" means run the scraper and aggregator."""
        tables = store.available()
        return Health(
            status="ok" if "race_results" in tables else "no data",
            data_dir=str(store.data_dir),
            tables=tables,
        )

    @app.get("/races", response_model=list[Race], tags=["races"])
    def races(season: int | None = None, series: Series | None = None):
        """Every event with a race session, newest season first."""
        df = store.races()
        if season is not None:
            df = df[df["season"] == season]
        if series is not None:
            df = df[df["series"] == series]
        return [Race(series_name=SERIES_LABELS[r["series"]], **r) for r in records(df)]

    @app.get("/races/{season}/{series}/{event}/results", tags=["races"])
    def results(season: int, series: Series, event: str, session_type: SessionType = "race"):
        """Classification: one row per car (race: total time and gaps; qualifying: best time)."""
        table = "race_results" if session_type == "race" else "qualifying_results"
        rows = store.event_rows(table, season, series, event)
        if rows.empty:
            raise HTTPException(404, f"No {session_type} results for {season}/{series}/{event}")
        rows["position"] = rows["position"].astype("Int64")
        return records(_pick(rows.sort_values(["session_timestamp", "position"]), RESULT_COLUMNS))

    @app.get("/races/{season}/{series}/{event}/laps", tags=["races"])
    def laps(
        season: int,
        series: Series,
        event: str,
        car: Annotated[list[str] | None, Query(description="car number(s), e.g. 96")] = None,
        session_type: SessionType = "race",
        green_only: bool = False,
    ):
        """Every lap of the event (optionally some cars, or green-flag non-pit laps only)."""
        df = event_laps(season, series, event, session_type)
        if car:
            df = df[df["number"].isin(car)]
        if green_only:
            df = analysis.green_laps(df)
        return records(df)

    @app.get("/races/{season}/{series}/{event}/pace", tags=["races"])
    def pace(
        season: int,
        series: Series,
        event: str,
        session_type: SessionType = "race",
        top: Annotated[int, Query(ge=1, le=50)] = 5,
    ):
        """Per car: best, median and top-N mean green lap, ranked within class."""
        return records(analysis.pace(event_laps(season, series, event, session_type), top))

    @app.get("/races/{season}/{series}/{event}/stints", tags=["races"])
    def stints(
        season: int, series: Series, event: str, car: Annotated[list[str] | None, Query()] = None
    ):
        """Runs of laps between pit stops, per car."""
        df = event_laps(season, series, event)
        if car:
            df = df[df["number"].isin(car)]
        return records(analysis.stints(df))

    @app.get("/races/{season}/{series}/{event}/cautions", tags=["races"])
    def cautions(
        season: int, series: Series, event: str, car: Annotated[list[str] | None, Query()] = None
    ):
        """Full-course yellow / red-flag lap ranges (from the given cars' laps, or all)."""
        df = event_laps(season, series, event)
        if car:
            df = df[df["number"].isin(car)]
        return records(analysis.flag_bands(df))

    @app.get("/races/{season}/{series}/{event}/pit-stops", tags=["races"])
    def pit_stops(
        season: int, series: Series, event: str, car: Annotated[list[str] | None, Query()] = None
    ):
        """Every pit stop with in/out times and drivers."""
        rows = store.event_rows("pit_stops", season, series, event)
        if car:
            rows = rows[rows["number"].isin(car)]
        return records(_pick(rows, PIT_COLUMNS))

    @app.get("/live/status", response_model=LiveStatus, tags=["live"])
    def live_status():
        """Feed health, by the same rule as the workbook's status cell."""
        snap = feed.snapshot()
        age = snap.age_s()
        return LiveStatus(
            status=snap.status(),
            heartbeat_age_s=None if age is None else round(age, 1),
            journal=str(snap.path) if snap.path else None,
            cars=len([c for c in snap.values if c != "*"]),
        )

    @app.get("/live/cars", response_model=list[LiveCar], tags=["live"])
    def live_cars():
        """Latest value of every channel, per car ("*" = session-wide: clock, flag)."""
        snap = feed.snapshot()
        return [
            LiveCar(car=c, updated_utc=snap.updated.get(c), values=v)
            for c, v in sorted(snap.values.items())
        ]

    @app.get("/live/cars/{car}", response_model=LiveCar, tags=["live"])
    def live_car(car: str):
        """Latest value of every channel for one car."""
        snap = feed.snapshot()
        if car not in snap.values:
            raise HTTPException(404, f"Car {car} not in the live journal")
        return LiveCar(car=car, updated_utc=snap.updated.get(car), values=snap.values[car])

    @app.get("/", include_in_schema=False)
    def index():
        return {"name": "IMSA data API", "docs": "/docs", "now_utc": datetime.now(UTC)}

    return app


app = create_app()
