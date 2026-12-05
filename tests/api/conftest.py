"""A tiny processed-data folder and a live journal, for the API tests."""

from datetime import UTC, datetime, timedelta
from pathlib import Path

import pandas as pd
import pytest
from fastapi.testclient import TestClient

from imsa_api.app import create_app

KEYS = {
    "season": 2025,
    "series": "mpc",
    "event": "Indy RC",
    "session": "race",
    "session_type": "race",
    "session_timestamp": 202509201240,
    "source_status": "official",
}


def _lap(
    number,
    lap,
    seconds,
    flag="GF",
    pit=None,
    driver="Ann Lee",
    cls="GS",
    team="Team A",
    in_pit=None,
):
    return {
        **KEYS,
        "number": number,
        "driver_number": "1",
        "lap_number": lap,
        "lap_time": f"{seconds}",
        "lap_time_seconds": seconds,
        # Like the real archive: "B" on in-laps, empty otherwise. Keep at least one "B" so
        # the column is a string column with blanks (an all-empty column hides null bugs).
        "crossing_finish_line_in_pit": in_pit,
        "pit_time_seconds": pit,
        "driver_name": driver,
        "team": team,
        "class": cls,
        "manufacturer": "X",
        "flag_at_fl": flag,
    }


def write_processed(root: Path) -> Path:
    out = root / "processed"
    out.mkdir(parents=True)
    laps = [
        _lap("44", 1, 120.0, "FCY"),
        _lap("44", 2, 91.0),
        _lap("44", 3, 92.0, in_pit="B"),
        _lap("44", 4, 140.0, "GF", pit=45.0, driver="Bo Ray"),
        _lap("44", 5, 90.5, driver="Bo Ray"),
        _lap("021", 1, 125.0, "FCY", team="Team B"),
        _lap("021", 2, 95.0, team="Team B"),
        _lap("021", 3, 94.0, "FCY", team="Team B"),
    ]
    pd.DataFrame(laps).to_csv(out / "laps.csv", index=False)
    pd.DataFrame(
        [
            {
                **KEYS,
                "position": 2,
                "number": "021",
                "class": "GS",
                "team": "Team B",
                "status": "Classified",
                "laps": 3,
                "total_time": "5:14.000",
                "total_time_seconds": 314.0,
                "gap_first": "+2 Laps",
                "gap_first_laps": 2,
            },
            {
                **KEYS,
                "position": 1,
                "number": "44",
                "class": "GS",
                "team": "Team A",
                "status": "Classified",
                "laps": 5,
                "total_time": "8:53.500",
                "total_time_seconds": 533.5,
                "gap_first": "-",
                "gap_first_laps": 0,
            },
        ]
    ).to_csv(out / "race_results.csv", index=False)
    pd.DataFrame(
        [
            {
                **KEYS,
                "number": "44",
                "team": "Team A",
                "class": "GS",
                "pit_number": 1,
                "in_time": "12:48:00",
                "out_time": "12:48:45",
                "pit_time": "0:45.000",
                "pit_time_seconds": 45.0,
            },
        ]
    ).to_csv(out / "pit_stops.csv", index=False)
    return out


def write_journal(root: Path, heartbeat_age_s: float) -> Path:
    journals = root / "Journals"
    session = journals / "2026-12-03_120000"
    session.mkdir(parents=True)
    now = datetime.now(UTC)
    beat = (now - timedelta(seconds=heartbeat_age_s)).isoformat()
    rows = [
        "seq,ts_utc,source,car,channel,value",
        f"1,{now.isoformat()},hh,*,flag,Green",
        f"2,{now.isoformat()},hh,96,last_lap_s,91.234",
        f'3,{now.isoformat()},hh,96,driver,"Smith, J"',
        f"4,{now.isoformat()},hh,96,last_lap_s,90.876",
        f"5,{beat},plugin,*,plugin_heartbeat,1",
    ]
    (session / "journal.csv").write_text("\n".join(rows) + "\n", encoding="utf-8")
    (journals / "current.txt").write_text(str(session / "journal.csv"), encoding="utf-8")
    return journals


@pytest.fixture
def client(tmp_path):
    app = create_app(write_processed(tmp_path), write_journal(tmp_path, heartbeat_age_s=2))
    return TestClient(app)


BASE = "/races/2025/mpc/Indy RC"
