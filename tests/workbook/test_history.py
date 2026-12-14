"""The FCY history pipeline end to end on synthetic races: fit, select, write."""

from __future__ import annotations

import pandas as pd

from pitwall_workbook import history, odds
from tests.api.test_fcy import synthetic_race


def synthetic_laps() -> pd.DataFrame:
    """Three seasons at two tracks, 2.5-hour races; Long Beach (street) has three cautions
    a race, Road America one."""
    frames = []
    for season in (2022, 2023, 2024):
        for event, cautions in (
            ("Road America", ((1200, 1500),)),
            ("Long Beach Street Circuit", ((600, 800), (1500, 1700), (2600, 2800))),
        ):
            race = synthetic_race(cautions=cautions, length=9000)
            race["season"] = season
            race["event"] = event
            race["session_timestamp"] = f"{season}0601{1300}"
            frames.append(race)
    return pd.concat(frames, ignore_index=True)


def test_pipeline_fits_selects_and_writes(tmp_path):
    res = history.run(synthetic_laps())
    tracks = res["tracks"].set_index("track")
    assert tracks.loc["Long Beach", "fcy"] == 9 and tracks.loc["Road America", "fcy"] == 3
    assert tracks.loc["Long Beach", "rate_h"] > tracks.loc["Road America", "rate_h"]
    assert tracks.loc["Long Beach", "median_min"] > 0  # flagged lengths
    assert {"term", "rate_ratio", "rr_lo", "rr_hi", "kept"} <= set(res["effects"].columns)
    assert res["selection"]["steps"]["model"].iloc[0] == "one rate per series"

    report = tmp_path / "fcy-model.md"
    history.write(res, data_dir=tmp_path, report=report)
    written = pd.read_csv(tmp_path / odds.TRACKS.name)
    assert list(written.columns) == history.TRACK_COLUMNS
    assert set(written["key"]) == {"wsc|Long Beach", "wsc|Road America"}
    text = report.read_text(encoding="utf-8")
    assert "## By season" in text and "| wsc | Long Beach |" in text
