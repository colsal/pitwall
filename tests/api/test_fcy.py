"""FCY history: cautions from flags and from pace, the Poisson fit, sun and tracks."""

from __future__ import annotations

import numpy as np
import pandas as pd
import pytest

from imsa_api import fcy, poisson


def synthetic_race(cautions=((1200, 1500),), cars=20, lap=100.0, length=3600, flags=True):
    """`cars` cars lapping at `lap` s (each a little different), staggered round the lap,
    running 1.6x slower under caution; flag at the line when `flags`."""
    rows = []
    for c in range(cars):
        t, n = c * lap / cars, 0
        own = lap * (1 + 0.002 * c)
        while t < length:
            under = any(a < t <= b for a, b in cautions)
            # a lap is slow if it ends under caution (it was run, at least partly, behind the car)
            duration = own * (1.6 if under else 1.0)
            t += duration
            n += 1
            under_at_line = any(a < t <= b for a, b in cautions)
            rows.append(
                {
                    "season": 2024,
                    "series": "wsc",
                    "event": "Road America",
                    "session": "race",
                    "session_timestamp": "202408041340",
                    "number": str(c),
                    "lap_number": n,
                    "lap_time_seconds": duration,
                    "elapsed_seconds": t,
                    "hour_of_day_seconds": 49200 + t,
                    "flag_at_fl": ("FCY" if under_at_line else "GF") if flags else None,
                    "class": "GTD" if c % 2 else "GTP",
                    "crossing_finish_line_in_pit": None,
                    "pit_time_seconds": None,
                }
            )
    return pd.DataFrame(rows)


def test_flagged_caution_starts_at_the_first_crossing_under_it():
    cx = fcy.crossings(synthetic_race())
    got = fcy.flagged_cautions(cx)
    assert len(got) == 1
    # someone crosses within lap / cars of the call: 5 s
    assert 1200 < got["start_s"].iloc[0] <= 1210
    # the restart: the first green crossing after it, the field still spaced at caution pace
    assert 1500 < got["end_s"].iloc[0] <= 1500 + 100 * 1.6 / 20 * 4
    assert got["source"].iloc[0] == "flag"


def test_no_flags_no_flagged_cautions():
    cx = fcy.crossings(synthetic_race(flags=False))
    assert fcy.flagged_cautions(cx).empty


def test_pace_detector_finds_the_caution_without_flags():
    cx = fcy.crossings(synthetic_race(cautions=((1200, 1600), (2600, 2900)), flags=False))
    got = fcy.detect_cautions(cx)
    assert len(got) == 2
    assert got["start_s"].tolist() == pytest.approx([1200, 2600], abs=150)


def test_detector_scores_itself_against_the_flags():
    race = synthetic_race(cautions=((1200, 1600), (2600, 2900)))
    cx = fcy.crossings(race)
    s = fcy.score_detector([(fcy.flagged_cautions(cx), fcy.detect_cautions(cx))])
    assert (s["flagged"], s["matched"], s["recall"]) == (2, 2, 1.0)


def test_pit_laps_are_not_pace():
    race = synthetic_race(cautions=())
    race.loc[
        (race["number"] == "3") & (race["lap_number"] == 10), "crossing_finish_line_in_pit"
    ] = "B"
    cx = fcy.crossings(race)
    car3 = cx[cx["number"] == "3"].set_index("lap_number")
    assert car3.loc[10, "pit"] and car3.loc[11, "pit"] and not car3.loc[12, "pit"]
    assert np.isnan(car3.loc[10, "ratio"])


def test_exposure_counts_green_time_only():
    race = synthetic_race(cautions=((1200, 1500),))
    cx = fcy.crossings(race)
    bins = fcy.exposure(cx, fcy.flagged_cautions(cx))
    assert bins["fcy"].sum() == 1
    under = fcy.flagged_cautions(cx)
    caution_s = float((under["end_s"] - under["start_s"]).sum())
    assert bins["green_s"].sum() == pytest.approx(cx["elapsed_seconds"].max() - caution_s)
    assert bins.loc[bins["t0"] == 0, "start"].iloc[0] == 1
    assert bins["final"].iloc[-1] == 1


def test_poisson_fit_recovers_known_rates():
    rng = np.random.default_rng(1)
    n = 20000
    x = rng.integers(0, 2, n)
    hours = rng.uniform(0.05, 0.1, n)
    y = rng.poisson(1.5 * np.where(x == 1, 3.0, 1.0) * hours)
    X = pd.DataFrame({"const": 1.0, "x": x.astype(float)})
    f = poisson.fit(X, y, hours)
    t = f.table().set_index("term")
    assert t.loc["const", "rate_ratio"] == pytest.approx(1.5, rel=0.1)
    assert t.loc["x", "rate_ratio"] == pytest.approx(3.0, rel=0.1)
    assert t.loc["x", "rr_lo"] < 3.0 < t.loc["x", "rr_hi"]
    assert f.dispersion == pytest.approx(1.0, abs=0.1)


def test_ridge_pulls_a_zero_event_level_to_a_finite_value():
    X = pd.DataFrame({"a": [1.0, 1.0, 0.0, 0.0], "b": [0.0, 0.0, 1.0, 1.0]})
    f = poisson.fit(X, np.array([2, 3, 0, 0]), np.ones(4), ridge=np.array([0.0, 1.0]))
    assert np.isfinite(f.coef).all() and f.coef[1] < 0


def test_sun_is_up_at_noon_and_down_at_midnight():
    daytona = fcy.BY_KEY["daytona"]
    assert fcy.sun_elevation(daytona, pd.Timestamp("2024-01-27 12:30")) > 30
    assert fcy.sun_elevation(daytona, pd.Timestamp("2024-01-27 00:30")) < -30
    # sunset at Daytona in late January is about 17:55; civil twilight ends about 18:20
    assert fcy.sun_elevation(daytona, pd.Timestamp("2024-01-27 18:00")) > fcy.NIGHT_BELOW_DEG
    assert fcy.sun_elevation(daytona, pd.Timestamp("2024-01-27 18:40")) < fcy.NIGHT_BELOW_DEG


@pytest.mark.parametrize(
    "event,key",
    [
        ("Rolex 24 at Daytona", "daytona"),
        ("Daytona International Speedway", "daytona"),
        ("Motul Petit Le Mans", "road_atlanta"),
        ("6H - Watkins Glen International", "watkins_glen"),
        ("Belle Isle Street Course", "belle_isle"),
        ("Detroit Street Circuit", "detroit"),
        ("ROAR Before the 24", None),
        ("Somewhere New", None),
    ],
)
def test_events_map_to_tracks(event, key):
    assert fcy.track_of(event) == key


def test_class_families_span_the_eras():
    assert fcy.family("DPi") == fcy.family("GTP") == fcy.family("P") == "proto"
    assert fcy.family("GTLM") == fcy.family("GTDPRO") == "gt_pro"
    assert fcy.family("GTD") == "GTD"
