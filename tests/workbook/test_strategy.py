"""The Strategy tab: stop cost, rejoin, FCY odds against hand-worked numbers from the
committed history, tires, and the class stints."""

from __future__ import annotations

import math

import pytest

from pitwall_workbook import odds, strategy
from tests.workbook.calc import Feed
from tests.workbook.test_workbook import CAR, race_feed

TRACK = "Daytona"
KEY = f"{strategy.SERIES}|{TRACK}"


def history() -> tuple[dict, dict]:
    row = next(r for r in odds.tracks() if r["key"] == KEY)
    effects = {r["term"]: r for r in odds._rows(odds.EFFECTS)}

    def used(term: str) -> float:
        e = effects.get(term)
        kept = e is not None and e["kept"] == "True"
        if term == "log_field":
            return float(e["coef"]) if kept else 0.0
        return float(e["rate_ratio"]) if kept else 1.0

    return row, {t: used(t) for t in [*odds.MULTIPLIERS, "log_field"]}


def mid_race(live: dict | None = None, online: bool = True) -> Feed:
    """90 minutes into a race with 2 hours to go: the next hour is neither the start nor the
    final hour."""
    feed = race_feed(online=online)
    feed.live |= {("*", "session_time"): "5400", ("*", "time_remaining"): "7200"} | (live or {})
    return feed


def st(model, feed: Feed, **inputs) -> dict[str, object]:
    """Every st_ name's value by short name, with day, the track's reference field and
    `inputs` typed in."""
    row, _ = history()
    typed = {"track": TRACK, "clock_override": 0.5, "field_override": int(row["ref_field"])}
    typed |= inputs
    return named(model, model.calc(feed, **{f"st_{k}": v for k, v in typed.items()}), "st_")


def named(model, values: dict, prefix: str) -> dict[str, object]:
    """Values of the single-cell defined names starting with `prefix`, by short name."""
    out = {}
    for name, ref in model.names.items():
        if name.startswith(prefix) and ":" not in ref:
            sheet, cell = ref.rsplit("!", 1)
            out[name[len(prefix) :]] = values.get(
                f"{sheet.strip(chr(39)).upper()}!{cell.replace('$', '')}"
            )
    return out


# ---- FCY odds ------------------------------------------------------------------------------


def test_fcy_odds_mid_race_are_the_track_rate(model):
    row, _ = history()
    v = st(model, mid_race())
    assert v["t"] == pytest.approx(90) and v["end"] == pytest.approx(210)
    rate = float(row["rate_h"])
    assert v["hazard"] == pytest.approx(rate, rel=1e-6)
    assert v["p30"] == pytest.approx(1 - math.exp(-rate * 0.5), rel=1e-6)


def test_the_band_carries_the_track_rates_interval(model):
    row, _ = history()
    feed = mid_race()
    values = model.calc(
        feed, st_track=TRACK, st_clock_override=0.5, st_field_override=int(row["ref_field"])
    )
    v = named(model, values, "st_")
    assert v["n2"] == pytest.approx(float(row["rate_h"]) * 0.5, rel=1e-6)  # E[n], next 30 min
    lo, hi = (1 - math.exp(-float(row[k]) * 0.5) for k in ("rate_lo", "rate_hi"))
    shown = {str(x[0][0]) if hasattr(x, "shape") else str(x) for x in values.values()}
    assert f"{lo:.0%}–{hi:.0%}" in shown


def test_wet_multiplies_the_rate(model):
    row, eff = history()
    v = st(model, mid_race(), wet="Wet")
    assert v["hazard"] == pytest.approx(float(row["rate_h"]) * eff["wet"], rel=1e-6)


def test_field_scales_by_its_elasticity(model):
    row, eff = history()
    v = st(model, mid_race(), field_override=2 * int(row["ref_field"]))
    assert v["hazard"] == pytest.approx(float(row["rate_h"]) * 2 ** eff["log_field"], rel=1e-6)


def test_final_hour_and_the_horizon_stops_at_the_flag(model):
    row, eff = history()
    feed = mid_race({("*", "time_remaining"): "1200"})  # 20 minutes left
    v = st(model, feed)
    rate = float(row["rate_h"]) * eff["final"]
    assert v["hazard"] == pytest.approx(rate, rel=1e-6)
    assert v["p30"] == pytest.approx(1 - math.exp(-rate * 20 / 60), rel=1e-6)


def test_night_by_the_track_clock(model):
    row, eff = history()
    night = st(model, mid_race(), clock_override=0.95)  # 22:48, after sunset everywhere
    assert night["hazard"] == pytest.approx(float(row["rate_h"]) * eff["night"], rel=1e-6)


def test_window_odds_cover_the_laps_between_opening_and_max_lap(book, model):
    row, _ = history()
    v = st(model, mid_race())
    typed = {
        "st_track": TRACK,
        "st_clock_override": 0.5,
        "st_field_override": int(row["ref_field"]),
    }
    gt = named(model, model.calc(mid_race(), **typed), "gt_")
    minutes = (gt["pit_by"] - max(gt["window_opens"], gt["lap"])) * gt["pace"] * 1440
    assert v["win_to"] - v["win_from"] == pytest.approx(minutes)
    assert v["p_win"] == pytest.approx(1 - math.exp(-float(row["rate_h"]) * minutes / 60), rel=1e-6)


def test_unknown_track_blanks_the_odds(model):
    v = st(model, mid_race(), track="Nürburgring")
    assert v["p30"] == "" and v["hazard"] == ""


# ---- stop cost and rejoin ------------------------------------------------------------------


def pitloss(ours=None, cls=None):
    """PW.PitLoss stub: our car's and the class's green medians, n = 3 each."""

    def f(scope, flag, what):
        value = ours if scope == CAR else cls
        if value is None:
            return None
        return 3 if what == "count" else value

    return f


def test_stop_cost_prefers_our_own_median(model):
    feed = mid_race()
    feed.views = {"PITLOSS": pitloss(ours=61.5, cls=64.0)}
    v = st(model, feed)
    assert v["cost"] == 61.5
    assert v["cost_src"] == "our median, n = 3 green stops"


def test_stop_cost_falls_back_to_the_class_then_gt(model):
    feed = mid_race()
    feed.views = {"PITLOSS": pitloss(cls=64.0)}
    v = st(model, feed)
    assert (v["cost"], v["cost_src"]) == (64.0, "class median, n = 3 green stops")
    feed.views = {}
    v = st(model, feed)
    assert v["cost_src"] == "no stop measured yet" and v["cost"] == ""


def test_typed_stop_cost_wins(model):
    feed = mid_race()
    feed.views = {"PITLOSS": pitloss(ours=61.5)}
    v = st(model, feed, cost_override=70)
    assert (v["cost"], v["cost_src"]) == (70, "typed override")


def test_rejoin_reads_pit_exit_at_the_stop_cost(model):
    feed = mid_race()
    seen = []

    def pit_exit(car, cost, field, window):
        seen.append(cost)
        return {"position": 7 if cost > 55 else 5, "ahead": "57", "ahead_gap": 1.2}.get(field)

    feed.views = {"PITLOSS": pitloss(ours=60.0), "PITEXIT": pit_exit}
    v = st(model, feed)
    assert v["rejoin"] == "P7"
    assert {50.0, 60.0, 70.0} <= set(seen)  # the -10 s / as is / +10 s rows


# ---- tires and the feed ------------------------------------------------------------------


def test_skip_tires_passes_next_stint_and_fuel_gain(model):
    feed = mid_race()
    feed.views = {"TIRECALL": lambda car, laps, fuel: 100 * laps + fuel}
    v = st(model, feed, fuel_effect=0.02)
    assert v["next_stint"] == 50  # GT's full-tank range: 100% / 2.0% per lap
    assert v["skip"] == pytest.approx(5000.02)


def test_feed_down_blanks_strategy_but_keeps_inputs(model):
    v = st(model, mid_race(online=False))
    for short in ("t", "cost", "rejoin", "p30", "tire_age", "skip", "hazard"):
        assert v[short] == "", short
    assert v["track"] == TRACK and v["wet"] == "Dry"
