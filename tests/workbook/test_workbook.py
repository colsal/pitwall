"""The race workbook: structure rules, the committed file, and the numbers it calculates."""

from __future__ import annotations

import re

import pytest
from openpyxl import load_workbook

from pitwall_workbook import race
from pitwall_workbook.build import OUT, TABS
from tests.workbook.calc import NA, Feed


def cells_by_label(ws) -> dict[str, str]:
    """Column-A label -> column-B address, for readable assertions."""
    return {
        str(row[0].value): f"B{row[0].row}"
        for row in ws.iter_rows(max_col=1)
        if isinstance(row[0].value, str) and not row[0].value.startswith("=")
    }


def all_formulas(wb):
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    yield ws.title, c.coordinate, c.value


# ---- structure ------------------------------------------------------------------------


def test_add_in_calls_carry_the_xll_prefix(book):
    for sheet, cell, f in all_formulas(book.wb):
        bare = re.findall(r"(?<!_xll\.)\bPW\.\w+\(", f)
        assert not bare, f"{sheet}!{cell} calls {bare} without _xll. (shows #NAME? in Excel)"


def _enclosing_functions(formula: str, pos: int) -> list[str]:
    """Names of the functions whose parentheses enclose position `pos`."""
    names, depth = [], 0
    for i in range(pos - 1, -1, -1):
        ch = formula[i]
        if ch == ")":
            depth += 1
        elif ch == "(":
            if depth == 0:
                m = re.search(r"([A-Za-z_.]+)$", formula[:i])
                names.append(m.group(1).upper() if m else "")
            else:
                depth -= 1
    return names


def test_every_live_call_is_inside_iferror(book):
    """A live value must blank (not show #N/A) when the feed is down."""
    for sheet, cell, f in all_formulas(book.wb):
        for m in re.finditer(r"_xll\.PW\.\w+\(", f):
            assert "IFERROR" in _enclosing_functions(f, m.start()), (
                f"{sheet}!{cell}: {m.group(0)} is not wrapped in IFERROR"
            )


def test_defined_names_resolve_and_every_used_name_exists(book):
    names = book.names
    for name, ref in names.items():
        sheet, cell = ref.rsplit("!", 1)
        assert sheet.strip("'") in book.wb.sheetnames, name
        assert re.fullmatch(r"\$[A-Z]+\$\d+(:\$[A-Z]+\$\d+)?", cell), name
    for sheet, cell, f in all_formulas(book.wb):
        without_strings = re.sub(r'"[^"]*"', "", f)
        for used in re.findall(r"\b((?:gt|gs|st|cfg|trk|eff|hist)_\w+)\b", without_strings):
            assert used in names, f"{sheet}!{cell} uses undefined name {used}"


def test_tabs_and_visibility(book):
    wb = book.wb
    assert wb.sheetnames[: len(TABS)] == list(TABS)
    assert wb.active.title == "GT"
    assert wb["Config"].sheet_state == "hidden"


def test_inputs_are_blue_and_formulas_are_not(book):
    for title in TABS:
        ws = book.wb[title]
        for row in ws.iter_rows(min_col=2, max_col=2):
            c = row[0]
            if c.value is None and c.font.color is None:
                continue
            is_formula = isinstance(c.value, str) and c.value.startswith("=")
            blue = c.font.color is not None and str(c.font.color.rgb).endswith("0000FF")
            if is_formula:
                assert not blue, f"{title}!{c.coordinate} is a formula but styled as an input"


def test_committed_workbook_matches_the_generator(book):
    """src/workbook/Pitwall.xlsx is what Pitwall.exe installs: it must be regenerated and
    committed together with any generator change (uv run pitwall-workbook)."""
    committed = load_workbook(OUT)
    assert committed.sheetnames == book.wb.sheetnames
    for ws in book.wb.worksheets:
        theirs = committed[ws.title]
        for row in ws.iter_rows():
            for c in row:
                assert theirs[c.coordinate].value == c.value, (
                    f"{ws.title}!{c.coordinate} differs: run `uv run pitwall-workbook` and commit"
                )
    assert set(committed.defined_names) == set(book.names)


# ---- calculations -----------------------------------------------------------------------

CAR = "96"


def race_feed(**overrides) -> Feed:
    """Car 96 on lap 12 of its stint, 74.2% left, 2.0%/lap over its last 4 green laps."""
    live = {
        (CAR, "lap"): "12",
        (CAR, "stint_start_lap"): "1",
        (CAR, "energy_stint_start"): "100",
        (CAR, "energy_used_stint"): "25.8",
        (CAR, "last_lap_s"): "90.5",
        ("*", "time_remaining"): "3600",
        ("*", "flag"): "Green",
    }
    stats = {
        (CAR, "last_lap_s", "mean"): 90.0,
        (CAR, "energy_lap", "mean"): 2.0,
        (CAR, "energy_lap", "count"): 4,
    }
    feed = Feed(live=live, stats=stats)
    for k, v in overrides.items():
        setattr(feed, k, v)
    return feed


def gt(model, feed: Feed, **inputs) -> dict[str, object]:
    """Calculate the GT tab with `inputs` typed into named input cells (short names, e.g.
    burn_start). Returns every gt_ name's value by short name, plus the feed status."""
    values = model.calc(feed, **{f"gt_{k}": v for k, v in inputs.items()})
    out = {}
    for name, ref in model.names.items():
        if name.startswith("gt_"):
            sheet, cell = ref.rsplit("!", 1)
            out[name[3:]] = values.get(f"{sheet.strip(chr(39))}!{cell.replace('$', '')}")
    return out


def test_live_green_average_drives_laps_and_time(book, model):
    v = gt(model, race_feed())
    assert v["left"] == pytest.approx(0.742)
    assert v["burn"] == pytest.approx(0.02)
    assert v["burn_note"] == "4-lap green average"
    assert v["laps_to_pit"] == 37  # 74.2 / 2.0 = 37.1, rounded down
    assert v["pit_by"] == 49
    assert v["run_time"] == pytest.approx(37 * 90 / 86400)
    assert v["race_left"] == pytest.approx(1 / 24)
    assert v["lap"] == 12
    assert v["status"] == "LIVE"


def test_starting_estimate_until_the_first_green_lap(book, model):
    feed = race_feed()
    del feed.stats[(CAR, "energy_lap", "mean")]  # no green lap yet -> #N/A
    feed.stats[(CAR, "energy_lap", "count")] = 0
    v = gt(model, feed, burn_start=0.021)
    assert v["burn"] == pytest.approx(0.021)
    assert v["burn_note"] == "Burn estimated"
    assert v["laps_to_pit"] == 35  # 74.2 / 2.1 = 35.3


def start_under_yellow() -> Feed:
    """Lap 3 of the race behind the safety car: live energy and timing, but no green lap yet,
    so no green burn or pace for anyone."""
    feed = rival_feed()
    feed.live[("*", "flag")] = "FullCourseYellow"
    feed.stats = {k: v for k, v in feed.stats.items() if k[1] not in ("energy_lap", "last_lap_s")}
    return feed


def test_start_under_yellow_says_what_to_type(book, model):
    v = gt(model, start_under_yellow())
    assert v["status"] == "LIVE" and v["left"] == pytest.approx(0.742)
    assert v["status_line"].startswith("No green lap yet: type a starting burn/lap and green pace")
    assert v["pit_by"] == "" and v["race_laps"] == ""


def test_start_under_yellow_fills_in_from_starting_estimates(book, model):
    v = gt(model, start_under_yellow(), burn_start=0.02, pace_start=90 / 86400)
    assert v["status_line"] == ""
    assert v["burn_note"] == "Burn estimated · pace estimated"
    assert (v["laps_to_pit"], v["pit_by"], v["race_laps"], v["stops"]) == (37, 49, 40, 1)
    assert v["pit_now"] == "Open now · last lap 49"
    # rivals without green laps of their own use ours
    p1 = rival_row(
        book,
        model.calc(start_under_yellow(), gt_burn_start=0.02, gt_pace_start=90 / 86400),
        "P1",
    )
    assert p1["pit_by"] == 50  # lap 30 + 40% / 2.0%


def test_waiting_message_only_when_needed(book, model):
    assert gt(model, race_feed())["status_line"] == ""
    assert gt(model, race_feed(online=False))["status_line"] == ""


def test_override_beats_live(book, model):
    v = gt(model, race_feed(), burn_override=0.025)
    assert v["burn"] == pytest.approx(0.025)
    assert v["burn_note"] == "Burn overridden"
    assert v["laps_to_pit"] == 29  # 74.2 / 2.5 = 29.7


def test_reserve_is_held_back(book, model):
    v = gt(model, race_feed(), reserve=0.05)
    assert v["laps_to_pit"] == 34  # (74.2 - 5) / 2.0 = 34.6


def test_nothing_to_go_on_leaves_the_stop_blank(book, model):
    feed = race_feed()
    del feed.stats[(CAR, "energy_lap", "mean")]
    v = gt(model, feed)
    assert v["burn"] == ""
    assert v["burn_note"] == ""
    assert v["laps_to_pit"] == ""
    assert v["pit_by"] == ""
    assert v["stops"] == ""


def test_clock_text_time_remaining(book, model):
    feed = race_feed()
    feed.live[("*", "time_remaining")] = "01:30:00"
    assert gt(model, feed)["race_left"] == pytest.approx(1.5 / 24)


def test_feed_down_blanks_everything_live(book, model):
    v = gt(model, race_feed(online=False))
    assert v["status"] == "OFFLINE"
    for short in ("lap", "left", "laps_to_pit", "race_left", "flag", "stops", "fill", "pit_now"):
        assert v[short] == "", short
    assert v["car"] == "96"  # inputs stay


# ---- R6 stops to finish, the caution card, R5 ------------------------------------------
# race_feed: 3600 s left at 90 s/lap = 40 laps to go; 37 laps in the tank; a full tank is
# 50 laps; so one stop, and stopping now already reaches the finish.


def test_laps_to_go_and_stops_to_finish(book, model):
    v = gt(model, race_feed())
    assert v["race_laps"] == 40
    assert v["full_stint"] == 50
    assert v["stops"] == 1


def test_no_stop_when_the_tank_reaches_the_flag(book, model):
    feed = race_feed()
    feed.live[("*", "time_remaining")] = "2700"  # 30 laps to go, 37 in the tank
    v = gt(model, feed)
    assert v["stops"] == 0
    assert v["pit_now"] == "Finishes on this tank"


def test_pit_now_fills_to_the_finish(book, model):
    v = gt(model, race_feed(), tank_mj=886, refuel_rate=22.15)
    assert v["pit_now"] == "Open now · last lap 49"
    assert v["window_opens"] == 12  # 40 laps to go fit in one full tank: open already
    assert v["fill"] == pytest.approx(0.058)  # 40 x 2.0% - 74.2%
    assert v["fill_mj"] == pytest.approx(0.058 * 886)
    assert v["fuel_time"] == pytest.approx(0.058 * 886 / 22.15)


def test_early_stop_costs_a_stop(book, model):
    feed = race_feed()
    feed.live[("*", "time_remaining")] = "7800"  # 86.7 -> 87 laps: 37 + 50 -> one stop
    v = gt(model, feed)
    assert v["stops"] == 1
    assert v["pit_now"] == "Laps 49–49 · opens in 37 laps"  # pit now: 1 + ceil(37 / 50) = 2
    assert v["window_opens"] == 49  # the one stop must come at the very end of this tank
    feed.live[("*", "time_remaining")] = "9450"  # 105 laps: 37 + 68 -> 2 stops
    v = gt(model, feed)
    assert v["stops"] == 2 and v["pit_now"] == "Laps 17–49 · opens in 5 laps"
    assert v["window_opens"] == 17  # 105 - 2 x 50 = 5 laps from now
    feed.live[("*", "time_remaining")] = "8990"  # 99.9 -> 100 laps: 37 + 63 -> 2 stops
    v = gt(model, feed)
    assert v["stops"] == 2 and v["pit_now"] == "Open now · last lap 49"  # now: 1 + 50/50
    assert v["window_opens"] == 12


def test_time_lost_follows_the_flag(book, model):
    assert gt(model, race_feed())["pit_loss"] == ""  # nothing typed: blank, not 0
    v = gt(model, race_feed(), loss_green=64, loss_yellow=31)
    assert v["pit_loss"] == 64  # no tank size typed: no fuel time to add
    feed = race_feed()
    feed.live[("*", "flag")] = "FullCourseYellow"
    assert gt(model, feed, loss_green=64, loss_yellow=31)["pit_loss"] == 31


def test_time_lost_is_the_drive_through_plus_fuelling(book, model):
    v = gt(model, race_feed(), loss_green=64, tank_mj=886, refuel_rate=22.15)
    assert v["pit_loss"] == pytest.approx(64 + 0.058 * 886 / 22.15)


def test_time_lost_falls_back_to_the_measured_drive_through(book, model):
    """Untyped, GT uses PW.PitLoss's drive-through: ours, else the class's. Typed wins."""
    medians = {(CAR, "green"): 30.5, ("GTD", "green"): 33.0, ("GTD", "yellow"): 21.0}
    feed = race_feed(views={"PITLOSS": lambda scope, flag, what: medians.get((scope, flag))})
    assert gt(model, feed)["pit_loss"] == 30.5
    assert gt(model, feed, loss_green=64)["pit_loss"] == 64
    feed.live[("*", "flag")] = "FullCourseYellow"
    assert gt(model, feed)["pit_loss"] == 21.0  # no yellow stop of ours: the class's


def test_box_now_shows_the_rejoin_position(book, model):
    feed = race_feed(
        views={"PITEXIT": lambda car, cost, field, window: 6 if field == "position" else None}
    )
    assert gt(model, feed, loss_green=60)["rejoin"] == "P6"
    assert gt(model, race_feed())["rejoin"] == ""


def test_yellow_burn_is_measured_when_we_have_yellow_laps(book, model):
    assert gt(model, race_feed())["yellow_burn"] == pytest.approx(0.007)  # 35% guess
    feed = race_feed()
    feed.stats[(CAR, "energy_lap", "mean:yellow")] = 0.6
    assert gt(model, feed)["yellow_burn"] == pytest.approx(0.006)


def test_laps_to_average_is_the_strategists_choice(book):
    ws = book.wb["GT"]
    burn_and_pace = [
        c.value
        for row in ws.iter_rows()
        for c in row
        if isinstance(c.value, str) and "_xll.PW.Stat(" in c.value
    ]
    assert burn_and_pace and all("gt_window" in f for f in burn_and_pace)


def test_yellow_table_nets_off_yellow_burn(book, model):
    book_ws = book.wb["GT"]
    h, i, j = race.at("H"), race.at("I"), race.at("J")
    top = row_of_in(book_ws, h, "FCY laps") + 1
    values = model.calc(race_feed())
    rows = {
        values.get(f"GT!{h}{r}"): (values.get(f"GT!{i}{r}"), values.get(f"GT!{j}{r}"))
        for r in range(top, top + 6)
    }
    # yellow burn = 35% of 2.0% = 0.7% a lap (no yellow laps this stint)
    assert rows[1] == (36, 49)  # (74.2 - 0.7) / 2.0 = 36.75
    assert rows[6] == (35, 53)  # (74.2 - 4.2) / 2.0 = 35


def row_of_in(ws, column: str, text: str) -> int:
    for (c,) in ws.iter_rows(min_col=ws[f"{column}1"].column, max_col=ws[f"{column}1"].column):
        if c.value == text:
            return c.row
    raise KeyError(text)


def test_stub_returns_na_for_unknown_values():
    assert Feed().functions()["PWLIVE"]("1", "x") is NA


# ---- R1: mileage spread -----------------------------------------------------------------


def row_of(ws, label) -> int:
    """Row number of the first cell in column A holding `label`."""
    for row in ws.iter_rows(max_col=1):
        if row[0].value == label:
            return row[0].row
    raise KeyError(label)


def spread(book, model, tab: str, feed: Feed, **inputs) -> dict[float, dict[str, object]]:
    """Save % -> {per lap, laps, pit by, time} from the tab's save table."""
    ws = book.wb[tab]
    at = cells_by_label(ws)
    top = row_of(ws, "Energy Δ") + 1
    values = model.calc(feed, cells={f"{tab}!{at[k]}": v for k, v in inputs.items()})
    cols = (("per lap", "B"), ("laps", "C"), ("pit by", "D"), ("time", "E"))
    if tab == "GT":
        cols = tuple(
            (k, race.at(c))
            for k, c in zip(("per lap", "laps", "pit by", "time"), "BCEF", strict=True)
        )
    out = {}
    for r in range(top, top + 13):
        m = ws[f"A{r}"].value
        out[m] = {key: values.get(f"{tab}!{col}{r}") for key, col in cols}
    return out


def test_spread_has_thirteen_steps_from_minus_to_plus_15(book):
    ws = book.wb["GT"]
    top = row_of(ws, "Energy Δ") + 1
    steps = [ws[f"A{r}"].value for r in range(top, top + 13)]
    assert steps == pytest.approx([i * 0.025 for i in range(-6, 7)])


def test_gt_spread_from_live_energy(book, model):
    s = spread(book, model, "GT", race_feed())
    assert s[0]["laps"] == 37  # same as "Laps we can still run"
    assert s[-0.15]["laps"] == 43  # 74.2 / (2.0 x 0.85) = 43.6
    assert s[0.15]["laps"] == 32  # 74.2 / (2.0 x 1.15) = 32.3
    assert s[-0.15]["per lap"] == pytest.approx(0.017)
    assert s[-0.15]["pit by"] == 55
    assert s[0.15]["time"] == pytest.approx(32 * 90 / 86400)


def test_gt_spread_blank_when_feed_down(book, model):
    s = spread(book, model, "GT", race_feed(online=False))
    assert all(v == "" for row in s.values() for v in row.values())


def test_gs_spread_from_typed_fuel(book, model):
    """The requirement's own example: 10 left at 1 a lap -> 8 / 10 / 11 laps."""
    feed = Feed(
        live={("95", "lap"): "20"},
        stats={("95", "last_lap_s", "mean"): 100.0},
    )
    s = spread(book, model, "GS", feed, **{"Fuel left": 10, "Fuel per lap": 1})
    assert (s[0.15]["laps"], s[0]["laps"], s[-0.15]["laps"]) == (8, 10, 11)
    assert s[-0.15]["pit by"] == 31
    assert s[0]["time"] == pytest.approx(10 * 100 / 86400)


def test_gs_spread_blank_until_fuel_is_typed(book, model):
    s = spread(book, model, "GS", Feed(live={("95", "lap"): "20"}))
    assert all(row["laps"] == "" for row in s.values())


# ---- R2: rivals in class ----------------------------------------------------------------


def rival_feed() -> Feed:
    """GTD: car 57 leads (40% left, 2.0%/lap, 1:32 pace, lap 30); we (96) are P2."""
    feed = race_feed()
    feed.classes = {("GTD", 1): "57", ("GTD", 2): CAR}
    feed.live |= {
        ("57", "lap"): "30",
        ("57", "energy_stint_start"): "100",
        ("57", "energy_used_stint"): "60",
    }
    feed.stats |= {("57", "energy_lap", "mean"): 2.0, ("57", "last_lap_s", "mean"): 92.0}
    return feed


def rival_row(book, values, pos: str) -> dict[str, object]:
    """One row of the rivals block by its Pos label ("P1", "P2", ...): the visible columns
    by key, the 28 strip cells under "laps", and the hidden "opens" lap."""
    ws = book.wb["GT"]
    r = row_of_in(ws, race.STRIP["pos"][0], pos)
    out = {
        key: values.get(f"GT!{first}{r}") for key, (first, _) in race.STRIP.items() if key != "laps"
    }
    first_lap = race.STRIP["laps"][0]
    out["laps"] = [values.get(f"GT!{race.col(first_lap, k)}{r}") for k in range(race.STRIP_LAPS)]
    helper = race.col(race.HELPER_START, race.HELPERS.index("open"))
    lap = race.col(race.HELPER_START, race.HELPERS.index("lap"))
    opens, now = values.get(f"GT!{helper}{r}"), values.get(f"GT!{lap}{r}")
    stops = values.get(f"GT!{race.col(race.HELPER_START, race.HELPERS.index('stops'))}{r}")
    out["opens"] = now + opens if isinstance(opens, (int, float)) and stops else ""
    return out


def test_rivals_lap_and_time_with_range(book, model):
    values = model.calc(rival_feed())
    p1 = rival_row(book, values, "P1")
    assert (p1["car"], p1["pit_by"]) == ("57", 50)  # lap 30 + 20 laps
    assert p1["left"] == pytest.approx(0.40)
    assert p1["range"] == "(47–53)"  # 17 / 23 laps at 15% more / less burn
    assert p1["runs"] == pytest.approx(20 * 92 / 86400)
    assert p1["extra"] == "−5%"  # 1 - 40 / (21 laps x 2.0) = 4.8%
    p2 = rival_row(book, values, "P2")
    assert p2["car"] == CAR and p2["pit_by"] == 49  # our own car, in its place, agrees
    assert all(
        v == "" for k, v in rival_row(book, values, "P3").items() if k not in ("pos", "laps")
    )


def test_rival_without_energy_data_stays_blank(book, model):
    feed = rival_feed()
    del feed.live[("57", "energy_used_stint")]
    p1 = rival_row(book, model.calc(feed), "P1")
    assert p1["car"] == "57"
    assert all(p1[k] == "" for k in ("left", "pit_by", "range", "runs", "extra")), p1
    assert set(p1["laps"]) == {""}


def test_ladder_shows_stops_per_mileage(book, model):
    ws = book.wb["GT"]
    top = row_of(ws, "Energy Δ") + 1
    values = model.calc(race_feed())
    g = race.at("G")
    stops = {ws[f"A{r}"].value: values.get(f"GT!{g}{r}") for r in range(top, top + 13)}
    assert stops[0] == 1
    assert stops[-0.05] == 1  # 39 laps in the tank
    assert stops[-0.075] == 0  # 40 laps in the tank: the smallest save that drops the stop


# ---- pit-window strips ------------------------------------------------------------------


def test_strips_colour_each_car_by_its_window(book, model):
    values = model.calc(rival_feed())
    us = rival_row(book, values, "P2")
    assert (us["opens"], us["pit_by"]) == (12, 49)
    assert set(us["laps"]) == {1}  # window open for the whole 28 laps, empty after lap 49
    assert us["extra"] == "−3%"  # 1 - 74.2 / (38 laps x 2.0) = 2.4%
    p1 = rival_row(book, values, "P1")
    assert (p1["opens"], p1["pit_by"]) == (30, 50)
    laps = p1["laps"]
    assert laps[:17] == [1] * 17 and laps[17:20] == [2] * 3 and laps[20:] == [3] * 8


def test_strips_blank_when_feed_down(book, model):
    feed = rival_feed()
    feed.online = False
    values = model.calc(feed)
    us = rival_row(book, values, "P2")
    assert set(us["laps"]) == {""} and us["pit_by"] == "" and us["range"] == ""
