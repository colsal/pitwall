"""The race workbook: structure rules, the committed file, and the numbers it calculates."""

from __future__ import annotations

import re

import pytest
from openpyxl import load_workbook

from pitwall_workbook.build import OUT, TABS, build
from tests.workbook.calc import NA, Feed, calculate


@pytest.fixture
def book():
    return build()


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
        assert re.fullmatch(r"\$[A-Z]+\$\d+", cell), name
    for sheet, cell, f in all_formulas(book.wb):
        without_strings = re.sub(r'"[^"]*"', "", f)
        for used in re.findall(r"\b((?:gt|gs|cfg)_\w+)\b", without_strings):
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


def gt(book, feed: Feed, tmp_path, **inputs) -> dict[str, object]:
    """Calculate the GT tab with `inputs` typed into the labelled input cells."""
    ws = book.wb["GT"]
    at = cells_by_label(ws)
    for label, value in inputs.items():
        ws[at[label]] = value
    values = calculate(book.wb, feed, tmp_path)
    return {label: values.get(f"GT!{addr}") for label, addr in at.items()} | {
        "status": values.get("GT!B1"),
        "per lap note": values.get(f"GT!C{at['Per lap'][1:]}"),
    }


def test_live_green_average_drives_laps_and_time(book, tmp_path):
    v = gt(book, race_feed(), tmp_path)
    assert v["Left"] == pytest.approx(0.742)
    assert v["Per lap"] == pytest.approx(0.02)
    assert v["per lap note"] == "live: average of last 4 green laps"
    assert v["Laps we can still run"] == 37  # 74.2 / 2.0 = 37.1, rounded down
    assert v["Pit by lap"] == 49
    assert v["Time we can still run"] == pytest.approx(37 * 90 / 86400)
    assert v["Laps since last pit stop"] == 12
    assert v["Time remaining"] == pytest.approx(1 / 24)
    assert v["status"] == "LIVE"


def test_starting_estimate_until_the_first_green_lap(book, tmp_path):
    feed = race_feed()
    del feed.stats[(CAR, "energy_lap", "mean")]  # no green lap yet -> #N/A
    feed.stats[(CAR, "energy_lap", "count")] = 0
    v = gt(book, feed, tmp_path, **{"Energy per lap — starting estimate": 0.021})
    assert v["Per lap"] == pytest.approx(0.021)
    assert v["per lap note"] == "your starting estimate (no green lap yet)"
    assert v["Laps we can still run"] == 35  # 74.2 / 2.1 = 35.3


def test_override_beats_live(book, tmp_path):
    v = gt(book, race_feed(), tmp_path, **{"Energy per lap — override": 0.025})
    assert v["Per lap"] == pytest.approx(0.025)
    assert v["per lap note"] == "your override"
    assert v["Laps we can still run"] == 29  # 74.2 / 2.5 = 29.7


def test_reserve_is_held_back(book, tmp_path):
    v = gt(book, race_feed(), tmp_path, **{"Reserve at the stop": 0.05})
    assert v["Laps we can still run"] == 34  # (74.2 - 5) / 2.0 = 34.6


def test_nothing_to_go_on_leaves_the_stop_blank(book, tmp_path):
    feed = race_feed()
    del feed.stats[(CAR, "energy_lap", "mean")]
    v = gt(book, feed, tmp_path)
    assert v["Per lap"] == ""
    assert v["per lap note"] == "type a starting estimate above"
    assert v["Laps we can still run"] == ""
    assert v["Pit by lap"] == ""


def test_clock_text_time_remaining(book, tmp_path):
    feed = race_feed()
    feed.live[("*", "time_remaining")] = "01:30:00"
    assert gt(book, feed, tmp_path)["Time remaining"] == pytest.approx(1.5 / 24)


def test_feed_down_blanks_everything_live(book, tmp_path):
    v = gt(book, race_feed(online=False), tmp_path)
    assert v["status"] == "OFFLINE"
    for label in ("Lap", "Left", "Laps we can still run", "Time remaining", "Flag"):
        assert v[label] == "", label
    assert v["Our car #"] == "96"  # inputs stay


def test_stub_returns_na_for_unknown_values():
    assert Feed().functions()["PWLIVE"]("1", "x") is NA


# ---- R1: mileage spread -----------------------------------------------------------------


def row_of(ws, label) -> int:
    """Row number of the first cell in column A holding `label`."""
    for row in ws.iter_rows(max_col=1):
        if row[0].value == label:
            return row[0].row
    raise KeyError(label)


def spread(book, tab: str, feed: Feed, tmp_path, **inputs) -> dict[float, dict[str, object]]:
    """Mileage change -> {per lap, laps, pit by, time} from the tab's spread table."""
    ws = book.wb[tab]
    at = cells_by_label(ws)
    for label, value in inputs.items():
        ws[at[label]] = value
    top = row_of(ws, "Mileage") + 1
    values = calculate(book.wb, feed, tmp_path)
    out = {}
    for r in range(top, top + 13):
        m = ws[f"A{r}"].value
        out[m] = {
            key: values.get(f"{tab}!{col}{r}")
            for key, col in (("per lap", "B"), ("laps", "C"), ("pit by", "D"), ("time", "E"))
        }
    return out


def test_spread_has_thirteen_steps_from_minus_to_plus_15(book):
    ws = book.wb["GT"]
    top = row_of(ws, "Mileage") + 1
    steps = [ws[f"A{r}"].value for r in range(top, top + 13)]
    assert steps == pytest.approx([i * 0.025 for i in range(-6, 7)])


def test_gt_spread_from_live_energy(book, tmp_path):
    s = spread(book, "GT", race_feed(), tmp_path)
    assert s[0]["laps"] == 37  # same as "Laps we can still run"
    assert s[0.15]["laps"] == 42  # 74.2 x 1.15 / 2.0 = 42.7
    assert s[-0.15]["laps"] == 31  # 74.2 x 0.85 / 2.0 = 31.5
    assert s[0.15]["per lap"] == pytest.approx(0.02 / 1.15)
    assert s[0.15]["pit by"] == 54
    assert s[-0.15]["time"] == pytest.approx(31 * 90 / 86400)


def test_gt_spread_blank_when_feed_down(book, tmp_path):
    s = spread(book, "GT", race_feed(online=False), tmp_path)
    assert all(v == "" for row in s.values() for v in row.values())


def test_gs_spread_from_typed_fuel(book, tmp_path):
    """The requirement's own example: 10 left at 1 a lap -> 8 / 10 / 11 laps."""
    feed = Feed(
        live={("95", "lap"): "20"},
        stats={("95", "last_lap_s", "mean"): 100.0},
    )
    s = spread(book, "GS", feed, tmp_path, **{"Fuel left": 10, "Fuel per lap": 1})
    assert (s[-0.15]["laps"], s[0]["laps"], s[0.15]["laps"]) == (8, 10, 11)
    assert s[0.15]["pit by"] == 31
    assert s[0]["time"] == pytest.approx(10 * 100 / 86400)


def test_gs_spread_blank_until_fuel_is_typed(book, tmp_path):
    s = spread(book, "GS", Feed(live={("95", "lap"): "20"}), tmp_path)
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


def rival_rows(book, feed: Feed, tmp_path) -> list[list[object]]:
    ws = book.wb["GT"]
    top = row_of(ws, "P1")
    values = calculate(book.wb, feed, tmp_path)
    return [[values.get(f"GT!{c}{r}") for c in "ABCDEFGHIJKLM"] for r in range(top, top + 3)]


def test_rivals_lap_and_time_with_range(book, tmp_path):
    p1, p2, p3 = rival_rows(book, rival_feed(), tmp_path)
    place, car, lap, left, burn, pace, lap_minus, lap_now, lap_plus, *times, plus_one = p1
    assert (place, car, lap) == ("P1", "57", 30)
    assert left == pytest.approx(0.40)
    assert burn == pytest.approx(0.02)
    assert (lap_minus, lap_now, lap_plus) == (47, 50, 53)  # 17 / 20 / 23 laps
    assert times == pytest.approx([17 * 92 / 86400, 20 * 92 / 86400, 23 * 92 / 86400])
    assert plus_one == pytest.approx(0.05)  # 21 laps x 2.0 / 40 - 1
    assert p2[1] == CAR and p2[7] == 49  # our row agrees with "Pit by lap"
    assert all(v == "" for v in p3[1:])  # nobody at P3


def test_rival_without_energy_data_stays_blank(book, tmp_path):
    feed = rival_feed()
    del feed.live[("57", "energy_used_stint")]
    p1 = rival_rows(book, feed, tmp_path)[0]
    assert p1[1] == "57" and p1[2] == 30
    assert all(v == "" for v in p1[3:4] + p1[6:]), p1
