"""The GT tab as one race screen: tiles, energy, a caution card and pit-window strips.

Layout (columns are a fixed grid, so blocks sit side by side):

    A-L   tiles across the top; the energy card (A-G) beside the caution card (H-L);
          inputs and track-book values; then the rival detail table (R2)
    N-AS  pit-window strips: us, then every car in our class, 28 laps ahead
    AU-   hidden helper columns for the strips

Energy is % of tank from HH for now (WinDarab MJ later: the same cells, a finer source).
Every value the other blocks use has a defined name (gt_left, gt_burn, gt_stops, ...), so
formulas never depend on where a block sits. Inputs are blue, like everywhere else.
"""

from __future__ import annotations

from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

from . import sections as s
from .sheet import (
    BAD_TXT,
    BODY,
    BOLD,
    FACE,
    GREY,
    INPUT,
    INPUT_LINE,
    INT,
    LAPTIME,
    LEFT,
    OK_TXT,
    PCT,
    PCT2,
    RIGHT,
    SIGNED_PCT,
    TEXT,
    TIME,
    WARN_TXT,
    Tab,
    guarded,
    live,
    stat,
)

WINDOW = s.WINDOW

BIG = Font(name=FACE, size=16, bold=True)
MID = Font(name=FACE, size=12, bold=True)
SMALL = Font(name=FACE, size=8, color="808080")


def fill(rgb: str) -> PatternFill:
    return PatternFill("solid", start_color=rgb, end_color=rgb)


TILE = fill("F2F2F2")
GREEN_TILE, YELLOW_TILE, RED_TILE = fill("C6EFCE"), fill("FFEB9C"), fill("FFC7CE")
SAVE_ROW = fill("E2EFDA")
# strip cell states: 0 too early, 1 window open, 2 last 3 laps, 3 out of energy, 4 race over
STRIP_FILLS = {0: "D9D9D9", 1: "70AD47", 2: "FFC000", 3: "C00000", 4: "FFFFFF"}
NOW_EDGE = Border(left=Side(style="medium", color="000000"))
RULE = Border(bottom=Side(style="thin", color="000000"))

SECONDS = '0.0"s"'
MJ = '0" MJ"'

STRIP_LAPS = 28
STRIP_RIVALS = 15
LEFT_COLS = "ABCDEFGHIJKL"
STRIP = {  # strip block columns
    "pos": "N",
    "car": "O",
    "first": "P",  # 28 lap cells P..AQ
    "opens": "AR",
    "pit_by": "AS",
}
HELPERS = ["lap", "left", "burn", "pace", "laps_to_go", "laps", "full", "stops", "open"]
HELPER_START = "AU"


# ---- placement helpers -------------------------------------------------------------------


def col(letter: str, offset: int) -> str:
    return get_column_letter(column_index_from_string(letter) + offset)


def put(
    tab: Tab,
    ref: str,
    value,
    fmt: str = "General",
    font: Font = BODY,
    *,
    to: str | None = None,
    name: str | None = None,
    is_input: bool = False,
    fill_: PatternFill | None = None,
    align=RIGHT,
) -> str:
    """Write one cell (optionally merged across to `to`), name it, style it. Returns `ref`."""
    ws = tab.ws
    c = ws[ref]
    c.value, c.number_format, c.alignment = value, fmt, align
    c.font = INPUT if is_input else font
    if is_input:
        c.border = INPUT_LINE
    if to:
        ws.merge_cells(f"{ref}:{to}")
    if fill_:
        last = to or ref
        for row in ws[f"{ref}:{last}"]:
            for cell in row:
                cell.fill = fill_
    if name:
        letters = "".join(ch for ch in ref if ch.isalpha())
        tab.book.define(tab.name(name), tab.title, f"${letters}${ref[len(letters) :]}")
    return ref


def label(tab: Tab, ref: str, text: str, to: str | None = None, font: Font = BODY) -> None:
    put(tab, ref, text, font=font, to=to, align=LEFT)


def heading(tab: Tab, row: int, first: str, last: str, text: str, note: str = "") -> None:
    for i in range(column_index_from_string(first), column_index_from_string(last) + 1):
        tab.ws[f"{get_column_letter(i)}{row}"].border = RULE
    label(tab, f"{first}{row}", text, font=BOLD)
    if note:
        put(tab, f"{last}{row}", note, font=SMALL)


def ok(*names: str) -> str:
    return "AND(" + ",".join(f"ISNUMBER({n})" for n in names) + ")"


def whole_laps(fuel: str, burn: str) -> str:
    return f"ROUNDDOWN({fuel}/{burn}+1E-9,0)"


# ---- blocks ------------------------------------------------------------------------------


def columns(tab: Tab) -> None:
    ws = tab.ws
    for letter in LEFT_COLS:
        ws.column_dimensions[letter].width = 10
    ws.column_dimensions["M"].width = 3
    ws.column_dimensions[STRIP["pos"]].width = 5
    ws.column_dimensions[STRIP["car"]].width = 6
    for k in range(STRIP_LAPS):
        ws.column_dimensions[col(STRIP["first"], k)].width = 2.4
    ws.column_dimensions[STRIP["opens"]].width = 7
    ws.column_dimensions[STRIP["pit_by"]].width = 7
    for i, _ in enumerate(HELPERS):
        ws.column_dimensions[col(HELPER_START, i)].hidden = True


def inputs(tab: Tab, top: int) -> None:
    """Typed values. Left: the strategist's own. Right: car and track numbers that the
    track book (history) will fill in later; typed by hand for now."""
    heading(tab, top, "A", "E", "Your inputs")
    heading(tab, top, "G", "L", "Car and track", "track book later")
    mine = [
        ("Our car #", "96", TEXT, "car"),
        ("Burn/lap: starting estimate", None, PCT2, "burn_start"),
        ("Burn/lap: override", None, PCT2, "burn_override"),
        ("Reserve at the stop", 0, PCT, "reserve"),
        ("Lap time cost per 1% saved", None, SECONDS, "save_cost"),
    ]
    track = [
        ("Yellow burn vs green", 0.35, "0%", "yellow_ratio"),
        ("Tank energy (BoP, 2026 Rolex)", 886, MJ, "tank_mj"),
        ("Refuel rate (BoP, 2026 Rolex)", 22.15, '0.000" MJ/s"', "refuel_rate"),
        ("Tyre change", None, SECONDS, "tyre_time"),
        ("Pit loss, green", None, SECONDS, "loss_green"),
        ("Pit loss, yellow", None, SECONDS, "loss_yellow"),
    ]
    for i, (text, value, fmt, name) in enumerate(mine):
        r = top + 1 + i
        label(tab, f"A{r}", text, to=f"D{r}")
        put(tab, f"E{r}", value, fmt, name=name, is_input=True)
    for i, (text, value, fmt, name) in enumerate(track):
        r = top + 1 + i
        label(tab, f"G{r}", text, to=f"J{r}")
        put(tab, f"K{r}", value, fmt, name=name, is_input=True, to=f"L{r}")


def tiles(tab: Tab) -> None:
    """Row 3-4: the six numbers that matter most, big."""
    n, car = tab.name, tab.car
    remaining = live('"*"', "time_remaining")
    race_left = guarded(
        f'IF(ISERROR(FIND(":",{remaining})),{remaining}/86400,TIMEVALUE({remaining}))'
    )
    race_laps = (
        f'IF({ok(n("race_left"), n("pace"))},ROUNDUP({n("race_left")}/{n("pace")}-1E-9,0),"")'
    )
    stops = (
        f"IF({ok(n('race_laps'), n('laps_to_pit'), n('full_stint'))},"
        f"IF({n('race_laps')}<={n('laps_to_pit')},0,"
        f'ROUNDUP(({n("race_laps")}-{n("laps_to_pit")})/{n("full_stint")},0)),"")'
    )
    items = [
        ("Time left", race_left, TIME, "race_left"),
        ("Flag", guarded(live('"*"', "flag")), "General", "flag"),
        ("Laps to go", f'=IFERROR({race_laps},"")', INT, "race_laps"),
        ("Stops to finish", f'=IFERROR({stops},"")', INT, "stops"),
        ("Class position", guarded(f'"P"&{live(car, "class_position")}'), TEXT, "class_pos"),
        ("Lap", guarded(f"1*{live(car, 'lap')}"), INT, "lap"),
    ]
    for i, (text, formula, fmt, name) in enumerate(items):
        a, b = LEFT_COLS[2 * i], LEFT_COLS[2 * i + 1]
        put(tab, f"{a}3", text, font=GREY, to=f"{b}3", fill_=TILE, align=LEFT)
        put(tab, f"{a}4", formula, fmt, BIG, to=f"{b}4", name=name, fill_=TILE, align=LEFT)
    for word, colour in (("Yellow", YELLOW_TILE), ("Red", RED_TILE), ("Green", GREEN_TILE)):
        tab.ws.conditional_formatting.add(
            "C3:D4", FormulaRule(formula=[f'ISNUMBER(SEARCH("{word}",$C$4))'], fill=colour)
        )
    put(
        tab,
        "A5",
        "Laps to go: time left ÷ our green pace, ±1 (the flag falls when the overall leader "
        "crosses after time expires; we finish on our next crossing)",
        font=SMALL,
        align=LEFT,
    )


def energy_card(tab: Tab, top: int) -> int:
    """Energy now, and the R1 mileage ladder with stops to the finish (R6) per row."""
    n, car = tab.name, tab.car
    heading(tab, top, "A", "G", "Energy (% of tank)")
    green_mean = f"{stat(car, 'energy_lap', 'mean', WINDOW, green_only=True)}/100"
    green_count = f'IFERROR({stat(car, "energy_lap", "count", WINDOW, green_only=True)},"")'
    burn = (
        f"=IF(ISNUMBER({n('burn_override')}),{n('burn_override')},"
        f"IFERROR({green_mean},"
        f'IF(ISNUMBER({n("burn_start")}),{n("burn_start")},"")))'
    )
    usable = f"MAX(0,{n('left')}-{n('reserve')})"
    laps_to_pit = (
        f'IF({ok(n("left"), n("burn"))},IF({n("burn")}>0,{whole_laps(usable, n("burn"))},""),"")'
    )
    full = f'IF({ok(n("burn"))},ROUNDDOWN((1-{n("reserve")})/{n("burn")}+1E-9,0),"")'
    now = [
        (
            "In tank",
            guarded(f"({live(car, 'energy_stint_start')}-{live(car, 'energy_used_stint')})/100"),
            PCT,
            "left",
        ),
        ("Burn/lap", burn, PCT2, "burn"),
        (
            "Green pace",
            guarded(f"{stat(car, 'last_lap_s', 'mean', WINDOW, green_only=True)}/86400"),
            LAPTIME,
            "pace",
        ),
        ("Laps left", f'=IFERROR({laps_to_pit},"")', INT, "laps_to_pit"),
        ("Pit by lap", guarded(f"{n('lap')}+{n('laps_to_pit')}"), INT, "pit_by"),
        ("Run time", guarded(f"{n('laps_to_pit')}*{n('pace')}"), TIME, "run_time"),
        ("Full tank", f'=IFERROR({full},"")', '0" laps"', "full_stint"),
    ]
    for i, (text, formula, fmt, name) in enumerate(now):
        c = LEFT_COLS[i]
        put(tab, f"{c}{top + 1}", text, font=GREY, fill_=TILE)
        put(tab, f"{c}{top + 2}", formula, fmt, MID, name=name, fill_=TILE)
    note = (
        f'=IF(ISNUMBER({n("burn_override")}),"Burn: your override",'
        f'IF(ISNUMBER(IFERROR({green_mean},"")),'
        f'"Burn: average of last "&{green_count}&" green laps",'
        f'IF(ISNUMBER({n("burn_start")}),"Burn: your starting estimate (no green lap yet)",'
        '"Burn: type a starting estimate below")))'
    )
    put(tab, f"A{top + 3}", note, font=SMALL, align=LEFT, name="burn_note")

    r0 = top + 5
    heads = ["Mileage", "Burn/lap", "Laps", "Pit by", "Time", "Stops left", "Cost/lap"]
    for i, h in enumerate(heads):
        put(tab, f"{LEFT_COLS[i]}{r0}", h, font=BOLD)
    first = r0 + 1
    for j, m in enumerate(s.MILEAGE_STEPS):
        r = first + j
        a = f"A{r}"
        cost = f'IF(AND(ISNUMBER({n("save_cost")}),{a}>0),{n("save_cost")}*{a}*100,"")'
        laps = f'IF({ok(n("left"), n("burn"))},{whole_laps(f"{usable}*(1+{a})", n("burn"))},"")'
        full_m = f"ROUNDDOWN((1-{n('reserve')})*(1+{a})/{n('burn')}+1E-9,0)"
        stops_m = (
            f"IF({ok(n('race_laps'), f'C{r}')},IF({n('race_laps')}<=C{r},0,"
            f'ROUNDUP(({n("race_laps")}-C{r})/{full_m},0)),"")'
        )
        font = BOLD if m == 0 else BODY
        put(tab, a, m, SIGNED_PCT, font)
        put(tab, f"B{r}", f'=IFERROR(IF({ok(n("burn"))},{n("burn")}/(1+{a}),""),"")', PCT2, font)
        put(tab, f"C{r}", f'=IFERROR({laps},"")', INT, font)
        put(tab, f"D{r}", guarded(f"{n('lap')}+C{r}"), INT, font)
        put(tab, f"E{r}", guarded(f"C{r}*({n('pace')}+N({cost})/86400)"), TIME, font)
        put(tab, f"F{r}", f'=IFERROR({stops_m},"")', INT, font)
        put(tab, f"G{r}", f'=IFERROR({cost},"")', SECONDS, font)
    last = first + len(s.MILEAGE_STEPS) - 1
    # the smallest save that removes a stop
    tab.ws.conditional_formatting.add(
        f"A{first}:G{last}",
        FormulaRule(
            formula=[
                f"AND($A{first}>0,ISNUMBER($F{first}),ISNUMBER({n('stops')}),"
                f"$F{first}<{n('stops')},N($F{first - 1})>={n('stops')})"
            ],
            fill=SAVE_ROW,
            font=Font(name=FACE, size=10, bold=True, color="00803C"),
        ),
    )
    put(
        tab,
        f"A{last + 1}",
        "+ mileage = saving. Green row: the smallest save that drops a stop.",
        font=SMALL,
        align=LEFT,
    )
    return last + 2


def caution_card(tab: Tab, top: int) -> None:
    """If we pit this lap: is the window open, what to fill, how long. Then R5: how far we
    can run once the yellow ends, for yellows of 1-6 more laps."""
    n, car = tab.name, tab.car
    heading(tab, top, "H", "L", "If we pit this lap")
    pit_now_stops = f"1+MAX(0,ROUNDUP(({n('race_laps')}-{n('full_stint')})/{n('full_stint')},0))"
    verdict = (
        f'=IFERROR(IF(NOT({ok(n("stops"), n("race_laps"), n("full_stint"))}),"",'
        f'IF({n("stops")}=0,"No stop needed",'
        f'IF({pit_now_stops}<={n("stops")},"Yes: window open","Early: +1 stop"))),"")'
    )
    gap = f"{n('race_laps')}-{n('stops')}*{n('full_stint')}"
    opens = f'=IFERROR(IF({n("stops")}>0,{n("lap")}+MAX(0,{gap}),"—"),"")'
    needed = f"{n('race_laps')}*{n('burn')}+{n('reserve')}-{n('left')}"
    fill_frac = f'=IFERROR(MIN(1-{n("left")},MAX(0,{needed})),"")'
    yellow = live(car, "energy_avg_yellow_lap")
    rows = [
        ("Pit now", verdict, "General", "pit_now", MID),
        ("Window opens, lap", opens, INT, "window_opens", BODY),
        ("Must pit by, lap", f'=IFERROR(1*{n("pit_by")},"")', INT, None, BODY),
        ("Fill to finish (or full)", fill_frac, PCT, "fill", BOLD),
        (
            "Desired MJ (rig)",
            f'=IFERROR(IF(ISNUMBER({n("tank_mj")}),{n("fill")}*{n("tank_mj")},""),"")',
            "0",
            "fill_mj",
            BOLD,
        ),
        (
            "Fuel time",
            f'=IFERROR({n("fill_mj")}/{n("refuel_rate")},"")',
            SECONDS,
            "fuel_time",
            BODY,
        ),
        (
            "Tyres add",
            f'=IFERROR(IF(ISNUMBER({n("tyre_time")}),MAX(0,{n("tyre_time")}-N({n("fuel_time")})),""),"")',
            SECONDS,
            "tyres_add",
            BODY,
        ),
        (
            "Pit loss now",
            f'=IFERROR(IF(ISNUMBER(SEARCH("Yellow",{n("flag")})),'
            f'IF(ISNUMBER({n("loss_yellow")}),{n("loss_yellow")},""),'
            f'IF(ISNUMBER({n("loss_green")}),{n("loss_green")},"")),"")',
            SECONDS,
            "pit_loss",
            BODY,
        ),
        (
            "Yellow burn/lap",
            guarded(
                f"IF({yellow}>0,{yellow}/100,{n('yellow_ratio')}*{n('burn')})",
                f'IFERROR({n("yellow_ratio")}*{n("burn")},"")',
            ),
            PCT2,
            "yellow_burn",
            BODY,
        ),
    ]
    for i, (text, formula, fmt, name, font) in enumerate(rows):
        r = top + 1 + i
        label(tab, f"H{r}", text, to=f"J{r}")
        put(tab, f"K{r}", formula, fmt, font, to=f"L{r}", name=name)
    verdict_cell = f"K{top + 1}"
    tab.ws.conditional_formatting.add(
        verdict_cell,
        FormulaRule(
            formula=[f'LEFT({verdict_cell},3)="Yes"'],
            font=Font(name=FACE, size=12, bold=True, color="00803C"),
        ),
    )
    tab.ws.conditional_formatting.add(
        verdict_cell,
        FormulaRule(
            formula=[f'LEFT({verdict_cell},5)="Early"'],
            font=Font(name=FACE, size=12, bold=True, color="B36B00"),
        ),
    )

    r0 = top + len(rows) + 2
    heading(tab, r0, "H", "L", "If the yellow ends in…", "net of yellow burn")
    for i, h in enumerate(["Laps", "Green laps", "Pit by", "Run time"]):
        put(tab, f"{'HIJK'[i]}{r0 + 1}", h, font=BOLD)
    usable = f"MAX(0,{n('left')}-{n('reserve')}-H{{r}}*{n('yellow_burn')})"
    for k in range(1, 7):
        r = r0 + 1 + k
        put(tab, f"H{r}", k, INT)
        laps = whole_laps(usable.format(r=r), n("burn"))
        green = f'IF({ok(n("left"), n("burn"), n("yellow_burn"))},{laps},"")'
        put(tab, f"I{r}", f'=IFERROR({green},"")', INT)
        put(tab, f"J{r}", guarded(f"{n('lap')}+H{r}+I{r}"), INT)
        put(tab, f"K{r}", guarded(f"I{r}*{n('pace')}"), TIME)


def strips(tab: Tab) -> None:
    """Pit windows for us and every car in our class, one coloured row each, 28 laps ahead.
    Grey: too early to stop without adding a stop. Green: window open. Amber: last 3 laps.
    Red: out of energy. White: race over."""
    n = tab.name
    first_lap = STRIP["first"]
    last_lap = col(first_lap, STRIP_LAPS - 1)
    heading(
        tab,
        2,
        STRIP["pos"],
        STRIP["pit_by"],
        "Pit windows, laps from now",
        "class from rival table",
    )
    hdr = 3
    put(tab, f"{STRIP['pos']}{hdr}", "Pos", font=GREY, align=LEFT)
    put(tab, f"{STRIP['car']}{hdr}", "Car", font=GREY, align=LEFT)
    for k in range(0, STRIP_LAPS, 5):
        put(tab, f"{col(first_lap, k)}{hdr}", "now" if k == 0 else k, font=SMALL, align=LEFT)
    put(tab, f"{STRIP['opens']}{hdr}", "Opens", font=GREY)
    put(tab, f"{STRIP['pit_by']}{hdr}", "Pit by", font=GREY)

    h = {name: col(HELPER_START, i) for i, name in enumerate(HELPERS)}
    rows = [("Us", f"={n('car')}", True)] + [
        (f"P{k}", guarded(f"_xll.PW.ClassCar({n('rival_class')},{k})"), False)
        for k in range(1, STRIP_RIVALS + 1)
    ]
    top = hdr + 1
    for i, (pos, car_formula, us) in enumerate(rows):
        r = top + i
        font = BOLD if us else BODY
        put(tab, f"{STRIP['pos']}{r}", pos, font=font, align=LEFT)
        put(tab, f"{STRIP['car']}{r}", car_formula, TEXT, font, align=LEFT)
        car = f"{STRIP['car']}{r}"
        H = {k: f"${v}{r}" for k, v in h.items()}
        if us:
            helpers = {
                "lap": f'=IFERROR(1*{n("lap")},"")',
                "left": f'=IFERROR(1*{n("left")},"")',
                "burn": f'=IFERROR(1*{n("burn")},"")',
                "pace": f'=IFERROR(1*{n("pace")},"")',
                "laps_to_go": f'=IFERROR(1*{n("race_laps")},"")',
                "laps": f'=IFERROR(1*{n("laps_to_pit")},"")',
                "full": f'=IFERROR(1*{n("full_stint")},"")',
                "stops": f'=IFERROR(1*{n("stops")},"")',
            }
        else:
            helpers = {
                "lap": guarded(f"1*{live(car, 'lap')}"),
                "left": guarded(
                    f"({live(car, 'energy_stint_start')}-{live(car, 'energy_used_stint')})/100"
                ),
                "burn": guarded(f"{stat(car, 'energy_lap', 'mean', WINDOW, green_only=True)}/100"),
                "pace": guarded(
                    f"{stat(car, 'last_lap_s', 'mean', WINDOW, green_only=True)}/86400"
                ),
                "laps_to_go": f'=IFERROR(ROUNDUP({n("race_left")}/{H["pace"]}-1E-9,0),"")',
                "laps": "=IFERROR(" + whole_laps(f"MAX(0,{H['left']})", H["burn"]) + ',"")',
                "full": f'=IFERROR(ROUNDDOWN(1/{H["burn"]}+1E-9,0),"")',
                "stops": (
                    f'=IFERROR(IF(NOT({ok(H["laps_to_go"], H["laps"], H["full"])}),"",'
                    f"IF({H['laps_to_go']}<={H['laps']},0,"
                    f'ROUNDUP(({H["laps_to_go"]}-{H["laps"]})/{H["full"]},0))),"")'
                ),
            }
        helpers["open"] = f'=IFERROR(MAX(0,{H["laps_to_go"]}-{H["stops"]}*{H["full"]}),"")'
        for key, formula in helpers.items():
            put(tab, f"{h[key]}{r}", formula, "General", SMALL)
        for k in range(STRIP_LAPS):
            c = f"{col(first_lap, k)}{r}"
            state = (
                f'=IFERROR(IF(NOT({ok(H["laps"], H["laps_to_go"], H["stops"], H["open"])}),"",'
                f"IF({k}>={H['laps_to_go']},4,IF({k}>={H['laps']},3,IF({k}>={H['laps']}-3,2,"
                f'IF(AND({H["stops"]}>0,{k}+1>={H["open"]}),1,0))))),"")'
            )
            put(tab, c, state, ";;;")
            if k == 0:
                tab.ws[c].border = NOW_EDGE
        put(
            tab,
            f"{STRIP['opens']}{r}",
            f'=IFERROR(IF(NOT({ok(H["stops"], H["lap"])}),"",'
            f'IF({H["stops"]}>0,{H["lap"]}+{H["open"]},"no stop")),"")',
            INT,
            font,
        )
        put(tab, f"{STRIP['pit_by']}{r}", f'=IFERROR({H["lap"]}+{H["laps"]},"")', INT, font)
    last = top + len(rows) - 1
    cells = f"{first_lap}{top}:{last_lap}{last}"
    for value, rgb in STRIP_FILLS.items():
        tab.ws.conditional_formatting.add(
            cells, CellIsRule(operator="equal", formula=[str(value)], fill=fill(rgb))
        )
    # our own car in the class list: bold
    tab.ws.conditional_formatting.add(
        f"{STRIP['pos']}{top + 1}:{STRIP['pit_by']}{last}",
        FormulaRule(formula=[f"${STRIP['car']}{top + 1}={n('car')}"], font=BOLD),
    )
    legend = last + 2
    for i, (text, rgb) in enumerate(
        (("too early", "D9D9D9"), ("open", "70AD47"), ("last 3", "FFC000"), ("empty", "C00000"))
    ):
        c = col(first_lap, i * 7)
        tab.ws[c + str(legend)].fill = fill(rgb)
        put(tab, f"{col(c, 1)}{legend}", text, font=SMALL, align=LEFT)
    put(
        tab,
        f"{STRIP['pos']}{legend + 1}",
        "Open = stopping now adds no stop to the finish. Rivals: their own green burn and "
        "pace from HH, no reserve.",
        font=SMALL,
        align=LEFT,
    )


def header(tab: Tab) -> None:
    """Title, feed status and age. Status sits in C1 so the title has room to spill."""
    put(tab, "A1", f"Pitwall — {tab.title}", font=Font(name=FACE, size=12, bold=True), align=LEFT)
    tab.ws["C1"].value = guarded("_xll.PW.Status()", '"OFFLINE"')
    tab.ws["C1"].font = BOLD
    tab.colour_text("C1", (("LIVE", OK_TXT), ("STALE", WARN_TXT), ("OFFLINE", BAD_TXT)))
    tab.ws["D1"].value = (
        '=IFERROR("updated "&TEXT(_xll.PW.Age(),"0")&" s ago · blue = your input",'
        '"blue = your input · blank = feed down")'
    )
    tab.ws["D1"].font = GREY


def board(tab: Tab) -> None:
    """The whole GT tab."""
    header(tab)
    columns(tab)
    tiles(tab)
    energy_top = 7
    below = energy_card(tab, energy_top)
    caution_card(tab, energy_top)
    inputs(tab, below + 1)
    strips(tab)
    tab.row = below + 9
    s.rivals(tab)
