"""The GT tab as one race screen, sized for half of a 1920-pixel screen.

Every block answers one question, answer first and big, detail small underneath:

    rows 1-5   title, feed status and six tiles; frozen, so they stay on screen
    energy     when must we pit? (energy bar, burn, pace)   | pit now? fill, MJ, times
    save       what if we save? (R1 mileage table)           | if the yellow ends in... (R5)
    rivals     every car in our class (R2): energy left, the lap and time it can run to
               with a range, the save that buys it one more lap, and a 28-lap pit-window strip
    inputs     the strategist's own values; car and track values (track book later)

The grid is 48 narrow columns (A-AV, 18 px each, 864 px in all). The cards use twelve
"card columns", A-L, four narrow columns each: `at("C")` is card column C's first narrow
column. The strips get one narrow column per lap. Hidden helper columns sit from AX on.

Energy is % of tank from HH for now (WinDarab MJ later: the same cells, a finer source).
Every value other blocks use has a defined name (gt_left, gt_burn, gt_stops, ...), so
formulas never depend on where a block sits. Inputs are blue, like everywhere else.
"""

from __future__ import annotations

from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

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

EASY_EXTRA_LAP = 0.03  # orange: a car needs to save at most this for one more lap
YELLOW_SHARE = 0.35  # yellow burn ÷ green burn, until a yellow lap is measured

BIG = Font(name=FACE, size=16, bold=True)
MID = Font(name=FACE, size=12, bold=True)
SMALL = Font(name=FACE, size=8, color="808080")


def fill(rgb: str) -> PatternFill:
    return PatternFill("solid", start_color=rgb, end_color=rgb)


TILE = fill("F2F2F2")
GREEN_TILE, YELLOW_TILE, RED_TILE = fill("C6EFCE"), fill("FFEB9C"), fill("FFC7CE")
SAVE_ROW = fill("E2EFDA")
INPUT_BOX = fill("DDEBF7")  # every cell the strategist types in
# strip cell states: 0 too early, 1 window open, 2 last 3 laps, 3 out of energy, 4 race over
STRIP_FILLS = {0: "D9D9D9", 1: "70AD47", 2: "FFC000", 3: "C00000", 4: "FFFFFF"}
NOW_EDGE = Border(left=Side(style="medium", color="000000"))
RULE = Border(bottom=Side(style="thin", color="000000"))

SECONDS = '0.0"s"'
MJ = '0" MJ"'

# ---- the grid ----------------------------------------------------------------------------

GRID = 48  # narrow columns, A-AV
NARROW = 2.57  # column width: 18 px at 100% zoom (Excel draws about 7 px a unit)
CARDS = "ABCDEFGHIJKL"  # card columns, four narrow columns each
UNIT = GRID // len(CARDS)


def narrow(i: int) -> str:
    """Narrow column `i`, counting from 0."""
    return get_column_letter(i + 1)


def at(card: str) -> str:
    """First narrow column of card column `card`."""
    return narrow(CARDS.index(card) * UNIT)


def end(card: str) -> str:
    """Last narrow column of card column `card`."""
    return narrow(CARDS.index(card) * UNIT + UNIT - 1)


def col(letter: str, offset: int) -> str:
    return get_column_letter(column_index_from_string(letter) + offset)


LAST = narrow(GRID - 1)
STRIP_LAPS = 28
RIVAL_ROWS = 25  # class places listed; empty places stay blank
# the rivals block, left to right: (key, narrow columns wide)
STRIP_SPANS = [
    ("pos", 2),
    ("car", 2),
    ("left", 3),
    ("pit_by", 2),
    ("range", 3),
    ("runs", 3),
    ("extra", 5),
    ("laps", STRIP_LAPS),
]
STRIP: dict[str, tuple[str, str]] = {}  # key -> (first, last) narrow column
_i = 0
for _key, _w in STRIP_SPANS:
    STRIP[_key] = (narrow(_i), narrow(_i + _w - 1))
    _i += _w
assert _i == GRID
HELPERS = [
    "lap",
    "left",
    "usable",
    "burn",
    "pace",
    "laps_to_go",
    "laps",
    "full",
    "stops",
    "open",
    "lo",
    "hi",
    "need",
]
HELPER_START = "AX"
SAVE_HELPER = col(HELPER_START, len(HELPERS) + 1)  # ladder: mileage of rows that drop a stop


# ---- placement helpers -------------------------------------------------------------------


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
        fill_ = fill_ or INPUT_BOX
    if to and to != ref:
        ws.merge_cells(f"{ref}:{to}")
    if fill_:
        for row in ws[f"{ref}:{to or ref}"]:
            for cell in row:
                cell.fill = fill_
    if name:
        letters = "".join(ch for ch in ref if ch.isalpha())
        tab.book.define(tab.name(name), tab.title, f"${letters}${ref[len(letters) :]}")
    return ref


def box(
    tab: Tab,
    card: str,
    row: int,
    value,
    fmt: str = "General",
    font: Font = BODY,
    *,
    to: str | None = None,
    **kw,
) -> str:
    """put() in card columns: from card column `card` across to card column `to`."""
    return put(tab, f"{at(card)}{row}", value, fmt, font, to=f"{end(to or card)}{row}", **kw)


def label(tab: Tab, card: str, row: int, text: str, to: str | None = None) -> None:
    box(tab, card, row, text, font=GREY, to=to, align=LEFT)


def heading(tab: Tab, row: int, first: str, last: str, text: str, note: str = "") -> None:
    """Section title with a rule under it, from card column `first` to `last`."""
    for i in range(column_index_from_string(at(first)), column_index_from_string(end(last)) + 1):
        tab.ws[f"{get_column_letter(i)}{row}"].border = RULE
    put(tab, f"{at(first)}{row}", text, font=BOLD, align=LEFT)
    if note:
        put(tab, f"{end(last)}{row}", note, font=SMALL)


def ok(*names: str) -> str:
    return "AND(" + ",".join(f"ISNUMBER({n})" for n in names) + ")"


def whole_laps(fuel: str, burn: str) -> str:
    return f"ROUNDDOWN({fuel}/{burn}+1E-9,0)"


# ---- blocks ------------------------------------------------------------------------------


def columns(tab: Tab) -> None:
    ws = tab.ws
    for i in range(GRID):
        ws.column_dimensions[narrow(i)].width = NARROW
    for i in range(len(HELPERS) + 2):
        ws.column_dimensions[col(HELPER_START, i)].hidden = True


def header(tab: Tab) -> None:
    """Title, feed status and age."""
    put(tab, "A1", f"Pitwall — {tab.title}", font=Font(name=FACE, size=12, bold=True), align=LEFT)
    status = f"{at('C')}1"
    put(tab, status, guarded("_xll.PW.Status()", '"OFFLINE"'), font=BOLD, align=LEFT, name="status")
    tab.colour_text(status, (("LIVE", OK_TXT), ("STALE", WARN_TXT), ("OFFLINE", BAD_TXT)))
    put(
        tab,
        f"{at('D')}1",
        '=IFERROR("updated "&TEXT(_xll.PW.Age(),"0")&" s ago","")',
        font=GREY,
        align=LEFT,
    )


def tiles(tab: Tab) -> None:
    """Rows 3-4: the six numbers that matter most, big."""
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
        ("Min stops", f'=IFERROR({stops},"")', INT, "stops"),
        ("Class position", guarded(f'"P"&{live(car, "class_position")}'), TEXT, "class_pos"),
        ("Lap", guarded(f"1*{live(car, 'lap')}"), INT, "lap"),
    ]
    for i, (text, formula, fmt, name) in enumerate(items):
        a, b = CARDS[2 * i], CARDS[2 * i + 1]
        box(tab, a, 3, text, font=GREY, to=b, fill_=TILE, align=LEFT)
        box(tab, a, 4, formula, fmt, BIG, to=b, name=name, fill_=TILE, align=LEFT)
    flag = f"${at('C')}$4"
    for word, colour in (("Yellow", YELLOW_TILE), ("Red", RED_TILE), ("Green", GREEN_TILE)):
        tab.ws.conditional_formatting.add(
            f"{at('C')}3:{end('D')}4",
            FormulaRule(formula=[f'ISNUMBER(SEARCH("{word}",{flag}))'], fill=colour),
        )
    # Under the tiles, frozen with them: what the sheet is waiting for when it can't work
    # things out (no green lap yet, e.g. a start under yellow). Blank otherwise.
    waiting = (
        f'IF(AND({n("status")}="LIVE",NOT({ok(n("burn"), n("pace"))})),'
        f'"No green lap yet: type a starting "&IF(ISNUMBER({n("burn")}),"","burn/lap"&'
        f'IF(ISNUMBER({n("pace")}),""," and "))&IF(ISNUMBER({n("pace")}),"","green pace")'
        f'&" in Your inputs","")'
    )
    put(
        tab,
        "A5",
        f'=IFERROR({waiting},"")',
        font=SMALL,
        align=LEFT,
        name="status_line",
    )
    tab.ws.conditional_formatting.add(
        f"A5:{LAST}5",
        FormulaRule(
            formula=['LEFT($A$5,8)="No green"'],
            fill=YELLOW_TILE,
            font=Font(name=FACE, size=10, bold=True, color="9C5700"),
        ),
    )


def energy_card(tab: Tab, top: int) -> None:
    """When must we pit? Big pit-by lap, an energy bar, then burn and pace (cards A-F)."""
    n, car = tab.name, tab.car
    heading(tab, top, "A", "F", "Energy")
    green_mean = f"{stat(car, 'energy_lap', 'mean', n('window'), green_only=True)}/100"
    green_count = f'IFERROR({stat(car, "energy_lap", "count", n("window"), green_only=True)},"")'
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

    r = top + 1
    label(tab, "A", r, "Range")
    box(tab, "B", r, f'=IFERROR({laps_to_pit},"")', '0" laps"', BIG, to="C", name="laps_to_pit")
    box(tab, "D", r, guarded(f"{n('lap')}+{n('laps_to_pit')}"), '"to lap "0', MID, name="pit_by")
    box(
        tab,
        "E",
        r,
        guarded(f"{n('laps_to_pit')}*{n('pace')}"),
        TIME,
        MID,
        to="F",
        name="run_time",
    )

    r += 1
    left = guarded(f"({live(car, 'energy_stint_start')}-{live(car, 'energy_used_stint')})/100")
    box(tab, "A", r, left, PCT, MID, to="F", name="left", fill_=TILE)
    tab.ws.conditional_formatting.add(
        f"{at('A')}{r}:{end('F')}{r}",
        DataBarRule(
            start_type="num",
            start_value=0,
            end_type="num",
            end_value=1,
            color="70AD47",
            showValue=True,
        ),
    )

    r += 1
    label(tab, "A", r, "Burn / lap", to="B")
    box(tab, "C", r, burn, PCT2, BOLD, name="burn")
    label(tab, "D", r, "Green pace", to="E")
    green_pace = f"{stat(car, 'last_lap_s', 'mean', n('window'), green_only=True)}/86400"
    pace = f'=IFERROR({green_pace},IF(ISNUMBER({n("pace_start")}),{n("pace_start")},""))'
    box(tab, "F", r, pace, LAPTIME, BOLD, name="pace")

    r += 1
    label(tab, "A", r, "Full-tank range", to="B")
    box(tab, "C", r, f'=IFERROR({full},"")', '0" laps"', BODY, name="full_stint")
    note = (
        f'=IF(ISNUMBER({n("burn_override")}),"Burn overridden",'
        f'IF(ISNUMBER(IFERROR({green_mean},"")),{green_count}&"-lap green average",'
        f'IF(ISNUMBER({n("burn_start")}),"Burn estimated","")))'
        f'&IF(AND(ISNUMBER({n("pace")}),NOT(ISNUMBER(IFERROR({green_pace},"")))),'
        '" · pace estimated","")'
    )
    box(tab, "D", r, note, font=SMALL, to="F", align=LEFT, name="burn_note")


def pit_card(tab: Tab, top: int) -> None:
    """The pit window in one line (when we can stop without adding a stop, and the lap we
    must stop by), then what a stop now takes: fill, fuel time, time lost (cards G-L)."""
    n, car = tab.name, tab.car
    heading(tab, top, "G", "L", "Min-stop window")
    gap = f"{n('race_laps')}-{n('stops')}*{n('full_stint')}"
    opens = f'=IFERROR(IF({n("stops")}>0,{n("lap")}+MAX(0,{gap}),"—"),"")'
    to_open = f"({n('window_opens')}-{n('lap')})"
    window = (
        f'=IFERROR(IF(NOT({ok(n("stops"), n("pit_by"))}),"",'
        f'IF({n("stops")}=0,"Finishes on this tank",'
        f'IF({n("lap")}>={n("window_opens")},"Open now · last lap "&{n("pit_by")},'
        f'"Laps "&{n("window_opens")}&"–"&{n("pit_by")}&" · opens in "&{to_open}'
        f'&IF({to_open}=1," lap"," laps")))),"")'
    )
    r = top + 1
    box(tab, "G", r, window, "General", MID, to="L", name="pit_now", fill_=TILE, align=LEFT)
    anchor = f"${at('G')}${r}"
    tab.ws.conditional_formatting.add(
        f"{at('G')}{r}:{end('L')}{r}",
        FormulaRule(
            formula=[f'LEFT({anchor},4)="Open"'],
            fill=fill("C6EFCE"),
            font=Font(name=FACE, size=12, bold=True, color="006100"),
        ),
    )
    put(tab, f"{SAVE_HELPER}{r}", opens, "General", SMALL, name="window_opens")

    needed = f"{n('race_laps')}*{n('burn')}+{n('reserve')}-{n('left')}"
    fill_frac = f'=IFERROR(MIN(1-{n("left")},MAX(0,{needed})),"")'
    fill_mj = f'=IFERROR(IF(ISNUMBER({n("tank_mj")}),{n("fill")}*{n("tank_mj")},""),"")'
    # each typed loss checked on its own: an empty cell passed through IF becomes 0. Typed
    # wins; blank falls back to the measured median drive-through (ours, else the class's)
    flag = f'IF(ISNUMBER(SEARCH("Yellow",{n("flag")})),"yellow","green")'
    measured = (
        f'IFERROR(_xll.PW.PitLoss({car},{flag},"drive"),'
        f'IFERROR(_xll.PW.PitLoss({n("rival_class")},{flag},"drive"),""))'
    )
    typed = {k: f"IF(ISNUMBER({n(k)}),{n(k)},{measured})" for k in ("loss_green", "loss_yellow")}
    drive = (
        f'IF(ISNUMBER(SEARCH("Yellow",{n("flag")})),{typed["loss_yellow"]},{typed["loss_green"]})'
    )
    lost = f'=IFERROR(IF(ISNUMBER({drive}),{drive}+N({n("fuel_time")}),""),"")'
    hh_yellow = live(car, "energy_avg_yellow_lap")
    measured = stat(car, "energy_lap", "mean", n("window"), only="yellow")
    yellow_burn = (
        f"=IFERROR(IF({hh_yellow}>0,{hh_yellow}/100,NA()),"
        f'IFERROR({measured}/100,IFERROR({YELLOW_SHARE}*{n("burn")},"")))'
    )
    fuel_time = f'=IFERROR({n("fill_mj")}/{n("refuel_rate")},"")'
    # class position if we stop this lap, at the Strategy tab's stop cost (st_cost)
    rejoin = f'=IFERROR("P"&_xll.PW.PitExit({car},st_cost,"position",st_window),"")'
    rows = [
        (("Fuel to add now", fill_frac, PCT, "fill"), ("Desired MJ", fill_mj, MJ, "fill_mj")),
        (("Fuel time", fuel_time, SECONDS, "fuel_time"), ("Time lost", lost, SECONDS, "pit_loss")),
        (
            ("Burn/lap under FCY", yellow_burn, PCT2, "yellow_burn"),
            ("Box now", rejoin, TEXT, "rejoin"),
        ),
    ]
    for i, (left_item, right_item) in enumerate(rows):
        r = top + 2 + i
        t1, f1, fmt1, n1 = left_item
        label(tab, "G", r, t1, to="H")
        box(tab, "I", r, f1, fmt1, BOLD, name=n1)
        if right_item:
            t2, f2, fmt2, n2 = right_item
            label(tab, "J", r, t2, to="K")
            box(tab, "L", r, f2, fmt2, BOLD, name=n2)


def save_table(tab: Tab, top: int) -> int:
    """What if we save? The R1 mileage table, -15% to +15%, with stops to the finish per row
    (R6) and a one-line answer on top (cards A-G). Returns the row after the block."""
    n = tab.name
    heading(tab, top, "A", "G", "Energy change")
    r0 = top + 1
    first = r0 + 1
    last = first + len(s.MILEAGE_STEPS) - 1
    heads = [
        ("A", "Energy Δ", LEFT),
        ("B", "Per lap", RIGHT),
        ("C", "Laps", LEFT),
        ("E", "Max lap", RIGHT),
        ("F", "Time", RIGHT),
        ("G", "Min stops", RIGHT),
    ]
    for card, h, align in heads:
        box(tab, card, r0, h, font=GREY, to="D" if card == "C" else None, align=align)
    usable = f"MAX(0,{n('left')}-{n('reserve')})"
    for j, m in enumerate(s.MILEAGE_STEPS):
        r = first + j
        a, laps_cell, stops_cell = f"{at('A')}{r}", f"{at('C')}{r}", f"{at('G')}{r}"
        # energy per lap = burn x (1 + delta); a negative delta is a save
        cost = f'IF(AND(ISNUMBER({n("save_cost")}),{a}<0),-{n("save_cost")}*{a}*100,"")'
        per_lap_burn = f"({n('burn')}*(1+{a}))"
        laps = f'IF({ok(n("left"), n("burn"))},{whole_laps(usable, per_lap_burn)},"")'
        full_m = f"ROUNDDOWN((1-{n('reserve')})/{per_lap_burn}+1E-9,0)"
        stops_m = (
            f"IF({ok(n('race_laps'), laps_cell)},IF({n('race_laps')}<={laps_cell},0,"
            f'ROUNDUP(({n("race_laps")}-{laps_cell})/{full_m},0)),"")'
        )
        font = BOLD if m == 0 else BODY
        f_ = TILE if m == 0 else None
        per_lap = f'=IFERROR(IF({ok(n("burn"))},{per_lap_burn},""),"")'
        time = guarded(f"{laps_cell}*({n('pace')}+N({cost})/86400)")
        box(tab, "A", r, m, SIGNED_PCT, font, fill_=f_, align=LEFT)
        box(tab, "B", r, per_lap, PCT2, font, fill_=f_)
        box(tab, "C", r, f'=IFERROR({laps},"")', INT, font, to="D", fill_=f_, align=LEFT)
        box(tab, "E", r, guarded(f"{n('lap')}+{laps_cell}"), INT, font, fill_=f_)
        box(tab, "F", r, time, TIME, font, fill_=f_)
        box(tab, "G", r, f'=IFERROR({stops_m},"")', INT, font, fill_=f_)
        drops = f'IF(AND({a}<0,ISNUMBER({stops_cell}),{stops_cell}<{n("stops")}),{a},"")'
        put(tab, f"{SAVE_HELPER}{r}", f'=IFERROR({drops},"")', font=SMALL)
    tab.ws.conditional_formatting.add(
        f"{at('C')}{first}:{end('D')}{last}",
        DataBarRule(
            start_type="num", start_value=0, end_type="max", color="5B9BD5", showValue=True
        ),
    )
    # the smallest save that removes a stop (none: MAX of the blank helper cells is 0)
    drop_rows = f"${SAVE_HELPER}${first}:${SAVE_HELPER}${last}"
    tab.ws.conditional_formatting.add(
        f"{at('A')}{first}:{end('G')}{last}",
        FormulaRule(
            formula=[f"AND(MAX({drop_rows})<0,${at('A')}{first}=MAX({drop_rows}))"],
            fill=SAVE_ROW,
            font=Font(name=FACE, size=10, bold=True, color="00803C"),
        ),
    )
    return last + 2


def yellow_table(tab: Tab, top: int) -> None:
    """R5: how far we can run once the yellow ends, for 1-6 more yellow laps (cards H-L)."""
    n = tab.name
    heading(
        tab,
        top,
        "H",
        "L",
        f'=IF(ISNUMBER(SEARCH("Yellow",{n("flag")})),"FCY in progress","If FCY now")'
        '&IFERROR(" · P(FCY in 30 min) "&TEXT(st_p30,"0%"),"")',
    )
    r0 = top + 1
    for card, h in zip("HIJK", ["FCY laps", "Green after", "Max lap", "Run time"], strict=True):
        box(tab, card, r0, h, font=GREY, to="L" if card == "K" else None)
    for k in range(1, 7):
        r = r0 + k
        yellow_laps, green_laps = f"{at('H')}{r}", f"{at('I')}{r}"
        usable = f"MAX(0,{n('left')}-{n('reserve')}-{yellow_laps}*{n('yellow_burn')})"
        laps = whole_laps(usable, n("burn"))
        green = f'IF({ok(n("left"), n("burn"), n("yellow_burn"))},{laps},"")'
        box(tab, "H", r, k, INT)
        box(tab, "I", r, f'=IFERROR({green},"")', INT, BOLD)
        box(tab, "J", r, guarded(f"{n('lap')}+{yellow_laps}+{green_laps}"), INT)
        box(tab, "K", r, guarded(f"{green_laps}*{n('pace')}"), TIME, to="L")


def rivals(tab: Tab, top: int) -> int:
    """R2 and the pit windows: us, then every car in our class, one row each. Energy left,
    the lap it must pit by (range: burning 15% more or less), the time it can still run,
    the save that buys one more lap (when inside the range), and a 28-lap strip:
    grey too early to stop without adding a stop, green window open, amber last 3 laps,
    red out of energy, white race over. Returns the row after the block."""
    n = tab.name
    band = n("rival_band")
    heading(tab, top, "A", "L", "Rivals in class")
    hdr = top + 1

    def span(key: str, r: int, value, fmt: str = "General", font: Font = BODY, align=RIGHT):
        first, last = STRIP[key]
        put(tab, f"{first}{r}", value, fmt, font, to=f"{last}{r}", align=align)

    first_lap = STRIP["laps"][0]
    for key, text, align in (
        ("pos", "Pos", LEFT),
        ("car", "Car", LEFT),
        ("left", "Left", RIGHT),
        ("pit_by", "Max lap", RIGHT),
        ("range", f'="±"&TEXT({band},"0%")', LEFT),
        ("runs", "Runs", RIGHT),
        ("extra", "+1 lap at Δ", RIGHT),
    ):
        span(key, hdr, text, font=GREY, align=align)
    for k in range(0, STRIP_LAPS, 5):
        put(tab, f"{col(first_lap, k)}{hdr}", "now" if k == 0 else k, font=SMALL, align=LEFT)

    h = {name: col(HELPER_START, i) for i, name in enumerate(HELPERS)}
    rows = [
        (f"P{k}", guarded(f"_xll.PW.ClassCar({n('rival_class')},{k})"))
        for k in range(1, RIVAL_ROWS + 1)
    ]
    top_row = hdr + 1
    for i, (pos, car_formula) in enumerate(rows):
        r = top_row + i
        font = BODY
        span("pos", r, pos, font=font, align=LEFT)
        span("car", r, car_formula, TEXT, font, align=LEFT)
        car = f"{STRIP['car'][0]}{r}"
        H = {k: f"${v}{r}" for k, v in h.items()}
        ours = {
            "lap": f'=IFERROR(1*{n("lap")},"")',
            "left": f'=IFERROR(1*{n("left")},"")',
            "usable": f'=IFERROR(MAX(0,{n("left")}-{n("reserve")}),"")',
            "burn": f'=IFERROR(1*{n("burn")},"")',
            "pace": f'=IFERROR(1*{n("pace")},"")',
            "laps_to_go": f'=IFERROR(1*{n("race_laps")},"")',
            "laps": f'=IFERROR(1*{n("laps_to_pit")},"")',
            "full": f'=IFERROR(1*{n("full_stint")},"")',
            "stops": f'=IFERROR(1*{n("stops")},"")',
        }
        used = live(car, "energy_used_stint")
        theirs = {
            "lap": guarded(f"1*{live(car, 'lap')}"),
            "left": guarded(f"({live(car, 'energy_stint_start')}-{used})/100"),
            "usable": f'=IFERROR(MAX(0,{H["left"]}*1),"")',
            # until a car has green laps of its own, it gets ours
            "burn": (
                f"=IFERROR({stat(car, 'energy_lap', 'mean', n('window'), green_only=True)}/100,"
                f'IFERROR(1*{n("burn")},""))'
            ),
            "pace": (
                f"=IFERROR({stat(car, 'last_lap_s', 'mean', n('window'), green_only=True)}/86400,"
                f'IFERROR(1*{n("pace")},""))'
            ),
            "laps_to_go": f'=IFERROR(ROUNDUP({n("race_left")}/{H["pace"]}-1E-9,0),"")',
            "laps": "=IFERROR(" + whole_laps(H["usable"], H["burn"]) + ',"")',
            "full": f'=IFERROR(ROUNDDOWN(1/{H["burn"]}+1E-9,0),"")',
            "stops": (
                f'=IFERROR(IF(NOT({ok(H["laps_to_go"], H["laps"], H["full"])}),"",'
                f"IF({H['laps_to_go']}<={H['laps']},0,"
                f'ROUNDUP(({H["laps_to_go"]}-{H["laps"]})/{H["full"]},0))),"")'
            ),
        }
        # our own car, wherever it runs, uses our numbers (override, reserve, estimates)
        helpers = {k: f"=IF({car}={n('car')},{ours[k][1:]},{theirs[k][1:]})" for k in ours}
        helpers["open"] = f'=IFERROR(MAX(0,{H["laps_to_go"]}-{H["stops"]}*{H["full"]}),"")'
        helpers["lo"] = f'=IFERROR({s._whole_laps(H["usable"], H["burn"], f"-{band}")},"")'
        helpers["hi"] = f'=IFERROR({s._whole_laps(H["usable"], H["burn"], f"+{band}")},"")'
        # the cut in energy per lap that buys one more lap before the stop
        helpers["need"] = f'=IFERROR(1-{H["usable"]}/(({H["laps"]}+1)*{H["burn"]}),"")'
        for key, formula in helpers.items():
            put(tab, f"{h[key]}{r}", formula, "General", SMALL)

        span("left", r, f'=IFERROR(1*{H["left"]},"")', "0%", font)
        span("pit_by", r, f'=IFERROR({H["lap"]}+{H["laps"]},"")', INT, BOLD)
        span(
            "range",
            r,
            f'=IFERROR(IF(NOT({ok(H["lap"], H["lo"], H["hi"])}),"",'
            f'"("&({H["lap"]}+{H["lo"]})&"–"&({H["lap"]}+{H["hi"]})&")"),"")',
            font=SMALL,
            align=LEFT,
        )
        span("runs", r, f'=IFERROR({H["laps"]}*{H["pace"]},"")', TIME, font)
        span(
            "extra",
            r,
            f'=IFERROR(IF(NOT({ok(H["need"], band)}),"",IF({H["need"]}<={band},'
            f'"−"&ROUNDUP({H["need"]}*100-1E-9,0)&"%","")),"")',
            font=GREY,
        )
        for k in range(STRIP_LAPS):
            c = f"{col(first_lap, k)}{r}"
            state = (
                f'=IFERROR(IF(NOT({ok(H["laps"], H["laps_to_go"], H["stops"], H["open"])}),"",'
                f"IF({k}>={H['laps_to_go']},4,IF({k}>={H['laps']},3,IF({k}>={H['laps']}-3,2,"
                f'IF(AND({H["stops"]}>0,{k}+1>={H["open"]}),1,0))))),"")'
            )
            put(tab, c, state, ";;;")
    last = top_row + len(rows) - 1
    need, car_col = col(HELPER_START, HELPERS.index("need")), STRIP["car"][0]
    # extra lap: orange when the save it takes is small
    tab.ws.conditional_formatting.add(
        f"{STRIP['extra'][0]}{top_row}:{STRIP['extra'][1]}{last}",
        FormulaRule(
            formula=[f"AND(ISNUMBER(${need}{top_row}),${need}{top_row}<={EASY_EXTRA_LAP})"],
            font=Font(name=FACE, size=10, bold=True, color="B36B00"),
        ),
    )
    # the "now" edge only where a strip is drawn; class places with no car stay invisible
    tab.ws.conditional_formatting.add(
        f"{first_lap}{top_row}:{first_lap}{last}",
        FormulaRule(formula=[f"ISNUMBER({first_lap}{top_row})"], border=NOW_EDGE),
    )
    tab.ws.conditional_formatting.add(
        f"{STRIP['pos'][0]}{top_row}:{STRIP['pos'][1]}{last}",
        FormulaRule(formula=[f'${car_col}{top_row}=""'], font=Font(color="FFFFFF")),
    )
    cells = f"{first_lap}{top_row}:{STRIP['laps'][1]}{last}"
    for value, rgb in STRIP_FILLS.items():
        tab.ws.conditional_formatting.add(
            cells, CellIsRule(operator="equal", formula=[str(value)], fill=fill(rgb))
        )
    # our own car, in its place in the class: bold on a pale band
    tab.ws.conditional_formatting.add(
        f"A{top_row}:{STRIP['runs'][1]}{last}",
        FormulaRule(
            formula=[f"${STRIP['car'][0]}{top_row}={n('car')}"], font=BOLD, fill=fill("FFF2CC")
        ),
    )
    # the strip's key, on the heading line where it's seen
    keys = (
        ("before window", "D9D9D9"),
        ("in window", "70AD47"),
        ("final 3 laps", "FFC000"),
        ("out of energy", "C00000"),
    )
    for i, (text, rgb) in enumerate(keys):
        c = col(first_lap, i * 7)
        tab.ws[c + str(top)].fill = fill(rgb)
        put(tab, f"{col(c, 1)}{top}", text, font=SMALL, align=LEFT)
    return last + 2


def inputs(tab: Tab, top: int) -> int:
    """Typed values. Left: the strategist's own. Right: car and track numbers that the
    track book (history) will fill in later; typed by hand for now."""
    heading(tab, top, "A", "E", "Your inputs")
    heading(tab, top, "G", "L", "Car and track")
    mine = [
        ("Our car #", "96", TEXT, "car"),
        ("Laps to average (green)", 4, INT, "window"),
        ("Burn/lap: starting estimate", None, PCT2, "burn_start"),
        ("Burn/lap: override", None, PCT2, "burn_override"),
        ("Green pace: starting estimate", None, LAPTIME, "pace_start"),
        ("Reserve at the stop", 0, PCT, "reserve"),
        ("Lap time cost per 1% saved", None, SECONDS, "save_cost"),
        ("Rival class (as HH names it)", "GTD", TEXT, "rival_class"),
        ("Rival burn range ±", 0.15, PCT, "rival_band"),
    ]
    track = [
        ("Tank energy", None, MJ, "tank_mj"),
        ("Refuel rate", None, '0.000" MJ/s"', "refuel_rate"),
        ("Drive-through loss, green", None, SECONDS, "loss_green"),
        ("Drive-through loss, yellow", None, SECONDS, "loss_yellow"),
    ]
    for i, (text, value, fmt, name) in enumerate(mine):
        r = top + 1 + i
        box(tab, "A", r, text, to="D", align=LEFT)
        box(tab, "E", r, value, fmt, name=name, is_input=True)
        if name == "window":
            dv = DataValidation(type="whole", operator="between", formula1="2", formula2="10")
            dv.error, dv.showErrorMessage = "Average over 2 to 10 green laps.", True
            tab.ws.add_data_validation(dv)
            dv.add(f"{at('E')}{r}")
    for i, (text, value, fmt, name) in enumerate(track):
        r = top + 1 + i
        box(tab, "G", r, text, to="J", align=LEFT)
        box(tab, "K", r, value, fmt, to="L", name=name, is_input=True)
    return top + 1 + max(len(mine), len(track)) + 1


def board(tab: Tab) -> None:
    """The whole GT tab."""
    columns(tab)
    header(tab)
    tiles(tab)
    energy_card(tab, 7)
    pit_card(tab, 7)
    below = save_table(tab, 13)
    yellow_table(tab, 13)
    below = inputs(tab, below + 1)
    rivals(tab, below)
    tab.ws.freeze_panes = "A6"  # title and tiles stay on screen
