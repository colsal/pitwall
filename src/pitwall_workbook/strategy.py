"""The Strategy tab (requirements R8): what the race log and IMSA's history add to the energy
picture on GT. Same half-screen grid as GT (race.py).

Every number says what it is measured from, and every median how many stops or laps it rests
on: a strategist weighs a number by its sample.

    rows 1-5   title, feed status, six tiles, and where the stop cost comes from (frozen)
    left       Box now: class position and the cars either side at the measured stop cost,
               -10 s and +10 s; traffic on the road at the rejoin
    right      Stop cost, measured: ours and the class's, green and yellow, n stops
    left       FCY odds: P(at least one FCY) and expected count over the next 15/30/60 min,
               our min-stop window, our range, the race; expected saving from a yellow stop
    right      Tires: age, stint trend (ours, class), tire-change time, the skip-tires call
    left       Drivers: time in the car, to the minimum, to the maximum
    right      Strategy inputs
    full       Class stints: every car in our class, its stint, tires, trend, pace, saving

Car, class, flag, laps and pace are GT's names (gt_car, gt_rival_class, ...): typed once.
"""

from __future__ import annotations

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation

from . import odds
from .race import BIG, CARDS, SECONDS, SMALL, TILE, at, box, columns, end, fill, heading, label, put
from .sheet import BODY, BOLD, FACE, GREY, INT, LAPTIME, LEFT, RIGHT, TEXT, Tab, guarded

SERIES = "wsc"  # the strategist's WeatherTech car; the GS tab (Michelin) has no strategy tab yet
DEFAULT_TRACK = "Daytona"
OFFSETS = (-10, 0, 10)  # stop-cost sensitivity, s
CLASS_ROWS = 25
SIGNED_S1 = '+0.0" s";-0.0" s";0.0" s"'
SIGNED_S3 = '+0.000" s";-0.000" s";0.000" s"'
PCT0 = "0%"
SIGNED_PCT1 = "+0.0%;-0.0%;0.0%"
SAVING_FLAG = -0.03  # burn this far under its own stint average: the car is saving
HELPER = "AX"  # hidden model-input cells

P = {  # the FCY formulas' inputs (defined names on this tab)
    "t": "st_t",
    "end": "st_end",
    "key": "st_key",
    "field": "st_field",
    "wet": "st_wet",
    "clock": "st_clock",
    "restart": "st_since_restart",
}
FLAG = 'IF(ISNUMBER(SEARCH("Yellow",gt_flag)),"yellow","green")'


def xl(fn: str, *args: str) -> str:
    """An add-in call: _xll.PW.<fn>(args)."""
    return f"_xll.PW.{fn}({','.join(args)})"


def q(text: str) -> str:
    return f'"{text}"'


def loss(scope: str, flag: str, what: str = "loss") -> str:
    return xl("PitLoss", scope, flag, q(what))


def helper(tab: Tab, row: int, formula: str, name: str) -> None:
    put(tab, f"{HELPER}{row}", formula, "General", SMALL, name=name)


# ---- header, hidden inputs, tiles ----------------------------------------------------------


def header(tab: Tab) -> None:
    put(tab, "A1", "Pitwall — Strategy", font=Font(name=FACE, size=12, bold=True), align=LEFT)
    put(tab, f"{at('C')}1", guarded("_xll.PW.Status()", '"OFFLINE"'), font=BOLD, align=LEFT)
    put(
        tab,
        f"{at('D')}1",
        '=IFERROR("#"&gt_car&" · "&gt_rival_class&" · "&st_track&IF(st_wet="Wet"," · wet",""),"")',
        font=GREY,
        align=LEFT,
    )


def stop_cost_cells(tab: Tab) -> None:
    """st_cost, the stop cost every block uses, and st_cost_src, where it came from: the
    override; else our own median under the current flag; else the class's; else GT's typed
    drive-through loss plus fuel time."""
    ours = f'IFERROR({loss("gt_car", FLAG)},"")'
    cls = f'IFERROR({loss("gt_rival_class", FLAG)},"")'
    n_ours = f"IFERROR({loss('gt_car', FLAG, 'count')},0)"
    n_cls = f"IFERROR({loss('gt_rival_class', FLAG, 'count')},0)"
    cost = (
        "=IF(ISNUMBER(st_cost_override),st_cost_override,"
        f"IF(ISNUMBER({ours}),{ours},IF(ISNUMBER({cls}),{cls},"
        'IF(ISNUMBER(gt_pit_loss),gt_pit_loss,""))))'
    )
    source = (
        '=IF(ISNUMBER(st_cost_override),"typed override",'
        f'IF(ISNUMBER({ours}),"our median, n = "&{n_ours}&" "&{FLAG}&" stop"&IF({n_ours}=1,"","s"),'
        f'IF(ISNUMBER({cls}),"class median, n = "&{n_cls}&" "&{FLAG}&" stops",'
        'IF(ISNUMBER(gt_pit_loss),"GT: typed drive-through + fuel time","no stop measured yet"))))'
    )
    helper(tab, 3, cost, "cost")
    helper(tab, 4, source, "cost_src")


def model_cells(tab: Tab) -> None:
    """The FCY model's inputs, in hidden cells: race minute now and at the flag, the track's
    key, field, conditions, local clock, minutes since the last restart, the hazard now, and
    our window in minutes from now (from GT's laps and pace)."""
    session = xl("Live", q("*"), q("session_time"))
    cells = [
        ("t", guarded(f"MAX(0,{session}/60)")),
        ("end", '=IFERROR(st_t+gt_race_left*1440,"")'),
        ("key", f'="{SERIES}|"&st_track'),
        (
            "field",
            "=IF(ISNUMBER(st_field_override),st_field_override,"
            f'IFERROR(1*{xl("Field", q(""))},IFERROR({odds.lookup("trk_field", "st_key")},"")))',
        ),
        ("clock", "=IF(ISNUMBER(st_clock_override),MOD(st_clock_override,1),MOD(NOW(),1))"),
        (
            "since_restart",
            "=IF(ISNUMBER(st_restart_at),MAX(0,st_t-st_restart_at),"
            f'IFERROR(MAX(0,st_t-{xl("Restart")}/60),""))',
        ),
        ("hazard", f'=IFERROR(({odds.expected("5", P)})*12,"")'),
        ("win_from", '=IFERROR(MAX(0,(gt_window_opens-gt_lap)*gt_pace*1440),"")'),
        ("win_to", '=IFERROR(MAX(0,(gt_pit_by-gt_lap)*gt_pace*1440),"")'),
    ]
    for i, (name, formula) in enumerate(cells):
        helper(tab, 6 + i, formula, name)


def window_expected() -> str:
    """Expected FCY starts between our window opening and our max lap."""
    return f"(({odds.expected('st_win_to', P)})-({odds.expected('st_win_from', P)}))"


def tiles(tab: Tab) -> None:
    rejoin = guarded(f'"P"&{xl("PitExit", "gt_car", "st_cost", q("position"), "st_window")}')
    items = [
        ("Stop cost", '=IFERROR(1*st_cost,"")', SECONDS, "cost_tile"),
        ("Box now: rejoin", rejoin, TEXT, "rejoin"),
        ("P(FCY) 30 min", f'=IFERROR({odds.p_any("30", P)},"")', PCT0, "p30"),
        ("P(FCY) in window", '=IFERROR(1*st_p_win,"")', PCT0, "p_win_tile"),
        ("Tire age", guarded(xl("Stint", "gt_car", q("tire_age"))), '0" laps"', "tire_age"),
        ("Skip tires", '=IFERROR(1*st_skip,"")', SIGNED_S1, "skip_tile"),
    ]
    for i, (text, formula, fmt, name) in enumerate(items):
        a, b = CARDS[2 * i], CARDS[2 * i + 1]
        box(tab, a, 3, text, font=GREY, to=b, fill_=TILE, align=LEFT)
        box(tab, a, 4, formula, fmt, BIG, to=b, name=name, fill_=TILE, align=LEFT)
    put(
        tab,
        "A5",
        '=IFERROR("Stop cost: "&st_cost_src&IF(gt_stops>0,"   ·   min-stop window: laps "'
        '&gt_window_opens&"–"&gt_pit_by,""),"")',
        font=SMALL,
        align=LEFT,
    )


# ---- blocks ------------------------------------------------------------------------------


def box_now(tab: Tab, top: int) -> int:
    """Where we rejoin at the measured stop cost, and 10 s either side (cards A-F)."""
    heading(tab, top, "A", "F", "Box now")
    hdr = top + 1
    for card, text, align, to in (
        ("A", "Stop cost", LEFT, None),
        ("B", "Class pos", RIGHT, None),
        ("C", "Rejoin behind", RIGHT, "D"),
        ("E", "Ahead of", RIGHT, "F"),
    ):
        box(tab, card, hdr, text, font=GREY, to=to, align=align)
    for i, off in enumerate(OFFSETS):
        r = hdr + 1 + i
        cost = f"(st_cost{off:+d})" if off else "st_cost"

        def exit_(field: str, cost=cost) -> str:
            return xl("PitExit", "gt_car", cost, q(field), "st_window")

        font = BOLD if off == 0 else BODY
        f_ = TILE if off == 0 else None
        car_gap = '"#"&{car}&"  "&TEXT({gap},"0.0")&" s"'
        box(tab, "A", r, f'=IFERROR(1*{cost},"")', SECONDS, font, fill_=f_, align=LEFT)
        box(tab, "B", r, guarded(f'"P"&{exit_("position")}'), TEXT, font, fill_=f_)
        ahead = car_gap.format(car=exit_("ahead"), gap=exit_("ahead_gap"))
        behind = car_gap.format(car=exit_("behind"), gap=exit_("behind_gap"))
        box(tab, "C", r, guarded(ahead), TEXT, font, to="D", fill_=f_)
        box(tab, "E", r, guarded(behind), TEXT, font, to="F", fill_=f_)
    r = hdr + 1 + len(OFFSETS)

    def at_cost(field: str) -> str:
        return xl("PitExit", "gt_car", "st_cost", q(field), "st_window")

    box(
        tab,
        "A",
        r,
        f'=IFERROR(IF({at_cost("traffic")}=0,"Road at the rejoin: clear within ±"&st_window&" s",'
        f'"Road at the rejoin (±"&st_window&" s, any class): "&{at_cost("traffic_cars")}),"")',
        font=SMALL,
        to="F",
        align=LEFT,
    )
    now = at_cost("now")
    box(
        tab,
        "A",
        r + 1,
        f'=IFERROR("Gap model now: P"&{now}&IF("P"&{now}=gt_class_pos,", as HH",'
        f'", HH "&gt_class_pos&" (HH updates at the line)"),"")',
        font=SMALL,
        to="F",
        align=LEFT,
    )
    return r + 2


def cost_table(tab: Tab, top: int) -> None:
    """Measured stop cost, ours and the class's, green and yellow (cards G-L)."""
    heading(tab, top, "G", "L", "Stop cost, measured (median)")
    hdr = top + 1
    for card, text in (("I", "Total"), ("J", "Drive"), ("K", "Stationary"), ("L", "n")):
        box(tab, card, hdr, text, font=GREY)
    rows = [
        ("Ours, green", "gt_car", '"green"', None),
        ("Class, green", "gt_rival_class", '"green"', "green_cls"),
        ("Ours, yellow", "gt_car", '"yellow"', None),
        ("Class, yellow", "gt_rival_class", '"yellow"', "yellow_cls"),
    ]
    for i, (text, scope, flag, name) in enumerate(rows):
        r = hdr + 1 + i
        label(tab, "G", r, text, to="H")
        for card, what, fmt in (
            ("I", "loss", SECONDS),
            ("J", "drive", SECONDS),
            ("K", "stationary", SECONDS),
            ("L", "count", INT),
        ):
            value = guarded(loss(scope, flag, what))
            box(
                tab,
                card,
                r,
                value,
                fmt,
                BOLD if card == "I" else BODY,
                name=name if card == "I" else None,
            )
    r = hdr + 1 + len(rows)
    pit = {k: xl("Pit", "gt_car", q(k)) for k in ("lap", "loss", "stationary", "tires")}
    last = (
        f'=IFERROR("Our last stop: lap "&{pit["lap"]}&", "&TEXT({pit["loss"]},"0.0")&" s total, "'
        f'&TEXT({pit["stationary"]},"0.0")&" s stationary, "&LOWER({pit["tires"]}),'
        '"Our last stop: none measured yet")'
    )
    box(tab, "G", r, last, font=SMALL, to="L", align=LEFT)
    box(
        tab,
        "G",
        r + 1,
        "Total = in-lap + out-lap − 2 × green pace (±6 laps). Drive = total − stationary.",
        font=SMALL,
        to="L",
        align=LEFT,
    )
    box(
        tab,
        "G",
        r + 2,
        "Left out: stops over 120 s stationary or 300 s total (repairs).",
        font=SMALL,
        to="L",
        align=LEFT,
    )


def fcy_block(tab: Tab, top: int) -> int:
    """P(at least one FCY) and the expected count, by horizon (cards A-F)."""
    heading(tab, top, "A", "F", "FCY odds (IMSA history)")
    hdr = top + 1
    box(tab, "A", hdr, "Horizon", font=GREY, to="B", align=LEFT)
    box(tab, "C", hdr, "P(≥1)", font=GREY)
    box(tab, "D", hdr, "90% range", font=GREY)
    box(tab, "E", hdr, "E[n]", font=GREY)
    box(tab, "F", hdr, "Min", font=GREY)
    horizons = [
        ("Next 15 min", "15", None),
        ("Next 30 min", "30", None),
        ("Next 60 min", "60", None),
        (
            '=IFERROR(IF(gt_stops=0,"Window: none",'
            '"Window, laps "&gt_window_opens&"–"&gt_pit_by),"Window")',
            "st_win_to",
            "st_win_from",
        ),
        ('=IFERROR("To max lap "&gt_pit_by,"To max lap")', "st_win_to", None),
        ("To the flag", "(st_end-st_t)", None),
    ]
    # the band carries the track rate's 90% interval; E[n] is linear in that rate
    lo = f"{odds.lookup('trk_lo', 'st_key')}/{odds.lookup('trk_rate', 'st_key')}"
    hi = f"{odds.lookup('trk_hi', 'st_key')}/{odds.lookup('trk_rate', 'st_key')}"
    for i, (text, upto, since) in enumerate(horizons):
        r = hdr + 1 + i
        e = window_expected() if since else f"({odds.expected(upto, P)})"
        minutes = (
            f"MIN({upto},st_end-st_t)-MIN({since},st_end-st_t)"
            if since
            else f"MIN({upto},st_end-st_t)"
        )
        p = f"1-EXP(-{e})"
        if since:  # no window when the car finishes on this tank
            p = f'IF(gt_stops=0,"",{p})'
        n, pn = f"n{i + 1}", "p_win" if since else f"p{i + 1}"
        band = (
            f'=IFERROR(IF(ISNUMBER({tab.name(pn)}),TEXT(1-EXP(-{tab.name(n)}*{lo}),"0%")'
            f'&"–"&TEXT(1-EXP(-{tab.name(n)}*{hi}),"0%"),""),"")'
        )
        box(tab, "A", r, text, font=BODY, to="B", align=LEFT)
        box(tab, "C", r, f'=IFERROR({p},"")', PCT0, BOLD, name=pn)
        box(tab, "D", r, band, TEXT, GREY)
        box(tab, "E", r, f'=IFERROR({e},"")', "0.00", name=n)
        box(tab, "F", r, f'=IFERROR({minutes},"")', "0")
    r = hdr + 1 + len(horizons)
    saving = (
        "=IFERROR(IF(NOT(AND(ISNUMBER(st_p_win),ISNUMBER(st_green_cls),ISNUMBER(st_yellow_cls))),"
        '"Value of a yellow stop: needs green and yellow class stops measured",'
        '"Value of a yellow stop: P(window) × (green − yellow cost) = "&TEXT(st_p_win,"0%")&" × "'
        '&TEXT(st_green_cls-st_yellow_cls,"0.0")&" s = "'
        '&TEXT(st_p_win*(st_green_cls-st_yellow_cls),"0.0")&" s"),"")'
    )
    box(tab, "A", r, saving, font=SMALL, to="F", align=LEFT)

    def trk(col: str) -> str:
        return odds.lookup(col, "st_key")

    record = (
        f'=IFERROR(st_track&": "&{trk("trk_races")}&" races "&{trk("trk_first")}'
        f'&"–"&{trk("trk_last")}'
        f'&", "&TEXT({trk("trk_per_race")},"0.0")&" FCY/race; length median "'
        f'&TEXT({trk("trk_median_min")},"0")&" min, IQR "&TEXT({trk("trk_q1_min")},"0")&"–"'
        f'&TEXT({trk("trk_q3_min")},"0")&" (n = "&{trk("trk_n_lengths")}&")",'
        f'IFERROR(st_track&": "&{trk("trk_races")}&" races; no flagged caution lengths yet",'
        '"Track not in the history: pick one in Strategy inputs"))'
    )
    box(tab, "A", r + 1, record, font=SMALL, to="F", align=LEFT)
    now = (
        f'=IFERROR("Rate now "&TEXT(st_hazard,"0.00")&" /green h; track base "'
        f'&TEXT({trk("trk_rate")},"0.00")'
        f'&" (90%: "&TEXT({trk("trk_lo")},"0.00")&"–"&TEXT({trk("trk_hi")},"0.00")&")","")'
    )
    box(tab, "A", r + 2, now, font=SMALL, to="F", align=LEFT)
    used = (
        '&" · field "&st_field&" · "&LOWER(st_wet)'
        f'&IF({FLAG}="yellow"," · FCY out: horizons count from now, not the restart","")'
    )
    if odds.kept("restart"):
        used += (
            "&IF(ISNUMBER(st_since_restart),"
            '" · "&TEXT(st_since_restart,"0")&" min since restart","")'
        )
    if odds.kept("night"):
        used += '&" · "&TEXT(st_clock,"h:mm")&" local"'
    inputs_line = f'=IFERROR("Inputs: race min "&TEXT(st_t,"0")&" of "&TEXT(st_end,"0"){used},"")'
    box(tab, "A", r + 3, inputs_line, font=SMALL, to="F", align=LEFT)
    box(
        tab,
        "A",
        r + 4,
        "90% range: the track rate's interval; other effects at their estimates. docs/fcy-model.md",
        font=SMALL,
        to="F",
        align=LEFT,
    )
    return r + 5


def tires(tab: Tab, top: int) -> int:
    """Tire age, stint trends and the skip-tires call (cards G-L)."""
    heading(tab, top, "G", "L", "Tires")
    car, cls = "gt_car", "gt_rival_class"
    rows = [
        (
            "Tire age",
            guarded(xl("Stint", car, q("tire_age"))),
            '0" laps"',
            None,
            f'=IFERROR("last stop: "&LOWER({xl("Stint", car, q("last_stop"))}),"no stop yet")',
        ),
        (
            "Trend, ours",
            guarded(xl("Stint", car, q("trend"))),
            SIGNED_S3,
            "trend",
            f'=IFERROR("s/lap, "&{xl("Stint", car, q("green"))}&" green laps","")',
        ),
        (
            "Trend, class",
            guarded(xl("Tires", cls, q("trend"))),
            SIGNED_S3,
            "class_trend",
            f'=IFERROR("s/lap, median of "&{xl("Tires", cls, q("cars"))}&" cars","")',
        ),
        (
            "Tire change adds",
            guarded(xl("Tires", cls, q("change_s"))),
            SECONDS,
            "change_s",
            '="stationary: tires − fuel only"',
        ),
        (
            "Next stint",
            '=IFERROR(1*gt_full_stint,"")',
            '0" laps"',
            "next_stint",
            '="full tank (GT)"',
        ),
        (
            "Skip tires next stop",
            guarded(xl("TireCall", car, "st_next_stint", "N(st_fuel_effect)")),
            SIGNED_S1,
            "skip",
            '=IFERROR(IF(st_skip>=0,"net gain: skip","net loss: change"),"")',
        ),
    ]
    for i, (text, formula, fmt, name, note) in enumerate(rows):
        r = top + 1 + i
        label(tab, "G", r, text, to="H")
        box(tab, "I", r, formula, fmt, BOLD, name=name)
        box(tab, "J", r, note, font=SMALL, to="L", align=LEFT)
    r = top + 1 + len(rows)
    for k, text in enumerate(
        (
            "Skip = change time − max(0, trend + fuel gain) × tire age × next stint.",
            "Trend: Theil–Sen slope, this stint's green laps; ours with 8+, else the class's.",
        )
    ):
        box(tab, "G", r + k, text, font=SMALL, to="L", align=LEFT)
    skip = f"{at('I')}{top + len(rows)}"
    tab.ws.conditional_formatting.add(
        skip,
        FormulaRule(
            formula=[f"AND(ISNUMBER({skip}),{skip}>=0)"],
            font=Font(name=FACE, size=10, bold=True, color="00803C"),
        ),
    )
    return r + 2


def drivers(tab: Tab, top: int) -> int:
    """Our drivers' time in the car against their minimum and maximum (cards A-F)."""
    heading(tab, top, "A", "F", "Drivers")
    hdr = top + 1
    for card, text, align, to in (
        ("A", "Driver", LEFT, "B"),
        ("C", "Cat", LEFT, None),
        ("D", "In car", RIGHT, None),
        ("E", "To min", RIGHT, None),
        ("F", "To max", RIGHT, None),
    ):
        box(tab, card, hdr, text, font=GREY, to=to, align=align)
    for i in range(1, 5):
        r = hdr + i

        def d(field: str, i=i) -> str:
            return xl("Driver", "gt_car", str(i), q(field))

        name = f'=IFERROR({d("name")}&IF({d("in_car")}="",""," ◀"),"")'
        box(tab, "A", r, name, TEXT, BODY, to="B", align=LEFT)
        box(tab, "C", r, guarded(d("category")), TEXT, GREY, align=LEFT)
        box(tab, "D", r, guarded(f"{d('time')}/86400"), "[h]:mm", BODY)
        box(tab, "E", r, guarded(f"MAX(0,{d('min_left')})/86400"), "[h]:mm", BOLD)
        box(tab, "F", r, guarded(f"MAX(0,{d('max_left')})/86400"), "[h]:mm", BODY)
    box(
        tab,
        "A",
        hdr + 5,
        "HH's drive-time limits for the event. ◀: in the car.",
        font=SMALL,
        to="F",
        align=LEFT,
    )
    return hdr + 6


def inputs(tab: Tab, top: int) -> int:
    """Typed values (cards G-L). Blank means: use the live or measured value."""
    heading(tab, top, "G", "L", "Strategy inputs")
    rows = [
        ("Track (FCY history)", DEFAULT_TRACK, TEXT, "track"),
        ("Conditions", "Dry", TEXT, "wet"),
        ("Stop cost: override", None, SECONDS, "cost_override"),
        ("Fuel gain, s/lap per lap", None, '0.000" s"', "fuel_effect"),
        ("Traffic window ±", 2, SECONDS, "window"),
    ]
    # inputs for what the FCY model uses (blank: the live value)
    if odds.kept("log_field"):
        rows.append(("Field: override", None, INT, "field_override"))
    if odds.kept("night"):
        rows.append(("Local time: override", None, "h:mm", "clock_override"))
    if odds.kept("restart"):
        rows.append(("Last restart, race min", None, "0", "restart_at"))
    for i, (text, value, fmt, name) in enumerate(rows):
        r = top + 1 + i
        box(tab, "G", r, text, font=BODY, to="J", align=LEFT)
        box(tab, "K", r, value, fmt, to="L", name=name, is_input=True)
        lists = {"track": f"=hist_tracks_{SERIES}", "wet": '"Dry,Wet"'}
        if name in lists:
            dv = DataValidation(type="list", formula1=lists[name], allow_blank=False)
            dv.error, dv.showErrorMessage = "Pick from the list.", True
            tab.ws.add_data_validation(dv)
            dv.add(f"{at('K')}{r}")
    return top + 1 + len(rows) + 1


def class_stints(tab: Tab, top: int) -> int:
    """Every car in our class: stint, tires, trend, pace, and whether it is saving."""
    heading(tab, top, "A", "L", "Class stints")
    hdr = top + 1
    cols = [
        ("A", "Pos", LEFT),
        ("B", "Car", LEFT),
        ("C", "Stint", RIGHT),
        ("D", "Tire age", RIGHT),
        ("E", "Last stop", LEFT),
        ("F", "Trend/lap", RIGHT),
        ("G", "Pace", RIGHT),
        ("H", "Δ to us", RIGHT),
        ("I", "Burn 3-lap", RIGHT),
        ("J", "Stops", RIGHT),
        ("K", "Last stop", RIGHT),
        ("L", "Stationary", RIGHT),
    ]
    for card, text, align in cols:
        box(tab, card, hdr, text, font=GREY, align=align)
    for k in range(1, CLASS_ROWS + 1):
        r = hdr + k
        car = f"${at('B')}{r}"
        pace = xl("Stint", car, q("pace"))
        recent = xl("Stat", car, q("energy_lap"), q("mean"), "3", "TRUE")
        stint_avg = xl("Live", car, q("energy_avg_green_lap"))
        cells = [
            ("A", f"P{k}", TEXT, BODY),
            ("B", guarded(xl("ClassCar", "gt_rival_class", str(k))), TEXT, BOLD),
            ("C", guarded(xl("Stint", car, q("laps"))), INT, BODY),
            ("D", guarded(xl("Stint", car, q("tire_age"))), INT, BODY),
            ("E", guarded(f"LOWER({xl('Stint', car, q('last_stop'))})"), TEXT, GREY),
            ("F", guarded(xl("Stint", car, q("trend"))), SIGNED_S3, BODY),
            ("G", guarded(f"{pace}/86400"), LAPTIME, BODY),
            ("H", guarded(f"{pace}-{xl('Stint', 'gt_car', q('pace'))}"), SIGNED_S1, BODY),
            ("I", guarded(f"{recent}/{stint_avg}-1"), SIGNED_PCT1, BODY),
            ("J", guarded(xl("Pit", car, q("count"))), INT, BODY),
            ("K", guarded(xl("Pit", car, q("loss"))), SECONDS, BODY),
            ("L", guarded(xl("Pit", car, q("stationary"))), SECONDS, BODY),
        ]
        for card, value, fmt, font in cells:
            box(tab, card, r, value, fmt, font, align=LEFT if card in "ABE" else RIGHT)
    first_row, last = hdr + 1, hdr + CLASS_ROWS
    tab.ws.conditional_formatting.add(
        f"A{first_row}:{end('L')}{last}",
        FormulaRule(formula=[f"${at('B')}{first_row}=gt_car"], font=BOLD, fill=fill("FFF2CC")),
    )
    burn = f"${at('I')}{first_row}"
    tab.ws.conditional_formatting.add(
        f"{at('I')}{first_row}:{end('I')}{last}",
        FormulaRule(
            formula=[f"AND(ISNUMBER({burn}),{burn}<={SAVING_FLAG})"],
            font=Font(name=FACE, size=10, bold=True, color="B36B00"),
        ),
    )
    tab.ws.conditional_formatting.add(
        f"A{first_row}:A{last}",
        FormulaRule(formula=[f'${at("B")}{first_row}=""'], font=Font(color="FFFFFF")),
    )
    notes = (
        "Trend: Theil–Sen slope of this stint's green laps. Δ to us: median green pace minus ours.",
        f"Burn 3-lap: last 3 green laps' energy vs the stint average; amber at {SAVING_FLAG:.0%} "
        "or less (saving, or held up).",
    )
    for k, text in enumerate(notes):
        box(tab, "A", last + 1 + k, text, font=SMALL, to="L", align=LEFT)
    return last + 3


def unused_inputs(tab: Tab) -> None:
    """Empty hidden cells for the overrides the model doesn't use, so the formulas that
    test them (ISNUMBER) still resolve."""
    for i, (term, name) in enumerate(
        (("log_field", "field_override"), ("night", "clock_override"), ("restart", "restart_at"))
    ):
        if not odds.kept(term):
            helper(tab, 20 + i, None, name)


def board(tab: Tab) -> None:
    columns(tab)
    unused_inputs(tab)
    header(tab)
    stop_cost_cells(tab)
    model_cells(tab)
    tiles(tab)
    below = box_now(tab, 7)
    cost_table(tab, 7)
    top = max(below, 7 + 9) + 1
    after_fcy = fcy_block(tab, top)
    after_tires = tires(tab, top)
    top = max(after_fcy, after_tires) + 1
    after = max(drivers(tab, top), inputs(tab, top))
    class_stints(tab, after + 1)
    tab.ws.freeze_panes = "A6"
