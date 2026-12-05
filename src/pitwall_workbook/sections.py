"""The building blocks of each tab. A section is a function `(tab) -> None` that writes its
rows with `tab.heading` / `tab.line`; tabs are lists of sections (see build.py).

To add an analytics component: write a section here, add it to a tab in build.TABS, rebuild,
and add a test in tests/workbook/. Reference other values by defined name (`tab.name(...)`),
never by cell address, so sections can be reordered freely.

Channels come from the HH plugin (docs/api.md lists them). Energy channels are % of tank
(100 = full), so they're divided by 100 for Excel's % format.
"""

from __future__ import annotations

from .sheet import (
    BAD_TXT,
    BODY,
    BOLD,
    GREY,
    INT,
    LAPTIME,
    OK_TXT,
    PCT,
    PCT2,
    RIGHT,
    SIGNED_PCT,
    TEXT,
    TIME,
    TITLE,
    WARN_TXT,
    Tab,
    guarded,
    live,
    stat,
)

WINDOW = "cfg_window"  # Config!B3: rolling-average window in laps (default 4)


def header(tab: Tab) -> None:
    """Title row with the feed status beside it."""
    tab.text(f"Pitwall — {tab.title}", "A1", TITLE)
    tab.ws["B1"].value = guarded("_xll.PW.Status()", '"OFFLINE"')
    tab.ws["B1"].alignment = RIGHT
    tab.colour_text("B1", (("LIVE", OK_TXT), ("STALE", WARN_TXT), ("OFFLINE", BAD_TXT)))
    tab.ws["C1"].value = (
        '=IFERROR("updated "&TEXT(_xll.PW.Age(),"0")&" s ago · blue = your input",'
        '"blue = your input · blank = feed down")'
    )
    tab.ws["C1"].font = GREY
    tab.row = 2


def session(tab: Tab) -> None:
    tab.heading("Session")
    # HH sends time_remaining as seconds ("21594") or clock text ("01:59:51"): no colon means
    # seconds. Kept numeric (days) so other sections can compare against it.
    remaining = live('"*"', "time_remaining")
    tab.line(
        "Time remaining",
        guarded(f'IF(ISERROR(FIND(":",{remaining})),{remaining}/86400,TIMEVALUE({remaining}))'),
        TIME,
        name="race_left",
    )
    flag = tab.line("Flag", guarded(live('"*"', "flag")))
    tab.colour_text(flag, (("Green", OK_TXT), ("Yellow", WARN_TXT), ("Red", BAD_TXT)))


def car_input(tab: Tab) -> None:
    tab.heading("Inputs")
    tab.line("Our car #", tab.car_default, TEXT, "as HH shows it", name="car", is_input=True)


def energy_inputs(tab: Tab) -> None:
    """Rows continue the Inputs section (call after car_input)."""
    tab.line(
        "Energy per lap — starting estimate",
        None,
        PCT2,
        "used until our first green lap; type 2.1 for 2.1% a lap",
        name="burn_start",
        is_input=True,
    )
    tab.line(
        "Energy per lap — override",
        None,
        PCT2,
        "if typed, always used instead of the live average",
        name="burn_override",
        is_input=True,
    )
    tab.line(
        "Reserve at the stop",
        0,
        PCT,
        "energy to keep in hand when we pit",
        name="reserve",
        is_input=True,
    )


def our_car(tab: Tab) -> None:
    car = tab.car
    tab.heading("Our car")
    tab.line("Lap", guarded(live(car, "lap")), INT, name="lap")
    tab.line("Last lap", guarded(f"{live(car, 'last_lap_s')}/86400"), LAPTIME)
    tab.line(
        f'="Average pace, last "&{WINDOW}&" green laps"',
        guarded(f"{stat(car, 'last_lap_s', 'mean', WINDOW, green_only=True)}/86400"),
        LAPTIME,
        "no yellow or red laps, no pit in/out laps",
        name="pace",
    )
    # HH calls the run between pit stops a stint; its own stint_lap only updates on in/out
    # laps, so count from the stint's start lap instead.
    tab.line(
        "Laps since last pit stop",
        guarded(f"{live(car, 'lap')}-{live(car, 'stint_start_lap')}+1"),
        INT,
    )


def energy(tab: Tab) -> None:
    """Energy left and the per-lap burn used for the pit-stop maths.

    Burn, in order: the strategist's override; else the live mean of the last `cfg_window`
    green laps (it builds 1, 2, 3 ... laps as they come; yellow laps burn about a third and
    never count); else his starting estimate. The note says which one is in use.
    """
    car = tab.car
    n = tab.name
    green_mean = f"{stat(car, 'energy_lap', 'mean', WINDOW, green_only=True)}/100"
    green_count = f'IFERROR({stat(car, "energy_lap", "count", WINDOW, green_only=True)},"")'

    tab.heading("Energy (% of tank, from HH)")
    tab.line(
        "Left",
        guarded(f"({live(car, 'energy_stint_start')}-{live(car, 'energy_used_stint')})/100"),
        PCT,
        "resets when we pit",
        name="left",
    )
    tab.line(
        "Per lap",
        f"=IF(ISNUMBER({n('burn_override')}),{n('burn_override')},"
        f"IFERROR({green_mean},"
        f'IF(ISNUMBER({n("burn_start")}),{n("burn_start")},"")))',
        PCT2,
        note=(
            f'=IF(ISNUMBER({n("burn_override")}),"your override",'
            f'IF(ISNUMBER(IFERROR({green_mean},"")),'
            f'"live: average of last "&{green_count}&" green laps",'
            f'IF(ISNUMBER({n("burn_start")}),"your starting estimate (no green lap yet)",'
            '"type a starting estimate above")))'
        ),  # same test as the value, so the note never disagrees with it
        name="burn",
    )


def _whole_laps(fuel: str, burn: str, mileage: str = "") -> str:
    """Whole laps `fuel` covers at `burn` per lap, with mileage changed by `mileage` (an
    expression such as "+A20" or "-gt_rival_band"; mileage = laps per unit of fuel, so +15%
    mileage means burn ÷ 1.15). Rounded down; the 1E-9 stops 10 ÷ 1 landing on 9.999..."""
    scaled = f"{fuel}*(1{mileage})" if mileage else fuel
    return f"ROUNDDOWN({scaled}/{burn}+1E-9,0)"


def to_the_stop(tab: Tab) -> None:
    """Laps and time until we must pit, from energy left and burn per lap."""
    n = tab.name
    usable = f"MAX(0,{n('left')}-{n('reserve')})"
    tab.heading("To the pit stop")
    tab.line(
        "Laps we can still run",
        guarded(
            f"IF(AND(ISNUMBER({n('left')}),ISNUMBER({n('burn')}),{n('burn')}>0),"
            f'{_whole_laps(usable, n("burn"))},"")'
        ),
        INT,
        "whole laps, rounded down",
        name="laps_to_pit",
    )
    tab.line(
        "Pit by lap", guarded(f"{n('lap')}+{n('laps_to_pit')}"), INT, "last lap before we must stop"
    )
    tab.line(
        "Time we can still run",
        guarded(f"{n('laps_to_pit')}*{n('pace')}"),
        TIME,
        "laps × average green pace",
    )


# ---- R1: mileage spread ------------------------------------------------------------------

MILEAGE_STEPS = [round(i * 0.025, 4) for i in range(-6, 7)]  # -15% ... +15% in 2.5% steps

# (fuel left, burn per lap) number formats: GT energy is % of tank, GS fuel is typed by hand
UNITS = {"gt": (PCT, PCT2), "gs": ("0.0", "0.00")}


def fuel_inputs(tab: Tab) -> None:
    """GS has no fuel telemetry: the strategist types fuel left and burn. Continues Inputs."""
    tab.line(
        "Fuel left",
        None,
        "0.0",
        "as you track it (litres or %: same unit below)",
        name="left",
        is_input=True,
    )
    tab.line("Fuel per lap", None, "0.00", "green-flag burn you expect", name="burn", is_input=True)
    tab.line("Reserve at the stop", 0, "0.0", "fuel to keep in hand", name="reserve", is_input=True)


def mileage_spread(tab: Tab) -> None:
    """R1: laps, pit-by lap and time if we stretch or lose mileage, −15% to +15% in 2.5% steps.

    Starts from the same fuel left, reserve and burn as "To the pit stop" (so the 0% row
    matches it). Time uses today's green pace on every row: saving usually costs lap time,
    which this doesn't model yet.
    """
    n = tab.name
    left_fmt, burn_fmt = UNITS[tab.prefix]
    usable = f"MAX(0,{n('left')}-{n('reserve')})"
    ok = f"AND(ISNUMBER({n('left')}),ISNUMBER({n('burn')}),{n('burn')}>0)"

    tab.heading("Mileage spread — what if we run ±15%?", width=5)
    tab.cells(["Mileage", "Per lap", "Laps", "Pit by lap", "Time"], font=BOLD)
    for m in MILEAGE_STEPS:
        r = tab.row
        tab.cells(
            [
                m,
                guarded(f'IF({ok},{n("burn")}/(1+A{r}),"")'),
                guarded(f'IF({ok},{_whole_laps(usable, n("burn"), f"+A{r}")},"")'),
                guarded(f"{n('lap')}+C{r}"),
                guarded(f"C{r}*{n('pace')}"),
            ],
            [SIGNED_PCT, burn_fmt, INT, INT, TIME],
            font=BOLD if m == 0 else BODY,
        )
    tab.text("+ mileage = less per lap (saving). Whole laps; time at today's green pace.")


# ---- R2: rivals in class -----------------------------------------------------------------

RIVAL_ROWS = 25  # class places listed; empty places stay blank


def rivals(tab: Tab) -> None:
    """R2: every car in a class (GTD by default), in class order: energy left, burn, and the
    last lap / time each can run to, as now and with mileage ± the band. "+1 lap needs" is
    the mileage gain that would buy one more full lap; orange when it's inside the band.

    Each car's numbers come from its own feed (energy, green-lap average, green pace), the
    same channels as our car. A car with no energy data shows blank.
    """
    n = tab.name
    band = n("rival_band")
    tab.heading("Rivals in class — how far can they go?", width=13)
    tab.line("Class", "GTD", TEXT, "as HH names it", name="rival_class", is_input=True)
    tab.line(
        "Mileage range ±",
        0.15,
        PCT,
        "how much more / less they might burn than their green average",
        name="rival_band",
        is_input=True,
    )
    tab.row += 1
    tab.cells(
        ["", "", "", "", "", "", "Last lap before they pit", "", "", "Time they can still run"],
        font=BOLD,
    )
    minus, plus = f'="−"&TEXT({band},"0%")', f'="+"&TEXT({band},"0%")'
    tab.cells(
        ["Class place", "Car", "Lap", "Left", "Per lap", "Pace"]
        + [minus, "as now", plus] * 2
        + ["+1 lap needs"],
        font=BOLD,
    )
    first = tab.row
    for k in range(1, RIVAL_ROWS + 1):
        r = tab.row
        car = f"B{r}"
        # D*1, not D: MAX() skips a blank (text) cell, which would read as 0 laps
        fuel, burn = f"MAX(0,D{r}*1)", f"E{r}"
        used = live(car, "energy_used_stint")
        laps = {s: _whole_laps(fuel, burn, s and f"{s}{band}") for s in ("-", "", "+")}
        tab.cells(
            [
                f"P{k}",
                guarded(f"_xll.PW.ClassCar({n('rival_class')},{k})"),
                guarded(f"1*{live(car, 'lap')}"),
                guarded(f"({live(car, 'energy_stint_start')}-{used})/100"),
                guarded(f"{stat(car, 'energy_lap', 'mean', WINDOW, green_only=True)}/100"),
                guarded(f"{stat(car, 'last_lap_s', 'mean', WINDOW, green_only=True)}/86400"),
                *(guarded(f"C{r}+{laps[s]}") for s in ("-", "", "+")),
                *(guarded(f"{laps[s]}*F{r}") for s in ("-", "", "+")),
                guarded(f"({laps['']}+1)*E{r}/D{r}-1"),
            ],
            [TEXT, TEXT, INT, PCT, PCT2, LAPTIME, INT, INT, INT, TIME, TIME, TIME, SIGNED_PCT],
        )
    last = tab.row - 1
    tab.font_when(f"A{first}:L{last}", f"$B{first}={n('car')}", BOLD)  # our car
    tab.font_when(f"M{first}:M{last}", f"AND(ISNUMBER(M{first}),M{first}<={band})", WARN_TXT)
    tab.text(
        "− = they burn more (fewer laps), + = they save. Bold = us. "
        "Orange: a save inside the range buys them one more lap."
    )
