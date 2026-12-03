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
    GREY,
    INT,
    LAPTIME,
    OK_TXT,
    PCT,
    PCT2,
    RIGHT,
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


def to_the_stop(tab: Tab) -> None:
    """Laps and time until we must pit, from energy left and burn per lap."""
    n = tab.name
    tab.heading("To the pit stop")
    tab.line(
        "Laps we can still run",
        guarded(
            f"IF(AND(ISNUMBER({n('burn')}),{n('burn')}>0),"
            f'ROUNDDOWN(MAX(0,{n("left")}-{n("reserve")})/{n("burn")},0),"")'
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


def gs_fuel_note(tab: Tab) -> None:
    tab.row += 1
    tab.text("GS fuel is entered by hand (no telemetry in GS): the fuel table comes with R1.")
