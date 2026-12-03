"""
Generate src/workbook/Pitwall.xlsx -- the strategist's race workbook (v3).

Layout (requirement R0 in docs/strategist-requirements.md):
  GT      visible  session, inputs, our GT car, energy -> laps and time to the pit stop
  GS      visible  session, inputs, our GS car
  Config  hidden   settings shared by both tabs (rolling-average window)

Look: plain and small, like a financial model. Calibri 10, no fills, thin rules under section
headings, numbers right-aligned. Blue text = an input the strategist types; black = formula.

Every live cell calls the Pitwall Excel add-in (_xll.PW.*) and is IFERROR-wrapped, so it blanks
when the feed is down. The add-in never writes here; the workbook is formulas only (no macros).

GT energy comes from HH itself (IMSA telemetry, % of tank, per stint):
  left      = energy_stint_start - energy_used_stint   (HH resets both at each pit stop)
  per lap   = override if typed, else the average of the last `cfg_window` green laps (1, 2, 3
              ... as they come; never yellow or in/out laps), else the starting estimate
  laps      = (left - reserve) / per lap, rounded down to whole laps
  time      = laps x average green-flag lap time over the last `cfg_window` laps

The generated file is committed so a machine without Python can still install it: the
installer copies it to Documents\\Pitwall\\Pitwall.xlsx and the "Pitwall" Desktop icon opens it.

Regenerate:  uv run python src/workbook/build_pitwall.py
The earlier six-sheet prototype is kept in src/workbook/archive/.
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import quote_sheetname
from openpyxl.workbook.defined_name import DefinedName

OUT = Path(__file__).resolve().parent / "Pitwall.xlsx"

# ---- style ---------------------------------------------------------------------
FACE = "Calibri"
BODY = Font(name=FACE, size=10)
BOLD = Font(name=FACE, size=10, bold=True)
TITLE = Font(name=FACE, size=12, bold=True)
GREY = Font(name=FACE, size=9, color="808080")
INPUT = Font(name=FACE, size=10, color="0000FF")   # blue = typed by the strategist
RULE = Border(bottom=Side(style="thin", color="000000"))
INPUT_BOX = Border(bottom=Side(style="hair", color="0000FF"))
RIGHT = Alignment(horizontal="right", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")

OK_TXT = Font(name=FACE, size=10, color="00803C")
WARN_TXT = Font(name=FACE, size=10, color="B36B00")
BAD_TXT = Font(name=FACE, size=10, color="C00000")

TIME = "[h]:mm:ss"
LAPTIME = "m:ss.000"
PCT = "0.0%"
PCT2 = "0.00%"

wb = Workbook()
names: dict[str, str] = {}


def define(name: str, sheet: str, cell: str) -> None:
    names[name] = f"{quote_sheetname(sheet)}!{cell}"


def pw(expr: str, fallback: str = '""') -> str:
    """Wrap a formula so the cell blanks (or shows `fallback`) when the feed is down."""
    return f"=IFERROR({expr},{fallback})"


# ---- Config (hidden) -----------------------------------------------------------
cfg = wb.active
cfg.title = "Config"
cfg.sheet_view.showGridLines = False
cfg["A1"] = "Config — shared settings (hidden: right-click a tab > Unhide)"
cfg["A1"].font = BOLD
cfg["A3"] = "Rolling-average window"
cfg["A3"].font = BODY
cfg["B3"] = 4
cfg["B3"].font = INPUT
cfg["B3"].border = INPUT_BOX
cfg["B3"].alignment = RIGHT
cfg["C3"] = "laps, green-flag only (average pace and energy per lap)"
cfg["C3"].font = GREY
define("cfg_window", "Config", "$B$3")
cfg.column_dimensions["A"].width = 26
cfg.column_dimensions["C"].width = 36
cfg.sheet_state = "hidden"


class Tab:
    """Writes label / value / note rows down columns A-C, one section at a time."""

    def __init__(self, title: str, tab_color: str):
        self.title = title
        self.ws = wb.create_sheet(title)
        self.ws.sheet_properties.tabColor = tab_color
        self.ws.sheet_view.showGridLines = False
        self.ws.sheet_view.zoomScale = 100
        self.row = 1
        for col, w in {"A": 34, "B": 13, "C": 52}.items():
            self.ws.column_dimensions[col].width = w

    def heading(self, text: str) -> None:
        self.row += 1                       # one blank row above each section
        for col in "ABC":
            self.ws[f"{col}{self.row}"].border = RULE
        c = self.ws[f"A{self.row}"]
        c.value = text
        c.font = BOLD
        self.row += 1

    def line(self, label, value, fmt="General", note="", name=None, is_input=False) -> str:
        r = self.row
        a = self.ws[f"A{r}"]
        a.value, a.font, a.alignment = label, BODY, LEFT
        b = self.ws[f"B{r}"]
        b.value, b.number_format, b.alignment = value, fmt, RIGHT
        b.font = INPUT if is_input else BODY
        if is_input:
            b.border = INPUT_BOX
        if note:
            c = self.ws[f"C{r}"]
            c.value, c.font = note, GREY
        if name:
            define(name, self.title, f"$B${r}")
        self.row += 1
        return f"B{r}"

    def colour_text(self, cell: str, rules) -> None:
        for text, font in rules:
            self.ws.conditional_formatting.add(
                cell, CellIsRule(operator="equal", formula=[f'"{text}"'], font=font))


def car_tab(title: str, tab_color: str, car_default: str, p: str, energy: bool) -> None:
    t = Tab(title, tab_color)
    ws = t.ws
    car = f"{p}_car"

    ws["A1"] = f"Pitwall — {title}"
    ws["A1"].font = TITLE
    ws["C1"] = "Blue = your input.  Blank = feed down or car not in the session."
    ws["C1"].font = GREY
    t.row = 2

    # -- session -------------------------------------------------------------------
    t.heading("Session")
    feed = t.line("Feed", pw("_xll.PW.Status()", '"OFFLINE"'),
                  note="LIVE / STALE / OFFLINE")
    t.colour_text(feed, (("LIVE", OK_TXT), ("STALE", WARN_TXT), ("OFFLINE", BAD_TXT)))
    t.line("Updated", pw("_xll.PW.Age()"), '0" s ago"')
    # HH sends time_remaining either as seconds (21594) or as clock text ("01:59:51"), and the
    # add-in passes both through as text: no colon means seconds. Kept numeric (days).
    t.line("Time remaining",
           pw('IF(ISERROR(FIND(":",_xll.PW.Live("*","time_remaining"))),'
              '_xll.PW.Live("*","time_remaining")/86400,'
              'TIMEVALUE(_xll.PW.Live("*","time_remaining")))'),
           TIME)
    flag = t.line("Flag", pw('_xll.PW.Live("*","flag")'))
    t.colour_text(flag, (("Green", OK_TXT), ("Yellow", WARN_TXT), ("Red", BAD_TXT)))

    # -- inputs ----------------------------------------------------------------------
    t.heading("Inputs")
    t.line("Our car #", car_default, "@", "as HH shows it", name=car, is_input=True)
    if energy:
        t.line("Energy per lap — starting estimate", None, PCT2,
               "used until our first green lap; type e.g. 2.1 for 2.1% a lap",
               name=f"{p}_burn_start", is_input=True)
        t.line("Energy per lap — override", None, PCT2,
               "if typed, always used instead of the live average",
               name=f"{p}_burn_override", is_input=True)
        t.line("Reserve at the stop", 0, PCT,
               "energy to keep in hand when we pit (% of tank)",
               name=f"{p}_reserve", is_input=True)

    # -- our car -----------------------------------------------------------------------
    t.heading("Our car")
    t.line("Lap", pw(f'_xll.PW.Live({car},"lap")'), "0", name=f"{p}_lap")
    t.line("Last lap", pw(f'_xll.PW.Live({car},"last_lap_s")/86400'), LAPTIME)
    t.line('="Average pace, last "&cfg_window&" green laps"',
           pw(f'_xll.PW.Stat({car},"last_lap_s","mean",cfg_window,TRUE)/86400'), LAPTIME,
           "no yellow/red laps, no in/out laps", name=f"{p}_pace")
    # HH calls the run between pit stops a "stint" (stint_start_lap). HH's own stint_lap
    # only updates on in/out laps, so count from the start lap instead.
    t.line("Laps since last pit stop",
           pw(f'_xll.PW.Live({car},"lap")-_xll.PW.Live({car},"stint_start_lap")+1'), "0")

    if not energy:
        t.row += 1
        t.line("GS fuel is entered by hand (no telemetry in GS) — table to come with R1.", None)
    else:
        # -- energy -------------------------------------------------------------------
        t.heading("Energy (HH telemetry, % of tank)")
        t.line("After last pit stop", pw(f'_xll.PW.Live({car},"energy_stint_start")/100'), PCT)
        t.line("Used since last pit stop", pw(f'_xll.PW.Live({car},"energy_used_stint")/100'), PCT)
        t.line("Left",
               pw(f'(_xll.PW.Live({car},"energy_stint_start")'
                  f'-_xll.PW.Live({car},"energy_used_stint"))/100'),
               PCT, name=f"{p}_left")
        # energy_lap is derived in the add-in: each lap's burn, tagged green or not. The
        # green-only mean over the window builds up 1, 2, 3 ... cfg_window laps and spans
        # pit stops. Yellow laps never count (about a third of the green burn).
        t.line('="Per lap, last "&cfg_window&" green laps (live)"',
               pw(f'_xll.PW.Stat({car},"energy_lap","mean",cfg_window,TRUE)/100'),
               PCT2, "blank until our first green lap", name=f"{p}_burn_live")
        t.line("Green laps in that average",
               pw(f'_xll.PW.Stat({car},"energy_lap","count",cfg_window,TRUE)', "0"), "0")
        t.line("Per lap — used below",
               f'=IF(ISNUMBER({p}_burn_override),{p}_burn_override,'
               f'IF(ISNUMBER({p}_burn_live),{p}_burn_live,'
               f'IF(ISNUMBER({p}_burn_start),{p}_burn_start,"")))',
               PCT2, name=f"{p}_burn")
        t.line("From",
               f'=IF(ISNUMBER({p}_burn_override),"Override",'
               f'IF(ISNUMBER({p}_burn_live),"Live green average",'
               f'IF(ISNUMBER({p}_burn_start),"Starting estimate","Type a starting estimate")))')

        # -- to the stop --------------------------------------------------------------
        t.heading("To the pit stop")
        t.line("Laps we can still run",
               pw(f'IF(AND(ISNUMBER({p}_burn),{p}_burn>0),'
                  f'ROUNDDOWN(MAX(0,{p}_left-{p}_reserve)/{p}_burn,0),"")'),
               "0", "whole laps, rounded down", name=f"{p}_laps_to_pit")
        t.line("Pit by lap", pw(f"{p}_lap+{p}_laps_to_pit"), "0", "last lap before we must stop")
        t.line("Time we can still run", pw(f"{p}_laps_to_pit*{p}_pace"), TIME,
               "laps × average green pace (blank until a green lap)")

    # -- footer -------------------------------------------------------------------------
    t.row += 1
    d = ws[f"A{t.row}"]
    d.value = pw("_xll.PW.Diag()",
                 '"Pitwall add-in not loaded: run Pitwall Setup, then reopen Excel."')
    d.font = GREY


car_tab("GT", "7F7F7F", "96", "gt", energy=True)
car_tab("GS", "BFBFBF", "95", "gs", energy=False)

for n, ref in names.items():
    wb.defined_names.add(DefinedName(n, attr_text=ref))

# visible tabs first, GT active
wb._sheets.sort(key=lambda s: {"GT": 0, "GS": 1}.get(s.title, 9))
wb.active = 0
wb.save(OUT)
print("wrote", OUT)
