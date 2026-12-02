"""
Generate src/workbook/Pitwall.xlsx -- the strategist's race workbook (bare minimum, v2).

Layout (requirement R0 in docs/strategist-requirements.md):
  GT      visible  feed status, clock, flag, our GT car's live essentials + energy
  GS      visible  feed status, clock, flag, our GS car's live essentials
  Config  hidden   settings shared by both tabs (rolling-average window)

Every live cell calls the Pitwall Excel add-in (_xll.PW.*) and is IFERROR-wrapped, so it
blanks when the feed is down. The add-in never writes here; the workbook is formulas only
(no macros). Cream cells are the strategist's to edit.

The generated file is committed so a machine without Python can still install it: the
installer copies it to Documents\\Pitwall\\Pitwall.xlsx and the "Pitwall" Desktop icon opens it.

Regenerate:  uv run python src/workbook/build_pitwall.py
The earlier six-sheet prototype is kept in src/workbook/archive/.
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import quote_sheetname
from openpyxl.workbook.defined_name import DefinedName

OUT = Path(__file__).resolve().parent / "Pitwall.xlsx"

# ---- style ---------------------------------------------------------------------
NAVY = PatternFill("solid", fgColor="1F3864")
SUB = PatternFill("solid", fgColor="2E5496")
EDIT = PatternFill("solid", fgColor="FFF2CC")      # cream = strategist edits this
LIVE = PatternFill("solid", fgColor="F2F2F2")      # live value
WHITE_B = Font(color="FFFFFF", bold=True)
TITLE = Font(bold=True, size=20)
BIG = Font(bold=True, size=16)
LABEL = Font(bold=True, size=12)
NOTE = Font(italic=True, size=9, color="595959")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")

GOOD = PatternFill("solid", fgColor="C6EFCE")
WARN = PatternFill("solid", fgColor="FFEB9C")
BAD = PatternFill("solid", fgColor="FFC7CE")

wb = Workbook()
names: dict[str, str] = {}


def define(name: str, sheet: str, cell: str) -> None:
    names[name] = f"{quote_sheetname(sheet)}!{cell}"


def pw(expr: str, fallback: str = '""') -> str:
    """Wrap an add-in call so the cell blanks (or shows `fallback`) when the feed is down."""
    return f"=IFERROR({expr},{fallback})"


# ---- Config (hidden) -----------------------------------------------------------
cfg = wb.active
cfg.title = "Config"
cfg["A1"] = "CONFIG — shared settings (hidden tab: right-click a tab > Unhide to edit)"
cfg["A1"].font = LABEL
cfg["A3"] = "Rolling-average window"
cfg["A3"].font = LABEL
cfg["B3"] = 4
cfg["B3"].fill = EDIT
cfg["B3"].border = BOX
cfg["B3"].alignment = CENTER
cfg["C3"] = "laps (used for average pace)"
define("cfg_window", "Config", "$B$3")
cfg.column_dimensions["A"].width = 26
cfg.column_dimensions["C"].width = 32
cfg.sheet_state = "hidden"


def car_tab(title: str, tab_color: str, car_default: str, prefix: str, energy: bool):
    ws = wb.create_sheet(title)
    ws.sheet_properties.tabColor = tab_color
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 120

    ws["A1"] = f"PITWALL · {title}"
    ws["A1"].font = TITLE

    # -- status strip: feed, clock, flag ---------------------------------------
    strip = [("A3", "FEED"), ("C3", "CLOCK"), ("E3", "FLAG")]
    for cell, text in strip:
        ws[cell] = text
        ws[cell].font = LABEL
        ws[cell].alignment = CENTER
    values = {
        "B3": pw("_xll.PW.Status()", '"OFFLINE"'),
        # HH sends time_remaining either as seconds (21594) or as clock text ("01:59:51"),
        # and the add-in passes both through as text: no colon means seconds.
        "D3": pw('IF(ISERROR(FIND(":",_xll.PW.Live("*","time_remaining"))),'
                 'TEXT(_xll.PW.Live("*","time_remaining")/86400,"[h]:mm:ss"),'
                 '_xll.PW.Live("*","time_remaining"))'),
        "F3": pw('_xll.PW.Live("*","flag")'),
    }
    for cell, formula in values.items():
        c = ws[cell]
        c.value = formula
        c.font = BIG
        c.alignment = CENTER
        c.border = BOX
    ws["B4"] = '=IFERROR("updated "&TEXT(_xll.PW.Age(),"0")&" s ago","")'
    ws["B4"].font = NOTE
    ws["B4"].alignment = CENTER
    ws["D4"] = "time remaining"
    ws["D4"].font = NOTE
    ws["D4"].alignment = CENTER

    for status, fill in (("LIVE", GOOD), ("STALE", WARN), ("OFFLINE", BAD)):
        ws.conditional_formatting.add(
            "B3", CellIsRule(operator="equal", formula=[f'"{status}"'], fill=fill))
    for flag, fill in (("Green", GOOD), ("Yellow", WARN), ("Red", BAD)):
        ws.conditional_formatting.add(
            "F3", CellIsRule(operator="equal", formula=[f'"{flag}"'], fill=fill))

    # -- settings box (right) ---------------------------------------------------
    ws["H3"] = "SETTINGS"
    ws["H3"].fill = SUB
    ws["H3"].font = WHITE_B
    ws.merge_cells("H3:J3")
    settings = [("Our car #", car_default, f"{prefix}_car", "@", "as HH shows it")]
    if energy:
        settings += [
            ("Energy per lap", 18.5, f"{prefix}_mj_lap", "0.0", "MJ — set per event (BoP)"),
            ("Stint energy", 864, f"{prefix}_stint_mj", "0", "MJ — set per event (BoP)"),
        ]
    for i, (label, default, nm, fmt, unit) in enumerate(settings):
        r = 4 + i
        ws[f"H{r}"] = label
        ws[f"H{r}"].font = LABEL
        c = ws[f"I{r}"]
        c.value = default
        c.fill = EDIT
        c.border = BOX
        c.alignment = CENTER
        c.number_format = fmt
        ws[f"J{r}"] = unit
        ws[f"J{r}"].font = NOTE
        define(nm, title, f"$I${r}")

    # -- our car ----------------------------------------------------------------
    car = f"{prefix}_car"
    ws["A7"] = "OUR CAR"
    ws["A7"].fill = NAVY
    ws["A7"].font = WHITE_B
    ws.merge_cells("A7:F7")
    rows = [
        ("Car", f"={car}", "@", ""),
        ("Lap", pw(f'_xll.PW.Live({car},"lap")'), "0", ""),
        ("Last lap", pw(f'_xll.PW.Live({car},"last_lap_s")/86400'), "m:ss.000", ""),
        ('="Average pace (last "&cfg_window&" laps)"',
         pw(f'_xll.PW.Stat({car},"last_lap_s","mean",cfg_window)/86400'), "m:ss.000",
         "all laps for now; green-flag-only comes with R1"),
        # Same rule as the energy model. HH's own stint_lap only updates on in/out laps.
        ("Laps this stint",
         pw(f'_xll.PW.Live({car},"lap")-_xll.PW.Live({car},"stint_start_lap")+1'), "0", ""),
    ]
    if energy:
        rows += [
            ("Energy left", pw(f'_xll.PW.Energy({car},{prefix}_mj_lap,{prefix}_stint_mj,"pct")'),
             "0.0%", "of stint energy"),
            ("Energy left (MJ)",
             pw(f'_xll.PW.Energy({car},{prefix}_mj_lap,{prefix}_stint_mj,"remaining")'),
             "0.0", ""),
            ("Energy source", pw(f"_xll.PW.EnergySource({car})"), "@",
             "HH = real telemetry · EST = estimate from laps × energy per lap"),
        ]
    for i, (label, formula, fmt, note) in enumerate(rows):
        r = 8 + i
        ws[f"A{r}"] = label
        ws[f"A{r}"].font = LABEL
        ws.merge_cells(f"A{r}:B{r}")
        c = ws[f"C{r}"]
        c.value = formula
        c.font = BIG
        c.fill = LIVE
        c.border = BOX
        c.alignment = CENTER
        c.number_format = fmt
        ws.merge_cells(f"C{r}:D{r}")
        if note:
            ws[f"E{r}"] = note
            ws[f"E{r}"].font = NOTE

    if energy:
        src = f"C{8 + len(rows) - 1}"
        ws.conditional_formatting.add(
            src, CellIsRule(operator="equal", formula=['"HH"'], fill=GOOD))
        ws.conditional_formatting.add(
            src, CellIsRule(operator="equal", formula=['"EST"'], fill=WARN))

    # -- footer -------------------------------------------------------------------
    foot = 8 + len(rows) + 2
    ws[f"A{foot}"] = ("Blank cells = feed down or car number not found. "
                      "The cream cells are yours to change.")
    ws[f"A{foot}"].font = NOTE
    ws[f"A{foot + 1}"] = pw("_xll.PW.Diag()",
                            '"Pitwall add-in not loaded: run Pitwall Setup, then reopen Excel."')
    ws[f"A{foot + 1}"].font = NOTE

    widths = {"A": 14, "B": 14, "C": 13, "D": 13, "E": 12, "F": 14,
              "G": 3, "H": 16, "I": 10, "J": 26}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    for r in range(8, 8 + len(rows)):
        ws.row_dimensions[r].height = 24
    ws.row_dimensions[3].height = 28
    return ws


car_tab("GT", "C00000", "96", "gt", energy=True)
car_tab("GS", "00B050", "95", "gs", energy=False)

for n, ref in names.items():
    wb.defined_names.add(DefinedName(n, attr_text=ref))

# visible tabs first, GT active
wb._sheets.sort(key=lambda s: {"GT": 0, "GS": 1}.get(s.title, 9))
wb.active = 0
wb.save(OUT)
print("wrote", OUT)
