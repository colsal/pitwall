"""Generate src/workbook/Pitwall.xlsx, the strategist's race workbook.

    uv run pitwall-workbook            # or: uv run python -m pitwall_workbook

Tabs (requirement R0 in docs/strategist-requirements.md):
  GT      visible  one race screen for half a 1920-pixel screen (race.py): tiles, our
                   energy, "if we pit this lap", the mileage table (R1) with stops to
                   finish (R6), the yellow table (R5), and the class rivals (R2), each
                   with a pit-window strip
  Strategy visible what the race log and IMSA history add (R8): rejoin position at the
                   measured stop cost, measured stop costs, FCY odds, tires, drivers, and
                   every class car's stint (strategy.py)
  GS      visible  session, inputs (fuel typed by hand), our GS car, to the pit stop,
                   mileage spread (R1)
  Config  hidden   shared settings (rolling-average window) and the add-in self-check
  History hidden   the FCY model fitted on IMSA's timing data (odds.py, `uv run pitwall-history`)

Every live cell calls the Pitwall Excel add-in and is IFERROR-wrapped, so it blanks when the
feed is down. The workbook is formulas only: no macros, and the add-in never writes to it.

The generated file is committed (Pitwall.exe installs it on PCs without Python): regenerate
and commit both together. tests/workbook/ checks they match.
"""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path

from openpyxl.workbook.defined_name import DefinedName

from . import odds, race, strategy
from . import sections as s
from .sheet import BOLD, GREY, INPUT, INPUT_LINE, RIGHT, Book, Tab, guarded

OUT = Path(__file__).resolve().parents[1] / "workbook" / "Pitwall.xlsx"

Section = Callable[[Tab], None]

# tab title -> (default car, defined-name prefix, sections top to bottom)
TABS: dict[str, tuple[str, str, list[Section]]] = {
    "GT": ("96", "gt", [race.board]),
    "Strategy": ("96", "st", [strategy.board]),
    "GS": (
        "95",
        "gs",
        [
            s.header,
            s.session,
            s.car_input,
            s.fuel_inputs,
            s.our_car,
            s.to_the_stop,
            s.mileage_spread,
        ],
    ),
}

DEFAULT_WINDOW = 4  # laps; strategist's standing rule


def config_sheet(book: Book) -> None:
    ws = book.wb.active
    ws.title = "Config"
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Config — shared settings (hidden: right-click a tab > Unhide)"
    ws["A1"].font = BOLD
    ws["A3"] = "Rolling-average window"
    ws["B3"] = DEFAULT_WINDOW
    ws["B3"].font, ws["B3"].border, ws["B3"].alignment = INPUT, INPUT_LINE, RIGHT
    ws["C3"] = "laps, green-flag only (average pace and energy per lap)"
    ws["C3"].font = GREY
    book.define("cfg_window", "Config", "$B$3")
    ws["A5"] = "Add-in self-check"
    ws["B5"] = guarded("_xll.PW.Diag()", '"Pitwall add-in not loaded: open Pitwall from its icon."')
    ws["B5"].font = GREY
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["C"].width = 50
    ws.sheet_state = "hidden"


def build() -> Book:
    book = Book()
    config_sheet(book)
    odds.history_sheet(book)
    for title, (car, prefix, parts) in TABS.items():
        tab = Tab(book, title, car, prefix)
        for section in parts:
            section(tab)
    for name, ref in book.names.items():
        book.wb.defined_names.add(DefinedName(name, attr_text=ref))
    # visible tabs first, in TABS order; GT opens
    order = {t: i for i, t in enumerate(TABS)}
    book.wb._sheets.sort(key=lambda ws: order.get(ws.title, len(order)))
    book.wb.active = 0
    return book


def main(out: Path = OUT) -> None:
    build().wb.save(out)
    print("wrote", out)


if __name__ == "__main__":
    main()
