"""Layout primitives: house style, formula helpers, and the row-writing `Tab`.

Look: a plain financial model. Calibri 10, no fills, a thin rule under each section heading,
numbers right-aligned. Blue text marks an input the strategist types; black is a formula.

Most sections are three columns: A label, B value, C note (notes spill right over the empty
cells beside them). Tables (the mileage spread, the rival table) run on across D, E, ...
Sections write rows top to bottom.
"""

from __future__ import annotations

from dataclasses import dataclass, field

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.worksheet.worksheet import Worksheet

# ---- house style -------------------------------------------------------------------------

FACE = "Calibri"
BODY = Font(name=FACE, size=10)
BOLD = Font(name=FACE, size=10, bold=True)
TITLE = Font(name=FACE, size=12, bold=True)
GREY = Font(name=FACE, size=9, color="808080")
INPUT = Font(name=FACE, size=10, color="0000FF")
OK_TXT = Font(name=FACE, size=10, color="00803C")
WARN_TXT = Font(name=FACE, size=10, color="B36B00")
BAD_TXT = Font(name=FACE, size=10, color="C00000")

RULE = Border(bottom=Side(style="thin", color="000000"))
INPUT_LINE = Border(bottom=Side(style="hair", color="0000FF"))
RIGHT = Alignment(horizontal="right", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")

# number formats
TIME = "[h]:mm:ss"
LAPTIME = "m:ss.000"
PCT = "0.0%"
PCT2 = "0.00%"
INT = "0"
TEXT = "@"
SIGNED_PCT = "+0.0%;-0.0%;0.0%"

COLUMN_WIDTHS = {"A": 34, "B": 13} | {get_column_letter(i): 11 for i in range(3, 14)}


# ---- formula helpers ---------------------------------------------------------------------
# In the file, add-in functions carry Excel's _xll. prefix (typed in Excel they're plain PW.*).


def q(text: str) -> str:
    """An Excel string literal."""
    return '"' + text.replace('"', '""') + '"'


def live(car: str, channel: str) -> str:
    """Latest value of a channel (text). `car` is a cell/name reference or a literal."""
    return f"_xll.PW.Live({car},{q(channel)})"


def stat(
    car: str, channel: str, how: str, window: str, green_only: bool = False, only: str = ""
) -> str:
    """Windowed statistic over a channel's history; green_only skips yellow and pit laps;
    only="yellow" keeps yellow laps only (never pit laps)."""
    tail = ",TRUE" if green_only else (f",{q(only)}" if only else "")
    return f"_xll.PW.Stat({car},{q(channel)},{q(how)},{window}{tail})"


def guarded(expr: str, fallback: str = '""') -> str:
    """The whole cell formula, blank (or `fallback`) whenever the expression errors - which
    is how every live cell goes blank when the feed is down."""
    return f"=IFERROR({expr},{fallback})"


# ---- the tab -----------------------------------------------------------------------------


@dataclass
class Tab:
    """One visible worksheet, written row by row by section functions."""

    book: Book
    title: str
    car_default: str
    prefix: str  # defined-name prefix for this tab, e.g. "gt"
    ws: Worksheet = field(init=False)
    row: int = field(init=False, default=1)

    def __post_init__(self) -> None:
        self.ws = self.book.wb.create_sheet(self.title)
        self.ws.sheet_view.showGridLines = False
        for col, width in COLUMN_WIDTHS.items():
            self.ws.column_dimensions[col].width = width

    def name(self, short: str) -> str:
        """This tab's defined name for `short`, e.g. "car" -> "gt_car"."""
        return f"{self.prefix}_{short}"

    @property
    def car(self) -> str:
        return self.name("car")

    def heading(self, text: str, width: int = 3) -> None:
        """Section title with a rule under it, `width` columns wide."""
        self.row += 1  # one blank row above each section
        for i in range(1, width + 1):
            self.ws[f"{get_column_letter(i)}{self.row}"].border = RULE
        self.ws[f"A{self.row}"].value = text
        self.ws[f"A{self.row}"].font = BOLD
        self.row += 1

    def line(
        self,
        label: str,
        value,
        fmt: str = "General",
        note: str = "",
        name: str | None = None,
        is_input: bool = False,
    ) -> str:
        """Write one label / value / note row. `name` defines `<prefix>_<name>` on the value
        cell; `note` may itself be a formula. Returns the value cell's address."""
        r = self.row
        a, b, c = self.ws[f"A{r}"], self.ws[f"B{r}"], self.ws[f"C{r}"]
        a.value, a.font, a.alignment = label, BODY, LEFT
        b.value, b.number_format, b.alignment = value, fmt, RIGHT
        b.font = INPUT if is_input else BODY
        if is_input:
            b.border = INPUT_LINE
        if note:
            c.value, c.font = note, GREY
        if name:
            self.book.define(self.name(name), self.title, f"$B${r}")
        self.row += 1
        return f"B{r}"

    def cells(self, values: list, fmts: list[str] | None = None, font: Font = BODY) -> int:
        """Write one table row from column A across; returns its row number. Values may be
        formulas; `fmts` gives a number format per value."""
        r = self.row
        for i, value in enumerate(values, start=1):
            if value == "":
                continue  # leave the cell empty
            c = self.ws[f"{get_column_letter(i)}{r}"]
            c.value, c.font = value, font
            c.alignment = LEFT if i == 1 else RIGHT
            if fmts:
                c.number_format = fmts[i - 1]
        self.row += 1
        return r

    def font_when(self, cells: str, condition: str, font: Font) -> None:
        """Conditional text style (never fill) on a range; `condition` is written for the
        range's top-left cell, as in Excel's "use a formula" rule."""
        self.ws.conditional_formatting.add(cells, FormulaRule(formula=[condition], font=font))

    def text(self, text: str, cell: str | None = None, font: Font = GREY) -> None:
        """A free-standing note (default: column A of the next row)."""
        if cell is None:
            cell = f"A{self.row}"
            self.row += 1
        self.ws[cell].value = text
        self.ws[cell].font = font

    def colour_text(self, cell: str, rules: tuple[tuple[str, Font], ...]) -> None:
        """Colour a status cell's text (never its fill) by value."""
        for value, font in rules:
            self.ws.conditional_formatting.add(
                cell, CellIsRule(operator="equal", formula=[q(value)], font=font)
            )


class Book:
    """The workbook plus its defined names (added at save, after every tab is written)."""

    def __init__(self) -> None:
        self.wb = Workbook()
        self.names: dict[str, str] = {}

    def define(self, name: str, sheet: str, cell: str) -> None:
        if name in self.names:
            raise ValueError(f"defined name {name!r} used twice")
        self.names[name] = f"{quote_sheetname(sheet)}!{cell}"
