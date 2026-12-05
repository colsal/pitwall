"""Calculate the generated workbook outside Excel, with the add-in's PW.* functions stubbed
by a fake feed. Lets tests assert the numbers the strategist would see.

The `formulas` engine doesn't know Excel-DNA's `_xll.` prefix, so formulas are rewritten
`_xll.PW.Live(` -> `PWLIVE(` in a temp copy and those names registered as Python functions.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import formulas
import numpy as np
import schedula as sh
from formulas.functions import Error
from openpyxl import Workbook

NA = Error.errors["#N/A"]


def _arg(x):
    """Engine arguments arrive as ranges/arrays; reduce to a plain Python value."""
    if hasattr(x, "value"):
        x = x.value
    if isinstance(x, np.ndarray):
        x = x.ravel()[0]
    if isinstance(x, np.generic):
        x = x.item()
    return x


@dataclass
class Feed:
    """What the add-in would return. Missing values (or `online=False`) give #N/A."""

    live: dict[tuple[str, str], str] = field(default_factory=dict)
    # (car, channel, stat) -> value; the window and green flag aren't modelled here
    stats: dict[tuple[str, str, str], float] = field(default_factory=dict)
    # (class, place in class) -> car number
    classes: dict[tuple[str, int], str] = field(default_factory=dict)
    online: bool = True

    def functions(self) -> dict:
        def pw_live(car, channel):
            if not self.online:
                return NA
            return self.live.get((str(_arg(car)), str(_arg(channel))), NA)

        def pw_stat(car, channel, how, window=None, green=None):
            if not self.online:
                return NA
            return self.stats.get((str(_arg(car)), str(_arg(channel)), str(_arg(how))), NA)

        def pw_classcar(cls, position):
            if not self.online:
                return NA
            return self.classes.get((str(_arg(cls)), int(_arg(position))), NA)

        return {
            "PWLIVE": pw_live,
            "PWCLASSCAR": pw_classcar,
            "PWSTAT": pw_stat,
            "PWSTATUS": lambda: "LIVE" if self.online else NA,
            "PWAGE": lambda: 1.0 if self.online else NA,
            "PWDIAG": lambda: "Pitwall test" if self.online else NA,
        }


_XLL = re.compile(r"_xll\.PW\.(\w+)\(")


def calculate(wb: Workbook, feed: Feed, tmp_dir: Path) -> dict[str, object]:
    """Values of every cell, keyed "GT!B21". `wb` is modified (formulas rewritten)."""
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and "_xll." in cell.value:
                    cell.value = _XLL.sub(lambda m: "PW" + m.group(1).upper() + "(", cell.value)
    path = tmp_dir / "calc.xlsx"
    wb.save(path)

    funcs = formulas.get_functions()
    funcs.update(feed.functions())
    solution = formulas.ExcelModel().loads(str(path)).finish().calculate()

    values: dict[str, object] = {}
    for ref, result in solution.items():
        m = re.match(r"'\[[^]]+\](\w+)'!([A-Z]+\d+)$", ref)
        if m:
            v = _arg(result)
            values[f"{m.group(1)}!{m.group(2)}"] = "" if v is sh.EMPTY else v
    return values
