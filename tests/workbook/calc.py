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

NA = Error.errors["#N/A"]
VIEWS = ("PIT", "PITLOSS", "PITEXIT", "STINT", "TIRES", "TIRECALL", "DRIVER", "FIELD", "RESTART")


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
    # the R8 views (PW.Pit, PW.PitLoss, PW.PitExit, PW.Stint, PW.Tires, PW.TireCall,
    # PW.Driver, PW.Field): name -> Python function of the plain arguments; missing gives #N/A
    views: dict = field(default_factory=dict)

    def functions(self) -> dict:
        def pw_live(car, channel):
            if not self.online:
                return NA
            return self.live.get((str(_arg(car)), str(_arg(channel))), NA)

        def pw_stat(car, channel, how, window=None, green=None):
            if not self.online:
                return NA
            how = str(_arg(how))
            if str(_arg(green)).lower() == "yellow":
                how += ":yellow"
            return self.stats.get((str(_arg(car)), str(_arg(channel)), how), NA)

        def pw_classcar(cls, position):
            if not self.online:
                return NA
            return self.classes.get((str(_arg(cls)), int(_arg(position))), NA)

        def view(name):
            def call(*args):
                if not self.online or name not in self.views:
                    return NA
                value = self.views[name](*(_arg(a) for a in args))
                return NA if value is None else value

            return call

        return {
            **{f"PW{v}": view(v) for v in VIEWS},
            "PWLIVE": pw_live,
            "PWCLASSCAR": pw_classcar,
            "PWSTAT": pw_stat,
            "PWSTATUS": lambda: "LIVE" if self.online else NA,
            "PWAGE": lambda: 1.0 if self.online else NA,
            "PWDIAG": lambda: "Pitwall test" if self.online else NA,
        }


_XLL = re.compile(r"_xll\.PW\.(\w+)\(")

# The feed the stubs answer from. Compiled formulas keep the function objects they were built
# with, so the stubs are fixed dispatchers and each calculation just swaps the feed.
_feed = Feed()


def _dispatch(name: str):
    return lambda _tick, *args: _feed.functions()[name](*args)


# The engine works out at compile time any formula whose arguments are all constants, such as
# PW.Live("*","flag"), so it would never see a later feed. Every stub call gets this cell as a
# first argument, changed on every calculation, so none is constant.
_TICK = "Config!$Z$1"


def _stub_call(m: re.Match) -> str:
    rest = m.string[m.end() :]
    sep = "" if rest.startswith(")") else ","
    return f"PW{m.group(1).upper()}({_TICK}{sep}"


class Model:
    """The workbook compiled once (the slow part, ~6 s), then calculated for any feed and
    typed inputs (~1 s each). One per test session."""

    def __init__(self, tmp_dir: Path):
        from pitwall_workbook.build import build

        book = build()
        self.names = book.names
        for ws in book.wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and "_xll." in cell.value:
                        cell.value = _XLL.sub(_stub_call, cell.value)
        book.wb["Config"]["Z1"] = 0
        path = tmp_dir / "calc.xlsx"
        book.wb.save(path)
        formulas.get_functions().update({k: _dispatch(k) for k in Feed().functions()})
        self._model = formulas.ExcelModel().loads(str(path)).finish()
        self._file = path.name
        self._ticks = 0

    def _key(self, ref: str) -> str:
        sheet, cell = ref.rsplit("!", 1)
        return f"'[{self._file}]{sheet.strip(chr(39)).upper()}'!{cell.replace('$', '')}"

    def calc(self, feed: Feed, cells: dict[str, object] | None = None, **names) -> dict:
        """Values of every cell, keyed "GT!B21", with `names` (defined names, e.g.
        gt_burn_start=0.02) and `cells` ("GS!B5": 10) typed in first."""
        global _feed
        _feed = feed
        self._ticks += 1
        inputs = {self._key(_TICK): self._ticks}
        inputs |= {self._key(self.names[k]): v for k, v in names.items()}
        inputs |= {self._key(k): v for k, v in (cells or {}).items()}
        solution = self._model.calculate(inputs=inputs)
        values: dict[str, object] = {}
        for ref, result in solution.items():
            m = re.match(r"'\[[^]]+\](\w+)'!([A-Z]+\d+)$", ref)
            if m:
                v = _arg(result)
                values[f"{m.group(1)}!{m.group(2)}"] = "" if v is sh.EMPTY else v
        return values
