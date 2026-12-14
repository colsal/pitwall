"""FCY odds in the workbook: the hidden History sheet (what `uv run pitwall-history` fitted)
and the formulas that turn it into live probabilities.

The hazard of a caution starting, per green hour, at race minute u:

    rate(u) = track rate x (field / track's reference field)^b x wet^[typed wet]
              x start^[u < 10] x final^[race end - u < 60] x restart^[u < last restart + 10]
              x night^[clock(u) after sunset or before sunrise]

where each multiplier is the model's rate ratio when selection kept the term and 1 when it
did not. Expected cautions in the next h minutes is the sum over 5-minute steps of
rate x minutes / 60; P(at least one) = 1 - exp(-expected), cautions being Poisson.
"""

from __future__ import annotations

import csv
from pathlib import Path

from openpyxl.styles import Font

from .sheet import BOLD, FACE, GREY, Book

DATA = Path(__file__).resolve().parent / "data"
TRACKS = DATA / "fcy_tracks.csv"
EFFECTS = DATA / "fcy_effects.csv"
SHEET = "History"
STEP_MIN = 5
STEPS = 300  # 25 hours of 5-minute steps: the longest race plus margin

# History sheet columns for the track table: (csv column, defined name)
TRACK_NAMES = [
    ("key", "trk_key"),
    ("track", "trk_track"),
    ("races", "trk_races"),
    ("first", "trk_first"),
    ("last", "trk_last"),
    ("fcy_per_race", "trk_per_race"),
    ("rate_h", "trk_rate"),
    ("rate_lo", "trk_lo"),
    ("rate_hi", "trk_hi"),
    ("ref_field", "trk_field"),
    ("median_min", "trk_median_min"),
    ("q1_min", "trk_q1_min"),
    ("q3_min", "trk_q3_min"),
    ("median_laps", "trk_median_laps"),
    ("n_lengths", "trk_n_lengths"),
    ("sunset", "trk_sunset"),
    ("sunrise", "trk_sunrise"),
]
MULTIPLIERS = ["start", "final", "restart", "wet", "night"]  # rate ratios (1 when not kept)


def _rows(path: Path) -> list[dict]:
    with path.open(newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def _num(v: str):
    if v in ("", None):
        return None
    try:
        x = float(v)
    except ValueError:
        return v
    return int(x) if x.is_integer() and "." not in v else x


def tracks() -> list[dict]:
    return _rows(TRACKS)


def kept(term: str) -> bool:
    """Whether the fitted model kept a term: the workbook asks for an input only if so."""
    return any(r["term"] == term and r["kept"] == "True" for r in _rows(EFFECTS))


def default_track(series: str) -> str:
    """The first track of a series, alphabetically: a valid starting value for the input."""
    names = sorted(r["track"] for r in tracks() if r["series"] == series)
    return names[0] if names else ""


def history_sheet(book: Book) -> None:
    """Hidden sheet: the track table, the model's multipliers, and the step column."""
    ws = book.wb.create_sheet(SHEET)
    ws.sheet_state = "hidden"
    ws["A1"] = "History: FCY model fitted on IMSA timing data (uv run pitwall-history)"
    ws["A1"].font = BOLD
    ws["A2"] = "docs/fcy-model.md has the method, the fit and every number below."
    ws["A2"].font = GREY
    rows = tracks()
    top, first = 4, 5
    last = first + len(rows) - 1
    for j, (column, name) in enumerate(TRACK_NAMES):
        letter = chr(ord("A") + j)
        ws[f"{letter}{top}"] = column
        ws[f"{letter}{top}"].font = BOLD
        for i, row in enumerate(rows):
            ws[f"{letter}{first + i}"] = _num(row[column])
        book.define(name, SHEET, f"${letter}${first}:${letter}${last}")
    # one name per series for the track input's list (the table is sorted by series)
    for series in sorted({r["series"] for r in rows}):
        idx = [i for i, r in enumerate(rows) if r["series"] == series]
        book.define(f"hist_tracks_{series}", SHEET, f"$C${first + idx[0]}:$C${first + idx[-1]}")

    effects = {r["term"]: r for r in _rows(EFFECTS)}
    col = "T"
    ws[f"{col}{top}"], ws[f"U{top}"], ws[f"V{top}"] = "term", "used", "rate ratio (95% CI) · kept"
    for c in (f"{col}{top}", f"U{top}", f"V{top}"):
        ws[c].font = BOLD
    terms = MULTIPLIERS + ["log_field"]
    for i, term in enumerate(terms):
        r = first + i
        e = effects.get(term)
        kept = e is not None and e["kept"] == "True"
        if term == "log_field":
            used = float(e["coef"]) if kept else 0.0  # elasticity
        else:
            used = float(e["rate_ratio"]) if kept else 1.0
        ws[f"{col}{r}"] = term
        ws[f"U{r}"] = used
        if e is not None:
            ws[f"V{r}"] = (
                f"{float(e['rate_ratio']):.2f} ({float(e['rr_lo']):.2f}–{float(e['rr_hi']):.2f})"
                + (" · kept" if kept else " · not kept")
            )
        name = "eff_field" if term == "log_field" else f"eff_{term}"
        book.define(name, SHEET, f"$U${r}")

    ws[f"X{top}"] = "step"
    ws[f"X{top}"].font = BOLD
    for k in range(STEPS):
        ws[f"X{first + k}"] = k
    book.define("hist_step", SHEET, f"$X${first}:$X${first + STEPS - 1}")
    for letter, width in (("A", 18), ("B", 14), ("C", 16), ("T", 10), ("V", 30)):
        ws.column_dimensions[letter].width = width
    ws["A3"].font = Font(name=FACE, size=9, color="808080")


# ---- formulas ------------------------------------------------------------------------------


def lookup(names: str, key: str) -> str:
    """The value of table column `names` on the track whose key is `key`."""
    return f"INDEX({names},MATCH({key},trk_key,0))"


def _clip(x: str, lo: str, hi: str) -> str:
    """min(hi, max(lo, x)) element by element (MIN and MAX would collapse an array)."""
    mx = f"(({x})+({lo})+ABS(({x})-({lo})))/2"
    return f"(({mx})+({hi})-ABS(({mx})-({hi})))/2"


def expected(horizon_min: str, p: dict[str, str]) -> str:
    """Expected caution starts over the next `horizon_min` minutes (clipped to the race's
    end). `p`: names of the inputs, keys t, end, key, field, wet, clock, restart."""
    t, end, key = p["t"], p["end"], p["key"]
    h = f"MIN({horizon_min},{end}-{t})"
    u = f"({t}+{STEP_MIN}*hist_step+{STEP_MIN / 2})"
    minutes = _clip(f"{h}-{STEP_MIN}*hist_step", "0", str(STEP_MIN))
    clock = f"MOD({p['clock']}+({u}-{t})/1440,1)"
    sunset, sunrise = lookup("trk_sunset", key), lookup("trk_sunrise", key)
    night = f"((({clock})>={sunset})+(({clock})<{sunrise})>0)"
    since = f"IF(ISNUMBER({p['restart']}),{p['restart']},999999)"
    steps = (
        f"POWER(eff_start,1*({u}<10))"
        f"*POWER(eff_final,1*(({end})-{u}<60))"
        f"*POWER(eff_restart,1*(({u})-{t}+{since}<10))"
        f"*POWER(eff_night,1*{night})"
        f"*({minutes})"
    )
    level = (
        f"{lookup('trk_rate', key)}"
        f"*POWER({p['field']}/{lookup('trk_field', key)},eff_field)"
        f'*POWER(eff_wet,1*({p["wet"]}="Wet"))'
    )
    return f"{level}*SUMPRODUCT({steps})/60"


def p_any(horizon_min: str, p: dict[str, str]) -> str:
    return f"1-EXP(-({expected(horizon_min, p)}))"
