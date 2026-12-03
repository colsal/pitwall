"""Small, pure analyses over the processed tables, shared by the API and the dashboard."""

from __future__ import annotations

import pandas as pd

# Flag at the finish line, per lap: GF green, FCY full-course yellow, RF red.
CAUTION_FLAGS = ("FCY", "RF")


def green_laps(laps: pd.DataFrame) -> pd.DataFrame:
    """Laps run under green with no pit entry or exit: the ones that say something about
    pace and consumption. Laps from before flag data existed (pre-2021) count as green."""
    flag = laps["flag_at_fl"] if "flag_at_fl" in laps else pd.Series(pd.NA, index=laps.index)
    in_pit = laps["crossing_finish_line_in_pit"].notna() | laps["pit_time_seconds"].notna()
    return laps[(flag.isna() | (flag == "GF")) & ~in_pit & laps["lap_time_seconds"].notna()]


def pace(laps: pd.DataFrame, top: int = 5) -> pd.DataFrame:
    """Per car: best green lap, median green lap, mean of its `top` fastest green laps, and
    rank within class by that mean. Sorted by class then rank."""
    green = green_laps(laps)
    if green.empty:
        return pd.DataFrame(
            columns=[
                "number",
                "class",
                "team",
                "green_laps",
                "best_lap_s",
                "median_lap_s",
                f"top{top}_mean_s",
                "class_rank",
            ]
        )
    by_car = green.groupby("number")
    out = pd.DataFrame(
        {
            "class": by_car["class"].first(),
            "team": by_car["team"].first(),
            "green_laps": by_car.size(),
            "best_lap_s": by_car["lap_time_seconds"].min(),
            "median_lap_s": by_car["lap_time_seconds"].median(),
            f"top{top}_mean_s": by_car["lap_time_seconds"].apply(lambda s: s.nsmallest(top).mean()),
        }
    ).reset_index()
    out["class_rank"] = out.groupby("class")[f"top{top}_mean_s"].rank(method="min").astype(int)
    return out.sort_values(["class", "class_rank"], ignore_index=True).round(3)


def stints(laps: pd.DataFrame) -> pd.DataFrame:
    """Stints per car: runs of laps between pit stops (a lap with pit time starts a stint)."""
    df = laps.sort_values(["number", "lap_number"]).copy()
    df["stint"] = (
        df.groupby("number")["pit_time_seconds"].transform(lambda s: s.notna().cumsum()) + 1
    )
    agg = df.groupby(["number", "stint"]).agg(
        first_lap=("lap_number", "min"),
        last_lap=("lap_number", "max"),
        laps=("lap_number", "size"),
        driver=("driver_name", "first"),
    )
    return agg.reset_index()


def flag_bands(laps: pd.DataFrame) -> pd.DataFrame:
    """Contiguous caution/red-flag lap ranges for the given laps.

    Pass only the laps of the cars being displayed: lap numbers diverge between cars over a
    race, so bands computed across the whole field smear each caution over many laps. A lap
    counts as FCY/RF if any given car crossed the line under that flag. Returns (start, end,
    flag) in lap numbers, half-lap padded so edges sit between laps; empty when flag data is
    absent (pre-2021).
    """
    flagged = laps.dropna(subset=["flag_at_fl"])
    if flagged.empty:
        return pd.DataFrame(columns=["start", "end", "flag"])

    def worst(flags: pd.Series) -> str:
        if (flags == "RF").any():
            return "RF"
        if (flags == "FCY").any():
            return "FCY"
        return "GF"

    per_lap = flagged.groupby("lap_number")["flag_at_fl"].agg(worst).sort_index()
    bands: list[dict] = []
    current: dict | None = None
    for lap, flag in per_lap.items():
        if flag in CAUTION_FLAGS:
            if current and current["flag"] == flag and lap == current["end"] + 1:
                current["end"] = lap
            else:
                if current:
                    bands.append(current)
                current = {"flag": flag, "start": lap, "end": lap}
        elif current:
            bands.append(current)
            current = None
    if current:
        bands.append(current)
    return pd.DataFrame(
        [{"start": b["start"] - 0.5, "end": b["end"] + 0.5, "flag": b["flag"]} for b in bands],
        columns=["start", "end", "flag"],
    )
