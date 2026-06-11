"""IMSA lap-time dashboard.

Single page for now. To grow it into multiple pages, turn this file into an
entrypoint with st.navigation/st.Page and move page bodies into app_pages/;
shared loaders already live in core/.
"""

import altair as alt
import pandas as pd
import streamlit as st

from core import data

st.set_page_config(page_title="IMSA Lap Times", page_icon="", layout="wide")

st.title("Lap Times")
st.caption(
    "Race data from the IMSA results archive"
)

FLAG_COLORS = {"FCY": "#FFD60A", "RF": "#FF453A"}


def fmt_laptime(seconds: float) -> str:
    if pd.isna(seconds):
        return "—"
    minutes, secs = divmod(seconds, 60)
    return f"{int(minutes)}:{secs:06.3f}"


def car_sort_key(number: str) -> tuple:
    return (int(number) if number.isdigit() else 1_000, number)


races = data.race_index()

with st.sidebar:
    st.header("Filters")

    season = st.selectbox("Season", races["season"].unique())
    season_races = races[races["season"] == season]

    series = st.selectbox(
        "Series",
        sorted(season_races["series"].unique(), reverse=True),  # wsc first
        format_func=lambda s: data.SERIES_LABELS.get(s, s),
    )

    event_options = sorted(
        season_races.loc[season_races["series"] == series, "event"].unique()
    )
    # Remember the track across season/series changes when it exists there.
    remembered_track = st.session_state.get("track_memory")
    event = st.selectbox(
        "Track",
        event_options,
        index=event_options.index(remembered_track)
        if remembered_track in event_options
        else 0,
    )
    st.session_state["track_memory"] = event

    laps = data.load_race_laps(int(season), series, event)

    sessions = laps["session_timestamp"].unique()
    if len(sessions) > 1:
        session_names = laps.groupby("session_timestamp")["session"].first()
        session_ts = st.selectbox(
            "Session",
            sessions,
            format_func=lambda ts: f"{session_names[ts]} — "
            f"{pd.to_datetime(str(ts), format='%Y%m%d%H%M'):%Y-%m-%d %H:%M}",
        )
        laps = laps[laps["session_timestamp"] == session_ts]

    car_class = st.selectbox("Class", sorted(laps["class"].dropna().unique()))
    in_class = laps[laps["class"] == car_class]

    team_options = sorted(in_class["team"].dropna().unique())
    # Remember team choices across season/track/class changes: pre-select the
    # remembered teams entered in this race, but keep remembering the others
    # so they reappear when a race they did enter is selected.
    memory = st.session_state.setdefault("teams_memory", [])
    teams = st.multiselect(
        "Teams", team_options, default=[t for t in memory if t in team_options]
    )
    st.session_state["teams_memory"] = [
        t for t in memory if t not in team_options
    ] + teams
    in_teams = in_class[in_class["team"].isin(teams)]

    car_options = sorted(in_teams["number"].dropna().unique(), key=car_sort_key)
    cars = st.multiselect("Cars", car_options, default=car_options)
    in_cars = in_teams[in_teams["number"].isin(cars)]

    driver_options = sorted(in_cars["driver_name"].dropna().unique())
    drivers = st.multiselect("Drivers", driver_options, default=driver_options)

    exclude_pits = st.checkbox(
        "Exclude pit in/out laps",
        value=True,
        help="Drops laps that enter or leave the pits so they don't stretch "
        "the y-axis. Pit stops stay marked by the dashed rules.",
    )

if not teams or not cars or not drivers:
    st.info("Pick at least one team, car, and driver in the sidebar.")
    st.stop()

selected = in_cars[in_cars["driver_name"].isin(drivers)]
shown = selected
if exclude_pits:
    shown = selected[
        selected["crossing_finish_line_in_pit"].isna()
        & selected["pit_time_seconds"].isna()
    ]

if len(cars) == 1:
    st.subheader(f"#{cars[0]} — {in_cars['team'].iloc[0]}")
else:
    st.subheader(", ".join(f"#{n}" for n in cars) + f" — {len(cars)} cars")

if shown.empty:
    st.info("No laps match the current filters.")
    st.stop()

# Lap-range zoom. Defaults to the selection's own extent, so picking a single
# driver already zooms to their stint(s).
lap_min = int(selected["lap_number"].min())
lap_max = int(selected["lap_number"].max())
if lap_max > lap_min:
    zoom_lo, zoom_hi = st.slider(
        "Lap range", lap_min, lap_max, (lap_min, lap_max)
    )
else:
    zoom_lo, zoom_hi = lap_min, lap_max

visible = shown[shown["lap_number"].between(zoom_lo, zoom_hi)]

m_laps, m_best, m_median = st.columns(3)
m_laps.metric("Laps", len(visible))
m_best.metric("Best lap", fmt_laptime(visible["lap_time_seconds"].min()))
m_median.metric("Median lap", fmt_laptime(visible["lap_time_seconds"].median()))

if visible.empty:
    st.info("No laps in this lap range.")
    st.stop()

x_scale = alt.Scale(domain=[zoom_lo - 1, zoom_hi + 1], nice=False)

# Break the line where the driver changes or laps are missing, so other
# drivers' stints stay blank instead of bridged. A same-driver gap of up to
# 3 laps is a pit stop's excluded in/out laps — keep the line connected there.
visible = visible.sort_values(["number", "lap_number"]).copy()
stint_break = (
    (visible["number"] != visible["number"].shift())
    | (visible["driver_name"] != visible["driver_name"].shift())
    | (visible["lap_number"].diff() > 3)
)
# pyarrow-backed bools don't support cumsum; the first row's shift is NA
visible["seg"] = stint_break.fillna(True).astype("int64").cumsum()
visible["lap_time_fmt"] = visible["lap_time_seconds"].map(fmt_laptime)

car_color = alt.Color(
    "number:N", title="Car", sort=[n for n in car_options if n in cars]
)

line = (
    alt.Chart(visible)
    .mark_line(point=alt.OverlayMarkDef(size=20), interpolate="linear")
    .encode(
        x=alt.X(
            "lap_number:Q",
            title="Lap",
            scale=x_scale,
            axis=alt.Axis(format="d", tickMinStep=1),
        ),
        y=alt.Y(
            "lap_time_seconds:Q", title="Lap time (s)", scale=alt.Scale(zero=False)
        ),
        color=car_color,
        detail="seg:N",
        tooltip=[
            alt.Tooltip("number", title="Car"),
            alt.Tooltip("driver_name", title="Driver"),
            alt.Tooltip("team", title="Team"),
            alt.Tooltip("lap_number", title="Lap"),
            alt.Tooltip("lap_time_fmt", title="Lap time"),
        ],
    )
)

# Pit stops: the out-lap row carries the stop length, and 99.9% of out-laps
# directly follow the in-lap, so a rule at out_lap - 0.5 sits where the stop
# happened. Car-level, so stops show even when the pitting driver is
# deselected or pit laps are excluded from the lines.
pit_stops = in_cars[in_cars["pit_time_seconds"].notna()].copy()
pit_stops["pit_x"] = pit_stops["lap_number"] - 0.5
pit_stops["pit_len"] = pit_stops["pit_time_seconds"].map(fmt_laptime)
pit_stops["kind"] = "Pit stop"
pit_stops = pit_stops[pit_stops["pit_x"].between(zoom_lo - 1, zoom_hi + 1)]

pit_tooltip = [
    alt.Tooltip("number", title="Car"),
    alt.Tooltip("driver_name", title="Driver out"),
    alt.Tooltip("lap_number", title="Out lap"),
    alt.Tooltip("pit_len", title="Pit time"),
]
pit_rules = (
    alt.Chart(pit_stops)
    .mark_rule(opacity=0.55, clip=True)
    .encode(
        x=alt.X("pit_x:Q", title="Lap", scale=x_scale),
        color=car_color,
        strokeDash=alt.StrokeDash(
            "kind:N",
            scale=alt.Scale(domain=["Pit stop"], range=[[4, 3]]),
            legend=alt.Legend(title=None),
        ),
        tooltip=pit_tooltip,
    )
)
# Near-invisible wide rule layered on top: a fat hover target so the pit
# tooltip wins over the line and the flag bands.
pit_hover = (
    alt.Chart(pit_stops)
    .mark_rule(size=12, opacity=0.01, clip=True)
    .encode(x=alt.X("pit_x:Q", title="Lap", scale=x_scale), tooltip=pit_tooltip)
)

# Caution periods from the displayed cars' own laps so bands line up with
# their lap numbers (no flag data -> no bands).
bands = data.flag_bands(in_cars)
if not bands.empty:
    bands["start"] = bands["start"].clip(lower=zoom_lo - 1)
    bands["end"] = bands["end"].clip(upper=zoom_hi + 1)
    bands = bands[bands["start"] < bands["end"]]
    bands["lap_range"] = (
        (bands["start"] + 0.5).astype(int).astype(str)
        + "–"
        + (bands["end"] - 0.5).astype(int).astype(str)
    )

layers = []
if not bands.empty:
    layers.append(
        alt.Chart(bands)
        .mark_rect(opacity=0.15, clip=True)
        .encode(
            x=alt.X("start:Q", title="Lap", scale=x_scale),
            x2="end:Q",
            color=alt.Color(
                "flag:N",
                title="Flag",
                scale=alt.Scale(
                    domain=list(FLAG_COLORS), range=list(FLAG_COLORS.values())
                ),
            ),
            tooltip=[
                alt.Tooltip("flag", title="Flag"),
                alt.Tooltip("lap_range", title="Laps"),
            ],
        )
    )
cars_layer = (
    alt.layer(line, pit_rules, pit_hover) if not pit_stops.empty else line
)
if layers:
    chart = alt.layer(layers[0], cars_layer).resolve_scale(color="independent")
else:
    chart = cars_layer

st.altair_chart(chart.properties(height=440), width="stretch")

st.caption(
    f"{len(visible)} laps shown. Drag the lap-range slider to zoom. "
    "Dashed rules mark pit stops (hover for the stop length); yellow/red bands "
    "mark full-course-yellow and red-flag periods for the displayed cars "
    "(flag data exists from 2021 on)."
)
