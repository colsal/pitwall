"""Cached data access for the dashboard: Streamlit caching over imsa_api.store.

The store and analyses are shared with the HTTP API (`uv run imsa-api`), so the dashboard
and the API always agree. IMSA_DATA_DIR overrides the data folder for both.
"""

import pandas as pd
import streamlit as st

from imsa_api import analysis
from imsa_api.store import SERIES_LABELS, MissingData, Store, default_data_dir

__all__ = ["SERIES_LABELS", "flag_bands", "load_race_laps", "race_index"]

flag_bands = analysis.flag_bands


# Caches are keyed on the data folder, so changing IMSA_DATA_DIR never serves stale tables.
@st.cache_resource
def _store(data_dir: str) -> Store:
    return Store(data_dir)


def _here() -> str:
    return str(default_data_dir())


def _or_stop(load):
    try:
        return load()
    except MissingData as err:
        st.error(str(err))
        st.stop()


def race_index() -> pd.DataFrame:
    """Unique (season, series, event) combinations that have a race session."""
    return _race_index(_here())


@st.cache_data
def _race_index(data_dir: str) -> pd.DataFrame:
    return _or_stop(_store(data_dir).races)


def load_race_laps(season: int, series: str, event: str) -> pd.DataFrame:
    """All race laps for one event, sorted by session/car/lap."""
    return _race_laps(_here(), season, series, event)


@st.cache_data(max_entries=4)
def _race_laps(data_dir: str, season: int, series: str, event: str) -> pd.DataFrame:
    with st.spinner("Loading laps..."):
        return _or_stop(lambda: _store(data_dir).laps(season, series, event))
