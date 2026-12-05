"""The Streamlit dashboard runs headless against a tiny data folder."""

from pathlib import Path

import pytest
from streamlit.testing.v1 import AppTest

from tests.api.conftest import write_processed

APP = Path(__file__).resolve().parents[2] / "src" / "app" / "streamlit_app.py"


@pytest.fixture
def data_dir(tmp_path, monkeypatch):
    monkeypatch.setenv("IMSA_DATA_DIR", str(write_processed(tmp_path)))
    monkeypatch.syspath_prepend(str(APP.parent))


def test_dashboard_renders_a_race(data_dir):
    at = AppTest.from_file(str(APP), default_timeout=60).run()
    assert not at.exception, at.exception
    at.sidebar.multiselect[0].select("Team A").run()  # pick a team -> chart for its car
    assert not at.exception, at.exception
    assert any("#44" in s.value for s in at.subheader)
    # The subheader renders before the laps are filtered: check laps actually survive the
    # default filters ("Exclude pit in/out laps" on). Laps 1, 2, 5 of #44; 3 is an in-lap
    # and 4 an out-lap.
    assert not [i.value for i in at.info], [i.value for i in at.info]
    assert at.metric[0].value == "3"


def test_dashboard_without_data_explains(tmp_path, monkeypatch):
    monkeypatch.setenv("IMSA_DATA_DIR", str(tmp_path / "nothing"))
    monkeypatch.syspath_prepend(str(APP.parent))
    at = AppTest.from_file(str(APP), default_timeout=60).run()
    assert any("imsa-aggregate" in e.value for e in at.error)
