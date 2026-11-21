"""Smoke test: the Streamlit dashboard runs without errors."""
from pathlib import Path

from streamlit.testing.v1 import AppTest

APP = Path(__file__).resolve().parents[1] / "app.py"


def test_app_runs():
    at = AppTest.from_file(str(APP), default_timeout=120).run()
    assert not at.exception
    assert at.title[0].value == "Next Challenge Portfolio"
    assert len(at.metric) == 5
