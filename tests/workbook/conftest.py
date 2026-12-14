"""Fixtures shared by the workbook tests: one build, one compiled model per run."""

from __future__ import annotations

import pytest

from pitwall_workbook.build import build
from tests.workbook.calc import Model


@pytest.fixture(scope="session")
def book():
    """The generated workbook, built once and never changed by a test."""
    return build()


@pytest.fixture(scope="session")
def model(tmp_path_factory):
    """The workbook compiled for calculation once per run (the slow step)."""
    return Model(tmp_path_factory.mktemp("calc"))
