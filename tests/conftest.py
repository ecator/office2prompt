"""Pytest configuration and session-level guards for office2prompt regression tests."""

from __future__ import annotations

import sys
from pathlib import Path

import pytest

TESTS_DIR = Path(__file__).resolve().parent
if str(TESTS_DIR) not in sys.path:
    sys.path.insert(0, str(TESTS_DIR))

from helpers import get_office_pids, wait_for_no_new_office_processes  # noqa: E402


@pytest.fixture(scope="session", autouse=True)
def verify_no_leaked_office_processes():
    """Ensure the test session does not leave behind any newly spawned Office processes."""
    baseline = get_office_pids()
    yield
    wait_for_no_new_office_processes(baseline, timeout=12.0)
