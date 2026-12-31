# /// script
# requires-python = ">=3.10"
# dependencies = [
#     "pytest>=8.0",
#     "pyyaml>=6.0",
#     "pillow>=10.0",
#     "openpyxl>=3.1",
#     "python-docx>=1.1",
#     "python-pptx>=1.0",
#     "pywin32>=306",
# ]
# ///
"""Local regression test runner for office2prompt.

Run all tests:
    uv run tests/run_tests.py

Run a filtered subset (any standard pytest arguments are forwarded):
    uv run tests/run_tests.py -k excel
    uv run tests/run_tests.py tests/test_word.py -v
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

# Keep the repository clean of __pycache__ directories during test runs.
sys.dont_write_bytecode = True
os.environ["PYTHONDONTWRITEBYTECODE"] = "1"

TESTS_DIR = Path(__file__).resolve().parent
if str(TESTS_DIR) not in sys.path:
    sys.path.insert(0, str(TESTS_DIR))

import pytest  # noqa: E402


# Options that consume the following CLI token as their argument value.
_OPTIONS_WITH_VALUE = {
    "-k",
    "-m",
    "-o",
    "-c",
    "-p",
    "-W",
    "-n",
    "--maxfail",
    "--tb",
    "--junitxml",
    "--rootdir",
    "--basetemp",
    "--durations",
    "--durations-min",
    "--color",
    "--capture",
    "--show-capture",
    "--log-level",
    "--log-cli-level",
}


def _has_explicit_target(args: list[str]) -> bool:
    """Return True if args already include an explicit test path or node id."""
    skip_next = False
    for arg in args:
        if skip_next:
            skip_next = False
            continue
        if arg in _OPTIONS_WITH_VALUE:
            skip_next = True
            continue
        if arg.startswith("-"):
            continue
        return True
    return False


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)

    # Disable cacheprovider (avoids .pytest_cache in repo) and faulthandler
    # (prevents noisy Windows SEH 0x80010108 tracebacks when pywin32 releases COM proxies after Office Quit).
    extra_flags: list[str] = []
    if not any("cacheprovider" in a for a in args):
        extra_flags.extend(["-p", "no:cacheprovider"])
    if not any("faulthandler" in a for a in args):
        extra_flags.extend(["-p", "no:faulthandler"])
    if not any(a in {"-q", "-v", "-vv", "--quiet", "--verbose"} for a in args):
        extra_flags.append("-v")

    args = [*extra_flags, *args]

    if not _has_explicit_target(args):
        args.append(str(TESTS_DIR))

    return pytest.main(args)


if __name__ == "__main__":
    raise SystemExit(main())
