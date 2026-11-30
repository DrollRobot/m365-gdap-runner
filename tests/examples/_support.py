"""Helpers the example tests share: where the examples are, reading workbooks, and runs."""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Any

import httpx2
from openpyxl import load_workbook

from m365_gdap_runner import cli

# The repository, and the examples folder in it.
ROOT = Path(__file__).resolve().parents[2]
EXAMPLES_DIR = ROOT / "examples"


def sheets(path: Path) -> dict[str, list[tuple[Any, ...]]]:
    """Read every sheet of a workbook as rows of values, the header row first."""
    workbook = load_workbook(path)
    return {sheet.title: list(sheet.iter_rows(values_only=True)) for sheet in workbook.worksheets}


def assert_consolas(path: Path) -> None:
    """Check a workbook is in Consolas throughout: every cell, and its default font."""
    for sheet in load_workbook(path).worksheets:
        cells = [cell for row in sheet.iter_rows() for cell in row]
        assert {cell.font.name for cell in cells} == {"Consolas"}
        # A theme scheme would make Excel show the theme's font, Calibri, in Consolas's place.
        assert {cell.font.scheme for cell in cells} == {None}
        # A cell nothing was written to has the workbook's default font.
        assert sheet["Z99"].font.name == "Consolas"


def run_all(module: Any, transport: httpx2.MockTransport) -> int:
    """Run an example through ``main()`` with ``--include all``, against a fake transport."""
    parser = argparse.ArgumentParser()
    cli.add_arguments(parser)
    return cli.main(module, parser.parse_args(["--include", "all"]), transport=transport)
