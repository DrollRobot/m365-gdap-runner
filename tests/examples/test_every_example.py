"""Tests every example must pass: its uv script header, and where it writes files."""

from __future__ import annotations

import re
import runpy
import sys
import tomllib
from pathlib import Path
from typing import Any

import pytest

from tests._gdap_fakes import load_script
from tests.examples._support import EXAMPLES_DIR, ROOT

EXAMPLES = sorted(EXAMPLES_DIR.glob("*.py"))

# The block a script's header lives in, as PEP 723 gives the pattern.
BLOCK = re.compile(r"(?m)^# /// (?P<type>[a-zA-Z0-9-]+)$\s(?P<content>(^#(| .*)$\s)+)^# ///$")

RUNNER = re.compile(
    r"m365-gdap-runner @ git\+https://github\.com/DrollRobot/m365-gdap-runner\.git@v\d+\.\d+\.\d+"
)


def _header(path: Path) -> dict[str, Any]:
    blocks = [m for m in BLOCK.finditer(path.read_text(encoding="utf-8")) if m["type"] == "script"]
    assert len(blocks) == 1, f"{path.name} needs exactly one '# /// script' block"
    lines = blocks[0]["content"].splitlines(keepends=True)
    return tomllib.loads("".join(line[2:] if line.startswith("# ") else line[1:] for line in lines))


@pytest.mark.unit
@pytest.mark.parametrize("path", EXAMPLES, ids=lambda path: path.name)
def test_example_header_installs_the_runner_from_a_release(path: Path) -> None:
    header = _header(path)
    pyproject = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    assert header["requires-python"] == pyproject["project"]["requires-python"]
    runner = [dep for dep in header["dependencies"] if dep.startswith("m365-gdap-runner")]
    assert len(runner) == 1
    assert RUNNER.fullmatch(runner[0]), runner[0]


@pytest.mark.unit
@pytest.mark.parametrize(
    "path",
    [path for path in EXAMPLES if "OUT_DIR" in path.read_text(encoding="utf-8")],
    ids=lambda path: path.name,
)
def test_example_that_writes_files_takes_its_folder_as_o_or_output(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str], path: Path
) -> None:
    monkeypatch.setattr(sys, "argv", [path.name, "--help"])
    with pytest.raises(SystemExit) as exc:
        runpy.run_path(str(path), run_name="__main__")
    assert exc.value.code == 0
    # Python 3.13 prints "-o, --output DIR"; older Pythons print "-o DIR, --output DIR".
    assert re.search(r"-o( DIR)?, --output DIR", capsys.readouterr().out)


@pytest.mark.unit
@pytest.mark.parametrize(
    "path",
    [path for path in EXAMPLES if "OUT_DIR" in path.read_text(encoding="utf-8")],
    ids=lambda path: path.name,
)
def test_example_that_writes_files_defaults_to_the_current_folder(path: Path) -> None:
    assert Path() == load_script(path).OUT_DIR
