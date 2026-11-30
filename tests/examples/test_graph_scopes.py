"""Tests for examples/graph_scopes.py."""

from __future__ import annotations

import datetime
from pathlib import Path
from typing import Any

import pytest
from openpyxl import load_workbook

from m365_gdap_runner.runner import TenantResult
from m365_gdap_runner.tenants import Tenant
from tests._gdap_fakes import TENANT_A, TENANT_B, load_script
from tests.examples._support import EXAMPLES_DIR, assert_consolas

GRAPH_SCOPES = EXAMPLES_DIR / "graph_scopes.py"


@pytest.fixture
def graph_scopes(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Any:
    """The example, checking for two scopes and writing to a temp dir."""
    module = load_script(GRAPH_SCOPES)
    monkeypatch.setattr(module, "OUT_DIR", tmp_path / "reports")
    monkeypatch.setattr(module, "REQUESTED_SCOPES", ["User.Read.All", "Mail.Read"])
    return module


def _graph_scopes_results() -> list[TenantResult]:
    """Return one tenant whose app lacks Mail.Read, and one that failed."""
    held = {"appId": "app-1", "scopes": ["Policy.Read.All", "User.Read.All"]}
    return [
        TenantResult(Tenant(TENANT_A, "Alpha"), "ok", held),
        TenantResult(Tenant(TENANT_B, "beta corp"), "auth_failed", error="AADSTS65001"),
    ]


@pytest.mark.integration
def test_graph_scopes_workbook_lists_every_tenant(
    graph_scopes: Any, tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    graph_scopes.report(_graph_scopes_results())

    (path,) = (tmp_path / "reports").iterdir()
    assert path.name == f"GraphScopes_{datetime.date.today().isoformat()}.xlsx"
    assert capsys.readouterr().out == f"Wrote {path}\n"
    sheet = load_workbook(path)["Tenants"]
    assert list(sheet.iter_rows(values_only=True)) == [
        ("Tenant", "Status", "TenantId", "HasScopes", "Missing", "Scopes", "Error"),
        ("Alpha", "ok", TENANT_A, False, "Mail.Read", "Policy.Read.All User.Read.All", None),
        ("beta corp", "auth_failed", TENANT_B, None, None, None, "AADSTS65001"),
    ]
    assert sheet.freeze_panes == "A2"
    (table,) = sheet.tables.values()
    assert table.ref == "A1:G3"
    assert_consolas(path)


@pytest.mark.integration
def test_graph_scopes_keeps_an_earlier_runs_files(
    graph_scopes: Any,
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(graph_scopes, "EXPORT_JSON", True)
    today = datetime.date.today().isoformat()
    reports = tmp_path / "reports"
    reports.mkdir()
    earlier = [reports / f"GraphScopes_{today}.xlsx", reports / f"GraphScopes_{today}.json"]
    for path in earlier:
        path.write_bytes(path.name.encode())

    graph_scopes.report(_graph_scopes_results())

    for path in earlier:
        assert path.read_bytes() == path.name.encode()
    workbook, exported = (path.with_name(f"{path.stem}_2{path.suffix}") for path in earlier)
    assert capsys.readouterr().out == f"Wrote {workbook}\nWrote {exported}\n"
    assert graph_scopes.load_results(exported) == _graph_scopes_results()
    assert_consolas(workbook)
