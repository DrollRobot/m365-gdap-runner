"""Tests for examples/entra_sign_in_logs.py."""

from __future__ import annotations

import datetime
import json
import logging
from pathlib import Path
from typing import Any

import httpx2
import pytest
from openpyxl import load_workbook

from m365_gdap_runner import cli
from m365_gdap_runner.config.schema import ENV_PREFIX
from m365_gdap_runner.runner import TenantResult
from m365_gdap_runner.tenants import Tenant
from tests._gdap_fakes import (
    PARTNER_TENANT,
    TENANT_A,
    TENANT_B,
    USER,
    FakeMsal,
    bearer_tenant,
    fake_services,
    load_script,
)
from tests.examples._support import EXAMPLES_DIR, run_all, sheets

ENTRA_SIGN_IN_LOGS = EXAMPLES_DIR / "entra_sign_in_logs.py"

SIGN_IN_FILTER = "userPrincipalName eq 'admin@contoso.com'"


def _sign_in(number: int) -> dict[str, Any]:
    """Build a sign-in as Graph returns it, in part."""
    return {
        "id": f"si-{number}",
        "userPrincipalName": "admin@contoso.com",
        "status": {"errorCode": 0},
    }


def _sign_in_services(
    sign_ins: dict[str, list[dict[str, Any]]], reads: list[httpx2.Request], version: str = "beta"
) -> httpx2.MockTransport:
    """Fake Graph holding *sign_ins* per tenant under *version*, recording every read of them.

    A tenant's sign-ins come one per page, each page but the last with a next link, so a read
    of more than one follows the links.
    """

    def handler(request: httpx2.Request) -> httpx2.Response:
        held = sign_ins.get(bearer_tenant(request), [])
        if request.url.path == f"/{version}/auditLogs/signIns":
            reads.append(request)
            index = int(request.url.params.get("$skiptoken", "0"))
            page: dict[str, Any] = {"value": held[index : index + 1]}
            if index + 1 < len(held):
                page["@odata.nextLink"] = (
                    f"https://graph.microsoft.com/{version}/auditLogs/signIns"
                    f"?$skiptoken={index + 1}"
                )
            return httpx2.Response(200, json=page)
        return fake_services(request)

    return httpx2.MockTransport(handler)


@pytest.fixture
def sign_in_logs(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Any:
    """The example, run through ``main()`` with ``--include all``, writing to a temp dir.

    Its filter is :data:`SIGN_IN_FILTER`, as the command line would set it.
    """
    monkeypatch.setenv(ENV_PREFIX + "PARTNER_TENANT_ID", PARTNER_TENANT)
    monkeypatch.setenv(ENV_PREFIX + "USERNAME", USER)
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module = load_script(ENTRA_SIGN_IN_LOGS)
    monkeypatch.setattr(module, "OUT_DIR", tmp_path / "reports")
    monkeypatch.setattr(module, "FILTER", SIGN_IN_FILTER)
    return module


def _sign_in_output(tmp_path: Path, tenant: str | None = None) -> Path:
    """Return where the example writes today's workbook, or with *tenant* that tenant's JSON."""
    today = datetime.date.today().isoformat()
    if tenant is None:
        return tmp_path / "reports" / f"EntraSignInLogs_{today}.xlsx"
    return tmp_path / "reports" / f"EntraSignInLogs_{tenant}_{today}.json"


@pytest.mark.integration
def test_sign_in_logs_writes_json_per_tenant_with_matches_and_a_count_workbook(
    fake_msal: FakeMsal,
    sign_in_logs: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    reads: list[httpx2.Request] = []
    held = [_sign_in(1), _sign_in(2), _sign_in(3)]

    assert run_all(sign_in_logs, _sign_in_services({TENANT_A: held}, reads)) == 0

    alpha_json = _sign_in_output(tmp_path, "Alpha")
    workbook = _sign_in_output(tmp_path)
    assert sorted(p.name for p in (tmp_path / "reports").iterdir()) == sorted(
        [alpha_json.name, workbook.name]
    )
    # Every page, whole, as Graph returned it.
    assert json.loads(alpha_json.read_text(encoding="utf-8")) == held
    assert capsys.readouterr().out == f"Wrote {workbook}\n"
    assert sheets(workbook) == {
        "Tenants": [
            (SIGN_IN_FILTER, None, None, None),
            ("Tenant", "TenantId", "Status", "SignIns"),
            ("Alpha", TENANT_A, "ok", 3),
            ("beta corp", TENANT_B, "ok", 0),
        ]
    }
    # The filter goes on the first page; next links carry their own query.
    firsts = [r for r in reads if "$skiptoken" not in r.url.params]
    assert [(bearer_tenant(r), r.url.params["$filter"]) for r in firsts] == [
        (TENANT_A, SIGN_IN_FILTER),
        (TENANT_B, SIGN_IN_FILTER),
    ]
    assert len(reads) == 4
    # Beta unless --v1 says otherwise.
    assert {(r.url.host, r.url.path) for r in reads} == {
        ("graph.microsoft.com", "/beta/auditLogs/signIns")
    }
    assert sorted(
        r.getMessage() for r in caplog.records if r.filename == ENTRA_SIGN_IN_LOGS.name
    ) == [f"3 sign-ins match; wrote {alpha_json}", "No sign-ins match"]


@pytest.mark.integration
def test_sign_in_logs_v1_reads_the_v1_endpoint(
    fake_msal: FakeMsal, monkeypatch: pytest.MonkeyPatch, sign_in_logs: Any, tmp_path: Path
) -> None:
    monkeypatch.setattr(sign_in_logs, "V1", True)
    reads: list[httpx2.Request] = []
    transport = _sign_in_services({TENANT_B: [_sign_in(1)]}, reads, version="v1.0")

    assert run_all(sign_in_logs, transport) == 0

    assert [(bearer_tenant(r), r.url.host, r.url.path) for r in reads] == [
        (TENANT_A, "graph.microsoft.com", "/v1.0/auditLogs/signIns"),
        (TENANT_B, "graph.microsoft.com", "/v1.0/auditLogs/signIns"),
    ]
    beta_json = _sign_in_output(tmp_path, "beta_corp")
    assert json.loads(beta_json.read_text(encoding="utf-8")) == [_sign_in(1)]
    rows = sheets(_sign_in_output(tmp_path))["Tenants"]
    assert rows[0][0] == SIGN_IN_FILTER
    assert [row[3] for row in rows[2:]] == [0, 1]


@pytest.mark.integration
def test_sign_in_logs_report_goes_on_after_a_tenant_error(
    fake_msal: FakeMsal, sign_in_logs: Any, tmp_path: Path
) -> None:
    reads: list[httpx2.Request] = []
    held = _sign_in_services({TENANT_B: [_sign_in(1)]}, reads)

    def handler(request: httpx2.Request) -> httpx2.Response:
        if request.url.path == "/beta/auditLogs/signIns" and bearer_tenant(request) == TENANT_A:
            error = {
                "code": "Authentication_RequestFromNonPremiumTenantOrB2CTenant",
                "message": "Neither tenant is B2C or tenant doesn't have premium license",
            }
            return httpx2.Response(403, json={"error": error})
        return held.handle_request(request)

    assert run_all(sign_in_logs, httpx2.MockTransport(handler)) == 1

    alpha, beta = sheets(_sign_in_output(tmp_path))["Tenants"][2:]
    assert (alpha[0], alpha[1], alpha[3]) == ("Alpha", TENANT_A, None)
    assert alpha[2].startswith("error: ")
    assert "premium license" in alpha[2]
    assert beta == ("beta corp", TENANT_B, "ok", 1)


@pytest.mark.integration
def test_sign_in_logs_workbook_has_the_filter_title_and_a_table_below_it(
    sign_in_logs: Any, tmp_path: Path
) -> None:
    sign_in_logs.report(
        [
            TenantResult(Tenant(TENANT_A, "Alpha"), "ok", 2),
            TenantResult(Tenant(TENANT_B, "beta corp"), "auth_failed", error="AADSTS65001"),
        ]
    )
    sheet = load_workbook(_sign_in_output(tmp_path))["Tenants"]
    assert sheet["A1"].value == SIGN_IN_FILTER
    assert sheet["A1"].font.b
    assert (sheet["A1"].font.sz, sheet["B3"].font.sz) == (20, 11)
    assert {cell.font.name for row in sheet.iter_rows() for cell in row} == {"Consolas"}
    # A theme scheme would make Excel show the theme's font, Calibri, in Consolas's place.
    assert {cell.font.scheme for row in sheet.iter_rows() for cell in row} == {None}
    assert sheet.column_dimensions["B"].width >= len(TENANT_A) + 2
    # The title is in A1 alone, and runs on across B1:D1, which stay empty.
    assert not sheet.merged_cells.ranges
    assert [cell.value for cell in sheet[1][1:]] == [None] * 3
    assert list(sheet.iter_rows(min_row=3, values_only=True)) == [
        ("Alpha", TENANT_A, "ok", 2),
        ("beta corp", TENANT_B, "auth_failed: AADSTS65001", None),
    ]
    assert sheet.freeze_panes == "A3"
    (table,) = sheet.tables.values()
    assert table.ref == "A2:D4"
    assert table.tableStyleInfo is not None
    assert table.tableStyleInfo.name == "TableStyleMedium8"
    # The workbook's default font: a cell nothing was written to has it too. Reading it
    # creates the cell, so this comes last.
    assert sheet["Z99"].font.name == "Consolas"


@pytest.mark.integration
def test_sign_in_logs_writes_nothing_when_no_tenant_ran(
    sign_in_logs: Any, tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    sign_in_logs.report([])
    assert not (tmp_path / "reports").exists()
    assert capsys.readouterr().out == "No tenants ran; no workbook written.\n"


@pytest.mark.integration
def test_sign_in_logs_keeps_an_earlier_runs_files(
    fake_msal: FakeMsal,
    sign_in_logs: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    earlier_json = _sign_in_output(tmp_path, "Alpha")
    earlier_workbook = _sign_in_output(tmp_path)
    earlier_json.parent.mkdir(parents=True)
    earlier_json.write_bytes(b"earlier sign-ins")
    earlier_workbook.write_bytes(b"earlier workbook")

    transport = _sign_in_services({TENANT_A: [_sign_in(1)]}, [])
    assert run_all(sign_in_logs, transport) == 0

    assert earlier_json.read_bytes() == b"earlier sign-ins"
    assert earlier_workbook.read_bytes() == b"earlier workbook"
    new_json = earlier_json.with_name(f"{earlier_json.stem}_2.json")
    new_workbook = earlier_workbook.with_name(f"{earlier_workbook.stem}_2.xlsx")
    assert json.loads(new_json.read_text(encoding="utf-8")) == [_sign_in(1)]
    assert sheets(new_workbook)["Tenants"][0][0] == SIGN_IN_FILTER
    assert capsys.readouterr().out == f"Wrote {new_workbook}\n"
    assert f"1 sign-ins match; wrote {new_json}" in caplog.messages


@pytest.mark.integration
def test_sign_in_logs_numbers_a_file_past_every_name_taken(
    sign_in_logs: Any, tmp_path: Path
) -> None:
    out = tmp_path / "reports"
    out.mkdir()
    for name in ("Alpha.json", "Alpha_2.json", "Alpha_4.json"):
        (out / name).write_bytes(name.encode())

    paths = []
    for _ in range(3):
        path, file = sign_in_logs._create("Alpha", ".json")
        with file:
            file.write(b"new")
        paths.append(path.name)

    assert paths == ["Alpha_3.json", "Alpha_5.json", "Alpha_6.json"]
    for name in ("Alpha.json", "Alpha_2.json", "Alpha_4.json"):
        assert (out / name).read_bytes() == name.encode()
