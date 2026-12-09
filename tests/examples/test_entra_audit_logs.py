"""Tests for examples/entra_audit_logs.py."""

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
from m365_gdap_runner.loader import payload_from_module
from m365_gdap_runner.runner import TenantResult, run_payload
from m365_gdap_runner.session import PartnerSession
from m365_gdap_runner.tenants import Tenant
from tests._gdap_fakes import (
    CONSENT_REQUIRED,
    PARTNER_TENANT,
    TENANT_A,
    TENANT_B,
    USER,
    FakeMsal,
    bearer_tenant,
    fake_services,
    load_script,
    make_settings,
)
from tests.examples._support import EXAMPLES_DIR, assert_consolas, run_all, sheets

ENTRA_AUDIT_LOGS = EXAMPLES_DIR / "entra_audit_logs.py"


@pytest.mark.integration
def test_graph_example_runs_through_session_and_azure_auth(
    fake_msal: FakeMsal, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    fake_msal.tenant_errors[TENANT_B] = CONSENT_REQUIRED
    reads: list[httpx2.Request] = []
    transport = _directory_audit_services({TENANT_A: [_directory_audit(1)]}, reads)

    module = load_script(ENTRA_AUDIT_LOGS)
    monkeypatch.setattr(module, "OUT_DIR", tmp_path)
    payload = payload_from_module(module, ENTRA_AUDIT_LOGS.stem)
    session = PartnerSession(make_settings(), transport=transport)
    session.login(payload.clients)
    tenants = session.list_tenants()
    ready = session.check_access(tenants, scopes=payload.scopes, clients=payload.clients)
    results = run_payload(session, payload, tenants, ready=ready)

    assert [t.tenant_id for t in tenants] == [TENANT_A, TENANT_B]
    assert [r.status for r in results] == ["ok", "auth_failed"]
    assert results[0].result == 1
    # Consent was checked in the tenant, which has none, and beta corp has no account to try.
    assert results[1].error == "partner: no Graph consent; direct: no m365_username"
    # The script never ran for the tenant that refused the token.
    assert [bearer_tenant(r) for r in reads] == [TENANT_A]
    assert fake_msal.interactive_calls == 1


AUDIT_FILTER = "activityDisplayName eq 'Add member to role'"


def _directory_audit(number: int) -> dict[str, Any]:
    """Build an audit event as Graph returns it, in part."""
    return {
        "id": f"da-{number}",
        "activityDisplayName": "Add member to role",
        "result": "success",
    }


def _directory_audit_services(
    events: dict[str, list[dict[str, Any]]], reads: list[httpx2.Request], version: str = "beta"
) -> httpx2.MockTransport:
    """Fake Graph holding *events* per tenant under *version*, recording every read of them.

    A tenant's audit events come one per page, each page but the last with a next link, so a
    read of more than one follows the links.
    """

    def handler(request: httpx2.Request) -> httpx2.Response:
        held = events.get(bearer_tenant(request), [])
        if request.url.path == f"/{version}/auditLogs/directoryAudits":
            reads.append(request)
            index = int(request.url.params.get("$skiptoken", "0"))
            page: dict[str, Any] = {"value": held[index : index + 1]}
            if index + 1 < len(held):
                page["@odata.nextLink"] = (
                    f"https://graph.microsoft.com/{version}/auditLogs/directoryAudits"
                    f"?$skiptoken={index + 1}"
                )
            return httpx2.Response(200, json=page)
        return fake_services(request)

    return httpx2.MockTransport(handler)


@pytest.fixture
def audit_logs(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Any:
    """The example, run through ``main()`` with ``--include all``, writing to a temp dir.

    Its filter is :data:`AUDIT_FILTER`, as the command line would set it.
    """
    monkeypatch.setenv(ENV_PREFIX + "PARTNER_TENANT_ID", PARTNER_TENANT)
    monkeypatch.setenv(ENV_PREFIX + "USERNAME", USER)
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module = load_script(ENTRA_AUDIT_LOGS)
    monkeypatch.setattr(module, "OUT_DIR", tmp_path / "reports")
    monkeypatch.setattr(module, "FILTER", AUDIT_FILTER)
    return module


def _audit_logs_output(tmp_path: Path, tenant: str | None = None) -> Path:
    """Return where the example writes today's workbook, or with *tenant* that tenant's JSON."""
    today = datetime.date.today().isoformat()
    if tenant is None:
        return tmp_path / "reports" / f"EntraAuditLogs_{today}.xlsx"
    return tmp_path / "reports" / f"EntraAuditLogs_{tenant}_{today}.json"


@pytest.mark.integration
def test_audit_logs_writes_json_per_tenant_with_matches_and_a_count_workbook(
    fake_msal: FakeMsal,
    audit_logs: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    reads: list[httpx2.Request] = []
    held = [_directory_audit(1), _directory_audit(2), _directory_audit(3)]

    assert run_all(audit_logs, _directory_audit_services({TENANT_A: held}, reads)) == 0

    alpha_json = _audit_logs_output(tmp_path, "Alpha")
    workbook = _audit_logs_output(tmp_path)
    assert sorted(p.name for p in (tmp_path / "reports").iterdir()) == sorted(
        [alpha_json.name, workbook.name]
    )
    # Every page, whole, as Graph returned it.
    assert json.loads(alpha_json.read_text(encoding="utf-8")) == held
    assert capsys.readouterr().out == f"Wrote {workbook}\n"
    assert sheets(workbook) == {
        "Tenants": [
            (AUDIT_FILTER, None, None, None),
            ("Tenant", "TenantId", "Status", "AuditEvents"),
            ("Alpha", TENANT_A, "ok", 3),
            ("beta corp", TENANT_B, "ok", 0),
        ]
    }
    # The filter goes on the first page; next links carry their own query.
    firsts = [r for r in reads if "$skiptoken" not in r.url.params]
    assert [(bearer_tenant(r), r.url.params["$filter"]) for r in firsts] == [
        (TENANT_A, AUDIT_FILTER),
        (TENANT_B, AUDIT_FILTER),
    ]
    assert len(reads) == 4
    # Beta unless --v1 says otherwise.
    assert {(r.url.host, r.url.path) for r in reads} == {
        ("graph.microsoft.com", "/beta/auditLogs/directoryAudits")
    }
    assert sorted(
        r.getMessage() for r in caplog.records if r.filename == ENTRA_AUDIT_LOGS.name
    ) == [f"3 audit events match; wrote {alpha_json}", "No audit events match"]


@pytest.mark.integration
def test_audit_logs_v1_reads_the_v1_endpoint(
    fake_msal: FakeMsal, monkeypatch: pytest.MonkeyPatch, audit_logs: Any, tmp_path: Path
) -> None:
    monkeypatch.setattr(audit_logs, "V1", True)
    reads: list[httpx2.Request] = []
    transport = _directory_audit_services({TENANT_B: [_directory_audit(1)]}, reads, "v1.0")

    assert run_all(audit_logs, transport) == 0

    assert [(bearer_tenant(r), r.url.host, r.url.path) for r in reads] == [
        (TENANT_A, "graph.microsoft.com", "/v1.0/auditLogs/directoryAudits"),
        (TENANT_B, "graph.microsoft.com", "/v1.0/auditLogs/directoryAudits"),
    ]
    beta_json = _audit_logs_output(tmp_path, "beta_corp")
    assert json.loads(beta_json.read_text(encoding="utf-8")) == [_directory_audit(1)]
    rows = sheets(_audit_logs_output(tmp_path))["Tenants"]
    assert rows[0][0] == AUDIT_FILTER
    assert [row[3] for row in rows[2:]] == [0, 1]


@pytest.mark.integration
def test_audit_logs_report_goes_on_after_a_tenant_error(
    fake_msal: FakeMsal, audit_logs: Any, tmp_path: Path
) -> None:
    reads: list[httpx2.Request] = []
    held = _directory_audit_services({TENANT_B: [_directory_audit(1)]}, reads)

    def handler(request: httpx2.Request) -> httpx2.Response:
        path = "/beta/auditLogs/directoryAudits"
        if request.url.path == path and bearer_tenant(request) == TENANT_A:
            error = {
                "code": "Authentication_RequestFromUnsupportedUserRole",
                "message": "User is not in the allowed roles",
            }
            return httpx2.Response(403, json={"error": error})
        return held.handle_request(request)

    assert run_all(audit_logs, httpx2.MockTransport(handler)) == 1

    alpha, beta = sheets(_audit_logs_output(tmp_path))["Tenants"][2:]
    assert (alpha[0], alpha[1], alpha[3]) == ("Alpha", TENANT_A, None)
    assert alpha[2].startswith("error: ")
    assert "allowed roles" in alpha[2]
    assert beta == ("beta corp", TENANT_B, "ok", 1)


@pytest.mark.integration
def test_audit_logs_workbook_has_the_filter_title_and_a_table_below_it(
    audit_logs: Any, tmp_path: Path
) -> None:
    audit_logs.report(
        [
            TenantResult(Tenant(TENANT_A, "Alpha"), "ok", 2),
            TenantResult(Tenant(TENANT_B, "beta corp"), "auth_failed", error="AADSTS65001"),
        ]
    )
    sheet = load_workbook(_audit_logs_output(tmp_path))["Tenants"]
    assert sheet["A1"].value == AUDIT_FILTER
    assert sheet["A1"].font.b
    assert (sheet["A1"].font.sz, sheet["B3"].font.sz) == (20, 11)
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
    assert_consolas(_audit_logs_output(tmp_path))


@pytest.mark.integration
def test_audit_logs_writes_nothing_when_no_tenant_ran(
    audit_logs: Any, tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    audit_logs.report([])
    assert not (tmp_path / "reports").exists()
    assert capsys.readouterr().out == "No tenants ran; no workbook written.\n"


@pytest.mark.integration
def test_audit_logs_keeps_an_earlier_runs_files(
    fake_msal: FakeMsal,
    audit_logs: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    earlier_json = _audit_logs_output(tmp_path, "Alpha")
    earlier_workbook = _audit_logs_output(tmp_path)
    earlier_json.parent.mkdir(parents=True)
    earlier_json.write_bytes(b"earlier audit events")
    earlier_workbook.write_bytes(b"earlier workbook")

    transport = _directory_audit_services({TENANT_A: [_directory_audit(1)]}, [])
    assert run_all(audit_logs, transport) == 0

    assert earlier_json.read_bytes() == b"earlier audit events"
    assert earlier_workbook.read_bytes() == b"earlier workbook"
    new_json = earlier_json.with_name(f"{earlier_json.stem}_2.json")
    new_workbook = earlier_workbook.with_name(f"{earlier_workbook.stem}_2.xlsx")
    assert json.loads(new_json.read_text(encoding="utf-8")) == [_directory_audit(1)]
    assert sheets(new_workbook)["Tenants"][0][0] == AUDIT_FILTER
    assert capsys.readouterr().out == f"Wrote {new_workbook}\n"
    assert f"1 audit events match; wrote {new_json}" in caplog.messages
    assert_consolas(new_workbook)
