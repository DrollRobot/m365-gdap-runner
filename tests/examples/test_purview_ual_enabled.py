"""Tests for examples/purview_ual_enabled.py.

The live tests run on the ``pilot`` group of the tenants file, the group the getting
started guide has you make to try a first script on, as the partner account in the
config system. They only read.
"""

from __future__ import annotations

import argparse
import datetime
import json
import logging
from pathlib import Path
from typing import Any

import httpx2
import pytest
from azure_auth.constants import EXCHANGE_POWERSHELL_CLIENT_ID, GRAPH_CLI_CLIENT_ID
from openpyxl import load_workbook

from m365_gdap_runner import cli
from m365_gdap_runner.config.schema import ENV_PREFIX
from m365_gdap_runner.loader import Payload, payload_from_module
from m365_gdap_runner.runner import TenantResult, run_payload
from m365_gdap_runner.session import PartnerSession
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
    make_settings,
)
from tests.examples._support import EXAMPLES_DIR, assert_consolas, sheets

PURVIEW_UAL_ENABLED = EXAMPLES_DIR / "purview_ual_enabled.py"


def _example(path: Path) -> Payload:
    return payload_from_module(load_script(path), path.stem)


@pytest.mark.integration
def test_exchange_example_signs_in_to_exchange_and_runs_the_cmdlets(fake_msal: FakeMsal) -> None:
    payload = _example(PURVIEW_UAL_ENABLED)
    assert (payload.clients, payload.scopes) == (("exchange",), ())

    session = PartnerSession(make_settings(), transport=httpx2.MockTransport(_ual_services))
    session.login(payload.clients)
    tenants = session.list_tenants()
    ready = session.check_access(tenants, clients=payload.clients)
    results = run_payload(session, payload, tenants, ready=ready)

    assert [r.status for r in results] == ["ok", "ok"]
    assert [r.result for r in results] == [
        {"UnifiedAuditLogIngestionEnabled": True, "AuditDisabled": False},
        {"UnifiedAuditLogIngestionEnabled": False, "AuditDisabled": True},
    ]
    # Graph for the tenant list, Exchange for the cmdlets: two home sign-ins.
    assert [c.client_id for c in fake_msal.calls if c.method == "interactive"] == [
        GRAPH_CLI_CLIENT_ID,
        EXCHANGE_POWERSHELL_CLIENT_ID,
    ]
    # Each customer was checked with the Exchange client id before the cmdlets ran.
    assert fake_msal.silent_calls(TENANT_A)[0] == (
        EXCHANGE_POWERSHELL_CLIENT_ID,
        ("https://outlook.office365.com/.default",),
    )


def _ual_services(request: httpx2.Request) -> httpx2.Response:
    """Fake Exchange for the Purview UAL example.

    The UAL is on in tenant A and off in tenant B. :func:`fake_services` answers
    ``Get-OrganizationConfig``: mailbox auditing is on in tenant A and off in tenant B.
    """
    tenant = bearer_tenant(request)
    if request.url.path != f"/adminapi/beta/{tenant}/InvokeCommand":
        return fake_services(request)
    cmdlet = json.loads(request.content)["CmdletInput"]["CmdletName"]
    if cmdlet != "Get-AdminAuditLogConfig":
        return fake_services(request)
    config = {"UnifiedAuditLogIngestionEnabled": tenant == TENANT_A}
    return httpx2.Response(200, json={"value": [config]})


@pytest.fixture
def purview_ual_enabled(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Any:
    """The example, writing its workbook to a temp dir, as ``--output`` makes it."""
    module = load_script(PURVIEW_UAL_ENABLED)
    monkeypatch.setattr(module, "OUT_DIR", tmp_path / "reports")
    return module


@pytest.mark.integration
def test_purview_ual_enabled_example_writes_one_workbook_for_every_tenant(
    fake_msal: FakeMsal,
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
    purview_ual_enabled: Any,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    monkeypatch.setenv(ENV_PREFIX + "PARTNER_TENANT_ID", PARTNER_TENANT)
    monkeypatch.setenv(ENV_PREFIX + "USERNAME", USER)
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)

    parser = argparse.ArgumentParser()
    cli.add_arguments(parser)
    args = parser.parse_args(["--include", "all"])
    assert cli.main(purview_ual_enabled, args, transport=httpx2.MockTransport(_ual_services)) == 0

    (path,) = (tmp_path / "reports").iterdir()
    assert path.name == f"PurviewUalEnabled_{datetime.date.today().isoformat()}.xlsx"
    assert capsys.readouterr().out == f"Wrote {path}\n"
    assert sheets(path) == {
        "Tenants": [
            (
                "Tenant",
                "TenantId",
                "Status",
                "UnifiedAuditLogIngestionEnabled",
                "AuditDisabled",
                "Error",
            ),
            ("Alpha", TENANT_A, "ok", True, False, None),
            ("beta corp", TENANT_B, "ok", False, True, None),
        ]
    }
    assert [
        (r.levelname, r.getMessage())
        for r in caplog.records
        if r.filename == PURVIEW_UAL_ENABLED.name
    ] == [
        ("INFO", "Purview unified audit log is on"),
        ("INFO", "Mailbox auditing is on tenant-wide"),
        ("WARNING", "Purview unified audit log is off (UnifiedAuditLogIngestionEnabled is False)"),
        ("WARNING", "Mailbox auditing is off tenant-wide (AuditDisabled is True)"),
    ]


@pytest.mark.integration
def test_purview_ual_enabled_workbook_lists_the_tenants_that_failed(
    tmp_path: Path, purview_ual_enabled: Any
) -> None:
    purview_ual_enabled.report(
        [
            TenantResult(
                Tenant(TENANT_A, "Alpha"),
                "ok",
                {"UnifiedAuditLogIngestionEnabled": False, "AuditDisabled": True},
            ),
            TenantResult(Tenant(TENANT_B, "beta corp"), "auth_failed", error="AADSTS65001"),
        ]
    )
    (path,) = (tmp_path / "reports").iterdir()
    sheet = load_workbook(path)["Tenants"]
    assert list(sheet.iter_rows(min_row=2, values_only=True)) == [
        ("Alpha", TENANT_A, "ok", False, True, None),
        ("beta corp", TENANT_B, "auth_failed", None, None, "AADSTS65001"),
    ]
    assert sheet.freeze_panes == "A2"
    (table,) = sheet.tables.values()
    assert table.ref == "A1:F3"
    assert table.tableStyleInfo is not None
    assert table.tableStyleInfo.name == "TableStyleMedium8"


@pytest.mark.integration
def test_purview_ual_enabled_writes_no_workbook_when_no_tenant_ran(
    tmp_path: Path, purview_ual_enabled: Any, capsys: pytest.CaptureFixture[str]
) -> None:
    purview_ual_enabled.report([])
    assert not (tmp_path / "reports").exists()
    assert capsys.readouterr().out == "No tenants ran; no workbook written.\n"


@pytest.mark.integration
def test_purview_ual_enabled_keeps_an_earlier_workbook(
    tmp_path: Path, purview_ual_enabled: Any, capsys: pytest.CaptureFixture[str]
) -> None:
    settings = {"UnifiedAuditLogIngestionEnabled": True, "AuditDisabled": False}
    results = [TenantResult(Tenant(TENANT_A, "Alpha"), "ok", settings)]
    purview_ual_enabled.report(results)
    (first,) = (tmp_path / "reports").iterdir()
    earlier = first.read_bytes()

    purview_ual_enabled.report(results)

    second = first.with_name(f"{first.stem}_2.xlsx")
    assert sorted(p.name for p in (tmp_path / "reports").iterdir()) == [first.name, second.name]
    assert first.read_bytes() == earlier
    assert capsys.readouterr().out == f"Wrote {first}\nWrote {second}\n"
    assert_consolas(second)


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_purview_ual_enabled_reads_both_settings_for_every_tenant(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module: Any = load_script(PURVIEW_UAL_ENABLED)
    module.OUT_DIR = tmp_path
    parser = argparse.ArgumentParser()
    cli.add_arguments(parser)

    code = cli.main(module, parser.parse_args(["--include", "pilot"]))

    assert code == 0
    (workbook,) = tmp_path.glob("PurviewUalEnabled_*.xlsx")
    rows = list(load_workbook(workbook)["Tenants"].iter_rows(min_row=2, values_only=True))
    assert rows
    assert {row[2] for row in rows} == {"ok"}
    # UnifiedAuditLogIngestionEnabled and AuditDisabled, True or False for every tenant.
    assert all(isinstance(row[3], bool) and isinstance(row[4], bool) for row in rows), rows
