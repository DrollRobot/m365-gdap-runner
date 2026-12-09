"""Tests for examples/service_principal_enabled.py."""

from __future__ import annotations

import argparse
import datetime
import json
import logging
import runpy
import sys
from pathlib import Path
from typing import Any

import httpx2
import pytest
from azure_auth.constants import GRAPH_CLI_CLIENT_ID
from openpyxl import load_workbook

import m365_gdap_runner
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
from tests.examples._support import EXAMPLES_DIR, assert_consolas, run_all, sheets

SERVICE_PRINCIPAL_ENABLED = EXAMPLES_DIR / "service_principal_enabled.py"

BACKUP_APP_ID = "cw000000-0000-0000-0000-000000000001"
REPORTER_APP_ID = "rp000000-0000-0000-0000-000000000002"
MAIL_APP_ID = "ml000000-0000-0000-0000-000000000003"


def _sp(object_id: str, name: str, app_id: str, *, enabled: bool) -> dict[str, Any]:
    """Build a service principal as the list read returns it."""
    return {"id": object_id, "appId": app_id, "displayName": name, "accountEnabled": enabled}


def _sp_services(
    apps: dict[str, list[dict[str, Any]]], changes: list[httpx2.Request]
) -> httpx2.MockTransport:
    """Fake Graph holding *apps* per tenant, recording every PATCH and DELETE it is sent.

    A read of one service principal returns it whole: as listed, plus ``tags``, which the list
    read leaves out. A PATCH changes nothing, so a later read still shows the old state. A
    DELETE removes the app, so a later read of it fails.
    """

    def handler(request: httpx2.Request) -> httpx2.Response:
        held = apps.get(bearer_tenant(request), [])
        path = request.url.path
        if path == "/v1.0/servicePrincipals":
            assert request.url.params["$select"] == "id,appId,displayName,accountEnabled"
            assert request.url.params["$top"] == "999"
            return httpx2.Response(200, json={"value": held})
        if path.startswith("/v1.0/servicePrincipals/"):
            if request.method == "PATCH":
                changes.append(request)
                return httpx2.Response(204)
            (app,) = [app for app in held if app["id"] == path.rsplit("/", 1)[1]]
            if request.method == "DELETE":
                changes.append(request)
                held.remove(app)
                return httpx2.Response(204)
            return httpx2.Response(200, json={**app, "tags": ["WindowsAzureActiveDirectoryApp"]})
        return fake_services(request)

    return httpx2.MockTransport(handler)


@pytest.fixture
def sp_enabled(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Any:
    """The example, run through ``main()`` with ``--include all``, writing to a temp dir.

    Its patterns are ``backup`` and the reporter app's ID, as the command line would set them.
    """
    monkeypatch.setenv(ENV_PREFIX + "PARTNER_TENANT_ID", PARTNER_TENANT)
    monkeypatch.setenv(ENV_PREFIX + "USERNAME", USER)
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module = load_script(SERVICE_PRINCIPAL_ENABLED)
    monkeypatch.setattr(module, "OUT_DIR", tmp_path / "reports")
    patterns = [module.pattern("backup"), module.pattern(REPORTER_APP_ID)]
    monkeypatch.setattr(module, "PATTERNS", patterns)
    return module


def _disable(monkeypatch: pytest.MonkeyPatch, module: Any) -> None:
    """Set what ``--disable`` sets."""
    monkeypatch.setattr(module, "DISABLE", True)
    monkeypatch.setattr(module, "SCOPES", ["Application.ReadWrite.All"])


def _delete(monkeypatch: pytest.MonkeyPatch, module: Any) -> None:
    """Set what ``--delete`` sets."""
    monkeypatch.setattr(module, "DELETE", True)
    monkeypatch.setattr(module, "SCOPES", ["Application.ReadWrite.All"])


def _output(tmp_path: Path, suffix: str = "xlsx") -> Path:
    """Return where the example writes today's workbook, or its JSON with ``json``."""
    today = datetime.date.today().isoformat()
    return tmp_path / "reports" / f"ServicePrincipalEnabled_{today}.{suffix}"


@pytest.mark.integration
def test_sp_enabled_reports_every_match_and_changes_nothing(
    fake_msal: FakeMsal,
    sp_enabled: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    changes: list[httpx2.Request] = []
    apps = {
        TENANT_A: [
            _sp("sp-a1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=True),
            _sp("sp-a2", "Reporter", REPORTER_APP_ID, enabled=False),
            _sp("sp-a3", "Mail", MAIL_APP_ID, enabled=True),
        ],
        TENANT_B: [_sp("sp-b1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=False)],
    }

    assert run_all(sp_enabled, _sp_services(apps, changes)) == 0

    assert changes == []
    path = _output(tmp_path)
    assert [p.name for p in path.parent.iterdir()] == [path.name]
    assert capsys.readouterr().out == f"Wrote {path}\n"
    assert sheets(path) == {
        "Tenants": [
            ("Tenant", "Status", "TenantId", "Contoso Cloud Backup", "Reporter"),
            ("Alpha", "ok", TENANT_A, "enabled", "disabled"),
            ("beta corp", "ok", TENANT_B, "disabled", None),
        ]
    }
    # Nothing is written while tenants run.
    assert [r for r in caplog.records if r.filename == SERVICE_PRINCIPAL_ENABLED.name] == []
    # A report asks only to read.
    assert (
        GRAPH_CLI_CLIENT_ID,
        ("https://graph.microsoft.com/Application.Read.All",),
    ) in fake_msal.silent_calls(TENANT_A)


@pytest.mark.integration
def test_sp_enabled_disable_turns_sign_in_off_where_it_is_on(
    fake_msal: FakeMsal, monkeypatch: pytest.MonkeyPatch, sp_enabled: Any, tmp_path: Path
) -> None:
    _disable(monkeypatch, sp_enabled)
    patches: list[httpx2.Request] = []
    apps = {
        TENANT_A: [
            _sp("sp-a1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=True),
            _sp("sp-a2", "Reporter", REPORTER_APP_ID, enabled=False),
        ],
        TENANT_B: [_sp("sp-b1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=True)],
    }

    assert run_all(sp_enabled, _sp_services(apps, patches)) == 0

    assert [(bearer_tenant(p), p.url.path) for p in patches] == [
        (TENANT_A, "/v1.0/servicePrincipals/sp-a1"),
        (TENANT_B, "/v1.0/servicePrincipals/sp-b1"),
    ]
    assert all(json.loads(p.content) == {"accountEnabled": False} for p in patches)
    assert sheets(_output(tmp_path))["Tenants"][1:] == [
        ("Alpha", "ok", TENANT_A, "disabled", "disabled"),
        ("beta corp", "ok", TENANT_B, "disabled", None),
    ]
    assert (
        GRAPH_CLI_CLIENT_ID,
        ("https://graph.microsoft.com/Application.ReadWrite.All",),
    ) in fake_msal.silent_calls(TENANT_A)


@pytest.mark.integration
def test_sp_enabled_exports_each_match_whole_keyed_by_tenant_id(
    fake_msal: FakeMsal,
    monkeypatch: pytest.MonkeyPatch,
    sp_enabled: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(sp_enabled, "EXPORT_JSON", True)
    # With --disable, the export shows each app as the run left it.
    _disable(monkeypatch, sp_enabled)
    apps = {
        TENANT_A: [
            _sp("sp-a1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=True),
            _sp("sp-a3", "Mail", MAIL_APP_ID, enabled=True),
        ]
    }

    assert run_all(sp_enabled, _sp_services(apps, [])) == 0

    path = _output(tmp_path, "json")
    assert capsys.readouterr().out == f"Wrote {_output(tmp_path)}\nWrote {path}\n"
    backup = _sp("sp-a1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=False)
    assert json.loads(path.read_text(encoding="utf-8")) == {
        TENANT_A: [{**backup, "tags": ["WindowsAzureActiveDirectoryApp"]}],
        TENANT_B: [],
    }


@pytest.mark.integration
def test_sp_enabled_delete_deletes_every_match(
    fake_msal: FakeMsal, monkeypatch: pytest.MonkeyPatch, sp_enabled: Any, tmp_path: Path
) -> None:
    _delete(monkeypatch, sp_enabled)
    changes: list[httpx2.Request] = []
    apps = {
        TENANT_A: [
            _sp("sp-a1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=True),
            _sp("sp-a2", "Reporter", REPORTER_APP_ID, enabled=False),
            _sp("sp-a3", "Mail", MAIL_APP_ID, enabled=True),
        ],
        TENANT_B: [_sp("sp-b1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=False)],
    }

    assert run_all(sp_enabled, _sp_services(apps, changes)) == 0

    # Enabled or not, every match is deleted; the app that does not match is left alone.
    assert [(bearer_tenant(r), r.method, r.url.path) for r in changes] == [
        (TENANT_A, "DELETE", "/v1.0/servicePrincipals/sp-a1"),
        (TENANT_A, "DELETE", "/v1.0/servicePrincipals/sp-a2"),
        (TENANT_B, "DELETE", "/v1.0/servicePrincipals/sp-b1"),
    ]
    assert [app["id"] for app in apps[TENANT_A]] == ["sp-a3"]
    assert sheets(_output(tmp_path))["Tenants"][1:] == [
        ("Alpha", "ok", TENANT_A, "deleted", "deleted"),
        ("beta corp", "ok", TENANT_B, "deleted", None),
    ]
    assert (
        GRAPH_CLI_CLIENT_ID,
        ("https://graph.microsoft.com/Application.ReadWrite.All",),
    ) in fake_msal.silent_calls(TENANT_A)


@pytest.mark.integration
def test_sp_enabled_delete_exports_each_match_as_it_was_before(
    fake_msal: FakeMsal, monkeypatch: pytest.MonkeyPatch, sp_enabled: Any, tmp_path: Path
) -> None:
    monkeypatch.setattr(sp_enabled, "EXPORT_JSON", True)
    _delete(monkeypatch, sp_enabled)
    changes: list[httpx2.Request] = []
    apps = {TENANT_A: [_sp("sp-a1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=True)]}

    # The fake fails a read of a deleted app, so this passes only if each is read first.
    assert run_all(sp_enabled, _sp_services(apps, changes)) == 0

    assert [r.url.path for r in changes] == ["/v1.0/servicePrincipals/sp-a1"]
    backup = _sp("sp-a1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=True)
    assert json.loads(_output(tmp_path, "json").read_text(encoding="utf-8")) == {
        TENANT_A: [{**backup, "tags": ["WindowsAzureActiveDirectoryApp"]}],
        TENANT_B: [],
    }


@pytest.mark.integration
def test_sp_enabled_workbook_lists_failed_tenants_and_apps_that_share_a_name(
    sp_enabled: Any, tmp_path: Path
) -> None:
    sp_enabled.report(
        [
            TenantResult(
                Tenant(TENANT_A, "Alpha"),
                "ok",
                [
                    _sp("sp-1", "Backup", "app-1", enabled=True),
                    _sp("sp-2", "Backup", "app-2", enabled=False),
                    {"id": "sp-3", "appId": "app-3", "accountEnabled": True},
                ],
            ),
            TenantResult(Tenant(TENANT_B, "beta corp"), "auth_failed", error="AADSTS65001"),
        ]
    )
    sheet = load_workbook(_output(tmp_path))["Tenants"]
    assert list(sheet.iter_rows(values_only=True)) == [
        # An app without a display name is shown by its app ID.
        ("Tenant", "Status", "TenantId", "app-3", "Backup"),
        ("Alpha", "ok", TENANT_A, "enabled", "disabled, enabled"),
        ("beta corp", "auth_failed: AADSTS65001", TENANT_B, None, None),
    ]
    assert sheet.freeze_panes == "A2"
    (table,) = sheet.tables.values()
    assert table.ref == "A1:E3"


@pytest.mark.integration
def test_sp_enabled_writes_nothing_when_no_tenant_ran(
    sp_enabled: Any, tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    sp_enabled.report([])
    assert not (tmp_path / "reports").exists()
    assert capsys.readouterr().out == "No tenants ran; nothing written.\n"


@pytest.mark.integration
def test_sp_enabled_keeps_an_earlier_runs_files(
    monkeypatch: pytest.MonkeyPatch,
    sp_enabled: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(sp_enabled, "EXPORT_JSON", True)
    earlier = [_output(tmp_path), _output(tmp_path, "json")]
    earlier[0].parent.mkdir(parents=True)
    for path in earlier:
        path.write_bytes(path.name.encode())
    app = _sp("sp-1", "Backup", BACKUP_APP_ID, enabled=True)

    sp_enabled.report([TenantResult(Tenant(TENANT_A, "Alpha"), "ok", [app])])

    for path in earlier:
        assert path.read_bytes() == path.name.encode()
    workbook, exported = (path.with_name(f"{path.stem}_2{path.suffix}") for path in earlier)
    assert capsys.readouterr().out == f"Wrote {workbook}\nWrote {exported}\n"
    assert json.loads(exported.read_text(encoding="utf-8")) == {TENANT_A: [app]}
    assert sheets(workbook)["Tenants"][1] == ("Alpha", "ok", TENANT_A, "enabled")
    assert_consolas(workbook)


def _refused_in_alpha(transport: httpx2.MockTransport) -> httpx2.MockTransport:
    """Wrap a fake Graph so Alpha refuses the app read, as without a role that may read it."""

    def handler(request: httpx2.Request) -> httpx2.Response:
        if request.url.path == "/v1.0/servicePrincipals" and bearer_tenant(request) == TENANT_A:
            error = {"code": "Authorization_RequestDenied", "message": "Insufficient privileges."}
            return httpx2.Response(403, json={"error": error})
        return transport.handle_request(request)

    return httpx2.MockTransport(handler)


@pytest.mark.integration
def test_sp_enabled_report_goes_on_after_a_tenant_error(
    fake_msal: FakeMsal, sp_enabled: Any, tmp_path: Path
) -> None:
    apps = {TENANT_B: [_sp("sp-b1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=True)]}

    assert run_all(sp_enabled, _refused_in_alpha(_sp_services(apps, []))) == 1

    alpha, beta = sheets(_output(tmp_path))["Tenants"][1:]
    assert (alpha[0], *alpha[2:]) == ("Alpha", TENANT_A, None)
    assert alpha[1].startswith("error: ")
    assert "403 Authorization_RequestDenied" in alpha[1]
    assert beta == ("beta corp", "ok", TENANT_B, "enabled")


@pytest.mark.integration
def test_sp_enabled_disable_goes_on_after_a_tenant_error(
    fake_msal: FakeMsal, monkeypatch: pytest.MonkeyPatch, sp_enabled: Any, tmp_path: Path
) -> None:
    _disable(monkeypatch, sp_enabled)
    patches: list[httpx2.Request] = []
    apps = {TENANT_B: [_sp("sp-b1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=True)]}

    assert run_all(sp_enabled, _refused_in_alpha(_sp_services(apps, patches))) == 1

    rows = sheets(_output(tmp_path))["Tenants"][1:]
    assert [(row[0], row[1].split(":")[0]) for row in rows] == [
        ("Alpha", "error"),
        ("beta corp", "ok"),
    ]
    assert rows[1][3] == "disabled"
    assert [(bearer_tenant(p), p.url.path) for p in patches] == [
        (TENANT_B, "/v1.0/servicePrincipals/sp-b1")
    ]


@pytest.mark.integration
def test_sp_enabled_delete_goes_on_after_a_tenant_refuses_one(
    fake_msal: FakeMsal, monkeypatch: pytest.MonkeyPatch, sp_enabled: Any, tmp_path: Path
) -> None:
    _delete(monkeypatch, sp_enabled)
    changes: list[httpx2.Request] = []
    apps = {
        TENANT_A: [
            _sp("sp-a1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=True),
            _sp("sp-a2", "Reporter", REPORTER_APP_ID, enabled=True),
        ],
        TENANT_B: [_sp("sp-b1", "Contoso Cloud Backup", BACKUP_APP_ID, enabled=True)],
    }
    transport = _sp_services(apps, changes)

    def handler(request: httpx2.Request) -> httpx2.Response:
        # Alpha refuses to delete its first match, as Graph does an app it will not let go.
        if request.method == "DELETE" and request.url.path.endswith("/sp-a1"):
            error = {"code": "Authorization_RequestDenied", "message": "Insufficient privileges."}
            return httpx2.Response(403, json={"error": error})
        return transport.handle_request(request)

    assert run_all(sp_enabled, httpx2.MockTransport(handler)) == 1

    # The refusal ends Alpha's run, so its other match stays; beta corp's is still deleted.
    assert [(bearer_tenant(r), r.url.path) for r in changes] == [
        (TENANT_B, "/v1.0/servicePrincipals/sp-b1")
    ]
    alpha, beta = sheets(_output(tmp_path))["Tenants"][1:]
    assert (alpha[0], *alpha[2:]) == ("Alpha", TENANT_A, None)
    assert alpha[1].startswith("error: ")
    assert beta == ("beta corp", "ok", TENANT_B, "deleted")


@pytest.mark.unit
def test_service_principal_pattern_is_case_insensitive_and_rejects_a_bad_regex() -> None:
    module = load_script(SERVICE_PRINCIPAL_ENABLED)
    assert module.pattern("BACKUP$").search("Contoso Cloud Backup")
    with pytest.raises(argparse.ArgumentTypeError, match=r"not a valid regular expression: '\('"):
        module.pattern("(")


@pytest.mark.unit
def test_service_principal_matches_display_name_or_app_id(monkeypatch: pytest.MonkeyPatch) -> None:
    module = load_script(SERVICE_PRINCIPAL_ENABLED)
    monkeypatch.setattr(module, "PATTERNS", [module.pattern("^backup"), module.pattern("^cw00")])
    assert module.is_match({"displayName": "Backup Tool", "appId": "x"})
    assert module.is_match({"displayName": "Other", "appId": "cw000000-0000"})
    assert not module.is_match({"displayName": "Cloud Backup", "appId": "x"})
    assert not module.is_match({})


@pytest.mark.unit
@pytest.mark.parametrize(
    ("flags", "expected"),
    [
        ([], ([("Application.Read.All", "Application.ReadWrite.All")], False, False)),
        (["--disable"], (["Application.ReadWrite.All"], True, False)),
        (["--delete"], (["Application.ReadWrite.All"], False, True)),
    ],
    ids=["read", "disable", "delete"],
)
def test_service_principal_flags_set_the_scopes_and_the_change(
    monkeypatch: pytest.MonkeyPatch, flags: list[str], expected: tuple[Any, bool, bool]
) -> None:
    seen: list[tuple[Any, bool, bool]] = []

    def fake_main(name: str, args: argparse.Namespace) -> int:
        script = sys.modules[name]
        seen.append((script.SCOPES, script.DISABLE, script.DELETE))
        return 0

    monkeypatch.setattr(m365_gdap_runner, "main", fake_main)
    monkeypatch.setattr(sys, "argv", ["service_principal_enabled.py", "Backup", *flags])
    with pytest.raises(SystemExit) as exc:
        runpy.run_path(str(SERVICE_PRINCIPAL_ENABLED), run_name="__main__")
    assert exc.value.code == 0
    assert seen == [expected]


@pytest.mark.unit
def test_service_principal_refuses_disable_with_delete(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    monkeypatch.setattr(
        sys, "argv", ["service_principal_enabled.py", "Backup", "--disable", "--delete"]
    )
    with pytest.raises(SystemExit) as exc:
        runpy.run_path(str(SERVICE_PRINCIPAL_ENABLED), run_name="__main__")
    assert exc.value.code == 2
    assert "argument --delete: not allowed with argument --disable" in capsys.readouterr().err
