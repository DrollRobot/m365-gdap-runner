"""Tests for examples/password_expiration.py.

The live tests run on the ``pilot`` group of the tenants file, the group the getting
started guide has you make to try a first script on, as the partner account in the
config system. They only read.
"""

from __future__ import annotations

import argparse
import datetime
import logging
import re
from collections.abc import Mapping
from pathlib import Path
from typing import Any

import httpx2
import pytest
from azure_auth.constants import GRAPH_CLI_CLIENT_ID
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
from tests.examples._support import EXAMPLES_DIR, assert_consolas, run_all, sheets

PASSWORD_EXPIRATION = EXAMPLES_DIR / "password_expiration.py"

# The passwordValidityPeriodInDays Graph returns for a domain set to never expire.
NEVER_EXPIRE = 2147483647

# The example's workbook columns.
PASSWORD_COLUMNS = (
    "Tenant",
    "Status",
    "TenantId",
    "PasswordExpiration",
    "OnPremisesSyncEnabled",
    "CloudPasswordPolicyForPasswordSyncedUsersEnabled",
)


def _domain(
    name: str, days: int | None, *, verified: bool = True, managed: bool = True
) -> dict[str, Any]:
    """Build a domain as the list read returns it."""
    return {
        "id": name,
        "isVerified": verified,
        "authenticationType": "Managed" if managed else "Federated",
        "passwordValidityPeriodInDays": days,
    }


def _password_services(
    domains: dict[str, list[dict[str, Any]]],
    sync: Mapping[str, tuple[bool | None, bool | None]],
    *,
    refused: str | None = None,
) -> httpx2.MockTransport:
    """Fake Graph holding *domains* and on-prem sync settings per tenant.

    *sync* maps a tenant to its ``onPremisesSyncEnabled`` and
    ``cloudPasswordPolicyForPasswordSyncedUsersEnabled``. A tenant missing from it has a null
    ``onPremisesSyncEnabled`` and no sync object at all. The tenant *refused* names answers
    the sync settings read with a 403, as without Global Administrator.
    """

    def handler(request: httpx2.Request) -> httpx2.Response:
        tenant = bearer_tenant(request)
        path = request.url.path
        enabled, cloud_policy = sync.get(tenant, (None, None))
        if path == "/v1.0/domains":
            assert request.url.params["$select"] == (
                "id,isVerified,authenticationType,passwordValidityPeriodInDays"
            )
            return httpx2.Response(200, json={"value": domains.get(tenant, [])})
        if path == "/v1.0/organization":
            assert request.url.params["$select"] == "onPremisesSyncEnabled"
            return httpx2.Response(200, json={"value": [{"onPremisesSyncEnabled": enabled}]})
        if path == "/v1.0/directory/onPremisesSynchronization":
            assert request.url.params["$select"] == "features"
            if tenant == refused:
                error = {"code": "Authorization_RequestDenied", "message": "Insufficient."}
                return httpx2.Response(403, json={"error": error})
            features = {"cloudPasswordPolicyForPasswordSyncedUsersEnabled": cloud_policy}
            held = [{"features": features}] if tenant in sync else []
            return httpx2.Response(200, json={"value": held})
        return fake_services(request)

    return httpx2.MockTransport(handler)


def _password_result(policy: str, enabled: bool | None, cloud_policy: bool | None) -> Any:
    """Build what the example's run() returns for one tenant."""
    return {
        "PasswordExpiration": policy,
        "OnPremisesSyncEnabled": enabled,
        "CloudPasswordPolicyForPasswordSyncedUsersEnabled": cloud_policy,
    }


@pytest.fixture
def password_expiration(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Any:
    """The example, run through ``main()`` with ``--include all``, writing to a temp dir."""
    monkeypatch.setenv(ENV_PREFIX + "PARTNER_TENANT_ID", PARTNER_TENANT)
    monkeypatch.setenv(ENV_PREFIX + "USERNAME", USER)
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module = load_script(PASSWORD_EXPIRATION)
    monkeypatch.setattr(module, "OUT_DIR", tmp_path / "reports")
    return module


@pytest.mark.integration
def test_password_expiration_shows_each_tenants_policy_and_sync_settings(
    fake_msal: FakeMsal,
    password_expiration: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    domains = {
        TENANT_A: [
            _domain("alpha.onmicrosoft.com", NEVER_EXPIRE),
            _domain("alpha.example", NEVER_EXPIRE),
            # Left out: no user name can end in an unverified domain, and the policy does not
            # apply to a federated domain's users.
            _domain("new.alpha.example", 90, verified=False),
            _domain("sso.alpha.example", 90, managed=False),
        ],
        TENANT_B: [
            _domain("beta.onmicrosoft.com", 90),
            _domain("new.beta.example", NEVER_EXPIRE),
            _domain("beta.example", 90),
            _domain("old.beta.example", None),
        ],
    }
    # Alpha has never synced and has no sync object. Beta syncs, with the default setting.
    sync = {TENANT_B: (True, False)}

    assert run_all(password_expiration, _password_services(domains, sync)) == 0

    (path,) = (tmp_path / "reports").iterdir()
    assert path.name == f"PasswordExpiration_{datetime.date.today().isoformat()}.xlsx"
    assert capsys.readouterr().out == f"Wrote {path}\n"
    # Every domain is listed, even where the tenant's domains agree.
    agreed = "Set passwords to never expire (alpha.example, alpha.onmicrosoft.com)"
    mixed = (
        "90 days (beta.example, beta.onmicrosoft.com); Not set (old.beta.example); "
        "Set passwords to never expire (new.beta.example)"
    )
    assert sheets(path) == {
        "Tenants": [
            PASSWORD_COLUMNS,
            ("Alpha", "ok", TENANT_A, agreed, None, None),
            ("beta corp", "ok", TENANT_B, mixed, True, False),
        ]
    }
    assert [
        (r.levelname, r.getMessage())
        for r in caplog.records
        if r.filename == PASSWORD_EXPIRATION.name
    ] == [
        (
            "INFO",
            f"Password expiration: {agreed}. OnPremisesSyncEnabled is None. "
            "CloudPasswordPolicyForPasswordSyncedUsersEnabled is None.",
        ),
        (
            "INFO",
            f"Password expiration: {mixed}. OnPremisesSyncEnabled is True. "
            "CloudPasswordPolicyForPasswordSyncedUsersEnabled is False.",
        ),
    ]
    # Each tenant is asked for the least privileged scope for each read.
    assert (
        GRAPH_CLI_CLIENT_ID,
        (
            "https://graph.microsoft.com/Domain.Read.All",
            "https://graph.microsoft.com/User.Read",
            "https://graph.microsoft.com/OnPremDirectorySynchronization.Read.All",
        ),
    ) in fake_msal.silent_calls(TENANT_A)


@pytest.mark.integration
def test_password_expiration_goes_on_after_a_tenant_error(
    fake_msal: FakeMsal, password_expiration: Any, tmp_path: Path
) -> None:
    domains = {
        TENANT_A: [_domain("alpha.onmicrosoft.com", 90)],
        TENANT_B: [_domain("beta.onmicrosoft.com", 90)],
    }
    sync = {TENANT_A: (True, True), TENANT_B: (True, True)}
    transport = _password_services(domains, sync, refused=TENANT_A)

    assert run_all(password_expiration, transport) == 1

    (path,) = (tmp_path / "reports").iterdir()
    alpha, beta = sheets(path)["Tenants"][1:]
    assert (alpha[0], *alpha[2:]) == ("Alpha", TENANT_A, None, None, None)
    assert alpha[1].startswith("error: ")
    assert "403 Authorization_RequestDenied" in alpha[1]
    assert beta == ("beta corp", "ok", TENANT_B, "90 days (beta.onmicrosoft.com)", True, True)


@pytest.mark.integration
def test_password_expiration_workbook_lists_the_tenants_that_failed(
    tmp_path: Path, password_expiration: Any
) -> None:
    password_expiration.report(
        [
            TenantResult(
                Tenant(TENANT_A, "Alpha"),
                "ok",
                _password_result("90 days (alpha.example)", True, False),
            ),
            TenantResult(Tenant(TENANT_B, "beta corp"), "auth_failed", error="AADSTS65001"),
        ]
    )
    (path,) = (tmp_path / "reports").iterdir()
    sheet = load_workbook(path)["Tenants"]
    assert list(sheet.iter_rows(values_only=True)) == [
        PASSWORD_COLUMNS,
        ("Alpha", "ok", TENANT_A, "90 days (alpha.example)", True, False),
        ("beta corp", "auth_failed: AADSTS65001", TENANT_B, None, None, None),
    ]
    assert sheet.freeze_panes == "A2"
    (table,) = sheet.tables.values()
    assert table.ref == "A1:F3"
    assert table.tableStyleInfo is not None
    assert table.tableStyleInfo.name == "TableStyleMedium8"
    assert_consolas(path)


@pytest.mark.integration
def test_password_expiration_writes_no_workbook_when_no_tenant_ran(
    tmp_path: Path, password_expiration: Any, capsys: pytest.CaptureFixture[str]
) -> None:
    password_expiration.report([])
    assert not (tmp_path / "reports").exists()
    assert capsys.readouterr().out == "No tenants ran; no workbook written.\n"


@pytest.mark.integration
def test_password_expiration_keeps_an_earlier_workbook(
    tmp_path: Path, password_expiration: Any, capsys: pytest.CaptureFixture[str]
) -> None:
    result = _password_result("90 days (alpha.example)", None, None)
    results = [TenantResult(Tenant(TENANT_A, "Alpha"), "ok", result)]
    password_expiration.report(results)
    (first,) = (tmp_path / "reports").iterdir()
    earlier = first.read_bytes()

    password_expiration.report(results)

    second = first.with_name(f"{first.stem}_2.xlsx")
    assert sorted(p.name for p in (tmp_path / "reports").iterdir()) == [first.name, second.name]
    assert first.read_bytes() == earlier
    assert capsys.readouterr().out == f"Wrote {first}\nWrote {second}\n"


@pytest.mark.unit
@pytest.mark.parametrize(
    ("days", "expected"),
    [
        (2147483647, "Set passwords to never expire"),
        (90, "90 days"),
        (730, "730 days"),
        (None, "Not set"),
    ],
    ids=["never", "90", "730", "not set"],
)
def test_password_expiration_policy_reads_graphs_value(days: int | None, expected: str) -> None:
    assert load_script(PASSWORD_EXPIRATION).policy(days) == expected


@pytest.mark.unit
def test_password_expiration_summary_lists_the_domains_even_when_they_agree() -> None:
    module = load_script(PASSWORD_EXPIRATION)
    policies = {"contoso.onmicrosoft.com": "90 days", "contoso.com": "90 days"}
    assert module.summary(policies) == "90 days (contoso.com, contoso.onmicrosoft.com)"


@pytest.mark.unit
def test_password_expiration_summary_lists_each_policy_with_its_domains_sorted() -> None:
    module = load_script(PASSWORD_EXPIRATION)
    policies = {
        "fabrikam.com": "Set passwords to never expire",
        "contoso.onmicrosoft.com": "90 days",
        "Contoso.com": "90 days",
    }
    assert module.summary(policies) == (
        "90 days (Contoso.com, contoso.onmicrosoft.com); "
        "Set passwords to never expire (fabrikam.com)"
    )


# One policy, as the password expiration example writes it.
POLICY = r"(\d+ days|Not set|Set passwords to never expire)"


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_password_expiration_shows_a_policy_for_every_tenant(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module: Any = load_script(PASSWORD_EXPIRATION)
    module.OUT_DIR = tmp_path
    parser = argparse.ArgumentParser()
    cli.add_arguments(parser)

    code = cli.main(module, parser.parse_args(["--include", "pilot"]))

    assert code == 0
    (workbook,) = tmp_path.glob("PasswordExpiration_*.xlsx")
    rows = list(load_workbook(workbook)["Tenants"].iter_rows(min_row=2, values_only=True))
    assert rows
    assert {row[1] for row in rows} == {"ok"}
    # Each policy, with its domains.
    shape = rf"{POLICY} \(.+\)(; {POLICY} \(.+\))*"
    assert all(re.fullmatch(shape, str(row[3])) for row in rows), [row[3] for row in rows]
    # OnPremisesSyncEnabled, then CloudPasswordPolicyForPasswordSyncedUsersEnabled.
    assert {value for row in rows for value in row[4:6]} <= {True, False, None}
