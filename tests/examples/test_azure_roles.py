"""Tests for examples/azure_roles.py.

The live test runs on the ``pilot`` group of the tenants file, the group the getting
started guide has you make to try a first script on, as the partner account in the
config system. It only reads.
"""

from __future__ import annotations

import argparse
import base64
import datetime
import json
import logging
from collections.abc import Mapping
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import httpx2
import pytest
from azure_auth.constants import AZURE_POWERSHELL_CLIENT_ID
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
    USER_OID,
    FakeMsal,
    bearer_tenant,
    fake_services,
    load_script,
)
from tests.examples._support import EXAMPLES_DIR, assert_consolas, run_all, sheets

AZURE_ROLES = EXAMPLES_DIR / "azure_roles.py"

# The example's workbook columns.
ROLE_COLUMNS = (
    "Tenant",
    "TenantId",
    "Status",
    "Listed",
    "Role",
    "Scope",
    "SubscriptionName",
    "AssignedThrough",
    "PrincipalId",
    "AssignmentId",
    "Note",
    "Error",
)

# The role assignments of a scope, relative to the scope's path.
ROLE_ASSIGNMENTS = "/providers/Microsoft.Authorization/roleAssignments"
ROLE_DEFINITIONS = "/providers/Microsoft.Authorization/roleDefinitions/"

# Built-in role definitions, by GUID, and a custom one whose definition ARM refuses to return.
OWNER = "8e3af657-a8ff-443c-a75c-2fe8c4bcb635"
READER = "acdd72a7-3385-48ef-bd42-f606fba81ae7"
CUSTOM = "c0c0c0c0-0000-0000-0000-0000000000c0"
ROLE_NAMES = {OWNER: "Owner", READER: "Reader"}

SUB_1 = "51515151-0000-0000-0000-000000000001"
SUB_2 = "52525252-0000-0000-0000-000000000002"
SUB_3 = "53535353-0000-0000-0000-000000000003"
SUB_4 = "54545454-0000-0000-0000-000000000004"

# Scopes in those subscriptions.
SCOPE_1 = f"/subscriptions/{SUB_1}"
SCOPE_2 = f"/subscriptions/{SUB_2}"
SCOPE_3 = f"/subscriptions/{SUB_3}"
WEB = f"{SCOPE_1}/resourceGroups/web"

# A group in the customer tenant, and a partner group, as a GDAP customer's role assignment
# names it.
GROUP = "6a6a6a6a-0000-0000-0000-00000000006a"
PARTNER_GROUP = "6b6b6b6b-0000-0000-0000-00000000006b"

POWER_APPS_ALPHA = "/providers/Microsoft.PowerApps/environments/Default-alpha"
POWER_APPS_BETA = "/providers/Microsoft.PowerApps/environments/Default-beta"
MANAGEMENT_GROUP = "/providers/Microsoft.Management/managementGroups/beta-root"

REFUSED = {"error": {"code": "AuthorizationFailed", "message": "The client does not have it."}}


def _assignment(
    name: str,
    scope: str,
    role: str,
    principal_id: str = USER_OID,
    principal_type: str = "User",
) -> dict[str, Any]:
    """Build a role assignment as ARM's tenant-wide list returns it."""
    return {
        "id": f"{scope.rstrip('/')}{ROLE_ASSIGNMENTS}/{name}",
        "name": name,
        "properties": {
            "scope": scope,
            "roleDefinitionId": f"{ROLE_DEFINITIONS}{role}",
            "principalId": principal_id,
            "principalType": principal_type,
        },
    }


@dataclass
class FakeArm:
    """One tenant's Azure: its subscriptions and the account's role assignments.

    Attributes:
        subscriptions: The subscriptions ARM lists for the account, ID to display name.
        assignments: Every role assignment that applies to the account.
        tenant_wide_refused: ARM answers the tenant-wide list with a 403.
        subscriptions_status: The status ARM answers the subscription list with.
    """

    subscriptions: dict[str, str] = field(default_factory=dict)
    assignments: list[dict[str, Any]] = field(default_factory=list)
    tenant_wide_refused: bool = False
    subscriptions_status: int = 200


def _applies(assignment: Mapping[str, Any], subscription: str) -> bool:
    """Say whether a subscription's list returns an assignment: at, above or below it.

    Every management group counts as being above every subscription.
    """
    scope = str(assignment["properties"]["scope"]).lower()
    subscription = subscription.lower()
    return (
        scope == "/"
        or scope.startswith("/providers/microsoft.management/managementgroups/")
        or scope == subscription
        or scope.startswith(subscription + "/")
    )


def _in_subscription(assignment: Mapping[str, Any], subscription: str) -> dict[str, Any]:
    """Return an assignment as a subscription's list returns it: definition ID in its path."""
    properties = dict(assignment["properties"])
    properties["roleDefinitionId"] = subscription + properties["roleDefinitionId"]
    return {**assignment, "properties": properties}


def _arm_services(arms: Mapping[str, FakeArm]) -> httpx2.MockTransport:
    """Fake ARM holding each tenant's *arms* entry. Graph is :func:`fake_services`."""

    def handler(request: httpx2.Request) -> httpx2.Response:
        if request.url.host != "management.azure.com":
            return fake_services(request)
        arm = arms[bearer_tenant(request)]
        path = request.url.path
        params = request.url.params
        if path == "/subscriptions":
            assert params["api-version"] == "2022-12-01"
            if arm.subscriptions_status != 200:
                error = {"code": "BadRequest", "message": "Not now."}
                return httpx2.Response(arm.subscriptions_status, json={"error": error})
            subscriptions = [
                {"subscriptionId": sub, "displayName": name}
                for sub, name in arm.subscriptions.items()
            ]
            return httpx2.Response(200, json={"value": subscriptions})
        assert params["api-version"] == "2022-04-01"
        if path.endswith(ROLE_ASSIGNMENTS):
            assert params["$filter"] == f"assignedTo('{USER_OID}')"
            scope = path.removesuffix(ROLE_ASSIGNMENTS)
            if not scope:
                if arm.tenant_wide_refused:
                    return httpx2.Response(403, json=REFUSED)
                return httpx2.Response(200, json={"value": arm.assignments})
            listed = [_in_subscription(a, scope) for a in arm.assignments if _applies(a, scope)]
            return httpx2.Response(200, json={"value": listed})
        if ROLE_DEFINITIONS in path:
            guid = path.rsplit("/", 1)[1]
            if guid in ROLE_NAMES:
                return httpx2.Response(200, json={"properties": {"roleName": ROLE_NAMES[guid]}})
            return httpx2.Response(403, json=REFUSED)
        return httpx2.Response(404, json={"error": {"code": "NotFound", "message": path}})

    return httpx2.MockTransport(handler)


@pytest.fixture
def azure_roles(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Any:
    """The example, run through ``main()`` with ``--include all``, writing to a temp dir."""
    monkeypatch.setenv(ENV_PREFIX + "PARTNER_TENANT_ID", PARTNER_TENANT)
    monkeypatch.setenv(ENV_PREFIX + "USERNAME", USER)
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module = load_script(AZURE_ROLES)
    monkeypatch.setattr(module, "OUT_DIR", tmp_path / "reports")
    return module


@pytest.mark.integration
def test_azure_roles_lists_each_tenants_roles_tenant_wide_or_per_subscription(
    fake_msal: FakeMsal,
    azure_roles: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    arms = {
        # ARM lists Alpha's roles tenant-wide. Alpha Dev is listed, but no role on it is.
        TENANT_A: FakeArm(
            subscriptions={SUB_1: "Alpha Prod", SUB_2: "Alpha Dev"},
            assignments=[
                _assignment("a1", SCOPE_1, OWNER),
                _assignment("a2", WEB, READER, GROUP, "Group"),
                _assignment("a3", POWER_APPS_ALPHA, OWNER),
            ],
        ),
        # ARM refuses to list Beta's tenant-wide, so they are listed per subscription. The
        # management group's role is in both subscriptions' lists, and listed once. The Power
        # Apps role is outside subscriptions, so it is left out.
        TENANT_B: FakeArm(
            subscriptions={SUB_3: "Beta Prod", SUB_4: "Beta Dev"},
            assignments=[
                _assignment("b1", MANAGEMENT_GROUP, READER, PARTNER_GROUP, "ForeignGroup"),
                _assignment("b2", SCOPE_3, CUSTOM),
                _assignment("b3", POWER_APPS_BETA, OWNER),
            ],
            tenant_wide_refused=True,
        ),
    }

    assert run_all(azure_roles, _arm_services(arms)) == 0

    (path,) = (tmp_path / "reports").iterdir()
    assert path.name == f"AzureRoles_{datetime.date.today().isoformat()}.xlsx"
    assert capsys.readouterr().out == f"Wrote {path}\n"
    alpha = ("Alpha", TENANT_A, "ok", "tenant-wide")
    beta = ("beta corp", TENANT_B, "ok", "per subscription")
    foreign = ("ForeignGroup", PARTNER_GROUP)
    no_role = "Subscription listed, but no role on it was found"
    assert sheets(path) == {
        "Roles": [
            ROLE_COLUMNS,
            (*alpha, "Owner", POWER_APPS_ALPHA, None, "Direct", USER_OID, "a3", None, None),
            (*alpha, "Owner", SCOPE_1, "Alpha Prod", "Direct", USER_OID, "a1", None, None),
            (*alpha, "Reader", WEB, "Alpha Prod", "Group", GROUP, "a2", None, None),
            (*alpha, None, SCOPE_2, "Alpha Dev", None, None, None, no_role, None),
            (*beta, "Reader", MANAGEMENT_GROUP, None, *foreign, "b1", None, None),
            (*beta, CUSTOM, SCOPE_3, "Beta Prod", "Direct", USER_OID, "b2", None, None),
        ]
    }
    assert [
        (r.levelname, r.getMessage()) for r in caplog.records if r.filename == AZURE_ROLES.name
    ] == [
        ("INFO", f"Owner on {POWER_APPS_ALPHA}, assigned directly"),
        ("INFO", f"Owner on {SCOPE_1} (Alpha Prod), assigned directly"),
        ("INFO", f"Reader on {WEB} (Alpha Prod), assigned to Group {GROUP}"),
        ("WARNING", f"Subscription {SUB_2} (Alpha Dev) is listed, but no role on it was found"),
        (
            "WARNING",
            "ARM refused to list role assignments for the whole tenant (403 "
            "AuthorizationFailed). Listing them per subscription, which leaves out roles "
            "outside subscriptions.",
        ),
        (
            "WARNING",
            f"ARM refused to return role definition {CUSTOM} (403 AuthorizationFailed); "
            "showing its ID as the role",
        ),
        ("INFO", f"Reader on {MANAGEMENT_GROUP}, assigned to ForeignGroup {PARTNER_GROUP}"),
        ("INFO", f"{CUSTOM} on {SCOPE_3} (Beta Prod), assigned directly"),
    ]
    # Each customer was checked with the ARM client id before run() started.
    assert fake_msal.silent_calls(TENANT_A)[0] == (
        AZURE_POWERSHELL_CLIENT_ID,
        ("https://management.azure.com/.default",),
    )


@pytest.mark.integration
def test_azure_roles_goes_on_after_a_tenant_error_and_shows_a_tenant_with_no_roles(
    fake_msal: FakeMsal, azure_roles: Any, tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    caplog.set_level(logging.INFO)
    arms = {TENANT_A: FakeArm(subscriptions_status=400), TENANT_B: FakeArm()}

    assert run_all(azure_roles, _arm_services(arms)) == 1

    (path,) = (tmp_path / "reports").iterdir()
    alpha, beta = sheets(path)["Roles"][1:]
    assert alpha[:11] == ("Alpha", TENANT_A, "error", *(None,) * 8)
    assert "400 BadRequest" in alpha[11]
    blank = (None,) * 6
    assert beta == ("beta corp", TENANT_B, "ok", "tenant-wide", *blank, "No Azure roles", None)
    assert ("INFO", "No Azure roles") in [
        (r.levelname, r.getMessage()) for r in caplog.records if r.filename == AZURE_ROLES.name
    ]


@pytest.mark.integration
def test_azure_roles_workbook_lists_the_tenants_that_failed(
    tmp_path: Path, azure_roles: Any
) -> None:
    role = {
        "Role": "Owner",
        "Scope": SCOPE_1,
        "SubscriptionName": "Alpha Prod",
        "AssignedThrough": "Direct",
        "PrincipalId": USER_OID,
        "AssignmentId": "a1",
        "Note": None,
    }
    azure_roles.report(
        [
            TenantResult(
                Tenant(TENANT_A, "Alpha"), "ok", {"Listed": "tenant-wide", "Roles": [role]}
            ),
            TenantResult(Tenant(TENANT_B, "beta corp"), "auth_failed", error="AADSTS65001"),
        ]
    )
    (path,) = (tmp_path / "reports").iterdir()
    sheet = load_workbook(path)["Roles"]
    assert list(sheet.iter_rows(values_only=True)) == [
        ROLE_COLUMNS,
        ("Alpha", TENANT_A, "ok", "tenant-wide", *role.values(), None),
        ("beta corp", TENANT_B, "auth_failed", *(None,) * 8, "AADSTS65001"),
    ]
    assert sheet.freeze_panes == "A2"
    (table,) = sheet.tables.values()
    assert table.ref == "A1:L3"
    assert table.tableStyleInfo is not None
    assert table.tableStyleInfo.name == "TableStyleMedium8"
    assert_consolas(path)


@pytest.mark.integration
def test_azure_roles_writes_no_workbook_when_no_tenant_ran(
    tmp_path: Path, azure_roles: Any, capsys: pytest.CaptureFixture[str]
) -> None:
    azure_roles.report([])
    assert not (tmp_path / "reports").exists()
    assert capsys.readouterr().out == "No tenants ran; no workbook written.\n"


@pytest.mark.integration
def test_azure_roles_keeps_an_earlier_workbook(
    tmp_path: Path, azure_roles: Any, capsys: pytest.CaptureFixture[str]
) -> None:
    results = [
        TenantResult(Tenant(TENANT_A, "Alpha"), "ok", {"Listed": "tenant-wide", "Roles": []})
    ]
    azure_roles.report(results)
    (first,) = (tmp_path / "reports").iterdir()
    earlier = first.read_bytes()

    azure_roles.report(results)

    second = first.with_name(f"{first.stem}_2.xlsx")
    assert sorted(p.name for p in (tmp_path / "reports").iterdir()) == [first.name, second.name]
    assert first.read_bytes() == earlier
    assert capsys.readouterr().out == f"Wrote {first}\nWrote {second}\n"


def _token(claims: Mapping[str, Any]) -> str:
    """Build an unsigned JWT carrying *claims*."""
    payload = base64.urlsafe_b64encode(json.dumps(claims).encode()).rstrip(b"=").decode()
    return f"e30.{payload}.signature"


@pytest.mark.unit
def test_azure_roles_object_id_reads_the_oid_claim_as_a_lower_case_guid() -> None:
    module = load_script(AZURE_ROLES)
    assert module.object_id(_token({"oid": USER_OID.upper()})) == USER_OID


@pytest.mark.unit
def test_azure_roles_object_id_refuses_an_oid_that_is_not_a_guid() -> None:
    # The ID goes into ARM's $filter, so nothing but a GUID may get there.
    module = load_script(AZURE_ROLES)
    with pytest.raises(ValueError, match="badly formed"):
        module.object_id(_token({"oid": "x') or principalId eq ('y"}))


@pytest.mark.unit
@pytest.mark.parametrize(
    ("scope", "expected"),
    [
        (SCOPE_1, SUB_1),
        (f"/SUBSCRIPTIONS/{SUB_1.upper()}/resourceGroups/web", SUB_1),
        ("/", None),
        (MANAGEMENT_GROUP, None),
        (POWER_APPS_ALPHA, None),
        ("/providers/Microsoft.Subscription/aliases/subscriptions", None),
    ],
    ids=[
        "subscription",
        "resource group, upper case",
        "root",
        "management group",
        "power apps",
        "alias",
    ],
)
def test_azure_roles_subscription_id_reads_the_scopes_subscription(
    scope: str, expected: str | None
) -> None:
    assert load_script(AZURE_ROLES).subscription_id(scope) == expected


@pytest.mark.unit
@pytest.mark.parametrize(
    ("scopes", "expected"),
    [
        ([SCOPE_1], [SUB_2]),
        ([f"{SCOPE_2}/resourceGroups/web"], [SUB_1]),
        ([POWER_APPS_ALPHA], [SUB_1, SUB_2]),
        (["/"], []),
        ([MANAGEMENT_GROUP.upper()], []),
        ([], [SUB_1, SUB_2]),
    ],
    ids=["subscription", "resource group", "outside", "root", "management group", "none"],
)
def test_azure_roles_uncovered_lists_the_subscriptions_no_role_covers(
    scopes: list[str], expected: list[str]
) -> None:
    assert load_script(AZURE_ROLES).uncovered([SUB_1, SUB_2], scopes) == expected


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_azure_roles_lists_roles_for_every_tenant(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module: Any = load_script(AZURE_ROLES)
    module.OUT_DIR = tmp_path
    parser = argparse.ArgumentParser()
    cli.add_arguments(parser)

    code = cli.main(module, parser.parse_args(["--include", "pilot"]))

    assert code == 0
    (workbook,) = tmp_path.glob("AzureRoles_*.xlsx")
    rows = list(load_workbook(workbook)["Roles"].iter_rows(min_row=2, values_only=True))
    assert rows
    assert {row[2] for row in rows} == {"ok"}
    assert {row[3] for row in rows} <= {"tenant-wide", "per subscription"}
    # Every row is a role, a listed subscription with no role found, or a tenant with none.
    notes = {"Subscription listed, but no role on it was found", "No Azure roles"}
    assert all(isinstance(row[4], str) or row[10] in notes for row in rows), rows
