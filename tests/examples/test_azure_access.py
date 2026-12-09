"""Tests for examples/azure_access.py.

The live test runs on the ``pilot`` group of the tenants file, the group the getting
started guide has you make to try a first script on, as the partner account in the
config system. It only reads.
"""

from __future__ import annotations

import argparse
import datetime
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
    FakeMsal,
    bearer_tenant,
    fake_services,
    load_script,
)
from tests.examples._support import EXAMPLES_DIR, assert_consolas, run_all, sheets

AZURE_ACCESS = EXAMPLES_DIR / "azure_access.py"

# The example's workbook columns, below its title row.
COLUMNS = (
    "Tenant",
    "TenantId",
    "Status",
    "SubscriptionId",
    "SubscriptionName",
    "Actions",
    "NotActions",
    "DataActions",
    "NotDataActions",
)

PERMISSIONS = "/providers/Microsoft.Authorization/permissions"

SUB_1 = "51515151-0000-0000-0000-000000000001"
SUB_2 = "52525252-0000-0000-0000-000000000002"
SUB_3 = "53535353-0000-0000-0000-000000000003"
SUB_4 = "54545454-0000-0000-0000-000000000004"


def _set(
    actions: list[str],
    not_actions: list[str] | None = None,
    data_actions: list[str] | None = None,
) -> dict[str, list[str]]:
    """Build one permission set as ARM's permissions list returns it."""
    return {
        "actions": actions,
        "notActions": not_actions or [],
        "dataActions": data_actions or [],
        "notDataActions": [],
    }


# Owner's set, and the two a Global Administrator holds on every subscription.
OWNER = _set(["*"])
ELEVATE = _set(["Microsoft.Authorization/elevateAccess/action"])
READ_ACCESS = _set(
    ["Microsoft.Authorization/roleAssignments/read", "Microsoft.Authorization/roleDefinitions/read"]
)

# Contributor's set, shortened, with a data action as Storage Blob Data Reader has.
CONTRIBUTOR = _set(
    ["*"],
    ["Microsoft.Authorization/*/Delete", "Microsoft.Authorization/*/Write"],
    ["Microsoft.Storage/storageAccounts/blobServices/containers/blobs/read"],
)

REFUSED = {"error": {"code": "AuthorizationFailed", "message": "The client does not have it."}}


@dataclass
class FakeArm:
    """One tenant's Azure: its subscriptions and the account's permissions on each.

    Attributes:
        subscriptions: The subscriptions ARM lists for the account, ID to display name.
        permissions: Each subscription's permission sets. A subscription missing here gets a
            403 for its permissions request.
        subscriptions_status: The status ARM answers the subscription list with.
    """

    subscriptions: dict[str, str] = field(default_factory=dict)
    permissions: dict[str, list[dict[str, list[str]]]] = field(default_factory=dict)
    subscriptions_status: int = 200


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
        if path.startswith("/subscriptions/") and path.endswith(PERMISSIONS):
            assert params["api-version"] == "2022-04-01"
            sub = path.removeprefix("/subscriptions/").removesuffix(PERMISSIONS)
            if sub not in arm.permissions:
                return httpx2.Response(403, json=REFUSED)
            return httpx2.Response(200, json={"value": arm.permissions[sub]})
        return httpx2.Response(404, json={"error": {"code": "NotFound", "message": path}})

    return httpx2.MockTransport(handler)


@pytest.fixture
def azure_access(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Any:
    """The example, run through ``main()`` with ``--include all``, writing to a temp dir."""
    monkeypatch.setenv(ENV_PREFIX + "PARTNER_TENANT_ID", PARTNER_TENANT)
    monkeypatch.setenv(ENV_PREFIX + "USERNAME", USER)
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module = load_script(AZURE_ACCESS)
    monkeypatch.setattr(module, "OUT_DIR", tmp_path / "reports")
    return module


def _table(path: Path) -> list[tuple[Any, ...]]:
    """Read the workbook's table, header row first: every row below the title row."""
    return sheets(path)["Subscriptions"][1:]


def _logged(caplog: pytest.LogCaptureFixture) -> list[tuple[str, str]]:
    """The example's own log records, as level and message."""
    return [
        (r.levelname, r.getMessage()) for r in caplog.records if r.filename == AZURE_ACCESS.name
    ]


@pytest.mark.integration
def test_azure_access_lists_each_subscriptions_actions(
    fake_msal: FakeMsal,
    azure_access: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    arms = {
        # Alpha Prod: Owner through two groups, shown once, and the Global Administrator's sets.
        # Alpha Dev is listed, but ARM returns no permission set for it.
        TENANT_A: FakeArm(
            subscriptions={SUB_1: "Alpha Prod", SUB_2: "Alpha Dev"},
            permissions={SUB_1: [OWNER, OWNER, ELEVATE, READ_ACCESS], SUB_2: []},
        ),
        # Beta Prod: one set, so no numbers. Beta Dev's permissions request gets a 403.
        TENANT_B: FakeArm(
            subscriptions={SUB_3: "Beta Prod", SUB_4: "Beta Dev"},
            permissions={SUB_3: [CONTRIBUTOR]},
        ),
    }

    assert run_all(azure_access, _arm_services(arms)) == 0

    (path,) = (tmp_path / "reports").iterdir()
    assert path.name == f"AzureAccess_{datetime.date.today().isoformat()}.xlsx"
    assert capsys.readouterr().out == f"Wrote {path}\n"
    alpha = ("Alpha", TENANT_A, "ok")
    beta = ("beta corp", TENANT_B)
    alpha_prod_actions = (
        "1: *\n"
        "2: Microsoft.Authorization/elevateAccess/action\n"
        "3: Microsoft.Authorization/roleAssignments/read\n"
        "3: Microsoft.Authorization/roleDefinitions/read"
    )
    blob_read = "Microsoft.Storage/storageAccounts/blobServices/containers/blobs/read"
    excluded = "Microsoft.Authorization/*/Delete\nMicrosoft.Authorization/*/Write"
    failed = "Permissions request failed: 403 AuthorizationFailed"
    assert _table(path) == [
        COLUMNS,
        (*alpha, SUB_1, "Alpha Prod", alpha_prod_actions, None, None, None),
        (*alpha, SUB_2, "Alpha Dev", None, None, None, None),
        (*beta, "ok", SUB_3, "Beta Prod", "*", excluded, blob_read, None),
        (*beta, f"error: {failed}", SUB_4, "Beta Dev", None, None, None, None),
    ]
    assert _logged(caplog) == [
        (
            "INFO",
            f"Subscription Alpha Prod ({SUB_1}): actions 1: *; "
            "2: Microsoft.Authorization/elevateAccess/action; "
            "3: Microsoft.Authorization/roleAssignments/read; "
            "3: Microsoft.Authorization/roleDefinitions/read",
        ),
        ("INFO", f"Subscription Alpha Dev ({SUB_2}): no actions listed"),
        ("INFO", f"Subscription Beta Prod ({SUB_3}): actions *"),
        ("WARNING", f"Subscription Beta Dev ({SUB_4}): {failed}"),
    ]
    # Each customer was checked with the ARM client id before run() started.
    assert fake_msal.silent_calls(TENANT_A)[0] == (
        AZURE_POWERSHELL_CLIENT_ID,
        ("https://management.azure.com/.default",),
    )


@pytest.mark.integration
def test_azure_access_goes_on_after_a_tenant_error_and_shows_a_tenant_with_no_subscriptions(
    fake_msal: FakeMsal, azure_access: Any, tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    caplog.set_level(logging.INFO)
    arms = {TENANT_A: FakeArm(subscriptions_status=400), TENANT_B: FakeArm()}

    assert run_all(azure_access, _arm_services(arms)) == 1

    (path,) = (tmp_path / "reports").iterdir()
    alpha, beta = _table(path)[1:]
    assert alpha[:2] == ("Alpha", TENANT_A)
    assert alpha[2].startswith("error: ")
    assert "400 BadRequest" in alpha[2]
    assert alpha[3:] == (None,) * 6
    # No subscriptions listed: the subscription cells are blank.
    assert beta == ("beta corp", TENANT_B, "ok", *(None,) * 6)
    assert ("INFO", "No subscriptions listed") in _logged(caplog)


@pytest.mark.integration
def test_azure_access_workbook_has_a_title_and_a_table_below_it(
    tmp_path: Path, azure_access: Any
) -> None:
    subscription = {
        "SubscriptionId": SUB_1,
        "SubscriptionName": "Alpha Prod",
        "Actions": "1: *\n2: Microsoft.Authorization/elevateAccess/action",
        "NotActions": None,
        "DataActions": None,
        "NotDataActions": None,
        "Error": None,
    }
    azure_access.report(
        [
            TenantResult(Tenant(TENANT_A, "Alpha"), "ok", [subscription]),
            TenantResult(Tenant(TENANT_B, "beta corp"), "auth_failed", error="AADSTS65001"),
        ]
    )
    (path,) = (tmp_path / "reports").iterdir()
    sheet = load_workbook(path)["Subscriptions"]
    assert sheet["A1"].value == "Actions allowed on each Azure subscription"
    assert sheet["A1"].font.b
    assert (sheet["A1"].font.sz, sheet["A3"].font.sz) == (20, 11)
    # The title is in A1 alone, and runs on across B1:I1, which stay empty.
    assert not sheet.merged_cells.ranges
    assert [cell.value for cell in sheet[1][1:]] == [None] * 8
    assert list(sheet.iter_rows(min_row=2, values_only=True)) == [
        COLUMNS,
        ("Alpha", TENANT_A, "ok", SUB_1, "Alpha Prod", subscription["Actions"], None, None, None),
        ("beta corp", TENANT_B, "auth_failed: AADSTS65001", *(None,) * 6),
    ]
    assert sheet.freeze_panes == "A3"
    (table,) = sheet.tables.values()
    assert table.ref == "A2:I4"
    assert table.tableStyleInfo is not None
    assert table.tableStyleInfo.name == "TableStyleMedium8"
    # A permission cell wraps, so each action shows on its own line.
    assert sheet["F3"].alignment.wrap_text
    assert not sheet["D3"].alignment.wrap_text
    assert_consolas(path)


@pytest.mark.integration
def test_azure_access_writes_no_workbook_when_no_tenant_ran(
    tmp_path: Path, azure_access: Any, capsys: pytest.CaptureFixture[str]
) -> None:
    azure_access.report([])
    assert not (tmp_path / "reports").exists()
    assert capsys.readouterr().out == "No tenants ran; no workbook written.\n"


@pytest.mark.integration
def test_azure_access_keeps_an_earlier_workbook(
    tmp_path: Path, azure_access: Any, capsys: pytest.CaptureFixture[str]
) -> None:
    results = [TenantResult(Tenant(TENANT_A, "Alpha"), "ok", [])]
    azure_access.report(results)
    (first,) = (tmp_path / "reports").iterdir()
    earlier = first.read_bytes()

    azure_access.report(results)

    second = first.with_name(f"{first.stem}_2.xlsx")
    assert sorted(p.name for p in (tmp_path / "reports").iterdir()) == [first.name, second.name]
    assert first.read_bytes() == earlier
    assert capsys.readouterr().out == f"Wrote {first}\nWrote {second}\n"


@pytest.mark.unit
@pytest.mark.parametrize(
    ("sets", "expected"),
    [
        ([OWNER], {"Actions": "*"}),
        (
            [OWNER, CONTRIBUTOR],
            {
                "Actions": "1: *\n2: *",
                "NotActions": (
                    "2: Microsoft.Authorization/*/Delete\n2: Microsoft.Authorization/*/Write"
                ),
                "DataActions": (
                    "2: Microsoft.Storage/storageAccounts/blobServices/containers/blobs/read"
                ),
            },
        ),
        ([], {}),
    ],
    ids=["one set", "two sets", "none"],
)
def test_azure_access_permission_cells_number_the_sets_when_there_is_more_than_one(
    sets: list[dict[str, list[str]]], expected: dict[str, str]
) -> None:
    columns = ("Actions", "NotActions", "DataActions", "NotDataActions")
    blank = dict.fromkeys(columns)
    assert load_script(AZURE_ACCESS).permission_cells(sets) == {**blank, **expected}


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_azure_access_lists_actions_for_every_tenant(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module: Any = load_script(AZURE_ACCESS)
    module.OUT_DIR = tmp_path
    parser = argparse.ArgumentParser()
    cli.add_arguments(parser)

    code = cli.main(module, parser.parse_args(["--include", "pilot"]))

    assert code == 0
    (workbook,) = tmp_path.glob("AzureAccess_*.xlsx")
    header, *rows = _table(workbook)
    assert header == COLUMNS
    assert rows
    assert {row[2] for row in rows} == {"ok"}
