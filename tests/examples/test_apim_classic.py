"""Tests for examples/apim_classic.py.

The live test runs on the ``pilot`` group of the tenants file, the group the getting
started guide has you make to try a first script on, as the partner account in the
config system. It only reads.
"""

from __future__ import annotations

import argparse
import datetime
import json
import logging
from collections.abc import Mapping
from dataclasses import dataclass, field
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
from tests.examples._support import EXAMPLES_DIR, assert_consolas, run_all, sheets

APIM_CLASSIC = EXAMPLES_DIR / "apim_classic.py"

# The example's workbook columns, below its title row.
COLUMNS = (
    "Tenant",
    "TenantId",
    "Status",
    "SubscriptionsVisible",
    "SubscriptionId",
    "SubscriptionName",
    "ResourceGroup",
    "Name",
    "Sku",
    "Created",
    "VnetType",
    "PublicNetworkAccess",
    "GatewayUrl",
    "DirectManagementApi",
)

TITLE = "Classic APIM instances created before 2026-11-19 (CVE-2026-139934)"

RESOURCE_GRAPH = "/providers/Microsoft.ResourceGraph/resources"
TENANT_ACCESS = "/tenant/access"

SUB_1 = "51515151-0000-0000-0000-000000000001"
SUB_2 = "52525252-0000-0000-0000-000000000002"
SUB_3 = "53535353-0000-0000-0000-000000000003"

REFUSED = {"error": {"code": "AuthorizationFailed", "message": "The client does not have it."}}


def _row(
    sub: str,
    group: str,
    name: str,
    sku: str,
    created: str,
    vnet: str,
    public: str,
) -> dict[str, Any]:
    """Build one row of the query's result, as Resource Graph returns it."""
    return {
        "subscriptionId": sub,
        "resourceGroup": group,
        "name": name,
        "skuName": sku,
        "createdAtUtc": created,
        "vnetType": vnet,
        "publicNetworkAccess": public,
        "gatewayUrl": f"https://{name}.azure-api.net",
    }


@dataclass
class FakeArm:
    """One tenant's Azure: its subscriptions, the query's rows, and each instance's setting.

    Attributes:
        subscriptions: The subscriptions ARM lists for the account, ID to display name.
        rows: The rows Resource Graph returns for the query, one per page.
        direct_access: Each instance's direct management API setting, by name. An instance
            missing here gets a 403.
        subscriptions_status: The status ARM answers the subscription list with.
        queries: Every Resource Graph request body, in order.
    """

    subscriptions: dict[str, str] = field(default_factory=dict)
    rows: list[dict[str, Any]] = field(default_factory=list)
    direct_access: dict[str, bool] = field(default_factory=dict)
    subscriptions_status: int = 200
    queries: list[dict[str, Any]] = field(default_factory=list)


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
        if path == RESOURCE_GRAPH:
            assert request.method == "POST"
            assert params["api-version"] == "2022-10-01"
            body = json.loads(request.content)
            arm.queries.append(body)
            # One row per page: every page but the last carries a token for the next.
            page = int(body["options"].get("$skipToken", 0))
            answer: dict[str, Any] = {"data": arm.rows[page : page + 1]}
            if page + 1 < len(arm.rows):
                answer["$skipToken"] = str(page + 1)
            return httpx2.Response(200, json=answer)
        if path.endswith(TENANT_ACCESS):
            assert params["api-version"] == "2024-05-01"
            name = path.removesuffix(TENANT_ACCESS).rsplit("/", 1)[1]
            if name not in arm.direct_access:
                return httpx2.Response(403, json=REFUSED)
            enabled = arm.direct_access[name]
            return httpx2.Response(200, json={"properties": {"enabled": enabled}})
        return httpx2.Response(404, json={"error": {"code": "NotFound", "message": path}})

    return httpx2.MockTransport(handler)


@pytest.fixture
def apim_classic(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Any:
    """The example, run through ``main()`` with ``--include all``, writing to a temp dir."""
    monkeypatch.setenv(ENV_PREFIX + "PARTNER_TENANT_ID", PARTNER_TENANT)
    monkeypatch.setenv(ENV_PREFIX + "USERNAME", USER)
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module = load_script(APIM_CLASSIC)
    monkeypatch.setattr(module, "OUT_DIR", tmp_path / "reports")
    return module


def _table(path: Path) -> list[tuple[Any, ...]]:
    """Read the workbook's table, header row first: every row below the title row."""
    return sheets(path)["Instances"][1:]


def _logged(caplog: pytest.LogCaptureFixture) -> list[tuple[str, str]]:
    """The example's own log records, as level and message."""
    return [
        (r.levelname, r.getMessage()) for r in caplog.records if r.filename == APIM_CLASSIC.name
    ]


@pytest.mark.integration
def test_apim_classic_lists_each_instance_and_its_direct_management_api(
    fake_msal: FakeMsal,
    apim_classic: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    # Alpha: two instances on two pages. apim-a2 has no creation date, and its direct
    # management API read gets a 403. Beta: a subscription, and no instance in it.
    alpha = FakeArm(
        subscriptions={SUB_1: "Alpha Prod", SUB_2: "Alpha Dev"},
        rows=[
            _row(SUB_1, "web", "apim-a1", "Developer", "2025-03-01T10:00:00Z", "None", "Enabled"),
            _row(SUB_2, "api", "apim-a2", "Premium", "", "Internal", "Disabled"),
        ],
        direct_access={"apim-a1": True},
    )
    beta = FakeArm(subscriptions={SUB_3: "Beta Prod"})

    assert run_all(apim_classic, _arm_services({TENANT_A: alpha, TENANT_B: beta})) == 0

    (path,) = (tmp_path / "reports").iterdir()
    assert path.name == f"ApimClassic_{datetime.date.today().isoformat()}.xlsx"
    assert capsys.readouterr().out == f"Wrote {path}\n"
    failed = "Direct management API read failed: 403 AuthorizationFailed"
    a1 = (SUB_1, "Alpha Prod", "web", "apim-a1", "Developer", "2025-03-01T10:00:00Z", "None")
    a2 = (SUB_2, "Alpha Dev", "api", "apim-a2", "Premium", None, "Internal")
    assert _table(path) == [
        COLUMNS,
        ("Alpha", TENANT_A, "ok", True, *a1, "Enabled", "https://apim-a1.azure-api.net", True),
        (
            "Alpha",
            TENANT_A,
            f"error: {failed}",
            True,
            *a2,
            "Disabled",
            "https://apim-a2.azure-api.net",
            None,
        ),
        ("beta corp", TENANT_B, "ok", True, *(None,) * 10),
    ]
    assert _logged(caplog) == [
        (
            "WARNING",
            "Classic APIM instance apim-a1 (Developer, created 2025-03-01T10:00:00Z); "
            "direct management API enabled: True",
        ),
        ("WARNING", f"Classic APIM instance apim-a2 (Premium, created None): {failed}"),
        ("INFO", "No Classic APIM instance created before 2026-11-19 in 1 visible subscription(s)"),
    ]
    # One query across the visible subscriptions; its second page is read with the token.
    first, second = alpha.queries
    assert first["subscriptions"] == [SUB_1, SUB_2]
    assert first["query"] == apim_classic.QUERY
    assert first["options"] == {"resultFormat": "objectArray", "$top": 1000}
    assert second["options"] == {"resultFormat": "objectArray", "$top": 1000, "$skipToken": "1"}
    assert [query["subscriptions"] for query in beta.queries] == [[SUB_3]]


@pytest.mark.integration
def test_apim_classic_goes_on_after_a_tenant_error_and_shows_a_tenant_with_no_subscriptions(
    fake_msal: FakeMsal, apim_classic: Any, tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    caplog.set_level(logging.INFO)
    beta = FakeArm()
    arms = {TENANT_A: FakeArm(subscriptions_status=400), TENANT_B: beta}

    assert run_all(apim_classic, _arm_services(arms)) == 1

    (path,) = (tmp_path / "reports").iterdir()
    alpha_row, beta_row = _table(path)[1:]
    assert alpha_row[:2] == ("Alpha", TENANT_A)
    assert alpha_row[2].startswith("error: ")
    assert "400 BadRequest" in alpha_row[2]
    assert alpha_row[3:] == (None,) * 11
    # No subscriptions visible: nothing to search.
    assert beta_row == ("beta corp", TENANT_B, "ok", *(None,) * 11)
    assert not beta.queries
    assert ("INFO", "No subscriptions visible") in _logged(caplog)


@pytest.mark.integration
def test_apim_classic_workbook_has_a_title_and_a_table_below_it(
    tmp_path: Path, apim_classic: Any
) -> None:
    instance = {
        "SubscriptionId": SUB_1,
        "SubscriptionName": "Alpha Prod",
        "ResourceGroup": "web",
        "Name": "apim-a1",
        "Sku": "Developer",
        "Created": "2025-03-01T10:00:00Z",
        "VnetType": "None",
        "PublicNetworkAccess": "Enabled",
        "GatewayUrl": "https://apim-a1.azure-api.net",
        "DirectManagementApi": False,
        "Error": None,
    }
    apim_classic.report(
        [
            TenantResult(
                Tenant(TENANT_A, "Alpha"),
                "ok",
                {"SubscriptionsVisible": True, "Instances": [instance]},
            ),
            TenantResult(Tenant(TENANT_B, "beta corp"), "auth_failed", error="AADSTS65001"),
        ]
    )
    (path,) = (tmp_path / "reports").iterdir()
    sheet = load_workbook(path)["Instances"]
    assert sheet["A1"].value == TITLE
    assert sheet["A1"].font.b
    assert (sheet["A1"].font.sz, sheet["A3"].font.sz) == (20, 11)
    # The title is in A1 alone, and runs on across B1:N1, which stay empty.
    assert not sheet.merged_cells.ranges
    assert [cell.value for cell in sheet[1][1:]] == [None] * 13
    cells = [value for key, value in instance.items() if key != "Error"]
    assert list(sheet.iter_rows(min_row=2, values_only=True)) == [
        COLUMNS,
        ("Alpha", TENANT_A, "ok", True, *cells),
        ("beta corp", TENANT_B, "auth_failed: AADSTS65001", *(None,) * 11),
    ]
    assert sheet.freeze_panes == "A3"
    (table,) = sheet.tables.values()
    assert table.ref == "A2:N4"
    assert table.tableStyleInfo is not None
    assert table.tableStyleInfo.name == "TableStyleMedium8"
    assert_consolas(path)


@pytest.mark.integration
def test_apim_classic_writes_no_workbook_when_no_tenant_ran(
    tmp_path: Path, apim_classic: Any, capsys: pytest.CaptureFixture[str]
) -> None:
    apim_classic.report([])
    assert not (tmp_path / "reports").exists()
    assert capsys.readouterr().out == "No tenants ran; no workbook written.\n"


@pytest.mark.integration
def test_apim_classic_keeps_an_earlier_workbook(
    tmp_path: Path, apim_classic: Any, capsys: pytest.CaptureFixture[str]
) -> None:
    found = {"SubscriptionsVisible": False, "Instances": []}
    results = [TenantResult(Tenant(TENANT_A, "Alpha"), "ok", found)]
    apim_classic.report(results)
    (first,) = (tmp_path / "reports").iterdir()
    earlier = first.read_bytes()

    apim_classic.report(results)

    second = first.with_name(f"{first.stem}_2.xlsx")
    assert sorted(p.name for p in (tmp_path / "reports").iterdir()) == [first.name, second.name]
    assert first.read_bytes() == earlier
    assert capsys.readouterr().out == f"Wrote {first}\nWrote {second}\n"


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_apim_classic_searches_every_tenant(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module: Any = load_script(APIM_CLASSIC)
    module.OUT_DIR = tmp_path
    parser = argparse.ArgumentParser()
    cli.add_arguments(parser)

    code = cli.main(module, parser.parse_args(["--include", "pilot"]))

    assert code == 0
    (workbook,) = tmp_path.glob("ApimClassic_*.xlsx")
    header, *rows = _table(workbook)
    assert header == COLUMNS
    assert rows
    assert {row[2] for row in rows} == {"ok"}
    assert {row[3] for row in rows} <= {True, None}
