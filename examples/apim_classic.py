# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "m365-gdap-runner @ git+https://github.com/DrollRobot/m365-gdap-runner.git@v0.2.0",
#   "xlsxwriter>=3.3.4",
# ]
# ///
"""Example script: Azure API Management instances exposed to CVE-2026-139934 in each tenant.

CVE-2026-139934 let an unauthenticated attacker run administrative operations on an Azure API
Management (APIM) instance, including reading its stored secrets. It affects the Classic tiers
(Developer, Basic, Standard and Premium), not the v2 tiers or Consumption. Microsoft fixed the
platform on 2026-11-19, so an instance is exposed when it is on a Classic tier and was created
before then::

    uv run apim_classic.py --include all
    uv run apim_classic.py --include all --output reports

``run()`` lists the subscriptions the signed-in account can see, and searches them with one
Azure Resource Graph query for Classic APIM instances created before 2026-11-19. An instance
whose creation date Resource Graph does not return is kept, so a missing date never hides one.
For each instance found, it reads whether the instance's direct management API is turned on:
calls through it may not appear in the Activity log, so the log proves less for that instance.

A tenant where nothing is found is clean only as far as the account can see. Azure Resource
Manager (ARM) lists a subscription only where the account holds some Azure role, and Resource
Graph returns only the resources the account can read. ``SubscriptionsVisible`` is TRUE where
ARM listed any subscription, and blank where it listed none.

Each instance gets a warning. After the last tenant, ``report()`` writes one workbook with a
row per instance, under a title row, and one row for each tenant with none found or that
failed. A workbook never replaces another: where its name is taken, it gets the first free
``_2``, ``_3``, and so on.

Every request only reads.
"""

from __future__ import annotations

import datetime
import io
import logging
from collections.abc import Iterable
from pathlib import Path
from typing import Any, BinaryIO

import xlsxwriter
from azure_auth import ArmError
from azure_auth.sync import ArmClient

from m365_gdap_runner import TenantContext, TenantResult

logger = logging.getLogger(__name__)

# Azure Resource Manager only: no Graph, so no SCOPES.
CLIENTS = ["arm"]

# A report only reads, so one tenant's error is no reason to stop the others.
CONTINUE_ON_ERROR = True

# Where the workbook goes: the current folder. ``--output`` replaces it.
OUT_DIR = Path()

# Output files are named this, then today's date.
FILE_STEM = "ApimClassic"

# The API versions of the subscription list, Resource Graph and API Management.
SUBSCRIPTIONS_API = "2022-12-01"
RESOURCE_GRAPH_API = "2022-10-01"
APIM_API = "2024-05-01"

# Resource Graph's query endpoint.
RESOURCE_GRAPH = "/providers/Microsoft.ResourceGraph/resources"

# The day Microsoft fixed the platform. An instance created before it may have been exposed.
FIXED = "2026-11-19"

# Classic APIM instances created before FIXED, or with no creation date.
QUERY = f"""
resources
| where type =~ 'microsoft.apimanagement/service'
| extend skuName = tostring(sku.name), created = todatetime(properties.createdAtUtc)
| where skuName in~ ('Developer', 'Basic', 'Standard', 'Premium')
| where isnull(created) or created < datetime({FIXED})
| project subscriptionId, resourceGroup, name, skuName,
    createdAtUtc = tostring(properties.createdAtUtc),
    vnetType = tostring(properties.virtualNetworkType),
    publicNetworkAccess = tostring(properties.publicNetworkAccess),
    gatewayUrl = tostring(properties.gatewayUrl)
| order by subscriptionId asc, resourceGroup asc, name asc
"""

# Rows per Resource Graph page; the most it returns.
PAGE_SIZE = 1000

# The workbook columns of one instance, in order.
INSTANCE_COLUMNS = [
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
]

# The workbook's columns, in order, below the title row.
COLUMNS = ["Tenant", "TenantId", "Status", "SubscriptionsVisible", *INSTANCE_COLUMNS]

# The workbook's title row.
TITLE = f"Classic APIM instances created before {FIXED} (CVE-2026-139934)"

# Widest a column is made to fit its longest value, in characters.
MAX_COLUMN_WIDTH = 80

# The workbook's font, its size in points, and the title row's size.
FONT = "Consolas"
FONT_SIZE = 11
TITLE_FONT_SIZE = 20


def run(ctx: TenantContext) -> dict[str, Any]:
    """Find the tenant's Classic APIM instances created before :data:`FIXED`.

    Args:
        ctx: The tenant context supplied by the runner.

    Returns:
        ``SubscriptionsVisible``, whether ARM listed any subscription, and ``Instances``: one
        dict per instance, with a key per name in :data:`INSTANCE_COLUMNS` and ``Error``.
        ``Error`` is None, or for an instance whose direct management API could not be read,
        the error, with ``DirectManagementApi`` blank.
    """
    subscriptions = {
        str(sub["subscriptionId"]).lower(): str(sub.get("displayName") or sub["subscriptionId"])
        for sub in ctx.arm.get_all("/subscriptions", api_version=SUBSCRIPTIONS_API)
    }
    if not subscriptions:
        logger.info("No subscriptions visible")
        return {"SubscriptionsVisible": False, "Instances": []}

    instances: list[dict[str, Any]] = []
    for row in classic_instances(ctx.arm, subscriptions):
        instance: dict[str, Any] = {
            "SubscriptionId": row["subscriptionId"],
            "SubscriptionName": subscriptions.get(str(row["subscriptionId"]).lower()),
            "ResourceGroup": row["resourceGroup"],
            "Name": row["name"],
            "Sku": row["skuName"],
            # tostring() of a missing property is an empty string.
            "Created": row.get("createdAtUtc") or None,
            "VnetType": row.get("vnetType") or None,
            "PublicNetworkAccess": row.get("publicNetworkAccess") or None,
            "GatewayUrl": row.get("gatewayUrl") or None,
            "DirectManagementApi": None,
            "Error": None,
        }
        where = f"{instance['Name']} ({instance['Sku']}, created {instance['Created']})"
        try:
            instance["DirectManagementApi"] = direct_management_api(ctx.arm, instance)
        except ArmError as exc:
            instance["Error"] = f"Direct management API read failed: {exc.status} {exc.code}"
            logger.warning("Classic APIM instance %s: %s", where, instance["Error"])
        else:
            logger.warning(
                "Classic APIM instance %s; direct management API enabled: %s",
                where,
                instance["DirectManagementApi"],
            )
        instances.append(instance)
    if not instances:
        logger.info(
            "No Classic APIM instance created before %s in %d visible subscription(s)",
            FIXED,
            len(subscriptions),
        )
    return {"SubscriptionsVisible": True, "Instances": instances}


def classic_instances(arm: ArmClient, subscriptions: Iterable[str]) -> list[dict[str, Any]]:
    """Run :data:`QUERY` in Resource Graph across the subscriptions, every page.

    Args:
        arm: The tenant's ARM client.
        subscriptions: The IDs of the subscriptions to search.

    Returns:
        Every row of the query's result, in order.

    Raises:
        ArmError: If Resource Graph returns an error.
    """
    options: dict[str, Any] = {"resultFormat": "objectArray", "$top": PAGE_SIZE}
    body = {"subscriptions": list(subscriptions), "query": QUERY, "options": options}
    rows: list[dict[str, Any]] = []
    while True:
        page = arm.post(RESOURCE_GRAPH, json=body, api_version=RESOURCE_GRAPH_API)
        rows.extend(page.get("data") or [])
        token = page.get("$skipToken")
        if not token:
            return rows
        options["$skipToken"] = token


def direct_management_api(arm: ArmClient, instance: dict[str, Any]) -> Any:
    """Read whether an instance's direct management API is turned on.

    Args:
        arm: The tenant's ARM client.
        instance: The instance, with its ``SubscriptionId``, ``ResourceGroup`` and ``Name``.

    Returns:
        The ``enabled`` property of the instance's ``access`` tenant settings, as API
        Management returns it.

    Raises:
        ArmError: If API Management returns an error.
    """
    path = (
        f"/subscriptions/{instance['SubscriptionId']}/resourceGroups/{instance['ResourceGroup']}"
        f"/providers/Microsoft.ApiManagement/service/{instance['Name']}/tenant/access"
    )
    return (arm.get(path, api_version=APIM_API).get("properties") or {}).get("enabled")


def report(results: list[TenantResult]) -> None:
    """Write one workbook with a row per instance, as a filterable table under a title.

    Args:
        results: Every tenant's result, in run order. A tenant that failed, or where none
            was found, gets one row with its status and error in its Status cell, as
            :func:`_status` writes them, and blank instance cells. An instance whose direct
            management API could not be read has ``error:`` and the error as its Status.
    """
    if not results:
        print("No tenants ran; no workbook written.")
        return
    rows = []
    for result in results:
        tenant = [result.tenant.display_name, result.tenant.tenant_id]
        found = result.result if isinstance(result.result, dict) else {}
        # TRUE, or blank: a blank cell says no subscription was visible.
        visible = found.get("SubscriptionsVisible") or None
        instances = found.get("Instances") or []
        if not instances:
            rows.append([*tenant, _status(result), visible, *[None] * len(INSTANCE_COLUMNS)])
        for instance in instances:
            error = instance.get("Error")
            status = f"error: {error}" if error else _status(result)
            cells = [instance.get(column) for column in INSTANCE_COLUMNS]
            rows.append([*tenant, status, visible, *cells])
    options = {
        # Every cell's font, unless its format says otherwise. With no font scheme, Excel shows
        # FONT itself, not the theme's font, Calibri.
        "default_format_properties": {
            "font_name": FONT,
            "font_size": FONT_SIZE,
            "font_scheme": "none",
        },
        # Text stays text, never a formula or a link.
        "strings_to_formulas": False,
        "strings_to_urls": False,
    }
    data = io.BytesIO()
    with xlsxwriter.Workbook(data, options) as workbook:
        sheet = workbook.add_worksheet("Instances")
        title = workbook.add_format({"bold": True, "font_size": TITLE_FONT_SIZE})
        sheet.write(0, 0, TITLE, title)
        sheet.add_table(
            1,
            0,
            len(rows) + 1,
            len(COLUMNS) - 1,
            {
                "name": "Instances",
                "style": "Table Style Medium 8",
                "columns": [{"header": column} for column in COLUMNS],
                "data": rows,
            },
        )
        sheet.freeze_panes(2, 0)
        # The title runs on across the empty cells to its right, so it is left out of the widths.
        for number, column in enumerate(zip(COLUMNS, *rows, strict=True)):
            longest = max(len(str(value)) for value in column if value is not None)
            sheet.set_column(number, number, min(longest + 2, MAX_COLUMN_WIDTH))

    path, file = _create(f"{FILE_STEM}_{datetime.date.today().isoformat()}", ".xlsx")
    with file:
        file.write(data.getvalue())
    print(f"Wrote {path}")


def _status(result: TenantResult) -> str:
    """Return a tenant's Status cell.

    Args:
        result: The tenant's result.

    Returns:
        Its status, such as ``ok``, and where it has an error, a colon and the error after it,
        such as ``auth_failed: AADSTS50020 ...``.
    """
    return f"{result.status}: {result.error}" if result.error else result.status


def _create(stem: str, suffix: str) -> tuple[Path, BinaryIO]:
    """Create a new file in :data:`OUT_DIR`, never one that is already there.

    Each name is created only if it does not exist, so an earlier run's file is never
    replaced.

    Args:
        stem: The file name before its suffix, such as ``ApimClassic_2026-12-08``.
        suffix: The file name's suffix, such as ``.xlsx``.

    Returns:
        Where the file is, and the file, open for writing bytes. The name is *stem* and
        *suffix*, or where that is taken, the first free one with ``_2``, ``_3``, and so on
        between them.
    """
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    path = OUT_DIR / f"{stem}{suffix}"
    number = 1
    while True:
        try:
            return path, path.open("xb")
        except FileExistsError:
            number += 1
            path = OUT_DIR / f"{stem}_{number}{suffix}"


if __name__ == "__main__":
    import argparse

    from m365_gdap_runner import add_arguments, main

    parser = argparse.ArgumentParser(
        description="Azure API Management instances exposed to CVE-2026-139934 in each tenant."
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=OUT_DIR,
        metavar="DIR",
        help="Folder for the workbook (default: the current folder).",
    )
    add_arguments(parser)
    args = parser.parse_args()
    OUT_DIR = args.output
    raise SystemExit(main(__name__, args))
