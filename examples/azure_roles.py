# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "m365-gdap-runner @ git+https://github.com/DrollRobot/m365-gdap-runner.git@v0.2.0",
#   "xlsxwriter>=3.3.4",
# ]
# ///
"""Example script: the signed-in account's Azure roles in each tenant.

Lists the Azure role assignments that apply to the signed-in account in each tenant: the
role, the scope it applies to, and whether it is assigned to the account itself or to a group
the account is in. Azure roles are separate from Entra roles. Global Administrator, an Entra
role, gives no access to Azure resources by itself. The account is the partner account in a
GDAP tenant, and the tenant's ``m365_username`` in a tenant that signs in on its own::

    uv run azure_roles.py --include all
    uv run azure_roles.py --include all --output reports

``run()`` reads the account's object ID from its Azure Resource Manager (ARM) token. It asks
ARM for every role assignment in the tenant that applies to that ID, including those held
through groups (ARM's ``assignedTo()`` filter). ARM lets some accounts list role assignments
for the whole tenant and refuses others with a 403. Where it refuses, ``run()`` asks one
subscription at a time instead. That finds every role on or under a subscription, and every
role inherited from a management group or the tenant root. It leaves out roles on other
scopes, such as a Power Apps environment. The ``Listed`` column says which way each tenant's
roles were listed: ``tenant-wide`` or ``per subscription``.

ARM lists a subscription only where the account holds a role that covers it. A listed
subscription with no role found means ARM left that role out of its answer. That subscription
gets a row and a warning saying so, never a "no roles" row.

Each role gets a log line. After the last tenant, ``report()`` writes one workbook with a row
per role, and one row for each tenant that has no roles or that failed. A workbook never
replaces another: where its name is taken, it gets the first free ``_2``, ``_3``, and so on.

Every request only reads.
"""

from __future__ import annotations

import base64
import datetime
import io
import json
import logging
import uuid
from collections.abc import Iterable, Mapping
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
FILE_STEM = "AzureRoles"

# The API versions of Microsoft.Authorization (role assignments and role definitions), and of
# the subscription list.
AUTHORIZATION_API = "2022-04-01"
SUBSCRIPTIONS_API = "2022-12-01"

# The role assignments of a scope, relative to the scope's path.
ROLE_ASSIGNMENTS = "providers/Microsoft.Authorization/roleAssignments"

# What every management group's scope starts with, lower-cased.
MANAGEMENT_GROUP_SCOPE = "/providers/microsoft.management/managementgroups/"

# The values of the Listed column: how ``run()`` listed a tenant's role assignments.
TENANT_WIDE = "tenant-wide"
PER_SUBSCRIPTION = "per subscription"

# What a subscription's row says when it is listed but no role on it was found.
NO_ROLE_FOUND = "Subscription listed, but no role on it was found"

# What a tenant's one row says when the account has no Azure role there.
NO_ROLES = "No Azure roles"

# The workbook columns of one role, in order: the keys of each role ``run()`` returns.
ROLE_COLUMNS = [
    "Role",
    "Scope",
    "SubscriptionName",
    "AssignedThrough",
    "PrincipalId",
    "AssignmentId",
    "Note",
]

# The workbook's columns, in order.
COLUMNS = ["Tenant", "TenantId", "Status", "Listed", *ROLE_COLUMNS, "Error"]

# The workbook's font, and its size in points.
FONT = "Consolas"
FONT_SIZE = 11


def run(ctx: TenantContext) -> dict[str, Any]:
    """List the Azure role assignments that apply to the signed-in account in the tenant.

    Args:
        ctx: The tenant context supplied by the runner.

    Returns:
        ``Listed``, :data:`TENANT_WIDE` or :data:`PER_SUBSCRIPTION`, and ``Roles``: one dict
        per role assignment, with a key per name in :data:`ROLE_COLUMNS`, sorted by scope and
        then role. A listed subscription with no role found adds one entry with no role and
        :data:`NO_ROLE_FOUND` as its note.
    """
    token = ctx.auth.acquire_token(ctx.arm.scopes, client_id=ctx.arm.client_id).token
    oid = object_id(token)
    subscriptions = {
        str(sub["subscriptionId"]).lower(): str(sub.get("displayName") or sub["subscriptionId"])
        for sub in ctx.arm.get_all("/subscriptions", api_version=SUBSCRIPTIONS_API)
    }
    listed, assignments = list_assignments(ctx.arm, oid, subscriptions)

    names: dict[str, str] = {}
    roles: list[dict[str, Any]] = []
    for assignment in assignments:
        properties = assignment["properties"]
        scope = str(properties["scope"])
        principal_id = str(properties["principalId"])
        roles.append(
            {
                "Role": role_name(ctx.arm, str(properties["roleDefinitionId"]), names),
                "Scope": scope,
                "SubscriptionName": subscriptions.get(subscription_id(scope) or ""),
                "AssignedThrough": (
                    "Direct" if principal_id.lower() == oid else str(properties["principalType"])
                ),
                "PrincipalId": principal_id,
                "AssignmentId": str(assignment["name"]),
                "Note": None,
            }
        )
    roles.sort(key=lambda role: (role["Scope"].lower(), role["Role"].lower()))
    for role in roles:
        where = role["Scope"]
        if role["SubscriptionName"]:
            where += f" ({role['SubscriptionName']})"
        if role["AssignedThrough"] == "Direct":
            logger.info("%s on %s, assigned directly", role["Role"], where)
        else:
            logger.info(
                "%s on %s, assigned to %s %s",
                role["Role"],
                where,
                role["AssignedThrough"],
                role["PrincipalId"],
            )

    for missed in uncovered(subscriptions, [role["Scope"] for role in roles]):
        logger.warning(
            "Subscription %s (%s) is listed, but no role on it was found",
            missed,
            subscriptions[missed],
        )
        roles.append(
            {
                "Role": None,
                "Scope": f"/subscriptions/{missed}",
                "SubscriptionName": subscriptions[missed],
                "AssignedThrough": None,
                "PrincipalId": None,
                "AssignmentId": None,
                "Note": NO_ROLE_FOUND,
            }
        )
    if not roles:
        logger.info(NO_ROLES)
    return {"Listed": listed, "Roles": roles}


def object_id(token: str) -> str:
    """Return the object ID in an access token's ``oid`` claim.

    The claim is read without checking the token's signature. The token came from Entra,
    and only the resource it is sent to checks it.

    Args:
        token: An access token, as a JWT.

    Returns:
        The object ID, as a lower-case GUID.

    Raises:
        KeyError: If the token has no ``oid`` claim.
        ValueError: If the token cannot be decoded, or the claim is not a GUID. ``run()``
            puts the ID in a ``$filter``, so anything else is refused.
    """
    payload = token.split(".")[1]
    claims = json.loads(base64.urlsafe_b64decode(payload + "=" * (-len(payload) % 4)))
    return str(uuid.UUID(str(claims["oid"])))


def list_assignments(
    arm: ArmClient, oid: str, subscriptions: Iterable[str]
) -> tuple[str, list[dict[str, Any]]]:
    """List the role assignments that apply to an object ID, tenant-wide where ARM allows it.

    Args:
        arm: The tenant's ARM client.
        oid: The object ID, as a GUID.
        subscriptions: The IDs of the subscriptions ARM lists for the account.

    Returns:
        How they were listed, :data:`TENANT_WIDE` or :data:`PER_SUBSCRIPTION`, and the
        assignments, as ARM returns them. Per subscription, an assignment inherited by more
        than one subscription is listed once.

    Raises:
        ArmError: If ARM refuses a request, other than the tenant-wide list with a 403.
    """
    params = {"$filter": f"assignedTo('{oid}')"}
    try:
        return TENANT_WIDE, arm.get_all(
            f"/{ROLE_ASSIGNMENTS}", api_version=AUTHORIZATION_API, params=params
        )
    except ArmError as exc:
        if exc.status != 403:
            raise
        logger.warning(
            "ARM refused to list role assignments for the whole tenant (403 %s). Listing them "
            "per subscription, which leaves out roles outside subscriptions.",
            exc.code,
        )
    found: dict[str, dict[str, Any]] = {}
    for subscription in subscriptions:
        for assignment in arm.get_all(
            f"/subscriptions/{subscription}/{ROLE_ASSIGNMENTS}",
            api_version=AUTHORIZATION_API,
            params=params,
        ):
            found.setdefault(str(assignment["id"]).lower(), assignment)
    return PER_SUBSCRIPTION, list(found.values())


def role_name(arm: ArmClient, definition_id: str, names: dict[str, str]) -> str:
    """Return a role's name, reading its definition from ARM the first time.

    Args:
        arm: The tenant's ARM client.
        definition_id: The role definition's ID, as a role assignment gives it.
        names: The names read so far, by role definition GUID. A name read here is added.

    Returns:
        The role's name. Where ARM refuses to return the definition, a warning is logged and
        the role definition's GUID stands in for the name.
    """
    guid = definition_id.rsplit("/", 1)[-1].lower()
    if guid not in names:
        try:
            definition = arm.get(definition_id, api_version=AUTHORIZATION_API)
            names[guid] = str(definition["properties"]["roleName"])
        except ArmError as exc:
            logger.warning(
                "ARM refused to return role definition %s (%s %s); showing its ID as the role",
                guid,
                exc.status,
                exc.code,
            )
            names[guid] = guid
    return names[guid]


def subscription_id(scope: str) -> str | None:
    """Return the subscription a scope is in.

    Args:
        scope: A role assignment's scope, such as
            ``/subscriptions/<id>/resourceGroups/<name>``.

    Returns:
        The subscription's ID, lower-cased, or None for a scope outside subscriptions.
    """
    parts = scope.split("/")
    if len(parts) > 2 and not parts[0] and parts[1].lower() == "subscriptions":
        return parts[2].lower()
    return None


def uncovered(subscriptions: Iterable[str], scopes: Iterable[str]) -> list[str]:
    """Return the subscriptions that none of the found roles covers.

    A role covers a subscription when its scope is the subscription or something in it. A
    role on the tenant root or on a management group counts as covering every subscription,
    because the script does not read which subscriptions are under a management group.

    Args:
        subscriptions: The IDs of the subscriptions ARM lists for the account, lower-cased.
        scopes: The scopes of the roles found.

    Returns:
        The IDs of the subscriptions no role covers, in the order given.
    """
    lowered = [scope.lower() for scope in scopes]
    if any(scope == "/" or scope.startswith(MANAGEMENT_GROUP_SCOPE) for scope in lowered):
        return []
    covered = {subscription_id(scope) for scope in lowered}
    return [subscription for subscription in subscriptions if subscription not in covered]


def report(results: list[TenantResult]) -> None:
    """Write one workbook with a row per role, as a filterable table.

    Args:
        results: Every tenant's result, in run order. A tenant that failed gets one row with
            its status and error, and blank role cells. A tenant with no roles gets one row
            with :data:`NO_ROLES` as its note.
    """
    if not results:
        print("No tenants ran; no workbook written.")
        return
    rows = []
    for result in results:
        tenant = [result.tenant.display_name, result.tenant.tenant_id, result.status]
        found: Mapping[str, Any] = result.result if isinstance(result.result, dict) else {}
        roles = found.get("Roles") or []
        if not roles:
            note = NO_ROLES if found else None
            blank = [None] * (len(ROLE_COLUMNS) - 1)
            rows.append([*tenant, found.get("Listed"), *blank, note, result.error])
        for role in roles:
            cells = [role.get(column) for column in ROLE_COLUMNS]
            rows.append([*tenant, found["Listed"], *cells, result.error])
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
        sheet = workbook.add_worksheet("Roles")
        sheet.add_table(
            0,
            0,
            len(rows),
            len(COLUMNS) - 1,
            {
                "name": "Roles",
                "style": "Table Style Medium 8",
                "columns": [{"header": column} for column in COLUMNS],
                "data": rows,
            },
        )
        sheet.freeze_panes(1, 0)
        for number, column in enumerate(zip(COLUMNS, *rows, strict=True)):
            longest = max(len(str(value)) for value in column if value is not None)
            sheet.set_column(number, number, min(longest + 2, 80))

    path, file = _create(f"{FILE_STEM}_{datetime.date.today().isoformat()}", ".xlsx")
    with file:
        file.write(data.getvalue())
    print(f"Wrote {path}")


def _create(stem: str, suffix: str) -> tuple[Path, BinaryIO]:
    """Create a new file in :data:`OUT_DIR`, never one that is already there.

    Each name is created only if it does not exist, so an earlier run's file is never
    replaced.

    Args:
        stem: The file name before its suffix, such as ``AzureRoles_2026-12-08``.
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
        description="The signed-in account's Azure roles in each tenant."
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
