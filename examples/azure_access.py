# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "m365-gdap-runner @ git+https://github.com/DrollRobot/m365-gdap-runner.git@v0.2.0",
#   "xlsxwriter>=3.3.4",
# ]
# ///
"""Example script: the actions the signed-in account can take on each Azure subscription.

Lists the Azure subscriptions in each tenant that the signed-in account can see, and the
actions Azure Resource Manager (ARM) allows the account on each one. The account is the
partner account in a GDAP tenant, and the tenant's ``m365_username`` in a tenant that signs
in on its own::

    uv run azure_access.py --include all
    uv run azure_access.py --include all --output reports

ARM lists a subscription only where the account holds some Azure role. A tenant with no
subscriptions listed may have none, or may have some the account has no role on: ARM's answer
is the same.

For each subscription, ARM's ``permissions`` list returns the account's actions there as one
set per role that applies: the actions allowed (``Actions``), the ones excluded from those
(``NotActions``), and the same two for data (``DataActions``, ``NotDataActions``). An
exclusion applies only to its own set, so where a subscription has more than one set, each
line starts with its set's number. Owner, for example, is one set with ``*`` allowed and
nothing excluded. A set that is the same as another is shown once.

Each subscription gets a log line. After the last tenant, ``report()`` writes one workbook
with a row per subscription, under a title row. A tenant with no subscriptions listed, or that
failed, gets one row with blank subscription cells. A subscription whose permissions request
fails has ``error:`` and the error in its row's Status cell. A workbook never replaces another:
where its name is taken, it gets the first free ``_2``, ``_3``, and so on.

Every request only reads.
"""

from __future__ import annotations

import datetime
import io
import logging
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
FILE_STEM = "AzureAccess"

# The API versions of the subscription list and of Microsoft.Authorization (permissions).
SUBSCRIPTIONS_API = "2022-12-01"
AUTHORIZATION_API = "2022-04-01"

# The four lists of each permission set, as ARM names them, and their workbook columns.
PERMISSION_LISTS = {
    "actions": "Actions",
    "notActions": "NotActions",
    "dataActions": "DataActions",
    "notDataActions": "NotDataActions",
}

# The workbook columns of one subscription, in order.
SUBSCRIPTION_COLUMNS = ["SubscriptionId", "SubscriptionName", *PERMISSION_LISTS.values()]

# The workbook's columns, in order, below the title row.
COLUMNS = ["Tenant", "TenantId", "Status", *SUBSCRIPTION_COLUMNS]

# The workbook's title row.
TITLE = "Actions allowed on each Azure subscription"

# Widest a column is made to fit its longest line, in characters.
MAX_COLUMN_WIDTH = 80

# The workbook's font, its size in points, and the title row's size.
FONT = "Consolas"
FONT_SIZE = 11
TITLE_FONT_SIZE = 20


def run(ctx: TenantContext) -> list[dict[str, Any]]:
    """List the tenant's subscriptions and the account's actions on each.

    Args:
        ctx: The tenant context supplied by the runner.

    Returns:
        One dict per subscription, in the order ARM lists them, with a key per name in
        :data:`SUBSCRIPTION_COLUMNS` and ``Error``. Each permission column holds one line per
        action, as :func:`permission_cells` writes them. ``Error`` is None, or for a
        subscription whose permissions request fails, the error, with blank permission cells.
    """
    subscriptions = ctx.arm.get_all("/subscriptions", api_version=SUBSCRIPTIONS_API)
    found: list[dict[str, Any]] = []
    for subscription in subscriptions:
        sub_id = str(subscription["subscriptionId"])
        name = str(subscription.get("displayName") or sub_id)
        row: dict[str, Any] = dict.fromkeys([*SUBSCRIPTION_COLUMNS, "Error"])
        row["SubscriptionId"] = sub_id
        row["SubscriptionName"] = name
        try:
            sets = permission_sets(ctx.arm, sub_id)
        except ArmError as exc:
            row["Error"] = f"Permissions request failed: {exc.status} {exc.code}"
            logger.warning("Subscription %s (%s): %s", name, sub_id, row["Error"])
            found.append(row)
            continue
        row.update(permission_cells(sets))
        if not sets:
            logger.info("Subscription %s (%s): no actions listed", name, sub_id)
        else:
            actions = "; ".join(str(row["Actions"] or "").splitlines()) or "none"
            logger.info("Subscription %s (%s): actions %s", name, sub_id, actions)
        found.append(row)
    if not found:
        logger.info("No subscriptions listed")
    return found


def permission_sets(arm: ArmClient, sub_id: str) -> list[dict[str, list[str]]]:
    """Return the account's permission sets on a subscription, each distinct set once.

    Args:
        arm: The tenant's ARM client.
        sub_id: The subscription's ID.

    Returns:
        One dict per set, with a list per key in :data:`PERMISSION_LISTS`, in the order ARM
        returns them. A set equal to an earlier one is left out.

    Raises:
        ArmError: If ARM returns an error for the request.
    """
    sets: list[dict[str, list[str]]] = []
    for permission in arm.get_all(
        f"/subscriptions/{sub_id}/providers/Microsoft.Authorization/permissions",
        api_version=AUTHORIZATION_API,
    ):
        entry = {key: [str(item) for item in permission.get(key) or []] for key in PERMISSION_LISTS}
        if entry not in sets:
            sets.append(entry)
    return sets


def permission_cells(sets: Iterable[Mapping[str, Iterable[str]]]) -> dict[str, str | None]:
    """Write permission sets as the text of the four permission columns.

    Args:
        sets: Permission sets, each with a list per key in :data:`PERMISSION_LISTS`.

    Returns:
        Each permission column's text, by column name: one line per item. With more than one
        set, each line starts with its set's number, from 1, so an exclusion can be read
        against the actions of its own set. A column with no items is None.
    """
    sets = list(sets)
    cells: dict[str, str | None] = {}
    for key, column in PERMISSION_LISTS.items():
        lines = [
            f"{number}: {item}" if len(sets) > 1 else item
            for number, entry in enumerate(sets, start=1)
            for item in entry[key]
        ]
        cells[column] = "\n".join(lines) or None
    return cells


def report(results: list[TenantResult]) -> None:
    """Write one workbook with a row per subscription, as a filterable table under a title.

    Args:
        results: Every tenant's result, in run order. A tenant that failed, or that has no
            subscriptions listed, gets one row with its status and error in its Status cell,
            as :func:`_status` writes them, and blank subscription cells. A subscription whose
            permissions request failed has ``error:`` and the error as its Status.
    """
    if not results:
        print("No tenants ran; no workbook written.")
        return
    rows = []
    for result in results:
        tenant = [result.tenant.display_name, result.tenant.tenant_id]
        found = result.result if isinstance(result.result, list) else []
        if not found:
            rows.append([*tenant, _status(result), *[None] * len(SUBSCRIPTION_COLUMNS)])
        for subscription in found:
            error = subscription.get("Error")
            status = f"error: {error}" if error else _status(result)
            cells = [subscription.get(column) for column in SUBSCRIPTION_COLUMNS]
            rows.append([*tenant, status, *cells])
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
        # The permission columns hold a line per action; without wrapping, Excel shows them
        # run together on one line.
        wrap = workbook.add_format({"text_wrap": True})
        columns = [
            {"header": column, "format": wrap}
            if column in PERMISSION_LISTS.values()
            else {"header": column}
            for column in COLUMNS
        ]
        sheet = workbook.add_worksheet("Subscriptions")
        title = workbook.add_format({"bold": True, "font_size": TITLE_FONT_SIZE})
        sheet.write(0, 0, TITLE, title)
        sheet.add_table(
            1,
            0,
            len(rows) + 1,
            len(COLUMNS) - 1,
            {
                "name": "Subscriptions",
                "style": "Table Style Medium 8",
                "columns": columns,
                "data": rows,
            },
        )
        sheet.freeze_panes(2, 0)
        # The title runs on across the empty cells to its right, so it is left out of the widths.
        for number, column in enumerate(zip(COLUMNS, *rows, strict=True)):
            longest = max(
                len(line)
                for value in column
                if value is not None
                for line in str(value).split("\n")
            )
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
        stem: The file name before its suffix, such as ``AzureAccess_2026-12-08``.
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
        description="The actions the signed-in account can take on each Azure subscription."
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
