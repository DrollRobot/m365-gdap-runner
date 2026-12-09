# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "m365-gdap-runner @ git+https://github.com/DrollRobot/m365-gdap-runner.git@v0.2.0",
#   "xlsxwriter>=3.3.4",
# ]
# ///
"""Example script: are the Purview unified audit log and mailbox auditing on in each tenant?

The unified audit log (UAL) is the log that Purview's Audit search reads. It holds audit
records from Exchange, SharePoint, Entra, Teams and other services.
``UnifiedAuditLogIngestionEnabled`` decides whether the UAL records anything. When it is
False, none of those records can be searched.

Mailbox auditing is Exchange's record of actions taken in mailboxes, such as reads, deletes
and sends. ``AuditDisabled`` is the tenant-wide switch for it. When it is True, Exchange
creates no mailbox audit records, even for mailboxes whose own ``AuditEnabled`` is True. With
no records created, none reach the UAL.

``run()`` reads both settings for one tenant and warns for each one that is off. After the
last tenant, ``report()`` writes one workbook with a row per tenant, failed ones included, in
the current folder or ``--output``::

    uv run purview_ual_enabled.py --include all
    uv run purview_ual_enabled.py --include all --output reports

A workbook never replaces another: where its name is taken, it gets the first free
``_2``, ``_3``, and so on.

``Get-AdminAuditLogConfig`` reaches Exchange here, because this script declares no Security &
Compliance client. That matters: the Security & Compliance version of the cmdlet always
reports ``UnifiedAuditLogIngestionEnabled`` as False.
"""

from __future__ import annotations

import datetime
import io
import logging
from pathlib import Path
from typing import BinaryIO

import xlsxwriter

from m365_gdap_runner import TenantContext, TenantResult

logger = logging.getLogger(__name__)

# Exchange only: no Graph, so no SCOPES.
CLIENTS = ["exchange"]

# A report only reads, so one tenant's error is no reason to stop the others.
CONTINUE_ON_ERROR = True

# Where the workbook goes: the current folder. ``--output`` replaces it.
OUT_DIR = Path()

# Output files are named this, then today's date.
FILE_STEM = "PurviewUalEnabled"

# The settings ``run()`` reads, by name, in the order of their workbook columns.
SETTINGS = ["UnifiedAuditLogIngestionEnabled", "AuditDisabled"]

# The workbook's columns, in order.
COLUMNS = ["Tenant", "TenantId", "Status", *SETTINGS]

# The workbook's font, and its size in points.
FONT = "Consolas"
FONT_SIZE = 11


def run(ctx: TenantContext) -> dict[str, bool]:
    """Read whether the tenant's Purview unified audit log (UAL) and mailbox auditing are on.

    Args:
        ctx: The tenant context supplied by the runner.

    Returns:
        ``UnifiedAuditLogIngestionEnabled`` and ``AuditDisabled``, by name.
    """
    (audit_log_config,) = ctx.exchange.run("Get-AdminAuditLogConfig")
    ual_enabled = bool(audit_log_config.get("UnifiedAuditLogIngestionEnabled"))
    if ual_enabled:
        logger.info("Purview unified audit log is on")
    else:
        logger.warning(
            "Purview unified audit log is off (UnifiedAuditLogIngestionEnabled is False)"
        )

    (org_config,) = ctx.exchange.run("Get-OrganizationConfig")
    audit_disabled = bool(org_config.get("AuditDisabled"))
    if audit_disabled:
        logger.warning("Mailbox auditing is off tenant-wide (AuditDisabled is True)")
    else:
        logger.info("Mailbox auditing is on tenant-wide")

    return {"UnifiedAuditLogIngestionEnabled": ual_enabled, "AuditDisabled": audit_disabled}


def report(results: list[TenantResult]) -> None:
    """Write one workbook with a row per tenant, as a filterable table.

    Args:
        results: Every tenant's result, in run order. A tenant that failed has its status
            and error in its Status cell, as :func:`_status` writes them, and blank settings.
    """
    if not results:
        print("No tenants ran; no workbook written.")
        return
    rows = []
    for result in results:
        settings = result.result if isinstance(result.result, dict) else {}
        rows.append(
            [
                result.tenant.display_name,
                result.tenant.tenant_id,
                _status(result),
                *(settings.get(name) for name in SETTINGS),
            ]
        )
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
        sheet = workbook.add_worksheet("Tenants")
        sheet.add_table(
            0,
            0,
            len(rows),
            len(COLUMNS) - 1,
            {
                "name": "Tenants",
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
        stem: The file name before its suffix, such as ``PurviewUalEnabled_2026-10-29``.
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
        description="Are the Purview unified audit log and mailbox auditing on in each tenant?"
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
