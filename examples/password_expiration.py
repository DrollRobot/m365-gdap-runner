# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "m365-gdap-runner @ git+https://github.com/DrollRobot/m365-gdap-runner.git@v0.2.0",
#   "xlsxwriter>=3.3.4",
# ]
# ///
"""Example script: the password expiration policy in each tenant.

Shows the admin center's password expiration policy (Settings > Org settings > Security &
privacy > Password expiration policy): a number of days, or "Set passwords to never
expire"::

    uv run password_expiration.py --include all
    uv run password_expiration.py --include all --output reports

The admin center saves the policy on each managed domain, as Graph's
``passwordValidityPeriodInDays``. ``run()`` reads it from every verified, managed domain and
logs it. When the domains disagree, the log line and the workbook list each policy with its
domains. Domains disagree when one was added, or converted from federated to managed, after
the policy was last saved. That domain keeps the default until the policy is saved again.
A domain where Graph returns no value shows "Not set". Graph documents 90 days for that
case. Unverified domains are left out, because no user name can end in one. Federated
domains are left out, because the policy does not apply to their users.

After the last tenant, ``report()`` writes one workbook with a row per tenant, failed ones
included. A workbook never replaces another: where its name is taken, it gets the first free
``_2``, ``_3``, and so on.

This is the tenant's policy only. A user whose ``passwordPolicies`` include
``DisablePasswordExpiration`` has a password that never expires, whatever the policy says.

Reading asks each tenant for ``Domain.Read.All``, or ``Directory.Read.All`` where that is the
one granted. The GDAP role must also allow reading domains, as Directory Readers or Global
Reader does.
"""

from __future__ import annotations

import datetime
import io
import logging
from collections.abc import Mapping
from pathlib import Path
from typing import Any, BinaryIO

import xlsxwriter

from m365_gdap_runner import TenantContext, TenantResult

logger = logging.getLogger(__name__)

CLIENTS = ["graph"]

# Read access to domains: either scope will do, the first preferred.
SCOPES: list[str | tuple[str, ...]] = [("Domain.Read.All", "Directory.Read.All")]

# A report only reads, so one tenant's error is no reason to stop the others.
CONTINUE_ON_ERROR = True

# Where the workbook goes: the current folder. ``--output`` replaces it before the run.
OUT_DIR = Path()

# What the policy needs from each domain.
PROPERTIES = "id,isVerified,authenticationType,passwordValidityPeriodInDays"

# The passwordValidityPeriodInDays Graph returns for a domain set to never expire: the largest
# 32-bit signed integer.
NEVER_EXPIRE = 2147483647

# The workbook's columns, in order.
COLUMNS = ["Tenant", "Status", "TenantId", "PasswordExpiration", "Error"]

# Output files are named this, then today's date.
FILE_STEM = "PasswordExpiration"

# The workbook's font, and its size in points.
FONT = "Consolas"
FONT_SIZE = 11


def run(ctx: TenantContext) -> str:
    """Read the password expiration policy of every verified, managed domain in the tenant.

    Args:
        ctx: The tenant context supplied by the runner.

    Returns:
        The policy, as :func:`summary` writes it.
    """
    domains = ctx.graph.get_all("/domains", params={"$select": PROPERTIES})
    policies = {
        str(domain["id"]): policy(domain.get("passwordValidityPeriodInDays"))
        for domain in domains
        if domain.get("isVerified") and domain.get("authenticationType") == "Managed"
    }
    text = summary(policies)
    logger.info("Password expiration: %s", text)
    return text


def report(results: list[TenantResult]) -> None:
    """Write one workbook with a row per tenant, as a filterable table.

    Args:
        results: Every tenant's result, in run order. A tenant that failed has its status
            and error, and a blank ``PasswordExpiration``.
    """
    if not results:
        print("No tenants ran; no workbook written.")
        return
    rows = [
        [
            result.tenant.display_name,
            result.status,
            result.tenant.tenant_id,
            result.result if isinstance(result.result, str) else None,
            result.error,
        ]
        for result in results
    ]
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


def policy(days: Any) -> str:
    """Write one domain's ``passwordValidityPeriodInDays`` as the admin center shows it.

    Args:
        days: The value Graph returned, or None when it returned none.

    Returns:
        ``Set passwords to never expire`` for :data:`NEVER_EXPIRE`, ``Not set`` for None, and
        otherwise the number of days, such as ``90 days``.
    """
    if days == NEVER_EXPIRE:
        return "Set passwords to never expire"
    if days is None:
        return "Not set"
    return f"{days} days"


def summary(policies: Mapping[str, str]) -> str:
    """Write a tenant's policy from each domain's.

    Args:
        policies: Domain name to that domain's policy, as :func:`policy` writes it.

    Returns:
        The policy, when every domain has the same one. Otherwise each policy, then its
        domains in parentheses, separated by semicolons, such as
        ``90 days (contoso.com); Set passwords to never expire (contoso.onmicrosoft.com)``.
        Policies and domains are sorted.
    """
    domains: dict[str, list[str]] = {}
    for domain, text in policies.items():
        domains.setdefault(text, []).append(domain)
    if len(domains) == 1:
        (text,) = domains
        return text
    return "; ".join(
        f"{text} ({', '.join(sorted(names, key=str.casefold))})"
        for text, names in sorted(domains.items())
    )


def _create(stem: str, suffix: str) -> tuple[Path, BinaryIO]:
    """Create a new file in :data:`OUT_DIR`, never one that is already there.

    Each name is created only if it does not exist, so an earlier run's file is never
    replaced.

    Args:
        stem: The file name before its suffix, such as ``PasswordExpiration_2026-11-30``.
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
        description="Show the password expiration policy in each tenant."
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
