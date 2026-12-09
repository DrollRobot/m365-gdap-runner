# /// script
# requires-python = ">=3.11"
# dependencies = [
#   "m365-gdap-runner @ git+https://github.com/DrollRobot/m365-gdap-runner.git@v0.2.0",
#   "xlsxwriter>=3.3.4",
# ]
# ///
"""Example script: the password expiration policy and on-prem sync settings in each tenant.

Shows the admin center's password expiration policy (Settings > Org settings > Security &
privacy > Password expiration policy) for each domain, as a number of days or "Set passwords
to never expire". It also shows whether the tenant syncs users from on-prem Active
Directory::

    uv run password_expiration.py --include all
    uv run password_expiration.py --include all --output reports

The admin center saves the policy on each managed domain, as Graph's
``passwordValidityPeriodInDays``. ``run()`` reads it from every verified, managed domain and
lists each policy with its domains, such as::

    Not set (ad.contoso.com); Set passwords to never expire (contoso.com, contoso.org)

Domains can disagree when one was added, or converted from federated to managed, after the
policy was last saved. That domain keeps the default until the policy is saved again. A
domain where Graph returns no value shows "Not set". Graph documents 90 days for that case.
Unverified domains are left out, because no user name can end in one. Federated domains are
left out, because the policy does not apply to their users.

The policy usually does not cover users synced from on-prem. ``OnPremisesSyncEnabled`` is
True where the tenant syncs users from on-prem, False where it did and has stopped, and blank
where it never has. With password hash sync, Entra Connect sets each synced user's cloud
password to never expire, unless ``CloudPasswordPolicyForPasswordSyncedUsersEnabled`` is
True. After that setting is turned on, each synced user gets the policy at their next on-prem
password change. With pass-through authentication or federation, on-prem Active Directory
checks the password, so its own policy applies. A user whose ``passwordPolicies`` include
``DisablePasswordExpiration`` has a password that never expires, whatever the policy says.

Each tenant gets a log line. After the last tenant, ``report()`` writes one workbook with a
row per tenant, failed ones included. A workbook never replaces another: where its name is
taken, it gets the first free ``_2``, ``_3``, and so on.

Each tenant must grant ``Domain.Read.All`` or ``Directory.Read.All``, ``User.Read`` or a
scope that includes it, and ``OnPremDirectorySynchronization.Read.All``. The GDAP role must
include Global Administrator. Microsoft documents it as the only role that can read
``CloudPasswordPolicyForPasswordSyncedUsersEnabled``.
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

# In a tuple, any one scope will do, the first preferred. In order: the domains, the
# organization (onPremisesSyncEnabled), and the on-prem sync settings.
SCOPES: list[str | tuple[str, ...]] = [
    ("Domain.Read.All", "Directory.Read.All"),
    ("User.Read", "Organization.Read.All", "Directory.Read.All"),
    "OnPremDirectorySynchronization.Read.All",
]

# A report only reads, so one tenant's error is no reason to stop the others.
CONTINUE_ON_ERROR = True

# Where the workbook goes: the current folder. ``--output`` replaces it before the run.
OUT_DIR = Path()

# What the policy needs from each domain.
DOMAIN_PROPERTIES = "id,isVerified,authenticationType,passwordValidityPeriodInDays"

# The passwordValidityPeriodInDays Graph returns for a domain set to never expire: the largest
# 32-bit signed integer.
NEVER_EXPIRE = 2147483647

# What run() returns for a tenant, in the workbook's column order.
RESULT_COLUMNS = [
    "PasswordExpiration",
    "OnPremisesSyncEnabled",
    "CloudPasswordPolicyForPasswordSyncedUsersEnabled",
]

# The workbook's columns, in order.
COLUMNS = ["Tenant", "Status", "TenantId", *RESULT_COLUMNS]

# Output files are named this, then today's date.
FILE_STEM = "PasswordExpiration"

# The workbook's font, and its size in points.
FONT = "Consolas"
FONT_SIZE = 11


def run(ctx: TenantContext) -> dict[str, Any]:
    """Read the tenant's password expiration policy and its on-prem sync settings.

    Args:
        ctx: The tenant context supplied by the runner.

    Returns:
        One value per name in :data:`RESULT_COLUMNS`. ``PasswordExpiration`` is every
        verified, managed domain's policy, as :func:`summary` writes it. The other two are
        Graph's values, or None where Graph returns none.
    """
    domains = ctx.graph.get_all("/domains", params={"$select": DOMAIN_PROPERTIES})
    policies = {
        str(domain["id"]): policy(domain.get("passwordValidityPeriodInDays"))
        for domain in domains
        if domain.get("isVerified") and domain.get("authenticationType") == "Managed"
    }
    (organization,) = ctx.graph.get_all(
        "/organization", params={"$select": "onPremisesSyncEnabled"}
    )
    syncs = ctx.graph.get_all(
        "/directory/onPremisesSynchronization", params={"$select": "features"}
    )
    # Graph documents one sync object per tenant. Where it returns none, the setting is None.
    features = (syncs[0].get("features") or {}) if syncs else {}
    values = [
        summary(policies),
        organization.get("onPremisesSyncEnabled"),
        features.get("cloudPasswordPolicyForPasswordSyncedUsersEnabled"),
    ]
    logger.info(
        "Password expiration: %s. OnPremisesSyncEnabled is %s. "
        "CloudPasswordPolicyForPasswordSyncedUsersEnabled is %s.",
        *values,
    )
    return dict(zip(RESULT_COLUMNS, values, strict=True))


def report(results: list[TenantResult]) -> None:
    """Write one workbook with a row per tenant, as a filterable table.

    Args:
        results: Every tenant's result, in run order. A tenant that failed has its status
            and error in its Status cell, as :func:`_status` writes them, and a blank cell for
            each name in :data:`RESULT_COLUMNS`.
    """
    if not results:
        print("No tenants ran; no workbook written.")
        return
    rows = [
        [
            result.tenant.display_name,
            _status(result),
            result.tenant.tenant_id,
            *_cells(result),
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
        Each policy, then its domains in parentheses, separated by semicolons, such as
        ``90 days (contoso.com); Set passwords to never expire (contoso.onmicrosoft.com)``.
        A tenant whose domains all have one policy gets it once, with every domain.
        Policies and domains are sorted.
    """
    domains: dict[str, list[str]] = {}
    for domain, text in policies.items():
        domains.setdefault(text, []).append(domain)
    return "; ".join(
        f"{text} ({', '.join(sorted(names, key=str.casefold))})"
        for text, names in sorted(domains.items())
    )


def _status(result: TenantResult) -> str:
    """Return a tenant's Status cell.

    Args:
        result: The tenant's result.

    Returns:
        Its status, such as ``ok``, and where it has an error, a colon and the error after it,
        such as ``auth_failed: AADSTS50020 ...``.
    """
    return f"{result.status}: {result.error}" if result.error else result.status


def _cells(result: TenantResult) -> list[Any]:
    """Return one tenant's cell for each name in :data:`RESULT_COLUMNS`.

    Args:
        result: The tenant's result.

    Returns:
        The values run() returned, in column order. All are None for a tenant that failed.
    """
    values = result.result if isinstance(result.result, dict) else {}
    return [values.get(column) for column in RESULT_COLUMNS]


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
        description="Show the password expiration policy and on-prem sync settings in each tenant."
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
