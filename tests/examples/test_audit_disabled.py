"""Tests for examples/audit_disabled.py."""

from __future__ import annotations

import logging
from pathlib import Path

import httpx2
import pytest
from azure_auth.constants import EXCHANGE_POWERSHELL_CLIENT_ID, GRAPH_CLI_CLIENT_ID

from m365_gdap_runner.loader import Payload, payload_from_module
from m365_gdap_runner.runner import run_payload
from m365_gdap_runner.session import PartnerSession
from tests._gdap_fakes import TENANT_A, FakeMsal, fake_services, load_script, make_settings
from tests.examples._support import EXAMPLES_DIR

AUDIT_DISABLED = EXAMPLES_DIR / "audit_disabled.py"


def _example(path: Path) -> Payload:
    return payload_from_module(load_script(path), path.stem)


@pytest.mark.integration
def test_exchange_example_signs_in_to_exchange_and_runs_the_cmdlet(
    fake_msal: FakeMsal, caplog: pytest.LogCaptureFixture
) -> None:
    caplog.set_level(logging.INFO)
    payload = _example(AUDIT_DISABLED)
    assert (payload.clients, payload.scopes, payload.report) == (("exchange",), (), None)

    session = PartnerSession(make_settings(), transport=httpx2.MockTransport(fake_services))
    session.login(payload.clients)
    tenants = session.list_tenants()
    ready = session.check_access(tenants, clients=payload.clients)
    results = run_payload(session, payload, tenants, ready=ready)

    assert [r.status for r in results] == ["ok", "ok"]
    assert [r.getMessage() for r in caplog.records if r.filename == "audit_disabled.py"] == [
        "Mailbox auditing is on",
        "Mailbox auditing is off tenant-wide (AuditDisabled is True)",
    ]
    # Graph for the tenant list, Exchange for the cmdlet: two home sign-ins.
    assert [c.client_id for c in fake_msal.calls if c.method == "interactive"] == [
        GRAPH_CLI_CLIENT_ID,
        EXCHANGE_POWERSHELL_CLIENT_ID,
    ]
    # Each customer was checked with the Exchange client id before the cmdlet ran.
    assert fake_msal.silent_calls(TENANT_A)[0] == (
        EXCHANGE_POWERSHELL_CLIENT_ID,
        ("https://outlook.office365.com/.default",),
    )
