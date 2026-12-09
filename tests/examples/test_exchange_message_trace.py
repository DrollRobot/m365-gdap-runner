"""Tests for examples/exchange_message_trace.py.

The live tests run on the ``pilot`` group of the tenants file, the group the getting
started guide has you make to try a first script on, as the partner account in the
config system. They only read.
"""

from __future__ import annotations

import argparse
import datetime
import json
import logging
import runpy
import sys
from pathlib import Path
from typing import Any

import httpx2
import pytest
from openpyxl import load_workbook

import m365_gdap_runner
from m365_gdap_runner import cli
from m365_gdap_runner.config import Settings
from m365_gdap_runner.config.schema import ENV_PREFIX
from m365_gdap_runner.runner import TenantResult
from m365_gdap_runner.tenants import Tenant, TenantFile, tenants_file_path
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

MESSAGE_TRACE = EXAMPLES_DIR / "exchange_message_trace.py"

TRACE_V2 = "Get-MessageTraceV2"
TRACE_V1 = "Get-MessageTrace"
TRACE_PARAMETERS = {"SenderAddress": "admin@contoso.com", "Status": ["Failed", "Quarantined"]}
TRACE_FILTER = json.dumps(TRACE_PARAMETERS)


def _trace_record(number: int) -> dict[str, Any]:
    """Build a record as the cmdlet returns it, in part."""
    return {
        "MessageTraceId": f"mt-{number}",
        "Received@data.type": "System.DateTime",
        "Received": f"2026-10-28T12:00:{number:02}.0000000Z",
        "RecipientAddress": f"user{number}@contoso.com",
        "Status": "Failed",
    }


def _trace_domain(tenant: str) -> str:
    """Return the ``m365_domain`` the example's tenants file gives *tenant*."""
    return f"{tenant}.example"


def _trace_services(
    records: dict[str, list[dict[str, Any]]],
    queries: list[tuple[str, str, dict[str, Any]]],
    *,
    refusals: dict[tuple[str, str], httpx2.Response] | None = None,
) -> httpx2.MockTransport:
    """Fake Exchange holding *records* per tenant, recording each query's cmdlet and parameters.

    *refusals* holds the answer a tenant gives a cmdlet in place of its records, by the tenant and
    the cmdlet. :func:`_unknown_cmdlet` is how it answers one it does not know.
    """

    def handler(request: httpx2.Request) -> httpx2.Response:
        tenant = bearer_tenant(request)
        if request.url.path == f"/adminapi/beta/{tenant}/InvokeCommand":
            cmdlet = json.loads(request.content)["CmdletInput"]
            name = cmdlet["CmdletName"]
            queries.append((tenant, name, cmdlet["Parameters"]))
            refusal = (refusals or {}).get((tenant, name))
            if refusal is not None:
                return refusal
            return httpx2.Response(200, json={"value": records.get(tenant, [])})
        return fake_services(request)

    return httpx2.MockTransport(handler)


def _unknown_cmdlet() -> httpx2.Response:
    """Answer as Exchange does a cmdlet it does not know: a 403 with no body."""
    return httpx2.Response(403)


def _cmdlet_error(reason: str) -> httpx2.Response:
    """Answer as Exchange does a cmdlet that failed, with *reason* in its details."""
    error = {
        "code": "BadRequest",
        "message": "Error executing cmdlet",
        "details": [{"message": f"Ex1|Exception|{reason}"}],
    }
    return httpx2.Response(400, json={"error": error})


@pytest.fixture
def message_trace(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Any:
    """The example, run through ``main()`` with ``--include all``, writing to a temp dir.

    Its filter is :data:`TRACE_FILTER`, as the command line would set it, and a tenants file
    gives each tenant its domain.
    """
    tenants_file = tmp_path / "tenants.csv"
    tenants_file.write_text(
        "m365_tenant_id,m365_tenant_name,m365_domain,m365_cloud,m365_username,m365_gdap,"
        "m365_pw_url\n"
        f"{TENANT_A},Alpha,{_trace_domain(TENANT_A)},Commercial,,TRUE,\n"
        f"{TENANT_B},beta corp,{_trace_domain(TENANT_B)},Commercial,,TRUE,\n",
        encoding="utf-8",
    )
    monkeypatch.setenv(ENV_PREFIX + "TENANTS_FILE", str(tenants_file))
    monkeypatch.setenv(ENV_PREFIX + "PARTNER_TENANT_ID", PARTNER_TENANT)
    monkeypatch.setenv(ENV_PREFIX + "USERNAME", USER)
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module = load_script(MESSAGE_TRACE)
    monkeypatch.setattr(module, "OUT_DIR", tmp_path / "reports")
    monkeypatch.setattr(module, "FILTER", TRACE_FILTER)
    return module


def _trace_output(tmp_path: Path, tenant: str | None = None) -> Path:
    """Return where the example writes today's workbook, or with *tenant* that tenant's JSON."""
    today = datetime.date.today().isoformat()
    if tenant is None:
        return tmp_path / "reports" / f"ExchangeMessageTrace_{today}.xlsx"
    return tmp_path / "reports" / f"ExchangeMessageTrace_{tenant}_{today}.json"


def _trace_records_output(tmp_path: Path) -> Path:
    """Return where the example writes today's records workbook."""
    today = datetime.date.today().isoformat()
    return tmp_path / "reports" / f"ExchangeMessageTraceRecords_{today}.xlsx"


@pytest.mark.integration
def test_message_trace_sends_the_filter_and_the_size_and_writes_json_and_a_count_workbook(
    fake_msal: FakeMsal,
    message_trace: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    queries: list[tuple[str, str, dict[str, Any]]] = []
    held = [_trace_record(1), _trace_record(2), _trace_record(3)]

    assert run_all(message_trace, _trace_services({TENANT_A: held}, queries)) == 0

    # One query per tenant: the parameters given, and the size.
    sent = {**TRACE_PARAMETERS, "ResultSize": 5000}
    assert queries == [(TENANT_A, TRACE_V2, sent), (TENANT_B, TRACE_V2, sent)]
    alpha_json = _trace_output(tmp_path, "Alpha")
    workbook = _trace_output(tmp_path)
    records_workbook = _trace_records_output(tmp_path)
    assert sorted(p.name for p in (tmp_path / "reports").iterdir()) == sorted(
        [alpha_json.name, workbook.name, records_workbook.name]
    )
    # Every record, whole, as the cmdlet returned it.
    assert json.loads(alpha_json.read_text(encoding="utf-8")) == held
    assert capsys.readouterr().out == f"Wrote {workbook}\nWrote {records_workbook}\n"
    assert sheets(workbook) == {
        "Tenants": [
            (TRACE_FILTER, None, None, None),
            ("Tenant", "TenantId", "Status", "Records"),
            ("Alpha", TENANT_A, "ok", 3),
            ("beta corp", TENANT_B, "ok", 0),
        ]
    }
    assert sorted(r.getMessage() for r in caplog.records if r.filename == MESSAGE_TRACE.name) == [
        f"3 records match; wrote {alpha_json}",
        "No records match",
    ]


@pytest.mark.integration
def test_message_trace_empty_filter_sends_only_the_size(
    fake_msal: FakeMsal, monkeypatch: pytest.MonkeyPatch, message_trace: Any
) -> None:
    monkeypatch.setattr(message_trace, "FILTER", "{}")
    monkeypatch.setattr(message_trace, "SIZE", 100)
    queries: list[tuple[str, str, dict[str, Any]]] = []

    assert run_all(message_trace, _trace_services({}, queries)) == 0

    sent = {"ResultSize": 100}
    assert queries == [(TENANT_A, TRACE_V2, sent), (TENANT_B, TRACE_V2, sent)]


@pytest.mark.integration
def test_message_trace_filters_own_size_wins(
    fake_msal: FakeMsal, monkeypatch: pytest.MonkeyPatch, message_trace: Any
) -> None:
    monkeypatch.setattr(message_trace, "FILTER", '{"ResultSize": 7}')
    queries: list[tuple[str, str, dict[str, Any]]] = []

    assert run_all(message_trace, _trace_services({}, queries)) == 0

    assert {tuple(parameters.items()) for _, _, parameters in queries} == {(("ResultSize", 7),)}


@pytest.mark.integration
def test_message_trace_falls_back_to_the_older_cmdlet_on_a_403(
    fake_msal: FakeMsal,
    monkeypatch: pytest.MonkeyPatch,
    message_trace: Any,
    tmp_path: Path,
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    monkeypatch.setattr(message_trace, "SIZE", 100)
    queries: list[tuple[str, str, dict[str, Any]]] = []
    held = [_trace_record(1), _trace_record(2)]
    refusals = {(TENANT_A, TRACE_V2): _unknown_cmdlet()}

    transport = _trace_services({TENANT_A: held}, queries, refusals=refusals)
    assert run_all(message_trace, transport) == 0

    # The same filter, with the size in the older cmdlet's spelling; the other tenant is untouched.
    assert queries == [
        (TENANT_A, TRACE_V2, {**TRACE_PARAMETERS, "ResultSize": 100}),
        (TENANT_A, TRACE_V1, {**TRACE_PARAMETERS, "PageSize": 100}),
        (TENANT_B, TRACE_V2, {**TRACE_PARAMETERS, "ResultSize": 100}),
    ]
    assert json.loads(_trace_output(tmp_path, "Alpha").read_text(encoding="utf-8")) == held
    assert sheets(_trace_output(tmp_path))["Tenants"][2:] == [
        ("Alpha", TENANT_A, "ok", 2),
        ("beta corp", TENANT_B, "ok", 0),
    ]
    assert "Exchange refused Get-MessageTraceV2; trying Get-MessageTrace" in caplog.messages


@pytest.mark.integration
@pytest.mark.parametrize(
    ("older", "reason"),
    [
        (
            _cmdlet_error("Get-MessageTrace will start deprecating on September 1st, 2025."),
            "Get-MessageTrace failed: Get-MessageTrace will start deprecating",
        ),
        (_unknown_cmdlet(), "Get-MessageTrace failed: Exchange sent no error body"),
    ],
    ids=["reason given", "no reason given"],
)
def test_message_trace_error_names_both_cmdlets_when_both_are_refused(
    fake_msal: FakeMsal,
    message_trace: Any,
    tmp_path: Path,
    older: httpx2.Response,
    reason: str,
) -> None:
    refusals = {(TENANT_A, TRACE_V2): _unknown_cmdlet(), (TENANT_A, TRACE_V1): older}

    assert run_all(message_trace, _trace_services({}, [], refusals=refusals)) == 1

    alpha, beta = sheets(_trace_output(tmp_path))["Tenants"][2:]
    assert (alpha[0], alpha[1], alpha[3]) == ("Alpha", TENANT_A, None)
    assert alpha[2].startswith("error: ")
    assert "Exchange refused Get-MessageTraceV2 with a 403" in alpha[2]
    assert reason in alpha[2]
    assert beta == ("beta corp", TENANT_B, "ok", 0)


@pytest.mark.integration
@pytest.mark.parametrize(
    "refusal",
    [httpx2.Response(401), _cmdlet_error("The interval is too long.")],
    ids=["401", "400"],
)
def test_message_trace_does_not_fall_back_on_any_other_error(
    fake_msal: FakeMsal, message_trace: Any, tmp_path: Path, refusal: httpx2.Response
) -> None:
    queries: list[tuple[str, str, dict[str, Any]]] = []
    refusals = {(TENANT_A, TRACE_V2): refusal}

    assert run_all(message_trace, _trace_services({}, queries, refusals=refusals)) == 1

    assert TRACE_V1 not in {cmdlet for _, cmdlet, _ in queries}
    alpha, _ = sheets(_trace_output(tmp_path))["Tenants"][2:]
    assert alpha[:2] == ("Alpha", TENANT_A)
    assert alpha[2].startswith("error: ")
    assert "Exchange refused" not in alpha[2]


@pytest.mark.integration
def test_message_trace_reports_a_filter_that_is_not_json(
    fake_msal: FakeMsal, monkeypatch: pytest.MonkeyPatch, message_trace: Any, tmp_path: Path
) -> None:
    monkeypatch.setattr(message_trace, "FILTER", "not json")
    queries: list[tuple[str, str, dict[str, Any]]] = []

    assert run_all(message_trace, _trace_services({}, queries)) == 1

    assert not queries
    alpha, beta = sheets(_trace_output(tmp_path))["Tenants"][2:]
    assert (alpha[0], alpha[1], alpha[3]) == ("Alpha", TENANT_A, None)
    assert (beta[0], beta[1], beta[3]) == ("beta corp", TENANT_B, None)
    assert alpha[2].startswith("error: ")
    assert beta[2].startswith("error: ")
    assert "Expecting value" in alpha[2]


@pytest.mark.integration
def test_message_trace_report_goes_on_after_a_tenant_error(
    fake_msal: FakeMsal, message_trace: Any, tmp_path: Path
) -> None:
    reason = "The interval between StartDate and EndDate is too long."
    refusals = {(TENANT_A, TRACE_V2): _cmdlet_error(reason)}
    transport = _trace_services({TENANT_B: [_trace_record(1)]}, [], refusals=refusals)

    assert run_all(message_trace, transport) == 1

    alpha, beta = sheets(_trace_output(tmp_path))["Tenants"][2:]
    assert (alpha[0], alpha[1], alpha[3]) == ("Alpha", TENANT_A, None)
    assert alpha[2].startswith("error: ")
    assert "The interval between StartDate and EndDate is too long." in alpha[2]
    assert beta == ("beta corp", TENANT_B, "ok", 1)
    assert not _trace_output(tmp_path, "Alpha").exists()


@pytest.mark.integration
def test_message_trace_records_workbook_lists_every_record_under_its_tenant_and_domain(
    fake_msal: FakeMsal, message_trace: Any, tmp_path: Path
) -> None:
    other = {"MessageTraceId": "mt-3", "FromIP": "203.0.113.10", "Subject": "=1+1"}
    held = {TENANT_A: [_trace_record(1), _trace_record(2)], TENANT_B: [other]}

    assert run_all(message_trace, _trace_services(held, [])) == 0

    path = _trace_records_output(tmp_path)
    # Every property any record has, in the order they first appear, without the type notes.
    assert sheets(path) == {
        "Records": [
            (TRACE_FILTER, *[None] * 7),
            (
                "Tenant",
                "Domain",
                "MessageTraceId",
                "Received",
                "RecipientAddress",
                "Status",
                "FromIP",
                "Subject",
            ),
            (
                "Alpha",
                _trace_domain(TENANT_A),
                "mt-1",
                _trace_record(1)["Received"],
                "user1@contoso.com",
                "Failed",
                None,
                None,
            ),
            (
                "Alpha",
                _trace_domain(TENANT_A),
                "mt-2",
                _trace_record(2)["Received"],
                "user2@contoso.com",
                "Failed",
                None,
                None,
            ),
            (
                "beta corp",
                _trace_domain(TENANT_B),
                "mt-3",
                None,
                None,
                None,
                "203.0.113.10",
                "=1+1",
            ),
        ]
    }
    sheet = load_workbook(path)["Records"]
    # A subject that looks like a formula stays text.
    assert sheet["H5"].data_type == "s"
    assert sheet["A1"].font.b
    assert sheet.freeze_panes == "A3"
    (table,) = sheet.tables.values()
    assert table.ref == "A2:H5"
    assert table.tableStyleInfo is not None
    assert table.tableStyleInfo.name == "TableStyleMedium8"
    assert_consolas(path)


@pytest.mark.integration
def test_message_trace_records_workbook_leaves_out_failed_tenants_and_writes_lists_as_json(
    message_trace: Any, tmp_path: Path
) -> None:
    record = {"MessageTraceId": "mt-1", "Recipients": ["a@contoso.com", "b@contoso.com"]}
    message_trace.report(
        [
            TenantResult(Tenant(TENANT_A, "Alpha", domain="a.example"), "ok", [record]),
            TenantResult(Tenant(TENANT_B, "beta corp"), "auth_failed", error="AADSTS65001"),
        ]
    )
    assert sheets(_trace_records_output(tmp_path))["Records"][2:] == [
        ("Alpha", "a.example", "mt-1", '["a@contoso.com", "b@contoso.com"]'),
    ]


@pytest.mark.integration
def test_message_trace_leaves_the_domain_blank_where_the_tenants_file_has_none(
    message_trace: Any, tmp_path: Path
) -> None:
    message_trace.report([TenantResult(Tenant(TENANT_A, "Alpha"), "ok", [_trace_record(1)])])
    assert sheets(_trace_records_output(tmp_path))["Records"][2][:3] == ("Alpha", None, "mt-1")


@pytest.mark.integration
def test_message_trace_writes_no_records_workbook_when_nothing_matches(
    fake_msal: FakeMsal,
    message_trace: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    assert run_all(message_trace, _trace_services({}, [])) == 0

    workbook = _trace_output(tmp_path)
    assert [p.name for p in (tmp_path / "reports").iterdir()] == [workbook.name]
    assert capsys.readouterr().out == (
        f"Wrote {workbook}\nNo records match; no records workbook written.\n"
    )


@pytest.mark.integration
def test_message_trace_workbook_has_the_filter_title_and_a_table_below_it(
    message_trace: Any, tmp_path: Path
) -> None:
    message_trace.report(
        [
            TenantResult(Tenant(TENANT_A, "Alpha"), "ok", [_trace_record(1), _trace_record(2)]),
            TenantResult(Tenant(TENANT_B, "beta corp"), "auth_failed", error="AADSTS65001"),
        ]
    )
    sheet = load_workbook(_trace_output(tmp_path))["Tenants"]
    assert sheet["A1"].value == TRACE_FILTER
    assert sheet["A1"].font.b
    assert (sheet["A1"].font.sz, sheet["B3"].font.sz) == (20, 11)
    # The title is in A1 alone, and runs on across B1:D1, which stay empty.
    assert not sheet.merged_cells.ranges
    assert [cell.value for cell in sheet[1][1:]] == [None] * 3
    assert list(sheet.iter_rows(min_row=3, values_only=True)) == [
        ("Alpha", TENANT_A, "ok", 2),
        ("beta corp", TENANT_B, "auth_failed: AADSTS65001", None),
    ]
    assert sheet.freeze_panes == "A3"
    (table,) = sheet.tables.values()
    assert table.ref == "A2:D4"
    assert table.tableStyleInfo is not None
    assert table.tableStyleInfo.name == "TableStyleMedium8"
    assert_consolas(_trace_output(tmp_path))


@pytest.mark.integration
def test_message_trace_writes_nothing_when_no_tenant_ran(
    message_trace: Any, tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    message_trace.report([])
    assert not (tmp_path / "reports").exists()
    assert capsys.readouterr().out == "No tenants ran; no workbook written.\n"


@pytest.mark.integration
def test_message_trace_keeps_an_earlier_runs_files(
    fake_msal: FakeMsal,
    message_trace: Any,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    caplog: pytest.LogCaptureFixture,
) -> None:
    caplog.set_level(logging.INFO)
    earlier_json = _trace_output(tmp_path, "Alpha")
    earlier_workbook = _trace_output(tmp_path)
    earlier_records = _trace_records_output(tmp_path)
    earlier_json.parent.mkdir(parents=True)
    earlier_json.write_bytes(b"earlier records")
    earlier_workbook.write_bytes(b"earlier workbook")
    earlier_records.write_bytes(b"earlier records workbook")

    transport = _trace_services({TENANT_A: [_trace_record(1)]}, [])
    assert run_all(message_trace, transport) == 0

    assert earlier_json.read_bytes() == b"earlier records"
    assert earlier_workbook.read_bytes() == b"earlier workbook"
    assert earlier_records.read_bytes() == b"earlier records workbook"
    new_json = earlier_json.with_name(f"{earlier_json.stem}_2.json")
    new_workbook = earlier_workbook.with_name(f"{earlier_workbook.stem}_2.xlsx")
    new_records = earlier_records.with_name(f"{earlier_records.stem}_2.xlsx")
    assert json.loads(new_json.read_text(encoding="utf-8")) == [_trace_record(1)]
    assert sheets(new_workbook)["Tenants"][0][0] == TRACE_FILTER
    assert sheets(new_records)["Records"][0][0] == TRACE_FILTER
    assert capsys.readouterr().out == f"Wrote {new_workbook}\nWrote {new_records}\n"
    assert f"1 records match; wrote {new_json}" in caplog.messages
    assert_consolas(new_workbook)
    assert_consolas(new_records)


@pytest.mark.unit
@pytest.mark.parametrize(
    ("flags", "size"),
    [(["--output", "x"], 5000), (["-o", "x", "--size", "100"], 100)],
    ids=["--output, default size", "-o, --size"],
)
def test_message_trace_command_line_takes_the_filter_as_given(
    monkeypatch: pytest.MonkeyPatch, flags: list[str], size: int
) -> None:
    given = '{"SenderAddress": "admin@contoso.com"}'
    seen: list[tuple[str, int, Path]] = []

    def fake_main(name: str, args: argparse.Namespace) -> int:
        script = sys.modules[name]
        seen.append((script.FILTER, script.SIZE, script.OUT_DIR))
        return 0

    monkeypatch.setattr(m365_gdap_runner, "main", fake_main)
    monkeypatch.setattr(sys, "argv", ["exchange_message_trace.py", given, *flags])
    with pytest.raises(SystemExit) as exc:
        runpy.run_path(str(MESSAGE_TRACE), run_name="__main__")
    assert exc.value.code == 0
    assert seen == [(given, size, Path("x"))]


def _window(days: int = 9) -> dict[str, str]:
    """Return a filter's dates, ending an hour ago, so that new mail cannot change the answer."""
    end = datetime.datetime.now(datetime.UTC) - datetime.timedelta(hours=1)
    start = end - datetime.timedelta(days=days)
    return {
        "StartDate": f"{start:%Y-%m-%dT%H:%M:%SZ}",
        "EndDate": f"{end:%Y-%m-%dT%H:%M:%SZ}",
    }


def _run_trace(
    monkeypatch: pytest.MonkeyPatch,
    out: Path,
    parameters: dict[str, Any],
    size: int | None = None,
) -> tuple[int, list[tuple[Any, ...]], list[dict[str, Any]]]:
    """Run the example on the pilot group.

    Args:
        monkeypatch: Keeps the run from stacking log handlers on the root logger.
        out: The folder to write to.
        parameters: The filter, before it is written as JSON.
        size: What ``--size`` would set, instead of the script's default.

    Returns:
        The exit code, the workbook's tenant rows, and every tenant's records together.
    """
    monkeypatch.setattr(cli, "configure_logging", lambda verbosity: None)
    module: Any = load_script(MESSAGE_TRACE)
    module.FILTER = json.dumps(parameters)
    module.OUT_DIR = out
    if size is not None:
        module.SIZE = size
    parser = argparse.ArgumentParser()
    cli.add_arguments(parser)
    code = cli.main(module, parser.parse_args(["--include", "pilot"]))
    (workbook,) = out.glob("ExchangeMessageTrace_*.xlsx")
    rows = list(load_workbook(workbook)["Tenants"].iter_rows(min_row=3, values_only=True))
    records = [
        record
        for path in sorted(out.glob("*.json"))
        for record in json.loads(path.read_text(encoding="utf-8"))
    ]
    return code, rows, records


def _keys(records: list[dict[str, Any]]) -> set[tuple[str, str]]:
    """Return what identifies each record: one message to one recipient."""
    return {(record["MessageTraceId"], record["RecipientAddress"]) for record in records}


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_message_trace_writes_every_record_the_cmdlet_returns(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    code, rows, records = _run_trace(monkeypatch, tmp_path, _window())
    assert code == 0
    assert {row[2] for row in rows} == {"ok"}
    assert sum(row[3] for row in rows) == len(records)


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_message_trace_records_workbook_holds_every_record_under_its_files_domain(
    monkeypatch: pytest.MonkeyPatch, settings: Settings, tmp_path: Path
) -> None:
    _, _, records = _run_trace(monkeypatch, tmp_path, _window())
    if not records:
        pytest.skip("The pilot tenants have no mail in the window to put in a workbook.")

    (workbook,) = tmp_path.glob("ExchangeMessageTraceRecords_*.xlsx")
    sheet: list[tuple[Any, ...]] = list(
        load_workbook(workbook)["Records"].iter_rows(values_only=True)
    )
    _, columns, *rows = sheet
    assert columns[:2] == ("Tenant", "Domain")
    assert {"MessageTraceId", "Received", "SenderAddress", "RecipientAddress"} <= set(columns)
    assert not [column for column in columns if "@" in column]
    assert len(rows) == len(records)
    tenant_file = TenantFile.load(tenants_file_path(settings))
    domains = {row.get("m365_domain", "").strip() or None for row in tenant_file.rows}
    assert {row[1] for row in rows} <= domains
    trace_ids = [row[columns.index("MessageTraceId")] for row in rows]
    assert sorted(trace_ids) == sorted(record["MessageTraceId"] for record in records)


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_message_trace_empty_filter_runs(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    code, rows, _ = _run_trace(monkeypatch, tmp_path, {})
    assert code == 0
    assert {row[2] for row in rows} == {"ok"}


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_message_trace_size_reaches_the_cmdlet(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    code, rows, _ = _run_trace(monkeypatch, tmp_path, _window(), size=1)
    assert code == 0
    assert {row[2] for row in rows} == {"ok"}
    assert max(row[3] for row in rows) <= 1


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_message_trace_result_size_in_the_filter_reaches_the_cmdlet(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    code, rows, _ = _run_trace(monkeypatch, tmp_path, {"ResultSize": 1, **_window()})
    assert code == 0
    assert {row[2] for row in rows} == {"ok"}
    assert max(row[3] for row in rows) <= 1


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
@pytest.mark.parametrize(
    "parameters",
    [
        {"Status": ["Delivered", "Failed"]},
        {"SenderAddress": ["nobody@contoso.com", "nothing@contoso.com"]},
        {"Subject": "a b", "SubjectFilterType": "Contains"},
        {"status": "Delivered"},
    ],
    ids=["several statuses", "several senders", "subject", "lowercase name"],
)
def test_message_trace_filters_the_cmdlet_accepts(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, parameters: dict[str, Any]
) -> None:
    code, rows, _ = _run_trace(monkeypatch, tmp_path, {**parameters, **_window()})
    assert code == 0
    assert {row[2] for row in rows} == {"ok"}


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_message_trace_several_statuses_return_only_those(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    filters = {"Status": ["Delivered", "Failed"], **_window()}
    _, _, records = _run_trace(monkeypatch, tmp_path, filters)
    assert {record["Status"] for record in records} <= {"Delivered", "Failed"}


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_message_trace_reads_on_from_a_records_time_and_recipient(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    window = _window()
    _, _, first = _run_trace(monkeypatch, tmp_path / "first", {"ResultSize": 2, **window})
    if len(first) < 2:
        pytest.skip("The pilot tenants have too little mail in the window to read on from.")

    after = {
        "ResultSize": 2,
        "StartDate": window["StartDate"],
        "EndDate": first[-1]["Received"],
        "StartingRecipientAddress": first[-1]["RecipientAddress"],
    }
    code, _, second = _run_trace(monkeypatch, tmp_path / "second", after)

    assert code == 0
    assert not _keys(first) & _keys(second)


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_message_trace_reports_what_exchange_refuses(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    code, rows, records = _run_trace(monkeypatch, tmp_path, _window(days=11))
    assert code == 1
    assert all(row[2].startswith("error: ") for row in rows), rows
    assert all("can't be longer than 10 days" in row[2] for row in rows)
    assert records == []


@pytest.mark.e2e
@pytest.mark.live
@pytest.mark.usefixtures("settings")
def test_message_trace_reports_one_date_without_the_other(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    start = {"StartDate": _window()["StartDate"]}
    code, rows, records = _run_trace(monkeypatch, tmp_path, start)
    assert code == 1
    assert all(row[2].startswith("error: ") for row in rows), rows
    assert records == []
