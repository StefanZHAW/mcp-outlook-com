"""Tests für das Audit-Log: Was protokolliert wird und was nie."""

import asyncio
import json
import logging

import pytest

from mcp_outlook_com import server

SECRETS = (
    "Geheimer Betreff", "Vertraulicher Inhalt", "max.muster@example.com",
    "anna@example.com", r"C:\Daten\Lohn.xlsx", "Lohnliste", "AAAA0000ENTRYID",
)


def _server():
    srv = server._AuditedFastMCP("test")

    async def create_draft(to: list[str] | None = None, subject: str = "",
                           body: str = "", start_date: str = "",
                           duration_minutes: int = 30,
                           open_in_outlook: bool = False,
                           attachments: list[str] | None = None,
                           entry_id: str = "") -> str:
        return "ok"

    async def failing(query: str = "") -> str:
        raise RuntimeError(f"Outlook-Fehler bei {query}")

    srv.add_tool(create_draft)
    srv.add_tool(failing)
    return srv


ARGS = {
    "to": ["max.muster@example.com", "anna@example.com"],
    "subject": "Geheimer Betreff",
    "body": "Vertraulicher Inhalt",
    "start_date": "2026-12-08",
    "duration_minutes": 45,
    "open_in_outlook": True,
    "attachments": [r"C:\Daten\Lohn.xlsx"],
    "entry_id": "AAAA0000ENTRYID",
}


def _records(caplog) -> list[dict]:
    return [json.loads(r.getMessage()) for r in caplog.records
            if r.name == "outlook-mcp.audit"]


def test_unkritische_werte_und_keine_inhalte(caplog):
    with caplog.at_level(logging.INFO, logger="outlook-mcp.audit"):
        asyncio.run(_server().call_tool("create_draft", ARGS))
    [entry] = _records(caplog)
    assert entry["werkzeug"] == "create_draft"
    assert entry["ergebnis"] == "ok"
    assert entry["zeit"]
    params = entry["parameter"]
    assert set(params) == set(ARGS)
    assert params["to"] == {"anzahl": 2}
    assert params["attachments"] == {"anzahl": 1}
    assert params["start_date"] == "2026-12-08"
    assert params["duration_minutes"] == 45
    assert params["open_in_outlook"] is True
    assert params["subject"] == params["body"] == params["entry_id"] == "<gesetzt>"
    text = caplog.text
    for secret in SECRETS:
        assert secret not in text


def test_fehler_ohne_meldungstext(caplog):
    with caplog.at_level(logging.INFO, logger="outlook-mcp.audit"):
        with pytest.raises(Exception):
            asyncio.run(_server().call_tool("failing", {"query": "Lohnliste"}))
    [entry] = _records(caplog)
    assert entry["werkzeug"] == "failing"
    assert entry["ergebnis"].startswith("fehler: ")
    assert "Lohnliste" not in caplog.text


@pytest.mark.parametrize("name, value, expected", [
    ("start", "2026-12-08 14:30", "2026-12-08 14:30"),
    ("day_start", "08:00", "08:00"),
    ("start_date", "nächsten Montag mit Max", "<gesetzt>"),
    ("query", "", "<leer>"),
    ("query", "Rechnung", "<gesetzt>"),
    ("emails", ["a@example.com"], {"anzahl": 1}),
    ("reminder_minutes", None, None),
    ("limit", 20, 20),
])
def test_audit_value(name, value, expected):
    assert server._audit_value(name, value) == expected


def test_audit_log_datei(tmp_path, monkeypatch):
    path = tmp_path / "logs" / "audit.jsonl"
    monkeypatch.setenv("OUTLOOK_MCP_AUDIT_LOG", str(path))
    server.setup_audit_log()
    server.setup_audit_log()  # zweimal: keine doppelten Einträge
    try:
        asyncio.run(_server().call_tool("create_draft", ARGS))
    finally:
        for handler in list(server.audit_log.handlers):
            if getattr(handler, "baseFilename", None) == str(path):
                server.audit_log.removeHandler(handler)
                handler.close()
    lines = path.read_text(encoding="utf-8").splitlines()
    assert len(lines) == 1
    entry = json.loads(lines[0])
    assert entry["werkzeug"] == "create_draft"
    for secret in SECRETS:
        assert secret not in lines[0]


def test_ohne_pfad_keine_datei(monkeypatch):
    monkeypatch.delenv("OUTLOOK_MCP_AUDIT_LOG", raising=False)
    before = list(server.audit_log.handlers)
    server.setup_audit_log()
    assert server.audit_log.handlers == before
