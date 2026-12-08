"""Tests für die Werkzeugauswahl über ENABLED_TOOLS.

Outlook wird dafür nicht gebraucht: Beim Start und bei tools/list greift
der Server nicht auf Outlook zu.
"""

import asyncio
import logging
import os
import sys
from types import SimpleNamespace

import pytest
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from mcp.server.fastmcp.exceptions import ToolError

from mcp_outlook_com import server

ALL_TOOLS = {
    "list_folders", "search_mails", "get_mail", "get_conversation",
    "get_attachment", "list_calendars", "list_events", "get_event",
    "get_free_busy", "find_meeting_times", "list_open_invitations",
    "list_rooms", "list_drafts", "list_signatures", "create_draft",
    "create_reply_draft", "create_forward_draft", "open_meeting_draft",
}


def _fresh_server():
    """Eigener Server mit Platzhaltern unter den echten Werkzeugnamen, damit
    der globale Server der Tests unverändert bleibt."""
    srv = server._AuditedFastMCP("test")
    for name in sorted(ALL_TOOLS):
        async def tool() -> str:
            return "ok"
        srv.add_tool(tool, name=name)
    return srv


def _names(srv) -> set[str]:
    return {tool.name for tool in srv._tool_manager.list_tools()}


def test_alle_werkzeuge_registriert():
    # Schutz gegen versehentliches Entfernen oder Umbenennen.
    assert _names(server.mcp) == ALL_TOOLS


def test_leer_oder_nicht_gesetzt_laesst_alle(monkeypatch):
    for value in ("", "   ", " , ,"):
        srv = _fresh_server()
        assert set(server.apply_enabled_tools(srv, value)) == ALL_TOOLS
        assert _names(srv) == ALL_TOOLS
    monkeypatch.delenv("ENABLED_TOOLS", raising=False)
    srv = _fresh_server()
    server.apply_enabled_tools(srv)
    assert _names(srv) == ALL_TOOLS


def test_nur_freigegebene_werkzeuge(monkeypatch):
    monkeypatch.setenv("ENABLED_TOOLS", " search_mails, get_mail ,list_events")
    srv = _fresh_server()
    active = server.apply_enabled_tools(srv)
    assert set(active) == {"search_mails", "get_mail", "list_events"}
    assert _names(srv) == {"search_mails", "get_mail", "list_events"}


def test_unbekannte_namen_warnen(caplog):
    srv = _fresh_server()
    with caplog.at_level(logging.WARNING, logger="outlook-mcp"):
        server.apply_enabled_tools(srv, "get_mail,send_mail,Get_Event")
    assert _names(srv) == {"get_mail"}
    warnings = [r.getMessage() for r in caplog.records if r.levelno == logging.WARNING]
    assert any("send_mail" in w for w in warnings)
    assert any("Get_Event" in w for w in warnings)
    assert not any("'get_mail'" in w for w in warnings)


def test_ohne_remove_tool():
    # Ältere mcp-Versionen kennen FastMCP.remove_tool nicht.
    srv = _fresh_server()
    old = SimpleNamespace(_tool_manager=srv._tool_manager)
    server.apply_enabled_tools(old, "get_mail")
    assert _names(srv) == {"get_mail"}


def test_entferntes_werkzeug_nicht_aufrufbar():
    srv = _fresh_server()
    server.apply_enabled_tools(srv, "list_folders")
    with pytest.raises(ToolError, match="create_draft"):
        asyncio.run(srv.call_tool("create_draft", {}))


def test_stdio_tools_list():
    """Startet den Server wie Claude Desktop über stdio und prüft tools/list."""
    async def run() -> set[str]:
        env = dict(os.environ, ENABLED_TOOLS="search_mails,get_mail,unbekannt")
        env.pop("OUTLOOK_MCP_AUDIT_LOG", None)
        params = StdioServerParameters(command=sys.executable,
                                       args=["-m", "mcp_outlook_com"], env=env)
        async with stdio_client(params) as (read, write):
            async with ClientSession(read, write) as session:
                await session.initialize()
                tools = await session.list_tools()
                return {tool.name for tool in tools.tools}

    assert asyncio.run(asyncio.wait_for(run(), 60)) == {"search_mails", "get_mail"}
