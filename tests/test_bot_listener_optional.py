"""The connector loads and runs without the compiled bot listener.

listener/auth_util is a compiled module that soarshelf does not ship. With it
absent (simulated by blocking the import, as a missing .so does), the connector
must still import, non-bot operations must dispatch, and the bot relay must
fail with a clear error.
"""
from __future__ import annotations

import importlib
import sys

import pytest

from connectors.core.connector import ConnectorError

AUTH_UTIL = "microsoft_teams_v2.listener.auth_util"
REFRESHED = ("microsoft_teams_v2.bot_rest_api", "microsoft_teams_v2.bot_handler",
             "microsoft_teams_v2.bot_config_handler", "microsoft_teams_v2.connector",
             "microsoft_teams_v2.operations")


@pytest.fixture
def no_listener(monkeypatch):
    for name in REFRESHED:
        monkeypatch.delitem(sys.modules, name, raising=False)
    monkeypatch.setitem(sys.modules, AUTH_UTIL, None)
    yield


def test_connector_imports_without_listener(no_listener):
    connector = importlib.import_module("microsoft_teams_v2.connector")
    assert hasattr(connector, "MicrosoftTeams")
    assert importlib.import_module("microsoft_teams_v2.bot_rest_api").bot_listener_secret() is None


def test_non_bot_operation_dispatches_without_listener(no_listener, monkeypatch):
    ops_mod = importlib.import_module("microsoft_teams_v2.operations")
    monkeypatch.setitem(ops_mod.operations, "get_users", lambda cfg, p, i: {"ok": True})
    assert ops_mod.operations["get_users"]({}, {"based_on": "Users"}, {}) == {"ok": True}


def test_bot_relay_refuses_with_clear_error(no_listener, monkeypatch):
    ops_mod = importlib.import_module("microsoft_teams_v2.operations")
    monkeypatch.setattr(ops_mod, "get_conversation_id", lambda *a, **k: "conv-id")
    monkeypatch.setattr(ops_mod, "get_bot_message_payload", lambda *a, **k: {})
    with pytest.raises(ConnectorError) as exc:
        ops_mod.send_message_or_approval_form_to_bot({"app_id": "x"}, {"input": {}}, {})
    assert "bot listener is not installed" in str(exc.value)
