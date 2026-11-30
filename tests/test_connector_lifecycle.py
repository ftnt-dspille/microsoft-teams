"""MicrosoftTeams (connector.py): dispatch, input refusal, and the config lifecycle hooks that start,
configure and stop the bot listener. Bot process control and the config push are faked; the hooks'
branching on enable/active/health is what is under test.
"""
from __future__ import annotations

import importlib
import time

import pytest

connector_mod = importlib.import_module("microsoft_teams_v2.connector")
bot_config_mod = importlib.import_module("microsoft_teams_v2.bot_config_handler")
MicrosoftTeams = connector_mod.MicrosoftTeams
ops_mod = importlib.import_module("microsoft_teams_v2.operations")
constant = importlib.import_module("microsoft_teams_v2.constant")
ConnectorError = importlib.import_module("connectors.core.connector").ConnectorError


@pytest.fixture
def conn():
    c = MicrosoftTeams.__new__(MicrosoftTeams)
    c._info_json = {"name": "microsoft-teams-v2", "version": "4.0.3"}
    return c


class Recorder:
    """Records the bot-listener and config calls the hooks make."""

    def __init__(self, monkeypatch, health=True):
        self.events = []
        self.health_ok = health
        for name in ("start_listener", "stop_listener", "add_bot_config", "remove_bot_config"):
            monkeypatch.setattr(connector_mod, name, self._make(name))
        monkeypatch.setattr(connector_mod, "_check_health", self._health)
        # get_list_bot_config_params (used by on_app_start and on_activate) health-checks through its own name.
        monkeypatch.setattr(bot_config_mod, "_check_health", self._health)
        monkeypatch.setattr(connector_mod, "update_connnector_config",
                            lambda name, version, config, config_id: self.events.append(
                                ("update_config", config_id, dict(config))))

    def _make(self, name):
        def record(*args, **kwargs):
            self.events.append((name, args))
            if name == "start_listener" and self.start_error is not None:
                raise self.start_error
            return None
        return record

    start_error = None

    def _health(self, config, connector_info=None, config_id=None):
        self.events.append(("health", config.get("app_id")))
        if not self.health_ok:
            raise ConnectorError("bot token rejected")
        return True

    def names(self):
        return [e[0] for e in self.events]


# ---------------------------------------------------------------------------
# execute: input is checked before the operation runs
# ---------------------------------------------------------------------------

def test_execute_refuses_an_unknown_operation(conn):
    with pytest.raises(ConnectorError) as err:
        conn.execute({}, "launch_missiles", {})
    assert "Unknown operation" in str(err.value)


def test_execute_refuses_missing_required_input_before_any_call(conn, monkeypatch):
    called = []
    monkeypatch.setitem(ops_mod.operations, "get_team", lambda *a: called.append(a))
    with pytest.raises(ConnectorError) as err:
        conn.execute({}, "get_team", {})
    assert "Invalid input for get_team" in str(err.value)
    assert called == []


def test_execute_dispatches_a_valid_call_with_connector_info(conn, monkeypatch):
    seen = {}

    def fake(config, params, info):
        seen.update(config=config, params=params, info=info)
        return {"ok": True}

    monkeypatch.setitem(ops_mod.operations, "get_team", fake)
    out = conn.execute({"config_id": "c"}, "get_team", {"group_id": "g1"})
    assert out == {"ok": True}
    assert seen["info"] == {"connector_name": "microsoft-teams-v2", "connector_version": "4.0.3"}
    assert seen["params"] == {"group_id": "g1"}


def test_execute_wraps_an_operation_failure_as_a_connector_error(conn, monkeypatch):
    def broken(config, params, info):
        raise RuntimeError("graph blew up")

    monkeypatch.setitem(ops_mod.operations, "get_team", broken)
    with pytest.raises(ConnectorError) as err:
        conn.execute({}, "get_team", {"group_id": "g1"})
    assert "graph blew up" in str(err.value)


def test_execute_treats_missing_params_as_empty(conn):
    with pytest.raises(ConnectorError) as err:
        conn.execute({}, "get_team", None)
    assert "Invalid input" in str(err.value)


def test_check_health_runs_the_health_probe(conn, monkeypatch):
    seen = []
    monkeypatch.setattr(connector_mod, "_check_health", lambda cfg, connector_info=None, config_id=None:
                        seen.append((cfg, connector_info)))
    conn.check_health({"config_id": "c"})
    assert seen[0][1]["connector_name"] == "microsoft-teams-v2"


# ---------------------------------------------------------------------------
# on_update_config
# ---------------------------------------------------------------------------

def test_delegated_update_with_a_new_code_forces_a_new_token(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    old = {"auth_type": constant.AUTH_BEHALF_OF_USER, "code": "old-code", "config_id": "c"}
    new = {"auth_type": constant.AUTH_BEHALF_OF_USER, "code": "new-code", "config_id": "c",
           "accessToken": "stale"}
    conn.on_update_config(old, new, active=False)
    assert "accessToken" not in new
    assert rec.names() == []


def test_delegated_update_with_the_same_code_keeps_the_tokens(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    old = {"auth_type": constant.AUTH_BEHALF_OF_USER, "code": "same", "accessToken": "tok",
           "refresh_token": "rt", "expiresOn": 123.0}
    new = {"auth_type": constant.AUTH_BEHALF_OF_USER, "code": "same", "config_id": "c"}
    conn.on_update_config(old, new, active=False)
    assert new["accessToken"] == "tok" and new["refresh_token"] == "rt" and new["expiresOn"] == 123.0
    kind, config_id, saved = rec.events[0]
    assert (kind, config_id) == ("update_config", "c")
    assert saved["accessToken"] == "tok"


def test_app_permission_update_drops_the_old_token(conn, monkeypatch):
    Recorder(monkeypatch)
    new = {"auth_type": constant.AUTH_USING_APP, "accessToken": "stale", "expiresOn": 1.0}
    conn.on_update_config({"auth_type": constant.AUTH_USING_APP}, new, active=False)
    assert "accessToken" not in new and "expiresOn" not in new


def test_turning_the_bot_off_removes_its_config(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    old = {"auth_type": constant.AUTH_USING_APP, "enable_teams_bot": True, "app_id": "bot"}
    new = {"auth_type": constant.AUTH_USING_APP, "enable_teams_bot": False}
    conn.on_update_config(old, new, active=True)
    assert rec.names() == ["remove_bot_config"]
    assert rec.events[0][1][0] is old


def test_turning_the_bot_on_starts_the_listener_and_pushes_the_config(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    new = {"auth_type": constant.AUTH_USING_APP, "enable_teams_bot": True, "app_id": "bot", "config_id": "c"}
    conn.on_update_config({"auth_type": constant.AUTH_USING_APP}, new, active=True)
    assert rec.names() == ["health", "start_listener", "add_bot_config"]
    assert rec.events[2][1][0] is new


def test_bot_settings_are_left_alone_when_the_connector_is_inactive(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    new = {"auth_type": constant.AUTH_USING_APP, "enable_teams_bot": True, "app_id": "bot"}
    conn.on_update_config({"auth_type": constant.AUTH_USING_APP}, new, active=False)
    assert rec.names() == []


def test_a_rejected_bot_token_is_reported_and_the_listener_is_not_started(conn, monkeypatch):
    # A bad bot credential surfaces as the save error (the health check raises), so the user sees it.
    rec = Recorder(monkeypatch, health=False)
    new = {"auth_type": constant.AUTH_USING_APP, "enable_teams_bot": True, "app_id": "bot"}
    with pytest.raises(ConnectorError) as err:
        conn.on_update_config({"auth_type": constant.AUTH_USING_APP}, new, active=True)
    assert "bot token rejected" in str(err.value)
    assert "start_listener" not in rec.names()


def test_a_listener_start_error_is_logged_not_raised(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    rec.start_error = RuntimeError("port busy")
    new = {"auth_type": constant.AUTH_USING_APP, "enable_teams_bot": True, "app_id": "bot"}
    conn.on_update_config({"auth_type": constant.AUTH_USING_APP}, new, active=True)
    assert rec.names() == ["health", "start_listener"]


# ---------------------------------------------------------------------------
# on_add_config, on_app_start, on_activate, on_delete_config, on_deactivate, teardown
# ---------------------------------------------------------------------------

def test_add_config_starts_the_bot_when_active_and_enabled(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    conn.on_add_config({"enable_teams_bot": True, "app_id": "bot"}, active=True)
    assert rec.names() == ["health", "start_listener", "add_bot_config"]


@pytest.mark.parametrize("config, active", [
    ({"enable_teams_bot": False, "app_id": "bot"}, True),
    ({"enable_teams_bot": True, "app_id": "bot"}, False),
])
def test_add_config_does_nothing_when_disabled_or_inactive(conn, monkeypatch, config, active):
    rec = Recorder(monkeypatch)
    conn.on_add_config(config, active=active)
    assert rec.names() == []


def test_app_start_pushes_every_healthy_bot_config(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    configs = {"a": {"enable_teams_bot": True, "app_id": "bot-a", "app_pass": "p", "tenant_id": "t",
                     "config_id": "a", "verify_ssl": True}}
    conn.on_app_start(configs, active=True)
    assert rec.names() == ["health", "start_listener", "add_bot_config"]
    assert rec.events[2][1][0] == [{"app_id": "bot-a", "app_pass": "p", "tenant_id": "t", "config_id": "a",
                                    "verify_ssl": True}]


def test_app_start_when_inactive_does_nothing(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    conn.on_app_start({"a": {"enable_teams_bot": True, "app_id": "bot"}}, active=False)
    assert rec.names() == []


def test_app_start_logs_a_listener_failure(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    rec.start_error = RuntimeError("listener missing")
    conn.on_app_start({"a": {"enable_teams_bot": True, "app_id": "bot", "app_pass": "p", "tenant_id": "t",
                             "config_id": "a", "verify_ssl": True}}, active=True)
    assert "add_bot_config" not in rec.names()


def test_activate_pushes_configs_without_the_active_check(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    conn.on_activate({"a": {"enable_teams_bot": True, "app_id": "bot", "app_pass": "p", "tenant_id": "t",
                            "config_id": "a", "verify_ssl": True}})
    assert rec.names() == ["health", "start_listener", "add_bot_config"]


def test_activate_with_no_bot_enabled_starts_nothing(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    conn.on_activate({"a": {"enable_teams_bot": False, "app_id": "bot"}})
    assert rec.names() == []


def test_delete_config_removes_an_enabled_bot(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    conn.on_delete_config({"enable_teams_bot": True, "app_id": "bot"})
    assert rec.names() == ["remove_bot_config"]


def test_delete_config_without_a_bot_leaves_listeners_alone(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    conn.on_delete_config({"enable_teams_bot": False})
    assert rec.names() == []


def test_deactivate_stops_the_listener(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    conn.on_deactivate({})
    assert rec.names() == ["stop_listener"]


def test_deactivate_logs_a_stop_failure(conn, monkeypatch):
    def broken():
        raise OSError("lsof missing")

    monkeypatch.setattr(connector_mod, "stop_listener", broken)
    conn.on_deactivate({})  # logged, not raised


def test_teardown_deactivates(conn, monkeypatch):
    seen = []
    monkeypatch.setattr(conn, "on_deactivate", lambda config: seen.append(config))
    conn.teardown({"x": 1})
    assert seen == [{"x": 1}]


def test_add_config_logs_a_listener_failure(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    rec.start_error = RuntimeError("listener missing")
    conn.on_add_config({"enable_teams_bot": True, "app_id": "bot"}, active=True)
    assert rec.names() == ["health", "start_listener"]


def test_activate_logs_a_listener_failure(conn, monkeypatch):
    rec = Recorder(monkeypatch)
    rec.start_error = RuntimeError("listener missing")
    conn.on_activate({"a": {"enable_teams_bot": True, "app_id": "bot", "app_pass": "p", "tenant_id": "t",
                            "config_id": "a", "verify_ssl": True}})
    assert rec.names() == ["health", "start_listener"]
