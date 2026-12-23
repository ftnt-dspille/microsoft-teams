"""The connector side of the bot: token handling, listener process control, config push, REST calls.

Covers bot_handler.py, bot_config_handler.py and bot_rest_api.py. Nothing here starts a process or
calls Bot Framework: subprocess, os.kill, requests and the token endpoint are faked.
"""
from __future__ import annotations

import importlib
import json
import subprocess
import sys
import time
import types

import pytest
import requests

from fakes import Resp

bot_handler = importlib.import_module("microsoft_teams_v2.bot_handler")
bot_config = importlib.import_module("microsoft_teams_v2.bot_config_handler")
bot_rest = importlib.import_module("microsoft_teams_v2.bot_rest_api")
constant = importlib.import_module("microsoft_teams_v2.constant")
ConnectorError = importlib.import_module("connectors.core.connector").ConnectorError
INFO = {"connector_name": "microsoft-teams-v2", "connector_version": "4.0.3"}
SECRET = sys.modules["microsoft_teams_v2.listener.auth_util"].SECRET_KEY


@pytest.fixture
def saved(monkeypatch):
    """Record every connector config write (update_connnector_config)."""
    writes = []
    monkeypatch.setattr(bot_handler, "update_connnector_config",
                        lambda name, version, config, config_id: writes.append((name, version, dict(config),
                                                                                config_id)))
    return writes


@pytest.fixture
def no_sleep(monkeypatch):
    waits = []
    monkeypatch.setattr(time, "sleep", lambda s: waits.append(s))
    return waits


# ---------------------------------------------------------------------------
# bot_handler: Bot Framework token
# ---------------------------------------------------------------------------

def _bot_config(**extra):
    base = {"config_id": "cfg-1", "tenant_id": "tenant-guid", "app_id": "bot-app", "app_pass": "bot-secret",
            "verify_ssl": True}
    base.update(extra)
    return base


def test_token_request_uses_the_configs_own_tenant_not_the_pseudo_tenant(monkeypatch, saved):
    seen = {}

    def fake_request(method, url, headers=None, data=None, verify=None):
        seen.update(method=method, url=url, data=data)
        return Resp(200, {"access_token": "bf-token", "expires_in": 3600})

    monkeypatch.setattr(bot_handler.requests, "request", fake_request)
    out = bot_handler.generate_botframework_token(_bot_config(), INFO, "cfg-1")
    assert out == "Bearer bf-token"
    assert seen["method"] == "POST"
    assert seen["url"] == "https://login.microsoftonline.com/tenant-guid/oauth2/v2.0/token"
    assert seen["data"]["client_id"] == "bot-app"
    assert seen["data"]["scope"] == constant.BOT_DEFAULT_SCOPE
    assert seen["data"]["grant_type"] == "client_credentials"


def test_token_falls_back_to_the_pseudo_tenant_when_the_config_has_none(monkeypatch, saved):
    seen = {}

    def fake_request(method, url, headers=None, data=None, verify=None):
        seen["url"] = url
        return Resp(200, {"access_token": "t", "expires_in": 60})

    monkeypatch.setattr(bot_handler.requests, "request", fake_request)
    bot_handler.generate_botframework_token(_bot_config(tenant_id=None), INFO, "cfg-1")
    assert seen["url"] == "https://login.microsoftonline.com/botframework.com/oauth2/v2.0/token"


def test_successful_token_is_saved_to_the_connector_config(monkeypatch, saved):
    monkeypatch.setattr(bot_handler.requests, "request",
                        lambda *a, **k: Resp(200, {"access_token": "bf-token", "expires_in": 3600}))
    config = _bot_config()
    before = time.time()
    bot_handler.generate_botframework_token(config, INFO, "cfg-1")
    assert config["botframeworkAccessToken"] == "bf-token"
    assert before + 3600 - 30 <= config["botframeworkExpiresOn"] <= time.time() + 3600 - 30 + 1
    name, version, saved_config, config_id = saved[0]
    assert (name, version, config_id) == ("microsoft-teams-v2", "4.0.3", "cfg-1")
    assert saved_config["botframeworkAccessToken"] == "bf-token"


def test_token_error_keeps_only_the_message_after_the_code(monkeypatch, saved):
    description = "AADSTS700016: Application with identifier 'bot-app' was not found in the directory.\r\nTrace"
    monkeypatch.setattr(bot_handler.requests, "request",
                        lambda *a, **k: Resp(401, {"error_description": description}))
    with pytest.raises(ConnectorError) as err:
        bot_handler.generate_botframework_token(_bot_config(), INFO, "cfg-1")
    assert "Application with identifier 'bot-app' was not found in the directory." in str(err.value)
    assert "AADSTS700016" not in str(err.value)
    assert saved == []


def test_token_error_without_a_description_passes_the_body_through(monkeypatch, saved):
    monkeypatch.setattr(bot_handler.requests, "request",
                        lambda *a, **k: Resp(400, {"error": "invalid_client"}))
    with pytest.raises(ConnectorError) as err:
        bot_handler.generate_botframework_token(_bot_config(), INFO, "cfg-1")
    assert "invalid_client" in str(err.value)


def test_token_error_with_a_non_json_body_is_a_connector_error(monkeypatch, saved):
    monkeypatch.setattr(bot_handler.requests, "request",
                        lambda *a, **k: Resp(502, text="<html>bad gateway</html>"))
    with pytest.raises(ConnectorError):
        bot_handler.generate_botframework_token(_bot_config(), INFO, "cfg-1")


def test_cached_token_is_reused_while_valid(monkeypatch, saved):
    def must_not_call(*a, **k):
        raise AssertionError("a valid cached token must not be re-requested")

    monkeypatch.setattr(bot_handler.requests, "request", must_not_call)
    config = _bot_config(botframeworkAccessToken="cached", botframeworkExpiresOn=time.time() + 600)
    assert bot_handler.get_botframework_token(config, INFO, "cfg-1") == "Bearer cached"


def test_expired_cached_token_is_replaced(monkeypatch, saved):
    monkeypatch.setattr(bot_handler.requests, "request",
                        lambda *a, **k: Resp(200, {"access_token": "fresh", "expires_in": 3600}))
    config = _bot_config(botframeworkAccessToken="stale", botframeworkExpiresOn=time.time() - 5)
    assert bot_handler.get_botframework_token(config, INFO, "cfg-1") == "Bearer fresh"


def test_token_with_no_cache_entry_is_generated(monkeypatch, saved):
    monkeypatch.setattr(bot_handler.requests, "request",
                        lambda *a, **k: Resp(200, {"access_token": "new", "expires_in": 60}))
    assert bot_handler.get_botframework_token(_bot_config(), INFO, "cfg-1") == "Bearer new"


def test_cache_entry_without_an_expiry_is_a_connector_error(saved):
    config = _bot_config(botframeworkAccessToken="cached")
    with pytest.raises(ConnectorError):
        bot_handler.get_botframework_token(config, INFO, "cfg-1")


# ---------------------------------------------------------------------------
# bot_handler: listener process control
# ---------------------------------------------------------------------------

def _lsof(monkeypatch, pid=b"4242\n"):
    """lsof reports the listener's pid; pass None to make it report no listener."""
    calls = []

    def fake_check_output(args=None, shell=False):
        calls.append(args)
        if pid is None:
            raise subprocess.CalledProcessError(1, args)
        return pid

    monkeypatch.setattr(bot_handler.subprocess, "check_output", fake_check_output)
    return calls


def test_start_listener_refuses_without_the_compiled_listener(monkeypatch):
    monkeypatch.setattr(bot_handler, "bot_listener_secret", lambda: None)
    with pytest.raises(ConnectorError) as err:
        bot_handler.start_listener()
    assert "not installed" in str(err.value)


def test_start_listener_leaves_a_running_listener_alone(monkeypatch):
    monkeypatch.setattr(bot_handler, "bot_listener_secret", lambda: SECRET)
    _lsof(monkeypatch, pid=b"777\n")
    popen = []
    monkeypatch.setattr(bot_handler.subprocess, "Popen", lambda *a, **k: popen.append(a))
    assert bot_handler.start_listener() is None
    assert popen == []


def test_start_listener_launches_and_waits_for_it(monkeypatch):
    monkeypatch.setattr(bot_handler, "bot_listener_secret", lambda: SECRET)
    _lsof(monkeypatch, pid=None)
    launched = []
    monkeypatch.setattr(bot_handler.subprocess, "Popen", lambda args: launched.append(args))
    monkeypatch.setattr(bot_handler, "is_listener_running", lambda: True)
    assert bot_handler.start_listener() is True
    assert launched[0][1] == bot_handler.listener_path


def test_start_listener_that_never_comes_up_is_an_error(monkeypatch):
    monkeypatch.setattr(bot_handler, "bot_listener_secret", lambda: SECRET)
    _lsof(monkeypatch, pid=None)
    monkeypatch.setattr(bot_handler.subprocess, "Popen", lambda args: None)
    monkeypatch.setattr(bot_handler, "is_listener_running", lambda: False)
    with pytest.raises(ConnectorError) as err:
        bot_handler.start_listener()
    assert "Error starting Bot service" in str(err.value)


def test_start_listener_that_comes_up_late_is_accepted(monkeypatch):
    monkeypatch.setattr(bot_handler, "bot_listener_secret", lambda: SECRET)
    calls = {"n": 0}

    def lsof_late(args=None, shell=False):
        calls["n"] += 1
        if calls["n"] == 1:
            raise subprocess.CalledProcessError(1, args)
        return b"55\n"

    monkeypatch.setattr(bot_handler.subprocess, "check_output", lsof_late)
    monkeypatch.setattr(bot_handler.subprocess, "Popen", lambda args: None)
    monkeypatch.setattr(bot_handler, "is_listener_running", lambda: False)
    assert bot_handler.start_listener() is None


def test_is_listener_running_when_the_health_check_says_auth_failed(monkeypatch):
    _lsof(monkeypatch)
    monkeypatch.setattr(bot_handler, "make_rest_call", lambda *a, **k: bot_handler.MSG_FAILED_TO_AUTHENTICATE)
    assert bot_handler.is_listener_running() is True


def test_is_listener_running_when_the_error_carries_the_auth_message(monkeypatch):
    _lsof(monkeypatch)

    def reject(*a, **k):
        raise ConnectorError('{"status": "Failed to authenticate"}')

    monkeypatch.setattr(bot_handler, "make_rest_call", reject)
    assert bot_handler.is_listener_running() is True


def test_is_listener_running_retries_through_bad_gateways_then_gives_up(monkeypatch, no_sleep):
    _lsof(monkeypatch)

    def bad_gateway(*a, **k):
        raise ConnectorError("502 Bad Gateway")

    monkeypatch.setattr(bot_handler, "make_rest_call", bad_gateway)
    assert bot_handler.is_listener_running() is False


def test_is_listener_running_with_no_process_retries_then_gives_up(monkeypatch, no_sleep):
    _lsof(monkeypatch, pid=None)
    assert bot_handler.is_listener_running() is False
    assert len(no_sleep) == bot_handler.MAX_RETRIES


def test_is_listener_running_surfaces_an_unexpected_health_error(monkeypatch):
    _lsof(monkeypatch)

    def strange(*a, **k):
        raise ConnectorError("certificate expired")

    monkeypatch.setattr(bot_handler, "make_rest_call", strange)
    with pytest.raises(ConnectorError):
        bot_handler.is_listener_running()


def test_stop_listener_kills_the_listener_pid(monkeypatch):
    _lsof(monkeypatch, pid=b"4242\n")
    killed = []
    monkeypatch.setattr(bot_handler.os, "kill", lambda pid, sig: killed.append((pid, sig)))
    bot_handler.stop_listener()
    assert killed == [(4242, 9)]


def test_stop_listener_falls_back_to_sudo_when_the_kill_is_refused(monkeypatch):
    _lsof(monkeypatch, pid=b"4242\n")

    def refused(pid, sig):
        raise PermissionError("owned by the integrations user")

    monkeypatch.setattr(bot_handler.os, "kill", refused)
    sudo = []
    monkeypatch.setattr(bot_handler.subprocess, "run", lambda args, **k: sudo.append(args))
    bot_handler.stop_listener()
    assert sudo == [["sudo", "-u", "fsr-integrations", "/bin/kill", "-9", "4242"]]


def test_stop_listener_when_nothing_is_running_does_nothing(monkeypatch):
    _lsof(monkeypatch, pid=None)
    sudo, kills = [], []
    monkeypatch.setattr(bot_handler.subprocess, "run", lambda args, **k: sudo.append(args))
    monkeypatch.setattr(bot_handler.os, "kill", lambda pid, sig: kills.append(pid))
    bot_handler.stop_listener()
    assert sudo == [] and kills == []


def test_stop_listener_logs_when_even_sudo_fails(monkeypatch):
    _lsof(monkeypatch, pid=b"4242\n")
    def refused(pid, sig):
        raise PermissionError("no")

    monkeypatch.setattr(bot_handler.os, "kill", refused)

    def sudo_fails(args, **k):
        raise OSError("sudo missing")

    monkeypatch.setattr(bot_handler.subprocess, "run", sudo_fails)
    bot_handler.stop_listener()  # logged, not raised


# ---------------------------------------------------------------------------
# bot_config_handler: pushing configuration to the listener
# ---------------------------------------------------------------------------

def test_required_config_keeps_only_what_the_listener_needs():
    cfg = {"tenant_id": "t", "app_id": "a", "app_pass": "p", "config_id": "c", "verify_ssl": True,
           "accessToken": "x", "name": "Example config"}
    assert bot_config.get_bot_required_config(cfg) == {"tenant_id": "t", "app_id": "a", "app_pass": "p",
                                                       "config_id": "c", "verify_ssl": True}


def test_add_bot_config_posts_only_the_required_keys(monkeypatch):
    calls = []

    def fake_rest(endpoint, method, data=None, **k):
        calls.append((endpoint, method, json.loads(data)))
        return "ok"

    monkeypatch.setattr(bot_config, "make_rest_call", fake_rest)
    assert bot_config.add_bot_config({"app_id": "a", "app_pass": "p", "tenant_id": "t", "config_id": "c",
                                      "verify_ssl": False, "accessToken": "leak-me-not"}) == "ok"
    endpoint, method, body = calls[0]
    assert endpoint == bot_config.BOT_HOST + bot_config.BOT_ADD_CONFIG_API
    assert method == "POST"
    assert "accessToken" not in body and body["app_id"] == "a"


def test_add_bot_config_passes_a_list_through_unchanged(monkeypatch):
    calls = []
    monkeypatch.setattr(bot_config, "make_rest_call", lambda e, m, data=None, **k: calls.append(json.loads(data)))
    bot_config.add_bot_config([{"app_id": "a"}, {"app_id": "b"}])
    assert calls == [[{"app_id": "a"}, {"app_id": "b"}]]


def test_add_bot_config_failure_is_logged_and_yields_nothing(monkeypatch):
    def boom(*a, **k):
        raise ConnectorError("listener down")

    monkeypatch.setattr(bot_config, "make_rest_call", boom)
    assert bot_config.add_bot_config({"app_id": "a"}) is None


def test_remove_last_bot_config_stops_the_listener(monkeypatch):
    monkeypatch.setattr(bot_config, "make_rest_call", lambda *a, **k: {"total_config": 0})
    stopped = []
    monkeypatch.setattr(bot_config, "stop_listener", lambda: stopped.append(True))
    bot_config.remove_bot_config({"app_id": "a", "app_pass": "p"})
    assert stopped == [True]


def test_remove_one_of_several_bot_configs_keeps_the_listener(monkeypatch):
    monkeypatch.setattr(bot_config, "make_rest_call", lambda *a, **k: {"total_config": 2})
    stopped = []
    monkeypatch.setattr(bot_config, "stop_listener", lambda: stopped.append(True))
    bot_config.remove_bot_config({"app_id": "a"})
    assert stopped == []


def test_bot_params_from_a_single_config_dict(monkeypatch):
    enabled, cfg = bot_config.get_list_bot_config_params(
        {"enable_teams_bot": True, "app_id": "a", "app_pass": "p", "tenant_id": "t", "config_id": "c",
         "verify_ssl": True, "name": "x"}, INFO)
    assert enabled is True
    assert cfg == {"app_id": "a", "app_pass": "p", "tenant_id": "t", "config_id": "c", "verify_ssl": True}


def test_bot_params_from_a_list_keep_only_healthy_bot_enabled_configs(monkeypatch):
    def health(config, connector_info):
        if config["app_id"] == "broken":
            raise ConnectorError("token failed")
        return True

    monkeypatch.setattr(bot_config, "_check_health", health)
    configs = [
        {"enable_teams_bot": True, "app_id": "good", "app_pass": "p", "tenant_id": "t", "config_id": "c1",
         "verify_ssl": True},
        {"enable_teams_bot": False, "app_id": "off", "app_pass": "p", "tenant_id": "t", "config_id": "c2",
         "verify_ssl": True},
        {"enable_teams_bot": True, "app_id": "broken", "app_pass": "p", "tenant_id": "t", "config_id": "c3",
         "verify_ssl": True},
    ]
    enabled, cfgs = bot_config.get_list_bot_config_params(configs, INFO)
    assert enabled is True
    assert [c["app_id"] for c in cfgs] == ["good"]


def test_bot_params_when_no_config_is_enabled(monkeypatch):
    monkeypatch.setattr(bot_config, "_check_health", lambda c, i: True)
    enabled, cfgs = bot_config.get_list_bot_config_params([{"enable_teams_bot": False, "app_id": "x"}], INFO)
    assert enabled is False and cfgs == []


def test_bot_params_with_an_unexpected_shape_are_empty():
    assert bot_config.get_list_bot_config_params(None, INFO) == (False, [])


# ---------------------------------------------------------------------------
# bot_rest_api: calls to the listener
# ---------------------------------------------------------------------------

def test_listener_secret_is_the_compiled_modules_key():
    assert bot_rest.bot_listener_secret() == SECRET


def test_listener_secret_is_none_without_the_compiled_module(monkeypatch):
    monkeypatch.setitem(sys.modules, "microsoft_teams_v2.listener.auth_util", None)
    assert bot_rest.bot_listener_secret() is None


def test_rest_call_without_the_listener_is_refused(monkeypatch):
    monkeypatch.setattr(bot_rest, "bot_listener_secret", lambda: None)
    with pytest.raises(ConnectorError) as err:
        bot_rest.make_rest_call("https://localhost/x", "POST")
    assert str(err.value) == bot_rest.BOT_LISTENER_MISSING_MSG


def test_rest_call_sends_the_secret_as_a_bearer_token(monkeypatch):
    seen = {}

    def fake_request(method, endpoint, headers=None, params=None, data=None, json=None, verify=None):
        seen.update(method=method, headers=headers, verify=verify, data=data)
        return Resp(200, {"ok": True})

    monkeypatch.setattr(bot_rest.requests, "request", fake_request)
    assert bot_rest.make_rest_call("https://localhost/x", "POST", data="{}") == {"ok": True}
    assert seen["headers"]["Authorization"] == "Bearer " + SECRET
    assert seen["verify"] is False


def test_rest_call_returns_text_when_the_reply_is_not_json(monkeypatch):
    monkeypatch.setattr(bot_rest.requests, "request", lambda *a, **k: Resp(200, text="Bot configuration successfully added."))
    assert bot_rest.make_rest_call("https://localhost/x", "POST") == "Bot configuration successfully added."


def test_rest_call_error_reply_becomes_a_connector_error(monkeypatch):
    monkeypatch.setattr(bot_rest.requests, "request", lambda *a, **k: Resp(401, {"status": "denied"}))
    with pytest.raises(ConnectorError) as err:
        bot_rest.make_rest_call("https://localhost/x", "POST")
    assert "denied" in str(err.value)


def test_rest_call_with_custom_headers_sends_them_as_given(monkeypatch):
    seen = {}
    monkeypatch.setattr(bot_rest.requests, "request",
                        lambda method, endpoint, headers=None, **k: seen.update(headers=headers) or Resp(200, {}))
    bot_rest.make_rest_call("https://localhost/x", "GET", headers={"is_debug_mode": "True"})
    assert seen["headers"] == {"is_debug_mode": "True"}


@pytest.mark.parametrize("exc, message", [
    (requests.exceptions.SSLError("bad cert"), "SSL certificate validation failed"),
    (requests.exceptions.ConnectTimeout("slow"), "The request timed out while trying to connect to the server"),
    (requests.exceptions.ReadTimeout("slow"), "The server did not send any data in the allotted amount of time"),
    (requests.exceptions.ConnectionError("refused"), "Invalid endpoint or credentials"),
])
def test_transport_errors_are_translated_to_plain_messages(monkeypatch, exc, message):
    def boom(*a, **k):
        raise exc

    monkeypatch.setattr(bot_rest.requests, "request", boom)
    with pytest.raises(ConnectorError) as err:
        bot_rest.make_rest_call("https://localhost/x", "POST")
    assert str(err.value) == message


def test_unexpected_transport_error_keeps_its_text(monkeypatch):
    def boom(*a, **k):
        raise RuntimeError("something else")

    monkeypatch.setattr(bot_rest.requests, "request", boom)
    with pytest.raises(ConnectorError) as err:
        bot_rest.make_rest_call("https://localhost/x", "POST")
    assert "something else" in str(err.value)


def test_python_path_comes_from_uwsgi_when_the_service_runs_under_it(monkeypatch):
    # Under uWSGI the listener runs in the app's virtualenv; locally it runs under this interpreter.
    fake_uwsgi = types.ModuleType("uwsgi")
    fake_uwsgi.opt = {"virtualenv": b"/opt/app/venv"}
    monkeypatch.setitem(sys.modules, "uwsgi", fake_uwsgi)
    try:
        reloaded = importlib.reload(bot_handler)
        assert reloaded._python_path == "/opt/app/venv/bin/python"
    finally:
        monkeypatch.delitem(sys.modules, "uwsgi", raising=False)
        importlib.reload(bot_handler)


def test_python_path_is_the_running_interpreter_without_uwsgi():
    assert bot_handler._python_path == sys.executable
