"""The listener's HTTP service (listener/teams_listener.py) and its log setup (listener/log_helper.py).

The aiohttp application is the real one. The Bot Framework adapter refuses a bad bearer token
(fakes.BotFrameworkAdapter), and the FortiSOAR side is not involved: the command router is a
recorder. Routes covered: /api/messages (Bot Framework activities), /api/sendCard (the
connector's outbound card), /api/addConfig and /api/deleteConfig (the connector's bot config).
"""
from __future__ import annotations

import asyncio
import copy
import json
import logging
import os
import runpy
import ssl
import sys
from pathlib import Path
from types import SimpleNamespace

import pytest
from aiohttp import web
from aiohttp.test_utils import TestClient, TestServer

import fakes
import listener_loader

L = listener_loader.load()
TL = L.teams_listener
BAH = L.bot_activity_handler
C = L.constants
ACTIVITIES = fakes.load_fixture("teams_activities.json")
BOT_APP_ID = "00000000-0000-0000-0000-0000000000b0"  # the recipient id of the fixtures, minus "28:"
LISTENER_DIR = Path(listener_loader.LISTENER_DIR)


def _secret():
    return sys.modules["microsoft_teams_v2.listener.auth_util"].SECRET_KEY


@pytest.fixture(autouse=True)
def fresh_config(monkeypatch):
    monkeypatch.setattr(TL, "BOT_CONFIG_DICT", {})
    yield


@pytest.fixture
def commands(monkeypatch):
    calls = []

    def fake(command, metadata=None):
        calls.append(command)
        return "ok-reply"

    monkeypatch.setattr(BAH, "process_command", fake)
    return calls


def _fresh_app():
    """A copy of the listener's routes on a new Application: aiohttp binds an app to one loop,
    and each test runs its own loop."""
    app = web.Application(middlewares=list(TL.APP.middlewares))
    for route in TL.APP.router.routes():
        app.router.add_route(route.method, route.resource.canonical, route.handler)
    return app


def _with_client(fn):
    async def go():
        async with TestClient(TestServer(_fresh_app())) as client:
            return await fn(client)

    return asyncio.run(go())


def _json_post(client, path, payload, headers=None):
    return client.post(path, data=json.dumps(payload), headers={"Content-Type": "application/json",
                                                                 **(headers or {})})


def _json_delete(client, path, payload, headers=None):
    return client.delete(path, data=json.dumps(payload), headers={"Content-Type": "application/json",
                                                                   **(headers or {})})


def _register_bot(app_id=BOT_APP_ID, app_pass="bot-secret", tenant="tenant-id"):
    TL.BOT_CONFIG_DICT[app_id] = {"app_pass": app_pass, "tenant_id": tenant}


def _secret_header():
    return {"Authorization": "Bearer " + _secret()}


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("raw, expected", [
    ("28:abc-123", "abc-123"),
    ("plain-id", "plain-id"),
    ("a:b:c", "b"),
])
def test_bot_app_id_loses_the_channel_prefix(raw, expected):
    assert TL.get_app_id_without_prefix(raw) == expected


def test_store_config_in_memory_keeps_the_latest_secret_per_app():
    asyncio.run(TL.store_config_in_memory([{"app_id": "a", "app_pass": "p1", "tenant_id": "t"}]))
    asyncio.run(TL.store_config_in_memory([{"app_id": "a", "app_pass": "p2", "tenant_id": "t"},
                                           {"app_id": "b", "app_pass": "q", "tenant_id": "t"}]))
    assert TL.BOT_CONFIG_DICT == {"a": {"app_pass": "p2", "tenant_id": "t"},
                                  "b": {"app_pass": "q", "tenant_id": "t"}}


# ---------------------------------------------------------------------------
# /api/messages: Bot Framework activities
# ---------------------------------------------------------------------------

def test_messages_rejects_a_non_json_body():
    async def go(client):
        resp = await client.post("/api/messages", data=b"hello", headers={"Content-Type": "text/plain"})
        return resp.status
    assert _with_client(go) == 415


def test_messages_for_an_unconfigured_bot_is_not_found(commands):
    async def go(client):
        resp = await _json_post(client, "/api/messages", ACTIVITIES["message_plain_command"],
                                headers={"Authorization": "Bearer " + fakes.VALID_BOT_TOKEN})
        return resp.status
    assert _with_client(go) == 404
    assert commands == []


def test_messages_with_a_bad_bot_token_is_unauthorized(commands):
    _register_bot()

    async def go(client):
        resp = await _json_post(client, "/api/messages", ACTIVITIES["message_plain_command"],
                                headers={"Authorization": "Bearer forged"})
        return resp.status
    assert _with_client(go) == 401
    assert commands == []


def test_messages_with_a_missing_token_is_unauthorized(commands):
    _register_bot()

    async def go(client):
        resp = await _json_post(client, "/api/messages", ACTIVITIES["message_plain_command"])
        return resp.status
    assert _with_client(go) == 401


def test_messages_with_a_malformed_activity_is_a_bad_request(commands):
    _register_bot()

    async def go(client):
        resp = await _json_post(client, "/api/messages", ["not", "an", "activity"],
                                headers={"Authorization": "Bearer " + fakes.VALID_BOT_TOKEN})
        return resp.status
    assert _with_client(go) == 400


def test_messages_routes_a_valid_activity_to_the_handler(commands):
    _register_bot()

    async def go(client):
        resp = await _json_post(client, "/api/messages", ACTIVITIES["message_plain_command"],
                                headers={"Authorization": "Bearer " + fakes.VALID_BOT_TOKEN})
        return resp.status
    assert _with_client(go) == 200
    assert commands == ["createIndicator 198.51.100.7"]


def test_messages_card_submit_reaches_the_resume_path(commands):
    _register_bot()

    async def go(client):
        resp = await _json_post(client, "/api/messages", ACTIVITIES["card_submit_approval"],
                                headers={"Authorization": "Bearer " + fakes.VALID_BOT_TOKEN})
        return resp.status
    assert _with_client(go) == 200
    assert commands == ["resume_playbook"]


# ---------------------------------------------------------------------------
# on_error: the adapter's catch-all reply
# ---------------------------------------------------------------------------

def test_on_error_tells_the_user_and_does_not_raise():
    ctx = fakes.TurnContext(fakes.Activity(channel_id="msteams"))
    asyncio.run(TL.on_error(ctx, RuntimeError("boom")))
    assert ctx.sent == [
        "The bot encountered an error or bug. \n  To continue to run this bot, please fix the bot error."]


def test_on_error_sends_a_trace_to_the_emulator():
    ctx = fakes.TurnContext(fakes.Activity(channel_id="emulator"))
    asyncio.run(TL.on_error(ctx, RuntimeError("boom")))
    assert len(ctx.sent) == 2
    assert ctx.sent[1].label == "TurnError"
    assert ctx.sent[1].value == "boom"


# ---------------------------------------------------------------------------
# /api/sendCard: the connector's outbound card or message
# ---------------------------------------------------------------------------

class _Sink:
    def __init__(self, fail=None):
        self.sent = []
        self.fail = fail

    def factory(self, credentials, base_url):
        sink = self

        def send_to_conversation(conversation_id, activity):
            if sink.fail is not None:
                raise sink.fail
            sink.sent.append((conversation_id, activity))

        return SimpleNamespace(conversations=SimpleNamespace(send_to_conversation=send_to_conversation))


@pytest.fixture
def sink(monkeypatch):
    s = _Sink()
    monkeypatch.setattr(BAH, "ConnectorClient", s.factory)
    return s


def _send_card_url(conversation="conv-1", app_id=BOT_APP_ID, service="https://smba.example.invalid/"):
    return "/api/sendCard?conversation_id={}&app_id={}&service_url={}".format(conversation, app_id, service)


def test_send_card_requires_the_listener_secret(sink):
    async def go(client):
        resp = await _json_post(client, _send_card_url(), {"message": "hi"})
        return resp.status
    assert _with_client(go) == 401
    assert sink.sent == []


def test_send_card_requires_json(sink):
    async def go(client):
        resp = await client.post(_send_card_url(), data=b"hi", headers={**_secret_header(),
                                                                       "Content-Type": "text/plain"})
        return resp.status
    assert _with_client(go) == 415


def test_send_card_posts_the_adaptive_card(sink):
    _register_bot()
    schema = {"type": "AdaptiveCard", "version": "1.4", "body": []}

    async def go(client):
        resp = await _json_post(client, _send_card_url(), {"adaptive_card_schema": schema},
                                headers=_secret_header())
        return resp.status, await resp.text()
    status, text = _with_client(go)
    assert (status, text) == (200, "ok")
    conversation, activity = sink.sent[0]
    assert conversation == "conv-1"
    assert activity.attachments[0].content == schema


def test_send_card_with_nothing_to_send_is_a_bad_request(sink):
    async def go(client):
        resp = await _json_post(client, _send_card_url(), {}, headers=_secret_header())
        return resp.status
    assert _with_client(go) == 400
    assert sink.sent == []


def test_send_card_reports_a_delivery_failure_instead_of_success(monkeypatch):
    failing = _Sink(fail=ConnectionError("Bot Framework unreachable"))
    monkeypatch.setattr(BAH, "ConnectorClient", failing.factory)

    async def go(client):
        resp = await _json_post(client, _send_card_url(), {"message": "hi"}, headers=_secret_header())
        return resp.status
    assert _with_client(go) == 500


def test_send_card_with_a_body_that_is_not_json_is_a_bad_request(sink):
    async def go(client):
        resp = await client.post(_send_card_url(), data=b"{not json",
                                 headers={**_secret_header(), "Content-Type": "application/json"})
        return resp.status
    assert _with_client(go) == 400


# ---------------------------------------------------------------------------
# /api/addConfig and /api/deleteConfig: the connector keeps the bot's config in memory
# ---------------------------------------------------------------------------

def test_add_config_requires_the_secret():
    async def go(client):
        resp = await _json_post(client, "/api/addConfig", {"app_id": "a"})
        return resp.status
    assert _with_client(go) == 401
    assert TL.BOT_CONFIG_DICT == {}


def test_add_config_refuses_non_json():
    async def go(client):
        resp = await client.post("/api/addConfig", data=b"x", headers={**_secret_header(),
                                                                       "Content-Type": "text/plain"})
        return resp.status
    assert _with_client(go) == 400


def test_add_config_refuses_an_empty_configuration():
    async def go(client):
        resp = await _json_post(client, "/api/addConfig", {}, headers=_secret_header())
        return resp.status, await resp.text()
    assert _with_client(go) == (400, "Bot configuration is empty")


def test_add_config_refuses_a_bare_json_value():
    async def go(client):
        resp = await _json_post(client, "/api/addConfig", "just-a-string", headers=_secret_header())
        return resp.status, await resp.text()
    assert _with_client(go) == (400, C.MSG_INVALID_CONFIG_TYPE)


def test_add_config_refuses_unparseable_json():
    async def go(client):
        resp = await client.post("/api/addConfig", data=b"{oops", headers={**_secret_header(),
                                                                          "Content-Type": "application/json"})
        return resp.status
    assert _with_client(go) == 400


def test_add_config_stores_a_single_configuration():
    cfg = {"app_id": "bot-a", "app_pass": "pa", "tenant_id": "t"}

    async def go(client):
        resp = await _json_post(client, "/api/addConfig", cfg, headers=_secret_header())
        return resp.status, await resp.text()
    assert _with_client(go) == (200, C.MSG_SUCCESS_CONFIG_ADD)
    assert TL.BOT_CONFIG_DICT["bot-a"] == {"app_pass": "pa", "tenant_id": "t"}


def test_add_config_stores_a_list_of_configurations():
    cfgs = [{"app_id": "bot-a", "app_pass": "pa", "tenant_id": "t"},
            {"app_id": "bot-b", "app_pass": "pb", "tenant_id": "t"}]

    async def go(client):
        resp = await _json_post(client, "/api/addConfig", cfgs, headers=_secret_header())
        return resp.status
    assert _with_client(go) == 200
    assert set(TL.BOT_CONFIG_DICT) == {"bot-a", "bot-b"}


def test_add_config_without_a_secret_field_is_a_bad_request():
    async def go(client):
        resp = await _json_post(client, "/api/addConfig", {"app_id": "x"}, headers=_secret_header())
        return resp.status, await resp.text()
    status, text = _with_client(go)
    assert status == 400
    assert "'app_pass'" in text


def test_delete_config_requires_the_secret():
    _register_bot()

    async def go(client):
        resp = await _json_delete(client, "/api/deleteConfig", {"app_id": BOT_APP_ID})
        return resp.status
    assert _with_client(go) == 401
    assert BOT_APP_ID in TL.BOT_CONFIG_DICT


def test_delete_config_requires_json():
    async def go(client):
        resp = await client.delete("/api/deleteConfig", data=b"x",
                                   headers={**_secret_header(), "Content-Type": "text/plain"})
        return resp.status
    assert _with_client(go) == 415


def test_delete_config_without_an_app_id_is_a_bad_request():
    async def go(client):
        resp = await _json_delete(client, "/api/deleteConfig", {"tenant_id": "t"}, headers=_secret_header())
        return resp.status
    assert _with_client(go) == 400


def test_delete_config_removes_the_bot_and_reports_what_remains():
    _register_bot("bot-a")
    _register_bot("bot-b")

    async def go(client):
        resp = await client.delete("/api/deleteConfig", data=json.dumps({"app_id": "bot-a"}),
                                   headers={**_secret_header(), "Content-Type": "application/json"})
        return resp.status, await resp.json()
    assert _with_client(go) == (200, {"total_config": 1})
    assert set(TL.BOT_CONFIG_DICT) == {"bot-b"}


def test_delete_config_for_an_unknown_bot_is_harmless():
    async def go(client):
        resp = await client.delete("/api/deleteConfig", data=json.dumps({"app_id": "ghost"}),
                                   headers={**_secret_header(), "Content-Type": "application/json"})
        return resp.status, await resp.json()
    assert _with_client(go) == (200, {"total_config": 0})


# ---------------------------------------------------------------------------
# The __main__ entry point: TLS on the loopback port, or a clean exit when the cert is missing
# ---------------------------------------------------------------------------

def test_main_serves_over_tls_on_the_loopback_port(monkeypatch):
    served = {}

    def fake_run_app(app, host, port, ssl_context):
        served.update(app=app, host=host, port=port, ssl=ssl_context)

    monkeypatch.setattr(web, "run_app", fake_run_app)
    monkeypatch.setattr(ssl.SSLContext, "load_cert_chain", lambda self, *a, **k: None)
    runpy.run_path(str(LISTENER_DIR / "teams_listener.py"), run_name="__main__")
    assert served["host"] == "127.0.0.1" and served["port"] == 3978
    assert isinstance(served["ssl"], ssl.SSLContext)


def test_main_exits_cleanly_when_the_certificate_is_missing(monkeypatch):
    def never(*a, **k):
        raise AssertionError("the service must not start without its certificate")

    monkeypatch.setattr(web, "run_app", never)
    with pytest.raises(SystemExit) as exit_info:
        runpy.run_path(str(LISTENER_DIR / "teams_listener.py"), run_name="__main__")
    assert exit_info.value.code == 0


# ---------------------------------------------------------------------------
# log_helper: the listener's file logger (the real module, with the write path redirected)
# ---------------------------------------------------------------------------

def test_log_helper_creates_the_log_directory_and_a_file_handler(monkeypatch, tmp_path):
    made, handler_paths = [], []

    class RecordingHandler(logging.Handler):
        def __init__(self, path):
            super().__init__()
            handler_paths.append(path)

    monkeypatch.setattr(os, "makedirs", lambda path, exist_ok=False: made.append((path, exist_ok)))
    monkeypatch.setattr(logging, "FileHandler", RecordingHandler)
    ns = runpy.run_path(str(LISTENER_DIR / "log_helper.py"))
    assert made == [("/var/log/cyops/cyops-integrations/microsoft-teams/", True)]
    assert handler_paths == ["/var/log/cyops/cyops-integrations/microsoft-teams/teams_listener.log"]
    assert ns["logger"].level == logging.ERROR


def test_messages_adapter_crash_is_a_server_error(monkeypatch, commands):
    _register_bot()

    async def crash(self, activity, auth_header, logic):
        raise RuntimeError("adapter fault")

    monkeypatch.setattr(fakes.BotFrameworkAdapter, "process_activity", crash)

    async def go(client):
        resp = await _json_post(client, "/api/messages", ACTIVITIES["message_plain_command"],
                                headers={"Authorization": "Bearer " + fakes.VALID_BOT_TOKEN})
        return resp.status
    assert _with_client(go) == 500


def test_messages_returns_the_adapters_invoke_response(monkeypatch, commands):
    _register_bot()
    invoke = fakes.Bag(body={"status": "invoked"}, status=202)

    async def reply(self, activity, auth_header, logic):
        return invoke

    monkeypatch.setattr(fakes.BotFrameworkAdapter, "process_activity", reply)

    async def go(client):
        resp = await _json_post(client, "/api/messages", ACTIVITIES["message_plain_command"],
                                headers={"Authorization": "Bearer " + fakes.VALID_BOT_TOKEN})
        return resp.status, await resp.json()
    assert _with_client(go) == (202, {"status": "invoked"})
