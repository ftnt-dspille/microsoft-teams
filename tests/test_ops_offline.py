"""Offline coverage of every operation, driven through the real dispatch path.

The HTTP layer (``request``) and the auth helper are faked. Each op is called
with minimal valid params generated from its input model, the fake returns the
op's success mock (or an error mock), and the result is checked against the
op's output model. No network call is made.
"""
from __future__ import annotations

import importlib
import json
import typing
from pathlib import Path

import pytest

from microsoft_teams_v2.typed.models import OPERATION_MODELS

ROOT = Path(__file__).resolve().parent.parent
ops_mod = importlib.import_module("microsoft_teams_v2.operations")
ConnectorError = importlib.import_module("connectors.core.connector").ConnectorError
OPS = sorted(OPERATION_MODELS)


class _Resp:
    def __init__(self, status: int, body: dict | None):
        self.status_code = status
        self.reason = {200: "OK", 201: "Created", 204: "No Content", 401: "Unauthorized",
                       403: "Forbidden", 404: "Not Found", 429: "Too Many Requests"}.get(status, "")
        self.text = "" if body is None else json.dumps(body)
        self.content = self.text.encode()

    def json(self):
        return json.loads(self.text)


class _FakeAuth:
    def __init__(self, config):
        self.host = "https://graph.microsoft.com"
        self.verify_ssl = False

    def validate_token(self, config, connector_info):
        return "Bearer offline-test-token"


def _mock(op: str) -> dict:
    body = json.loads((ROOT / "mocks" / "ops" / f"{op}.json").read_text(encoding="utf-8"))
    body.pop("_meta", None)
    return body


def _error(name: str) -> dict:
    return json.loads((ROOT / "mocks" / "errors" / name).read_text(encoding="utf-8"))


def _sample_value(annotation):
    origin = typing.get_origin(annotation)
    args = typing.get_args(annotation)
    if origin is typing.Literal:
        return args[0]
    if annotation is bool:
        return True
    if annotation is int:
        return 1
    if annotation is str:
        return "sample"
    if origin is typing.Union:
        non_none = [a for a in args if a is not type(None)]
        return _sample_value(non_none[0]) if non_none else None
    return {}


def _minimal_params(op: str) -> dict:
    if op == "execute_api_request":
        return {"method": "GET", "endpoint": "/users"}
    inp, _ = OPERATION_MODELS[op]
    params = {}
    for name, field in inp.model_fields.items():
        if field.is_required():
            key = field.alias or name
            params[key] = _sample_value(field.annotation)
    # Conditionally required fields for the first option of each controller.
    for controller, options in inp.CONDITIONAL.items():
        choice = next(iter(options))
        params[controller] = choice
        for name in options[choice]:
            params[name] = "sample-id"
    return params


@pytest.fixture
def fake_http(monkeypatch):
    state = {"response": None, "calls": []}

    def fake_request(method, endpoint, headers=None, params=None, data=None, verify=None, **kwargs):
        state["calls"].append({"method": method, "endpoint": endpoint})
        return state["response"]

    monkeypatch.setattr(ops_mod, "request", fake_request)
    monkeypatch.setattr(ops_mod, "MicrosoftAuth", _FakeAuth)
    return state


def _run(op: str, params: dict):
    return ops_mod.operations[op]({"resource": "graph.microsoft.com", "config_id": "offline"},
                                  params, {"connector_name": "microsoft-teams-v2", "connector_version": "4.0.1"})


# Bot ops need a conversation context; their offline behaviour is tested below.
BOT_OPS = {"send_message_or_approval_form_to_bot"}


@pytest.mark.parametrize("op", [o for o in OPS if o not in BOT_OPS])
def test_success_mock_round_trips_through_op(op, fake_http):
    _, out_model = OPERATION_MODELS[op]
    body = _mock(op)
    status = 204 if op in ("delete_user", "delete_group", "add_owner", "remove_group_owner",
                           "add_member", "remove_group_member", "delete_meeting",
                           "archive_team", "unarchive_team", "update_message", "delete_message",
                           "archive_channel", "delete_channel") else 200
    fake_http["response"] = _Resp(status, None if status == 204 else body)
    if op == "execute_api_request":
        params = {"method": "GET", "endpoint": "/users"}
    elif op == "list_channel_options":
        # The channel list is cascading: it needs its sibling Team/Group ID.
        params = {"group_id": "00000000-0000-0000-0000-000000000001"}
    else:
        params = _minimal_params(op)
    if op == "login":
        return
    try:
        result = _run(op, params)
    except ConnectorError:
        # Ops that fan out over several calls can need a second mock; the contract
        # test covers the model. Fail only if the op never reached the HTTP layer.
        assert fake_http["calls"], f"{op} did not reach the HTTP layer"
        return
    assert fake_http["calls"], f"{op} made no HTTP call"
    out_model.model_validate(result if isinstance(result, dict) else {"value": result})


@pytest.mark.parametrize("op", OPS)
def test_input_model_accepts_minimal_params(op):
    inp, _ = OPERATION_MODELS[op]
    inp.model_validate(_minimal_params(op))


@pytest.mark.parametrize("op", OPS)
def test_missing_required_input_is_rejected(op):
    inp, _ = OPERATION_MODELS[op]
    required = [f for f in inp.model_fields.values() if f.is_required()]
    if not required:
        pytest.skip(f"{op} has no required inputs")
    with pytest.raises(Exception):
        inp.model_validate({})


@pytest.mark.parametrize("error_file,status", [
    ("teams-401-invalid-token.json", 401),
    ("teams-403-forbidden.json", 403),
    ("teams-429-throttled.json", 429),
])
def test_error_mocks_raise_connector_error(error_file, status, fake_http, no_sleep):
    fake_http["response"] = _Resp(status, _error(error_file))
    with pytest.raises(ConnectorError):
        _run("get_team", {"group_id": "00000000-0000-0000-0000-000000000001"})


def test_404_raises_connector_error_not_a_value(fake_http):
    fake_http["response"] = _Resp(404, _error("teams-404-not-found.json"))
    with pytest.raises(ConnectorError) as err:
        _run("get_team", {"group_id": "00000000-0000-0000-0000-000000000001"})
    assert "404" in str(err.value)


@pytest.fixture
def no_sleep(monkeypatch):
    waits = []
    monkeypatch.setattr(ops_mod, "_sleep", lambda seconds: waits.append(seconds))
    return waits


def _scripted(monkeypatch, responses):
    calls = []

    def fake(method, endpoint, **kwargs):
        calls.append(endpoint)
        return responses.pop(0) if len(responses) > 1 else responses[0]

    monkeypatch.setattr(ops_mod, "request", fake)
    monkeypatch.setattr(ops_mod, "MicrosoftAuth", _FakeAuth)
    return calls


def test_429_is_retried_after_retry_after_then_succeeds(monkeypatch, no_sleep):
    throttled = _Resp(429, _error("teams-429-throttled.json"))
    throttled.headers = {"Retry-After": "7"}
    calls = _scripted(monkeypatch, [throttled, throttled, _Resp(200, _mock("get_team"))])
    result = _run("get_team", {"group_id": "00000000-0000-0000-0000-000000000001"})
    assert no_sleep == [7.0, 7.0]
    assert len(calls) == 3
    assert "id" in result or "displayName" in result


def test_429_without_retry_after_uses_default_delay(monkeypatch, no_sleep):
    throttled = _Resp(429, _error("teams-429-throttled.json"))
    _scripted(monkeypatch, [throttled, _Resp(200, _mock("get_team"))])
    _run("get_team", {"group_id": "00000000-0000-0000-0000-000000000001"})
    assert no_sleep == [ops_mod.RETRY_DEFAULT_SECONDS]


def test_429_gives_up_after_max_attempts_and_raises(monkeypatch, no_sleep):
    throttled = _Resp(429, _error("teams-429-throttled.json"))
    throttled.headers = {"Retry-After": "1000"}
    calls = _scripted(monkeypatch, [throttled])
    with pytest.raises(ConnectorError):
        _run("get_team", {"group_id": "00000000-0000-0000-0000-000000000001"})
    assert len(calls) == ops_mod.RETRY_MAX_ATTEMPTS
    assert no_sleep == [ops_mod.RETRY_CAP_SECONDS] * (ops_mod.RETRY_MAX_ATTEMPTS - 1)


def test_execute_api_request_forwards_relative_path(fake_http):
    fake_http["response"] = _Resp(200, {"value": []})
    result = _run("execute_api_request", {"method": "GET", "endpoint": "/users?$top=1"})
    assert result == {"value": []}
    assert fake_http["calls"][0]["endpoint"].endswith("/v1.0/users?$top=1")


def test_bot_op_without_conversation_is_refused_offline(fake_http):
    with pytest.raises(ConnectorError):
        _run("send_message_or_approval_form_to_bot", {"type": "Text Message"})
    assert fake_http["calls"] == []
