"""Offline checks for the 4.1.0 chat, message, channel-membership and presence operations.

Each test records the Graph method, path and JSON body the op sends, through the real dispatch
path (``operations.py``), with the HTTP layer and the token helper faked. No tenant call is made.
"""
from __future__ import annotations

import importlib
import json

import pytest

ops_mod = importlib.import_module("microsoft_teams_v2.operations")
ConnectorError = importlib.import_module("connectors.core.connector").ConnectorError

APP = {"auth_type": "Without a User - Application Permission", "resource": "graph.microsoft.com"}
DELEGATED = {"auth_type": "On behalf of User - Delegate Permission", "resource": "graph.microsoft.com"}
BIND = "https://graph.microsoft.com/v1.0/users('{0}')"
PREFIX = "https://graph.microsoft.com/v1.0"


def _path(endpoint):
    """The Graph path without host and API version, as the op builds it."""
    return endpoint[len(PREFIX):] if endpoint.startswith(PREFIX) else endpoint


class _Resp:
    def __init__(self, status=200, body=None):
        self.status_code = status
        self.reason = "OK"
        self.text = "" if body is None else json.dumps(body)
        self.content = self.text.encode()
        self.headers = {}

    def json(self):
        return json.loads(self.text)


class _Auth:
    def __init__(self, config):
        self.host = "https://graph.microsoft.com"
        self.verify_ssl = False

    def validate_token(self, config, connector_info):
        return "Bearer offline-test-token"


@pytest.fixture
def graph(monkeypatch):
    """Records each request; returns the body the fake Graph replies with (default: 201 + object)."""
    state = {"calls": [], "reply": _Resp(201, {"id": "synthetic-id-0001"})}

    def fake_request(method, endpoint, headers=None, params=None, data=None, verify=None, **kwargs):
        state["calls"].append({"method": method, "endpoint": _path(endpoint),
                               "body": json.loads(data) if data else None})
        return state["reply"]

    monkeypatch.setattr(ops_mod, "request", fake_request)
    monkeypatch.setattr(ops_mod, "MicrosoftAuth", _Auth)
    return state


def _run(op, params, config=APP):
    return ops_mod.operations[op](dict(config), dict(params), {"connector_name": "microsoft-teams-v2"})


# --- create_chat --------------------------------------------------------------------------------

def test_create_one_on_one_binds_both_members_as_owners(graph):
    graph["reply"] = _Resp(201, {"id": "19:c1@thread.v2", "chatType": "oneOnOne"})
    result = _run("create_chat", {"chat_type": "oneOnOne", "members": "a@x.test, b@x.test"})
    call = graph["calls"][0]
    assert (call["method"], call["endpoint"]) == ("POST", "/chats")
    assert call["body"]["chatType"] == "oneOnOne"
    assert [m["user@odata.bind"] for m in call["body"]["members"]] == [BIND.format("a@x.test"), BIND.format("b@x.test")]
    assert all(m["roles"] == ["owner"] for m in call["body"]["members"])
    assert result["id"] == "19:c1@thread.v2"
    assert result["firstMessageId"] is None


def test_one_on_one_needs_exactly_two_members(graph):
    with pytest.raises(ConnectorError, match="exactly two"):
        _run("create_chat", {"chat_type": "oneOnOne", "members": "a@x.test"})
    with pytest.raises(ConnectorError, match="exactly two"):
        _run("create_chat", {"chat_type": "oneOnOne", "members": "a@x.test,b@x.test,c@x.test"})
    assert graph["calls"] == []


def test_group_chat_makes_first_member_owner_and_sets_topic(graph):
    _run("create_chat", {"chat_type": "group", "members": "a@x.test,b@x.test", "topic": "Incident 42"})
    body = graph["calls"][0]["body"]
    assert body["topic"] == "Incident 42"
    assert [m["roles"] for m in body["members"]] == [["owner"], []]


def test_group_chat_drops_topic_only_when_blank(graph):
    _run("create_chat", {"chat_type": "group", "members": "a@x.test", "topic": ""})
    assert "topic" not in graph["calls"][0]["body"]


def test_members_are_deduplicated_and_blanks_ignored(graph):
    _run("create_chat", {"chat_type": "group", "members": " a@x.test ,, A@x.test, b@x.test ,"})
    binds = [m["user@odata.bind"] for m in graph["calls"][0]["body"]["members"]]
    assert binds == [BIND.format("a@x.test"), BIND.format("b@x.test")]


def test_empty_member_list_is_refused_before_any_call(graph):
    with pytest.raises(ConnectorError, match="At least one member"):
        _run("create_chat", {"chat_type": "group", "members": " , "})
    assert graph["calls"] == []


def test_first_message_is_posted_after_chat_is_created(graph):
    graph["reply"] = _Resp(201, {"id": "19:c2@thread.v2", "chatType": "group"})
    calls_before = []
    original = ops_mod.request

    def reply_by_path(method, endpoint, **kwargs):
        calls_before.append(_path(endpoint))
        if endpoint.endswith("/messages"):
            return _Resp(201, {"id": "1700000000009"})
        return _Resp(201, {"id": "19:c2@thread.v2", "chatType": "group"})

    ops_mod.request = reply_by_path
    try:
        result = _run("create_chat", {"chat_type": "group", "members": "a@x.test", "first_message": "Opened"})
    finally:
        ops_mod.request = original
    assert calls_before == ["/chats", "/chats/19:c2@thread.v2/messages"]
    assert result["firstMessageId"] == "1700000000009"


# --- membership ----------------------------------------------------------------------------------

def test_add_chat_member_uses_owner_flag_and_bind(graph):
    _run("add_chat_member", {"chat_id": "19:c1@thread.v2", "member": "c@x.test", "owner": True})
    call = graph["calls"][0]
    assert (call["method"], call["endpoint"]) == ("POST", "/chats/19:c1@thread.v2/members")
    assert call["body"]["roles"] == ["owner"]
    assert call["body"]["user@odata.bind"] == BIND.format("c@x.test")


def test_add_chat_member_defaults_to_plain_member(graph):
    _run("add_chat_member", {"chat_id": "19:c1@thread.v2", "member": "c@x.test"})
    assert graph["calls"][0]["body"]["roles"] == []


def test_list_chat_members_path(graph):
    graph["reply"] = _Resp(200, {"value": []})
    assert _run("list_chat_members", {"chat_id": "19:c1@thread.v2"}) == {"value": []}
    assert graph["calls"][0]["endpoint"] == "/chats/19:c1@thread.v2/members"
    assert graph["calls"][0]["method"] == "GET"


def test_list_chats_application_needs_user(graph):
    with pytest.raises(ConnectorError, match="user_id is required"):
        _run("list_chats", {}, APP)
    assert graph["calls"] == []


def test_list_chats_paths_for_user_and_delegated(graph):
    graph["reply"] = _Resp(200, {"value": []})
    _run("list_chats", {"user_id": "a@x.test"}, APP)
    _run("list_chats", {}, DELEGATED)
    assert [c["endpoint"] for c in graph["calls"]] == ["/users/a@x.test/chats", "/me/chats"]


# --- messages --------------------------------------------------------------------------------------

def test_update_chat_message_patches_body(graph):
    graph["reply"] = _Resp(204, None)
    result = _run("update_message", {"scope": "chat", "chat_id": "19:c1@thread.v2",
                                     "message_id": "1700000000001", "message": "Edited"}, DELEGATED)
    call = graph["calls"][0]
    assert (call["method"], call["endpoint"]) == ("PATCH", "/chats/19:c1@thread.v2/messages/1700000000001")
    assert call["body"] == {"body": {"content": "Edited"}}
    assert result["messageId"] == "1700000000001"


def test_update_channel_message_uses_team_path(graph):
    graph["reply"] = _Resp(204, None)
    _run("update_message", {"scope": "channel", "team_id": "t1", "channel_id": "19:ch@thread.tacv2",
                            "message_id": "1700000000002", "message": "Edited"}, DELEGATED)
    assert graph["calls"][0]["endpoint"] == "/teams/t1/channels/19:ch@thread.tacv2/messages/1700000000002"


def test_soft_delete_chat_message_is_user_scoped(graph):
    graph["reply"] = _Resp(204, None)
    result = _run("delete_message", {"scope": "chat", "user_id": "u1", "chat_id": "19:c1@thread.v2",
                                     "message_id": "1700000000003"}, DELEGATED)
    call = graph["calls"][0]
    assert (call["method"], call["endpoint"]) == (
        "POST", "/users/u1/chats/19:c1@thread.v2/messages/1700000000003/softDelete")
    assert result == {"message": "Message soft-deleted", "messageId": "1700000000003"}


def test_soft_delete_channel_message(graph):
    graph["reply"] = _Resp(204, None)
    _run("delete_message", {"scope": "channel", "team_id": "t1", "channel_id": "19:ch@thread.tacv2",
                            "message_id": "1700000000004"}, DELEGATED)
    call = graph["calls"][0]
    assert (call["method"], call["endpoint"]) == (
        "POST", "/teams/t1/channels/19:ch@thread.tacv2/messages/1700000000004/softDelete")


def test_pin_chat_message_binds_message(graph):
    _run("pin_message", {"chat_id": "19:c1@thread.v2", "message_id": "1700000000005"}, DELEGATED)
    call = graph["calls"][0]
    assert (call["method"], call["endpoint"]) == ("POST", "/chats/19:c1@thread.v2/pinnedMessages")
    assert call["body"] == {"message@odata.bind": "https://graph.microsoft.com/v1.0/chats('19:c1@thread.v2')/messages('1700000000005')"}


# --- channels ---------------------------------------------------------------------------------------

def test_add_private_channel_member_owner_and_plain(graph):
    _run("add_channel_member", {"team_id": "t1", "channel_id": "19:p@thread.tacv2",
                                "member": "c@x.test", "owner": False})
    call = graph["calls"][0]
    assert (call["method"], call["endpoint"]) == ("POST", "/teams/t1/channels/19:p@thread.tacv2/members")
    assert call["body"]["roles"] == []
    _run("add_channel_member", {"team_id": "t1", "channel_id": "19:p@thread.tacv2",
                                "member": "c@x.test", "owner": True})
    assert graph["calls"][1]["body"]["roles"] == ["owner"]


def test_list_channel_members_path(graph):
    graph["reply"] = _Resp(200, {"value": []})
    _run("list_channel_members", {"team_id": "t1", "channel_id": "19:p@thread.tacv2"})
    assert (graph["calls"][0]["method"], graph["calls"][0]["endpoint"]) == (
        "GET", "/teams/t1/channels/19:p@thread.tacv2/members")


def test_archive_channel_posts_and_accepts_empty_202(graph):
    graph["reply"] = _Resp(202, None)
    result = _run("archive_channel", {"team_id": "t1", "channel_id": "19:p@thread.tacv2"})
    assert (graph["calls"][0]["method"], graph["calls"][0]["endpoint"]) == (
        "POST", "/teams/t1/channels/19:p@thread.tacv2/archive")
    assert result["status"] == "success"


def test_delete_channel_sends_delete(graph):
    graph["reply"] = _Resp(204, None)
    result = _run("delete_channel", {"team_id": "t1", "channel_id": "19:p@thread.tacv2"})
    assert (graph["calls"][0]["method"], graph["calls"][0]["endpoint"]) == (
        "DELETE", "/teams/t1/channels/19:p@thread.tacv2")
    assert result["message"] == "Channel deleted"


# --- presence ----------------------------------------------------------------------------------------

def test_presence_path(graph):
    graph["reply"] = _Resp(200, {"id": "u1", "availability": "Available", "activity": "Available"})
    result = _run("get_user_presence", {"user_id": "a@x.test"})
    assert (graph["calls"][0]["method"], graph["calls"][0]["endpoint"]) == ("GET", "/users/a@x.test/presence")
    assert result["availability"] == "Available"
