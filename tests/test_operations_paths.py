"""Branch-level tests for operations.py: request plumbing, each operation's payload and endpoint choices,
the conversation resolution used by the bot, and the health check.

The Graph side is a route table (GraphFake): each request is matched by method and endpoint pattern
and answered with a canned Resp, and every call is recorded so a test can assert the exact request.
test_ops_offline.py already runs every op's success mock; this file pins the branches inside them.
"""
from __future__ import annotations

import importlib
import json
import re
import time

import pytest
import requests

from fakes import Resp

ops = importlib.import_module("microsoft_teams_v2.operations")
constant = importlib.import_module("microsoft_teams_v2.constant")
ConnectorError = importlib.import_module("connectors.core.connector").ConnectorError
INFO = {"connector_name": "microsoft-teams-v2", "connector_version": "4.0.3"}
APP_ONLY = constant.AUTH_USING_APP
DELEGATED = constant.AUTH_BEHALF_OF_USER
TEAM = "00000000-0000-0000-0000-00000000aa01"
CHANNEL = "19:channel-example@thread.tacv2"
USER = "00000000-0000-0000-0000-00000000bb01"


def _cfg(**extra):
    base = {"config_id": "cfg-1", "resource": "graph.microsoft.com", "tenant_id": "tenant-guid",
            "client_id": "app-id", "client_secret": "app-secret", "auth_type": APP_ONLY,
            "accessToken": "graph-token", "expiresOn": time.time() + 3600, "refresh_token": None,
            "verify_ssl": True, "app_id": "bot-app", "app_pass": "bot-pass", "enable_teams_bot": False,
            "app_service_url": "https://smba.example.invalid/"}
    base.update(extra)
    return base


class GraphFake:
    """Route table for ops_mod.request. Routes are (method, endpoint regex, reply); the first match wins."""

    def __init__(self):
        self.routes = []
        self.calls = []

    def on(self, method, pattern, reply):
        self.routes.append((method, re.compile(pattern), reply))
        return self

    def __call__(self, method, endpoint, headers=None, params=None, data=None, verify=None, **_kwargs):
        call = {"method": method, "endpoint": endpoint, "params": params, "data": data, "headers": headers,
                "verify": verify}
        self.calls.append(call)
        for route_method, rx, reply in self.routes:
            if route_method == method and rx.search(endpoint):
                return reply(call) if callable(reply) else reply
        raise AssertionError("unrouted {} {}".format(method, endpoint))

    def body(self, index=-1):
        return json.loads(self.calls[index]["data"])


@pytest.fixture
def graph(monkeypatch):
    fake = GraphFake()
    monkeypatch.setattr(ops, "request", fake)
    return fake


@pytest.fixture
def bot_token(monkeypatch):
    """The Bot Framework token is never fetched in these tests."""
    monkeypatch.setattr(ops, "get_botframework_token", lambda cfg, info, cid: "Bearer bot-token")


@pytest.fixture
def no_sleep(monkeypatch):
    waits = []
    monkeypatch.setattr(ops, "_sleep", lambda s: waits.append(s))
    return waits


OK_EMPTY = Resp(204)


def _ok(body):
    return Resp(200, body)


# ---------------------------------------------------------------------------
# api_request: the one HTTP path every operation takes
# ---------------------------------------------------------------------------

def test_request_targets_graph_v1_with_the_bearer_token(graph):
    graph.on("GET", r"/v1\.0/users$", _ok({"value": []}))
    assert ops.api_request("GET", "/users", INFO, _cfg()) == {"value": []}
    call = graph.calls[0]
    assert call["endpoint"] == "https://graph.microsoft.com/v1.0/users"
    assert call["headers"]["Authorization"] == "Bearer graph-token"
    assert call["headers"]["consistencylevel"] == "eventual"
    assert call["verify"] is True


def test_empty_success_reply_is_an_empty_dict(graph):
    graph.on("DELETE", r"/users/", OK_EMPTY)
    assert ops.api_request("DELETE", "/users/x", INFO, _cfg()) == {}


def test_success_with_a_text_body_that_is_not_json_is_an_error_not_a_crash(graph):
    graph.on("GET", r"/users", Resp(200, text="<html>not graph</html>"))
    with pytest.raises(ConnectorError):
        ops.api_request("GET", "/users", INFO, _cfg())


def test_graph_error_message_is_surfaced_with_status(graph):
    graph.on("GET", r"/teams/", Resp(401, {"error": {"code": "InvalidAuthenticationToken",
                                                       "message": "Access token has expired."}}))
    with pytest.raises(ConnectorError) as err:
        ops.api_request("GET", "/teams/x", INFO, _cfg())
    assert "401" in str(err.value) and "Access token has expired." in str(err.value)


def test_error_body_without_a_message_still_reports_the_status(graph):
    graph.on("GET", r"/teams/", Resp(403, {"error": {"code": "Forbidden"}}))
    with pytest.raises(ConnectorError) as err:
        ops.api_request("GET", "/teams/x", INFO, _cfg())
    assert "403" in str(err.value)


def test_error_with_an_html_body_from_a_proxy_reports_the_status(graph):
    graph.on("GET", r"/teams/", Resp(502, text="<html><body>Bad Gateway</body></html>", reason="Bad Gateway"))
    with pytest.raises(ConnectorError) as err:
        ops.api_request("GET", "/teams/x", INFO, _cfg())
    assert "502" in str(err.value)
    assert "Expecting value" not in str(err.value)


def test_error_with_an_empty_body_reports_the_status(graph):
    graph.on("GET", r"/teams/", Resp(404, text="", reason="Not Found"))
    with pytest.raises(ConnectorError) as err:
        ops.api_request("GET", "/teams/x", INFO, _cfg())
    assert "[404:Not Found]" in str(err.value)


def test_login_probe_failure_returns_the_raw_reply(graph):
    graph.on("GET", r"/users", Resp(401, {"error": {"message": "nope"}}))
    with pytest.raises(ConnectorError) as err:
        ops.api_request("GET", "/users", INFO, _cfg(), flag=1)
    assert "nope" in str(err.value)


@pytest.mark.parametrize("exc, message", [
    (requests.exceptions.SSLError("x"), "An SSL error occurred"),
    (requests.exceptions.ConnectionError("x"), "A connection error occurred"),
    (requests.exceptions.Timeout("x"), "The request timed out"),
    (requests.exceptions.RequestException("x"), "There was an error while handling the request"),
])
def test_transport_errors_map_to_plain_messages(monkeypatch, exc, message):
    def boom(*a, **k):
        raise exc

    monkeypatch.setattr(ops, "request", boom)
    with pytest.raises(ConnectorError) as err:
        ops.api_request("GET", "/users", INFO, _cfg())
    assert str(err.value) == message


def test_an_unexpected_failure_is_still_a_connector_error(monkeypatch):
    def boom(*a, **k):
        raise KeyError("odd")

    monkeypatch.setattr(ops, "request", boom)
    with pytest.raises(ConnectorError):
        ops.api_request("GET", "/users", INFO, _cfg())


def test_bot_api_call_uses_the_app_service_url_and_the_bot_token(monkeypatch):
    seen = {}

    def fake(method, endpoint, headers=None, params=None, data=None, verify=None, **k):
        seen.update(endpoint=endpoint, headers=headers, verify=verify)
        return Resp(200, {"id": "19:conv@thread.v2"})

    monkeypatch.setattr(ops, "request", fake)
    monkeypatch.setattr(ops, "get_botframework_token", lambda cfg, info, cid: "Bearer bot-token")
    ops.api_request("POST", "v3/conversations", INFO, _cfg(verify_ssl=False), data="{}", is_bot_api=True)
    assert seen["endpoint"] == "https://smba.example.invalid/v3/conversations"
    assert seen["headers"]["Authorization"] == "Bearer bot-token"
    assert seen["verify"] is False


def test_request_headers_are_not_shared_between_calls(graph):
    graph.on("GET", r"/a", _ok({})).on("GET", r"/b", _ok({}))
    ops.api_request("GET", "/a", INFO, _cfg(accessToken="one"))
    ops.api_request("GET", "/b", INFO, _cfg(accessToken="two"))
    assert graph.calls[0]["headers"]["Authorization"] == "Bearer one"
    assert graph.calls[1]["headers"]["Authorization"] == "Bearer two"
    assert graph.calls[0]["headers"] is not graph.calls[1]["headers"]


def test_throttled_reply_that_never_clears_is_reported(graph, no_sleep):
    graph.on("GET", r"/teams", Resp(429, {"error": {"message": "slow down"}}, headers={"Retry-After": "1"}))
    with pytest.raises(ConnectorError) as err:
        ops.api_request("GET", "/teams", INFO, _cfg())
    assert "429" in str(err.value)
    assert len(no_sleep) == ops.RETRY_MAX_ATTEMPTS - 1


def test_unparseable_retry_after_falls_back_to_the_default(graph, no_sleep):
    throttled = Resp(429, {"error": {"message": "slow"}}, headers={"Retry-After": "soon"})
    graph.on("GET", r"/teams", throttled)
    with pytest.raises(ConnectorError):
        ops.api_request("GET", "/teams", INFO, _cfg())
    assert no_sleep[0] == ops.RETRY_DEFAULT_SECONDS


def test_negative_retry_after_is_clamped_to_zero(graph, no_sleep):
    seq = iter([Resp(429, {"error": {"message": "x"}}, headers={"Retry-After": "-5"}), Resp(204)])
    graph.on("DELETE", r"/x", lambda call: next(seq))
    ops.api_request("DELETE", "/x", INFO, _cfg())
    assert no_sleep == [0.0]


def test_check_payload_drops_blanks_and_keeps_falsy_real_values():
    out = ops.check_payload({"a": "", "b": None, "c": False, "d": 0, "e": {"x": None, "y": "keep"},
                             "f": {"z": None}})
    assert out == {"c": False, "d": 0, "e": {"y": "keep"}}


# ---------------------------------------------------------------------------
# Users and groups
# ---------------------------------------------------------------------------

def test_create_user_sends_only_the_supplied_fields(graph):
    graph.on("POST", r"/users$", _ok({"id": USER}))
    ops.create_user(_cfg(), {"accountEnabled": True, "displayName": "Example", "mailNickname": "example",
                             "userPrincipalName": "example@tenant.invalid", "password": "",
                             "forceChangePasswordNextSignIn": True, "custom_attributes": {"jobTitle": "Analyst"}},
                    INFO)
    body = graph.body()
    assert body["passwordProfile"] == {"forceChangePasswordNextSignIn": True}
    assert body["jobTitle"] == "Analyst"
    assert body["userPrincipalName"] == "example@tenant.invalid"


def test_list_users_quotes_the_search_and_asks_for_the_count(graph):
    graph.on("GET", r"/users$", _ok({"value": []}))
    ops.list_users(_cfg(), {"$search": "Example", "$top": 5, "custom_attributes": {"$skip": 10}}, INFO)
    params = graph.calls[0]["params"]
    assert params["$search"] == '"Example"'
    assert params["$count"] == "true"
    assert params["$top"] == 5 and params["$skip"] == 10


def test_get_user_details_reads_the_user_by_id(graph):
    graph.on("GET", r"/users/abc$", _ok({"id": "abc"}))
    assert ops.get_user_details(_cfg(), {"id": "abc"}, INFO) == {"id": "abc"}


def test_update_user_with_no_reply_body_reports_success(graph):
    graph.on("PATCH", r"/users/", OK_EMPTY)
    out = ops.update_user(_cfg(), {"id": USER, "based_on": "User ID", "displayName": "New"}, INFO)
    assert out == {"message": "Successfully updated user {}".format(USER)}
    assert graph.body() == {"displayName": "New"}


def test_update_user_with_a_message_in_the_reply_passes_it_through(graph):
    graph.on("PATCH", r"/users/", _ok({"message": "partial"}))
    out = ops.update_user(_cfg(), {"id": USER, "based_on": "User ID"}, INFO)
    assert out == {"message": "partial"}


def test_delete_user_reports_success(graph):
    graph.on("DELETE", r"/users/", OK_EMPTY)
    assert ops.delete_user(_cfg(), {"id": USER}, INFO) == {"message": "Successfully deleted user {}".format(USER)}


def test_create_group_splits_group_types_into_a_list(graph):
    graph.on("POST", r"/groups$", _ok({"id": "g"}))
    ops.create_group(_cfg(), {"displayName": "G", "groupTypes": "Unified,DynamicMembership"}, INFO)
    assert graph.body()["groupTypes"] == ["Unified", "DynamicMembership"]


def test_create_group_without_group_types_sends_an_empty_list(graph):
    graph.on("POST", r"/groups$", _ok({"id": "g"}))
    ops.create_group(_cfg(), {"displayName": "G"}, INFO)
    assert graph.body()["groupTypes"] == []


def test_get_groups_by_id_or_listing(graph):
    graph.on("GET", r"/groups/g1$", _ok({"id": "g1"})).on("GET", r"/groups$", _ok({"value": []}))
    ops.get_groups(_cfg(), {"group_id": "g1"}, INFO)
    ops.get_groups(_cfg(), {"$top": 3}, INFO)
    assert graph.calls[0]["endpoint"].endswith("/groups/g1")
    assert graph.calls[1]["endpoint"].endswith("/groups")
    assert graph.calls[1]["params"] == {"$top": 3}


def test_delete_group_reports_success(graph):
    graph.on("DELETE", r"/groups/", OK_EMPTY)
    assert ops.delete_group(_cfg(), {"group_id": "g1"}, INFO) == {"message": "Successfully deleted group g1"}


@pytest.mark.parametrize("op, path, verb, result_key", [
    (ops.add_owner, r"/owners/\$ref", "POST", "Owner successfully added"),
    (ops.add_member, r"/members/\$ref", "POST", "Member successfully added"),
])
def test_add_owner_or_member_binds_the_user_by_odata_id(graph, op, path, verb, result_key):
    graph.on(verb, path, OK_EMPTY)
    out = op(_cfg(), {"group_id": "g1", "user_id": USER}, INFO)
    assert out["message"] == result_key
    assert graph.body() == {"@odata.id": "https://graph.microsoft.com/v1.0/users/{}".format(USER)}


def test_add_member_with_an_error_message_in_the_reply_passes_it_through(graph):
    graph.on("POST", r"/members/\$ref", _ok({"message": "already a member"}))
    assert ops.add_member(_cfg(), {"group_id": "g1", "user_id": USER}, INFO) == {"message": "already a member"}


def test_get_group_owner_lists_owners(graph):
    graph.on("GET", r"/groups/g1/owners", _ok({"value": [{"id": USER}]}))
    assert ops.get_group_owner(_cfg(), {"group_id": "g1"}, INFO) == {"value": [{"id": USER}]}


def test_get_group_member_by_id_or_listing(graph):
    graph.on("GET", r"/members/", _ok({"id": USER})).on("GET", r"/members$", _ok({"value": []}))
    ops.get_group_member(_cfg(), {"group_id": "g1", "user_id": USER}, INFO)
    ops.get_group_member(_cfg(), {"group_id": "g1"}, INFO)
    assert graph.calls[0]["endpoint"].endswith("/groups/g1/members/" + USER)
    assert graph.calls[1]["endpoint"].endswith("/groups/g1/members")


@pytest.mark.parametrize("op, path, result", [
    (ops.remove_group_owner, "/owners/", "Owner successfully removed"),
    (ops.remove_group_member, "/members/", "Member successfully removed"),
])
def test_removing_an_owner_or_member_reports_success(graph, op, path, result):
    graph.on("DELETE", path, OK_EMPTY)
    key = "owner_id" if op is ops.remove_group_owner else "user_id"
    out = op(_cfg(), {"group_id": "g1", key: USER}, INFO)
    assert out["message"] == result


def test_removing_a_member_with_an_error_reply_passes_it_through(graph):
    graph.on("DELETE", r"/members/", _ok({"message": "not found"}))
    assert ops.remove_group_member(_cfg(), {"group_id": "g1", "user_id": USER}, INFO) == {"message": "not found"}


# ---------------------------------------------------------------------------
# Channels and messages
# ---------------------------------------------------------------------------

def test_create_channel_lowercases_membership_and_posts_to_the_team(graph):
    graph.on("POST", r"/teams/.*/channels$", _ok({"id": CHANNEL}))
    ops.create_channel(_cfg(), {"group_id": TEAM, "displayName": "alerts", "membershipType": "Standard",
                                "custom_attributes": {"description": "SOC"}}, INFO)
    assert graph.calls[0]["endpoint"].endswith("/teams/{}/channels".format(TEAM))
    assert graph.body() == {"displayName": "alerts", "membershipType": "standard", "description": "SOC"}


def test_get_channel_by_id_is_wrapped_as_a_listing(graph):
    graph.on("GET", r"/channels/", _ok({"id": CHANNEL, "displayName": "General"}))
    out = ops.get_channel(_cfg(), {"group_id": TEAM, "channel_id": CHANNEL}, INFO)
    assert out == {"value": [{"id": CHANNEL, "displayName": "General"}]}


def test_get_channel_listing_is_returned_as_is(graph):
    graph.on("GET", r"/channels$", _ok({"value": [{"id": CHANNEL}]}))
    assert ops.get_channel(_cfg(), {"group_id": TEAM}, INFO) == {"value": [{"id": CHANNEL}]}


def test_get_channel_messages_by_message_id(graph):
    graph.on("GET", r"/messages/m1$", _ok({"id": "m1"}))
    ops.get_channel_messages(_cfg(), {"group_id": TEAM, "channel_id": CHANNEL, "message_id": "m1"}, INFO)
    assert graph.calls[0]["endpoint"].endswith("/messages/m1")


def test_send_text_message_posts_plain_content(graph):
    graph.on("POST", r"/messages$", _ok({"id": "m"}))
    ops.send_message(_cfg(), {"group_id": TEAM, "channel_id": CHANNEL, "message_type": "Text",
                              "message": "hello"}, INFO)
    assert graph.body() == {"body": {"content": "hello"}}


def test_send_card_message_embeds_an_adaptive_card_attachment(graph):
    graph.on("POST", r"/messages$", _ok({"id": "m"}))
    schema = {"type": "AdaptiveCard", "version": "1.4", "body": []}
    ops.send_message(_cfg(), {"group_id": TEAM, "channel_id": CHANNEL, "message_type": "Card",
                              "adaptive_card_schema": schema}, INFO)
    body = graph.body()
    attachment = body["attachments"][0]
    assert attachment["contentType"] == "application/vnd.microsoft.card.adaptive"
    assert json.loads(attachment["content"]) == schema
    assert body["body"]["content"] == '<attachment id="{}"></attachment>'.format(attachment["id"])


def test_messages_mention_tags_the_user_in_html_and_in_mentions(graph):
    graph.on("POST", r"/messages$", _ok({"id": "m"}))
    ops.messages_mention(_cfg(), {"group_id": TEAM, "channel_id": CHANNEL, "message": "Please review",
                                  "user_id": USER, "displayName": "Example Analyst"}, INFO)
    body = graph.body()
    assert body["body"]["content"] == 'Please review <at id="0">Example Analyst</at>'
    mention = body["mentions"][0]
    assert mention["mentionText"] == "Example Analyst"
    assert mention["mentioned"]["user"] == {"id": USER, "displayName": "Example Analyst",
                                            "userIdentityType": "aadUser"}


def test_reply_posts_under_the_parent_message(graph):
    graph.on("POST", r"/messages/m1/replies$", _ok({"id": "r"}))
    ops.reply_messages(_cfg(), {"group_id": TEAM, "channel_id": CHANNEL, "message_id": "m1",
                                "message": "thanks"}, INFO)
    assert graph.calls[0]["endpoint"].endswith("/messages/m1/replies")
    assert graph.body() == {"body": {"content": "thanks"}}


def test_replies_list_honours_the_limit(graph):
    graph.on("GET", r"/replies$", _ok({"value": []}))
    ops.get_replies_to_channel_message(_cfg(), {"group_id": TEAM, "channel_id": CHANNEL, "message_id": "m1",
                                                "limit": 4}, INFO)
    assert graph.calls[0]["params"] == {"$top": 4}


def test_all_messages_for_a_user_filter_and_limit(graph):
    graph.on("GET", r"/chats/getAllMessages", _ok({"value": []}))
    ops.get_users_all_messages(_cfg(), {"user_id": USER, "query_string": "lastModifiedDateTime gt 2026-01-01",
                                        "limit": 3}, INFO)
    assert graph.calls[0]["params"] == {"$filter": "lastModifiedDateTime gt 2026-01-01", "$top": 3}


# ---------------------------------------------------------------------------
# Teams
# ---------------------------------------------------------------------------

def test_create_team_for_an_app_adds_the_owner_and_the_template(graph):
    graph.on("POST", r"/teams$", _ok({"id": TEAM}))
    out = ops.create_team(_cfg(), {"user_id": USER, "displayName": "SOC", "teamsTemplates": "educationClass"},
                          INFO)
    assert out == {"status": "success", "message": "Team successfully created", "displayName": "SOC"}
    body = graph.body()
    assert body["members"][0]["roles"] == ["owner"]
    assert body["members"][0]["user@odata.bind"].endswith("('{}')".format(USER))
    assert body["template@odata.bind"].endswith("teamsTemplates('educationClass')")
    assert "teamsTemplates" not in body


def test_create_team_defaults_to_the_standard_template_and_no_members_when_delegated(graph):
    graph.on("POST", r"/teams$", _ok({"id": TEAM}))
    ops.create_team(_cfg(auth_type=DELEGATED), {"displayName": "SOC"}, INFO)
    body = graph.body()
    assert "members" not in body
    assert body["template@odata.bind"].endswith("teamsTemplates('standard')")


def test_create_team_error_reply_is_passed_through(graph):
    graph.on("POST", r"/teams$", _ok({"message": "group name in use"}))
    assert ops.create_team(_cfg(), {"displayName": "SOC"}, INFO) == {"message": "group name in use"}


def test_joined_teams_use_the_user_path_for_apps_and_me_for_delegates(graph):
    graph.on("GET", r"/joinedTeams", _ok({"value": []}))
    ops.list_user_joined_teams(_cfg(), {"user_id": USER}, INFO)
    ops.list_user_joined_teams(_cfg(auth_type=DELEGATED), {"user_id": USER}, INFO)
    assert graph.calls[0]["endpoint"].endswith("/users/{}/joinedTeams".format(USER))
    assert graph.calls[1]["endpoint"].endswith("/me/joinedTeams")


def test_get_team_reads_by_group_id(graph):
    graph.on("GET", r"/teams/", _ok({"id": TEAM}))
    assert ops.get_team(_cfg(), {"group_id": TEAM}, INFO) == {"id": TEAM}
    assert graph.calls[0]["endpoint"].endswith("/teams/" + TEAM)


def test_update_team_with_an_empty_reply_reads_the_team_back(graph):
    graph.on("PATCH", r"/teams/", OK_EMPTY).on("GET", r"/teams/", _ok({"id": TEAM, "description": "x"}))
    out = ops.update_team(_cfg(), {"id": TEAM, "custom_attributes": {"description": "x"}}, INFO)
    assert out == {"status": "success", "message": "User properties successfully updated",
                   "result": {"id": TEAM, "description": "x"}}
    assert graph.body(0) == {"description": "x"}


def test_update_team_without_custom_attributes_still_updates(graph):
    graph.on("PATCH", r"/teams/", OK_EMPTY).on("GET", r"/teams/", _ok({"id": TEAM}))
    out = ops.update_team(_cfg(), {"id": TEAM, "displayName": "Renamed"}, INFO)
    assert out["status"] == "success"
    assert graph.body(0) == {"displayName": "Renamed"}


def test_update_team_with_a_body_in_the_reply_reports_success(graph):
    graph.on("PATCH", r"/teams/", _ok({"id": TEAM, "description": "x"}))
    out = ops.update_team(_cfg(), {"id": TEAM, "custom_attributes": {"description": "x"}}, INFO)
    assert out == {"status": "success", "message": "User properties successfully updated",
                   "result": {"id": TEAM, "description": "x"}}


def test_update_team_read_back_error_is_returned(graph):
    graph.on("PATCH", r"/teams/", OK_EMPTY).on("GET", r"/teams/", _ok({"message": "gone"}))
    assert ops.update_team(_cfg(), {"id": TEAM, "custom_attributes": {}}, INFO) == {"message": "gone"}


def test_update_team_patch_error_is_returned(graph):
    graph.on("PATCH", r"/teams/", _ok({"message": "forbidden"}))
    assert ops.update_team(_cfg(), {"id": TEAM, "custom_attributes": {}}, INFO) == {"message": "forbidden"}


@pytest.mark.parametrize("op, verb, suffix, status", [
    (ops.archive_team, "POST", "/archive", "Team successfully archived"),
    (ops.unarchive_team, "POST", "/unarchive", "Team successfully restore an archived"),
])
def test_archive_and_unarchive(graph, op, verb, suffix, status):
    graph.on(verb, suffix, OK_EMPTY)
    assert op(_cfg(), {"id": TEAM}, INFO) == {"status": "success", "message": status}


def test_archive_error_is_returned(graph):
    graph.on("POST", r"/archive", _ok({"message": "already archived"}))
    assert ops.archive_team(_cfg(), {"id": TEAM}, INFO) == {"message": "already archived"}


def test_clone_lowercases_visibility_and_reports_success(graph):
    graph.on("POST", r"/clone$", OK_EMPTY)
    out = ops.clone_team(_cfg(), {"id": TEAM, "displayName": "Copy", "visibility": "Private"}, INFO)
    assert out == {"status": "success", "message": "Team successfully cloned"}
    assert graph.body()["visibility"] == "private"


def test_clone_error_is_returned(graph):
    graph.on("POST", r"/clone$", _ok({"message": "quota"}))
    assert ops.clone_team(_cfg(), {"id": TEAM}, INFO) == {"message": "quota"}


# ---------------------------------------------------------------------------
# Meetings: the app path names the organiser, the delegated path uses /me
# ---------------------------------------------------------------------------

def test_meeting_endpoints_for_an_app_name_the_organiser(graph):
    graph.on("POST", r"/users/.*/onlineMeetings$", _ok({"id": "meet"}))
    graph.on("GET", r"/users/.*/onlineMeetings/meet$", _ok({"id": "meet"}))
    graph.on("PATCH", r"/users/.*/onlineMeetings/meet$", _ok({"id": "meet"}))
    graph.on("DELETE", r"/users/.*/onlineMeetings/meet$", OK_EMPTY)
    ops.create_meeting(_cfg(), {"user_id": USER, "subject": "Review"}, INFO)
    ops.get_meeting(_cfg(), {"user_id": USER, "meeting_id": "meet"}, INFO)
    ops.update_meeting(_cfg(), {"user_id": USER, "meeting_id": "meet", "subject": "Renamed"}, INFO)
    out = ops.delete_meeting(_cfg(), {"user_id": USER, "meeting_id": "meet"}, INFO)
    assert out == {"message": "Successfully deleted meeting: meet"}
    assert all("/users/" + USER in c["endpoint"] for c in graph.calls)


def test_meeting_endpoints_for_a_delegate_use_me(graph):
    graph.on("POST", r"/me/onlineMeetings$", _ok({"id": "meet"}))
    graph.on("GET", r"/me/onlineMeetings/meet$", _ok({"id": "meet"}))
    graph.on("PATCH", r"/me/onlineMeetings/meet$", _ok({"id": "meet"}))
    graph.on("DELETE", r"/me/onlineMeetings/meet$", OK_EMPTY)
    cfg = _cfg(auth_type=DELEGATED)
    ops.create_meeting(cfg, {"subject": "Review"}, INFO)
    ops.get_meeting(cfg, {"meeting_id": "meet"}, INFO)
    ops.update_meeting(cfg, {"meeting_id": "meet", "subject": "x"}, INFO)
    ops.delete_meeting(cfg, {"meeting_id": "meet"}, INFO)
    assert [c["endpoint"].split("/v1.0")[1] for c in graph.calls] == [
        "/me/onlineMeetings", "/me/onlineMeetings/meet", "/me/onlineMeetings/meet", "/me/onlineMeetings/meet"]


def test_delete_meeting_error_is_returned(graph):
    graph.on("DELETE", r"/onlineMeetings/", _ok({"message": "not found"}))
    assert ops.delete_meeting(_cfg(), {"meeting_id": "m", "user_id": USER}, INFO) == {"message": "not found"}


def test_get_meeting_forwards_custom_attributes_as_query(graph):
    graph.on("GET", r"/onlineMeetings/", _ok({"id": "m"}))
    ops.get_meeting(_cfg(auth_type=DELEGATED), {"meeting_id": "m", "custom_attributes": {"$select": "id"}}, INFO)
    assert graph.calls[0]["params"] == {"$select": "id"}


# ---------------------------------------------------------------------------
# Chats
# ---------------------------------------------------------------------------

def _chat_routes(graph, found=True):
    users = {"value": [{"userPrincipalName": "sender@tenant.invalid"}]} if found else {"value": []}
    graph.on("GET", r"/users$", _ok(users))
    graph.on("POST", r"/chats$", _ok({"id": "19:chat@unq.gbl.spaces"}))
    graph.on("POST", r"/chats/.*/messages$", _ok({"id": "msg"}))


def test_send_chat_text_creates_a_one_to_one_chat_then_posts(graph):
    _chat_routes(graph)
    ops.send_chat(_cfg(), {"receiver_user_email": "a@x.invalid", "sender_user_email": "b@x.invalid",
                           "message_type": "Text", "message": "hi"}, INFO)
    chat_body = json.loads(graph.calls[2]["data"])
    assert chat_body["chatType"] == "oneOnOne"
    assert len(chat_body["members"]) == 2
    assert graph.calls[-1]["endpoint"].endswith("/chats/19:chat@unq.gbl.spaces/messages")
    assert graph.body() == {"body": {"content": "hi"}}


def test_send_chat_with_no_matching_user_is_refused(graph):
    _chat_routes(graph, found=False)
    with pytest.raises(ConnectorError) as err:
        ops.send_chat(_cfg(), {"receiver_user_email": "nobody@x.invalid", "sender_user_email": "b@x.invalid",
                               "message_type": "Text", "message": "hi"}, INFO)
    assert "No user found" in str(err.value)


def test_send_chat_when_the_chat_cannot_be_created_is_refused(graph):
    graph.on("GET", r"/users$", _ok({"value": [{"userPrincipalName": "x@t"}]}))
    graph.on("POST", r"/chats$", _ok({"message": "chat quota"}))
    with pytest.raises(ConnectorError) as err:
        ops.send_chat(_cfg(), {"receiver_user_email": "a@x", "sender_user_email": "b@x",
                               "message_type": "Text", "message": "hi"}, INFO)
    assert "Failed to initiate a chat" in str(err.value)


def test_send_chat_custom_card_posts_the_card_definition(graph):
    _chat_routes(graph)
    card = {"type": "AdaptiveCard", "version": "1.4", "body": []}
    ops.send_chat(_cfg(), {"receiver_user_email": "a@x", "sender_user_email": "b@x", "message_type": "Custom Card",
                           "card_definition": card}, INFO)
    attachment = graph.body()["attachments"][0]
    assert attachment["contentType"] == "application/vnd.microsoft.card.adaptive"
    assert json.loads(attachment["content"]) == card


def test_send_chat_thumbnail_card_carries_title_subtitle_body_and_buttons(graph):
    _chat_routes(graph)
    ops.send_chat(_cfg(), {"receiver_user_email": "a@x", "sender_user_email": "b@x", "message_type": "Card",
                           "subject": "Alert", "title": "Phishing", "subtitle": "High", "body": "Review it",
                           "buttons": [{"type": "openUrl", "title": "Open"}]}, INFO)
    body = graph.body()
    assert body["subject"] == "Alert"
    content = json.loads(body["attachments"][0]["content"])
    assert content == {"title": "Phishing", "subtitle": "High", "text": "Review it",
                       "buttons": [{"type": "openUrl", "title": "Open"}]}


def test_get_chat_messages_reads_the_chat(graph):
    graph.on("GET", r"/chats/c1/messages$", _ok({"value": []}))
    assert ops.get_chat_messages(_cfg(), {"chat_id": "c1"}, INFO) == {"value": []}


def test_get_user_by_mail_filters_on_mail_and_wraps_a_single_user(graph):
    graph.on("GET", r"/users$", _ok({"id": USER}))
    out = ops.get_user(_cfg(), {"email": "a@x.invalid"}, INFO)
    assert out == {"value": [{"id": USER}]}
    assert graph.calls[0]["params"] == {"$filter": "mail eq 'a@x.invalid'"}


# ---------------------------------------------------------------------------
# Generic Graph passthrough
# ---------------------------------------------------------------------------

def test_execute_api_request_sends_a_body_only_for_writes(graph):
    graph.on("GET", r"/users", _ok({"value": []})).on("POST", r"/groups", _ok({"id": "g"}))
    ops.execute_api_request(_cfg(), {"method": "GET", "endpoint": "/users", "body": {"ignored": True}}, INFO)
    assert graph.calls[0]["data"] is None
    ops.execute_api_request(_cfg(), {"method": "POST", "endpoint": "/groups", "body": {"displayName": "G"},
                                     "query": {"$top": "1"}}, INFO)
    assert json.loads(graph.calls[1]["data"]) == {"displayName": "G"}
    assert graph.calls[1]["params"] == {"$top": "1"}


def test_execute_api_request_refuses_a_bad_path_before_any_call(graph):
    with pytest.raises(ValueError):
        ops.execute_api_request(_cfg(), {"method": "GET", "endpoint": "https://evil.invalid/x"}, INFO)
    assert graph.calls == []


# ---------------------------------------------------------------------------
# Bot conversations: resolve where a card goes, then post it
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("link, expected", [
    ("https://teams.microsoft.com/l/channel/19%3Aabc%40thread.tacv2/General?groupId=1", "19%3Aabc%40thread.tacv2"),
    ("https://teams.microsoft.com/l/conversations/19:c@thread.v2?x=1", "19:c@thread.v2"),
    ("https://teams.microsoft.com/l/message/19:c@thread.v2/1700000000000?parent=2", "19:c@thread.v2;messageid=1700000000000"),
    ("https://teams.microsoft.com/l/team/19:team@thread.tacv2/conversations", "19:team@thread.tacv2"),
    ("just-a-name", None),
])
def test_conversation_link_parsing(link, expected):
    assert ops.get_conversation_id_from_link(link) == expected


def test_mail_lookup_resolves_the_bot_conversation_for_a_known_user(graph, bot_token):
    graph.on("GET", r"/users/", _ok({"id": USER, "message": None}))
    graph.on("POST", r"/v3/conversations", _ok({"id": "19%3Ax%40thread.v2"}))
    out = ops.get_conversation_id_from_mail_id(_cfg(), {}, INFO, "user@tenant.invalid")
    assert out == "19:x@thread.v2"


def test_mail_lookup_for_an_unknown_user_returns_nothing(graph):
    graph.on("GET", r"/users/", _ok({"message": "Not Found"}))
    assert ops.get_conversation_id_from_mail_id(_cfg(), {}, INFO, "ghost@tenant.invalid") is None


def test_mail_lookup_failure_is_swallowed(graph):
    graph.on("GET", r"/users/", Resp(500, {"error": {"message": "boom"}}))
    assert ops.get_conversation_id_from_mail_id(_cfg(), {}, INFO, "x@tenant.invalid") is None


def test_channel_lookup_finds_a_named_channel_in_a_named_team(graph):
    graph.on("GET", r"/groups$", _ok({"value": [{"id": TEAM, "displayName": "SOC"}]}))
    graph.on("GET", r"/teams/.*/channels", _ok({"value": [{"id": CHANNEL, "displayName": "alerts"}]}))
    assert ops.get_conversation_id_from_channel(_cfg(), {}, INFO, "SOC/alerts") == CHANNEL


def test_channel_lookup_defaults_to_the_general_channel(graph):
    graph.on("GET", r"/groups$", _ok({"value": [{"id": TEAM, "displayName": "SOC"}]}))
    graph.on("GET", r"/teams/.*/channels", _ok({"value": [{"id": "19:gen", "displayName": "General"}]}))
    assert ops.get_conversation_id_from_channel(_cfg(), {}, INFO, "SOC") == "19:gen"


def test_channel_lookup_with_an_unknown_team_or_channel_returns_nothing(graph):
    graph.on("GET", r"/groups$", _ok({"value": [{"id": TEAM, "displayName": "SOC"}]}))
    assert ops.get_conversation_id_from_channel(_cfg(), {}, INFO, "Nope/alerts") is None
    graph.on("GET", r"/teams/.*/channels", _ok({"value": []}))
    assert ops.get_conversation_id_from_channel(_cfg(), {}, INFO, "SOC/missing") is None


def test_channel_lookup_asks_for_the_team_by_name(monkeypatch):
    """A plain /groups list stops at 100, so a team past the first page was never found."""
    seen = []

    def api(method, endpoint, info, config, params=None, **kw):
        seen.append((endpoint, params))
        if endpoint == "/groups":
            return {"value": [{"id": TEAM, "displayName": "O'Hare NOC", "resourceProvisioningOptions": ["Team"]}]}
        return {"value": [{"id": CHANNEL, "displayName": "alerts"}]}

    monkeypatch.setattr(ops, "api_request", api)
    assert ops.get_conversation_id_from_channel(_cfg(), {}, INFO, "O'Hare NOC/alerts") == CHANNEL
    assert seen[0] == ("/groups", {"$filter": "displayName eq 'O''Hare NOC'"})


def test_channel_lookup_skips_a_group_of_the_same_name_without_a_team(monkeypatch):
    def api(method, endpoint, info, config, params=None, **kw):
        if endpoint == "/groups":
            return {"value": [{"id": "plain", "displayName": "SOC"}, {"id": "other", "displayName": "SOC"}, {"id": TEAM, "displayName": "SOC"}]}
        if "plain" in endpoint:
            raise ops.ConnectorError("404")
        return {"value": [{"id": CHANNEL, "displayName": "alerts"}] if TEAM in endpoint else []}

    monkeypatch.setattr(ops, "api_request", api)
    assert ops.get_conversation_id_from_channel(_cfg(), {}, INFO, "SOC/alerts") == CHANNEL


def test_channel_lookup_failure_is_swallowed(graph):
    graph.on("GET", r"/groups$", Resp(500, {"error": {"message": "x"}}))
    assert ops.get_conversation_id_from_channel(_cfg(), {}, INFO, "SOC") is None


def test_extract_falls_through_link_then_mail_then_channel_then_raw(monkeypatch):
    calls = []
    monkeypatch.setattr(ops, "get_conversation_id_from_link", lambda c: calls.append("link") or None)
    monkeypatch.setattr(ops, "get_conversation_id_from_mail_id", lambda *a: calls.append("mail") or None)
    monkeypatch.setattr(ops, "get_conversation_id_from_channel", lambda *a: calls.append("channel") or None)
    assert ops.extract_conversation_id(_cfg(), {}, INFO, "raw-id") == "raw-id"
    assert calls == ["link", "mail", "channel"]


def test_extract_stops_at_the_first_resolver_that_answers(monkeypatch):
    monkeypatch.setattr(ops, "get_conversation_id_from_link", lambda c: "from-link")
    monkeypatch.setattr(ops, "get_conversation_id_from_mail_id", lambda *a: pytest.fail("not reached"))
    assert ops.extract_conversation_id(_cfg(), {}, INFO, "x") == "from-link"


def test_bot_card_payload_is_a_message_or_an_adaptive_card():
    assert ops.get_bot_message_payload({"message": "plain"}) == {"message": "plain"}
    schema = {"title": "Approve", "description": "Please", "inputVariables": []}
    params = {"input": {"id": "in1", "step_id": "st1", "workflow": "wf1",
                        "response_mapping": {"options": [{"option": "Yes", "step_iri": "/s/1"}]},
                        "input": {"schema": schema}}}
    payload = ops.get_bot_message_payload(params)
    card = payload["adaptive_card_schema"]
    assert card["actions"][0]["data"] == {"value": "/s/1", "action_id": "wf1_in1_st1"}


def _bot_params(inputs):
    return {"input": {"id": "in1", "step_id": "st1", "workflow": "wf1",
                      "response_mapping": {"options": []},
                      "input": {"schema": {"title": "T", "description": "D", "inputVariables": inputs}}}}


def _stub_crudhub(monkeypatch, pages):
    """Install a fake integrations.crudhub whose make_request answers by URL."""
    import sys
    import types

    calls = []

    def make_request(url, method, **kwargs):
        calls.append((method, url))
        for prefix, page in pages:
            if url.startswith(prefix):
                return page
        return {"hydra:member": [], "hydra:totalItems": 0}

    pkg = sys.modules.get("integrations")
    if pkg is None:
        pkg = types.ModuleType("integrations")
        pkg.__path__ = []
        sys.modules["integrations"] = pkg
    crudhub = types.ModuleType("integrations.crudhub")
    crudhub.make_request = make_request
    pkg.crudhub = crudhub
    monkeypatch.setitem(sys.modules, "integrations.crudhub", crudhub)
    return calls


def test_bot_card_resolves_picklist_choices_from_the_box(monkeypatch):
    calls = _stub_crudhub(monkeypatch, [
        ("/api/3/picklist_names", {"hydra:member": [
            {"@id": "/api/3/picklist_names/sev", "name": "Severity"}], "hydra:totalItems": 1}),
        ("/api/3/picklists", {"hydra:member": [
            {"@id": "/api/3/picklists/low", "itemValue": "Low", "display": None,
             "orderIndex": 0, "listName": "/api/3/picklist_names/sev"},
            {"@id": "/api/3/picklists/high", "itemValue": "High", "display": None,
             "orderIndex": 1, "listName": "/api/3/picklist_names/sev"}], "hydra:totalItems": 2}),
    ])
    params = _bot_params([{"formType": "picklist", "name": "sev", "label": "Severity",
                           "picklist": "Severity"}])
    card = ops.get_bot_message_payload(params)["adaptive_card_schema"]
    field = [b for b in card["body"] if b.get("id") == "sev"][0]
    assert field["type"] == "Input.ChoiceSet"
    assert [c["value"] for c in field["choices"]] == ["Low", "High"]
    assert any(method == "GET" for method, _ in calls)


def test_bot_card_without_crudhub_falls_back_to_answerable_text(monkeypatch):
    import sys

    monkeypatch.setitem(sys.modules, "integrations.crudhub", None)
    params = _bot_params([
        {"formType": "picklist", "name": "sev", "label": "Severity", "picklist": "Severity"},
        {"formType": "lookup", "name": "lead", "label": "Lead", "type": "people"},
    ])
    card = ops.get_bot_message_payload(params)["adaptive_card_schema"]
    fields = {b.get("id"): b for b in card["body"] if b.get("id")}
    assert fields["sev"]["type"] == "Input.Text"
    assert fields["lead"]["type"] == "Input.Text"
    assert fields["lead"]["placeholder"].startswith("Record IRI")


def test_conversation_id_prefers_the_bot_context_then_external_recipients(monkeypatch):
    monkeypatch.setattr(ops, "extract_conversation_id", lambda cfg, p, info, conv: conv)
    params = {"input": {"input": {"bot_context": {"conversation_id": "19:ctx@thread.v2"}}}}
    assert ops.get_conversation_id(_cfg(), params, INFO) == "19:ctx@thread.v2"
    params["input"]["owner_details"] = {"externalRecipients": "SOC/alerts"}
    assert ops.get_conversation_id(_cfg(), params, INFO) == "SOC/alerts"


def test_conversation_id_with_nothing_to_go_on_is_refused():
    with pytest.raises(ConnectorError) as err:
        ops.get_conversation_id(_cfg(), {"input": {}}, INFO)
    assert "Provided conversation details empty or missing" in str(err.value)


def test_bot_send_posts_the_card_to_the_listener_with_the_app_credentials(monkeypatch):
    seen = {}
    monkeypatch.setattr(ops, "get_conversation_id", lambda c, p, i: "19:conv@thread.v2")
    monkeypatch.setattr(ops, "make_rest_call", lambda endpoint, method, params=None, data=None, **kwargs:
                        seen.update(endpoint=endpoint, method=method, params=params, data=data) or "ok")
    params = {"input": {"input": {"bot_context": {"service_url": "https://svc.invalid/"}}, "id": "in1",
                        "step_id": "st1", "workflow": "wf1", "response_mapping": {"options": []}},
              "message": "hello"}
    assert ops.send_message_or_approval_form_to_bot(_cfg(), params, INFO) == "ok"
    assert seen["params"] == {"conversation_id": "19:conv@thread.v2", "app_id": "bot-app", "app_pass": "bot-pass",
                              "service_url": "https://svc.invalid/"}
    assert json.loads(seen["data"]) == {"message": "hello"}


def test_bot_send_failure_is_a_connector_error(monkeypatch):
    monkeypatch.setattr(ops, "get_conversation_id", lambda c, p, i: "19:conv@thread.v2")

    def down(*a, **k):
        raise ConnectorError("listener down")

    monkeypatch.setattr(ops, "make_rest_call", down)
    with pytest.raises(ConnectorError):
        ops.send_message_or_approval_form_to_bot(_cfg(), {"message": "x"}, INFO)


# ---------------------------------------------------------------------------
# Health check and login
# ---------------------------------------------------------------------------

def test_health_check_passes_with_a_working_token_and_login(graph):
    graph.on("GET", r"/users", _ok({"value": []}))
    assert ops._check_health(_cfg(), INFO) is True


def test_health_check_also_checks_the_bot_token_when_the_bot_is_enabled(graph, monkeypatch):
    graph.on("GET", r"/users", _ok({"value": []}))
    seen = []
    monkeypatch.setattr(ops, "get_botframework_token", lambda cfg, info, cid: seen.append(cid) or "Bearer b")
    assert ops._check_health(_cfg(enable_teams_bot=True), INFO) is True
    assert seen == ["cfg-1"]


def test_health_check_failure_is_a_connector_error(graph):
    graph.on("GET", r"/users", Resp(403, {"error": {"message": "Insufficient privileges"}}))
    with pytest.raises(ConnectorError) as err:
        ops._check_health(_cfg(), INFO)
    assert "Insufficient privileges" in str(err.value)


def test_health_check_with_no_token_is_refused_before_any_request(graph):
    with pytest.raises(ConnectorError):
        ops._check_health(_cfg(accessToken=None), INFO)
    assert graph.calls == []


def test_picker_channel_lookup_needs_a_team_id(graph):
    assert ops.list_channel_options(_cfg(), {}, INFO) == []
    assert graph.calls == []
