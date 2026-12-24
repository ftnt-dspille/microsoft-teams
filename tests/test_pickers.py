"""Dropdown option providers (apiOperation) and the 'Name [id]' value handling."""
from __future__ import annotations

import importlib
import json

import pytest

ops_mod = importlib.import_module("microsoft_teams_v2.operations")
ConnectorError = importlib.import_module("connectors.core.connector").ConnectorError
CFG = {"resource": "graph.microsoft.com", "config_id": "offline"}
INFO = {"connector_name": "microsoft-teams-v2", "connector_version": "4.0.2"}


class _Resp:
    def __init__(self, status, body):
        self.status_code = status
        self.reason = "OK" if status == 200 else ""
        self.text = json.dumps(body)

    def json(self):
        return json.loads(self.text)


@pytest.fixture
def capture(monkeypatch):
    state = {"calls": [], "body": {"value": []}}

    class _Auth:
        def __init__(self, config):
            self.host = "https://graph.microsoft.com"
            self.verify_ssl = True

        def validate_token(self, config, connector_info):
            return "Bearer t"

    def fake_request(method, endpoint, headers=None, params=None, data=None, verify=None, **kwargs):
        state["calls"].append({"method": method, "endpoint": endpoint, "params": params})
        return _Resp(200, state["body"])

    monkeypatch.setattr(ops_mod, "request", fake_request)
    monkeypatch.setattr(ops_mod, "MicrosoftAuth", _Auth)
    return state


def test_team_options_are_name_id_strings_filtered_to_teams(capture):
    capture["body"] = {"value": [{"id": "g1", "displayName": "Alpha"}, {"id": "g2", "displayName": "Beta"}]}
    out = ops_mod.operations["list_team_options"](CFG, {}, INFO)
    assert out == ["Alpha [g1]", "Beta [g2]"]
    assert "Team" in capture["calls"][0]["params"]["$filter"]


def test_options_follow_the_next_page(monkeypatch, capture):
    pages = [{"value": [{"id": "g1", "displayName": "Alpha"}],
              "@odata.nextLink": "https://graph.microsoft.com/v1.0/groups?$select=id,displayName&$skiptoken=x"},
             {"value": [{"id": "g2", "displayName": "Beta"}]}]
    calls = []
    monkeypatch.setattr(ops_mod, "request", lambda method, endpoint, params=None, **kw: (
        calls.append((endpoint, params)), _Resp(200, pages[len(calls) - 1]))[1])
    assert ops_mod.operations["list_group_options"](CFG, {}, INFO) == ["Alpha [g1]", "Beta [g2]"]
    assert calls[0][1]["$top"] == 999
    assert calls[1] == ("https://graph.microsoft.com/v1.0/groups?$select=id,displayName&$skiptoken=x", None)


def test_options_stop_after_a_few_pages(monkeypatch, capture):
    calls = []
    page = {"value": [{"id": "g", "displayName": "G"}], "@odata.nextLink": "https://graph.microsoft.com/v1.0/groups?$skiptoken=x"}
    monkeypatch.setattr(ops_mod, "request", lambda *a, **kw: (calls.append(a), _Resp(200, page))[1])
    assert len(ops_mod.operations["list_team_options"](CFG, {}, INFO)) == len(calls) == ops_mod._PICKER_PAGES


def test_user_options_fall_back_to_upn(capture):
    capture["body"] = {"value": [{"id": "u1", "userPrincipalName": "a@example.com"}]}
    assert ops_mod.operations["list_user_options"](CFG, {}, INFO) == ["a@example.com [u1]"]


def test_channel_options_need_a_team_and_are_cascading(capture):
    assert ops_mod.operations["list_channel_options"](CFG, {}, INFO) == []
    assert capture["calls"] == []
    capture["body"] = {"value": [{"id": "19:c1", "displayName": "General"}]}
    out = ops_mod.operations["list_channel_options"](CFG, {"group_id": "Alpha [g1]"}, INFO)
    assert out == ["General [19:c1]"]
    assert capture["calls"][0]["endpoint"].endswith("/teams/g1/channels")


def test_action_ops_strip_the_picker_suffix_and_accept_bare_ids(capture):
    capture["body"] = {"value": []}
    params = {"group_id": "Alpha [g1]", "channel_id": "19:c1"}
    wrapped = ops_mod.operations["get_channel"]
    try:
        wrapped(CFG, params, INFO)
    except ConnectorError:
        pass
    assert params == {"group_id": "Alpha [g1]", "channel_id": "19:c1"}, "caller dict must not be mutated"
    assert "/teams/g1/channels/19:c1" in capture["calls"][0]["endpoint"]
    try:
        ops_mod.operations["get_channel"](CFG, {"group_id": "g2"}, INFO)
    except ConnectorError:
        pass
    assert capture["calls"][1]["endpoint"].endswith("/teams/g2/channels")
