"""Offline dispatch tests: input validation runs before any network call.

The FortiSOAR runtime (connectors.core) is stubbed when it is not installed, so
these run on a plain checkout. No Graph call is made: operations are patched.
"""
from __future__ import annotations

import importlib

import pytest

from microsoft_teams_v2.typed.handwritten import check_relative_graph_path, ExecuteApiRequestInput  # noqa: E402

ops_mod = importlib.import_module("microsoft_teams_v2.operations")
MicrosoftTeams = importlib.import_module("microsoft_teams_v2.connector").MicrosoftTeams


@pytest.fixture
def connector_under_test(monkeypatch):
    c = MicrosoftTeams.__new__(MicrosoftTeams)
    c._info_json = {"name": "microsoft-teams-v2", "version": "4.0.0"}
    calls = []

    def fake_op(config, params, info):
        calls.append(params)
        return {"ok": True}

    monkeypatch.setitem(ops_mod.operations, "get_users", fake_op)
    monkeypatch.setitem(ops_mod.operations, "execute_api_request", fake_op)
    c._calls = calls
    return c


def test_missing_required_input_is_refused_before_network(connector_under_test):
    with pytest.raises(Exception) as exc:
        connector_under_test.execute({}, "get_users", {})  # based_on is required
    assert "Invalid input" in str(exc.value)
    assert connector_under_test._calls == []


def test_valid_input_dispatches(connector_under_test):
    out = connector_under_test.execute({}, "get_users", {"based_on": "User ID", "id": "abc"})
    assert out == {"ok": True}
    assert connector_under_test._calls == [{"based_on": "User ID", "id": "abc"}]


def test_unknown_operation_is_refused(connector_under_test):
    with pytest.raises(Exception) as exc:
        connector_under_test.execute({}, "no_such_op", {})
    assert "Unknown operation" in str(exc.value)


@pytest.mark.parametrize("endpoint", [
    "https://graph.microsoft.com/v1.0/users",
    "//evil.example.com/users",
    "users",
    "/users/../../secrets",
    "/users\\..\\x",
    "/users\r\nHost: evil",
])
def test_execute_api_request_refuses_non_relative_paths(endpoint):
    with pytest.raises(ValueError):
        ExecuteApiRequestInput(method="GET", endpoint=endpoint)


@pytest.mark.parametrize("endpoint", ["/users", "/users?$top=5", "/teams/abc/channels"])
def test_execute_api_request_accepts_relative_paths(endpoint):
    assert check_relative_graph_path(endpoint) == endpoint


def test_execute_api_request_rejects_unknown_method():
    with pytest.raises(ValueError):
        ExecuteApiRequestInput(method="TRACE", endpoint="/users")


def test_execute_api_request_dispatches_and_refuses_bad_path(connector_under_test):
    with pytest.raises(Exception):
        connector_under_test.execute({}, "execute_api_request",
                                     {"method": "GET", "endpoint": "https://evil.example.com/x"})
    assert connector_under_test._calls == []
