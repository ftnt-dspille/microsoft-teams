"""Offline tests for tools/install_bot.py: required environment checks, token handling, the catalogue
lookup, owner add, team install and personal installs, with one failing install not stopping the rest.
requests is replaced by a route-table fake, so no call reaches Microsoft."""
from __future__ import annotations

import re

import pytest

from fakes import Resp
from tools_helpers import load

ib = load("tools/install_bot.py", "tools_install_bot")

TENANT = "00000000-0000-0000-0000-0000000000d1"
TEAM = "00000000-0000-0000-0000-0000000000d2"
APP = "00000000-0000-0000-0000-0000000000d3"
OWNER_OID = "00000000-0000-0000-0000-0000000000d4"
REQUIRED = {
    "M365_TENANT_ID": TENANT,
    "M365_CLIENT_ID": "00000000-0000-0000-0000-0000000000d5",
    "M365_CLIENT_SECRET": "<your-password>",
    "M365_TEAM_ID": TEAM,
    "M365_TEAM_OWNER_UPN": "owner-lab@tenant.invalid",
    "M365_TEST_USER_UPNS": "user-a@tenant.invalid, user-b@tenant.invalid",
}


class FakeRequests:
    """requests.get/post by (method, URL regex). A route reply is a Resp or a callable(url, kwargs)."""

    def __init__(self, routes):
        self.routes = routes
        self.calls: list[dict] = []

    def _dispatch(self, method, url, kwargs):
        self.calls.append({"method": method, "url": url, **kwargs})
        for route_method, pattern, reply in self.routes:
            if route_method == method and re.search(pattern, url):
                return reply(url, kwargs) if callable(reply) else reply
        raise AssertionError("unrouted {} {}".format(method, url))

    def get(self, url, **kwargs):
        return self._dispatch("GET", url, kwargs)

    def post(self, url, **kwargs):
        return self._dispatch("POST", url, kwargs)

    def posts_to(self, fragment):
        return [c for c in self.calls if c["method"] == "POST" and fragment in c["url"]]


def _happy_routes(owner_status=204, bad_user=None):
    def personal(url, kwargs):
        if bad_user and bad_user in url:
            return Resp(500, text="upstream exploded for " + bad_user)
        return Resp(201, body={"id": "installed"})

    return [
        ("POST", r"login\.microsoftonline\.com", Resp(200, body={"access_token": "tok-123"})),
        ("GET", r"/appCatalogs/teamsApps", Resp(200, body={"value": [
            {"id": "other-app", "displayName": "Something else"},
            {"id": APP, "displayName": "FortiSOAR Lab Bot"}]})),
        ("GET", r"/users/[^/]+$", Resp(200, body={"id": OWNER_OID})),
        ("POST", r"/groups/.+/owners/\$ref", Resp(owner_status)),
        ("POST", r"/teams/.+/installedApps", Resp(201, body={"id": "team-install"})),
        ("POST", r"/users/.+/teamwork/installedApps", personal),
    ]


@pytest.fixture
def env(monkeypatch):
    for name in list(REQUIRED) + ["M365_BOT_APP_NAME"]:
        monkeypatch.delenv(name, raising=False)
    for name, value in REQUIRED.items():
        monkeypatch.setenv(name, value)
    return monkeypatch


def _use(monkeypatch, routes):
    fake = FakeRequests(routes)
    monkeypatch.setattr(ib, "requests", fake)
    return fake


@pytest.mark.parametrize("missing", sorted(REQUIRED))
def test_each_required_variable_is_named_when_missing(env, missing):
    env.delenv(missing)
    with pytest.raises(SystemExit, match=missing):
        ib.require(missing)


def test_require_uses_the_default_only_when_the_variable_is_unset(env):
    env.delenv("M365_BOT_APP_NAME", raising=False)
    assert ib.require("M365_BOT_APP_NAME", "FortiSOAR Lab Bot") == "FortiSOAR Lab Bot"
    env.setenv("M365_BOT_APP_NAME", "Renamed Bot")
    assert ib.require("M365_BOT_APP_NAME", "FortiSOAR Lab Bot") == "Renamed Bot"


def test_token_request_targets_the_tenant_with_client_credentials(env, monkeypatch):
    fake = _use(monkeypatch, [("POST", r"login\.microsoftonline\.com", Resp(200, body={"access_token": "t"}))])
    assert ib.token() == "t"
    call = fake.calls[0]
    assert call["url"] == "https://login.microsoftonline.com/{}/oauth2/v2.0/token".format(TENANT)
    assert call["data"]["grant_type"] == "client_credentials"
    assert call["data"]["client_id"] == REQUIRED["M365_CLIENT_ID"]
    assert call["data"]["scope"] == "https://graph.microsoft.com/.default"


def test_token_failure_exits_with_the_error_code(env, monkeypatch):
    _use(monkeypatch, [("POST", r"login\.microsoftonline\.com",
                        Resp(401, body={"error": "invalid_client"}))])
    with pytest.raises(SystemExit, match="token request failed: invalid_client"):
        ib.token()


def test_happy_path_owner_team_and_personal_installs_in_order(env, monkeypatch, capsys):
    fake = _use(monkeypatch, _happy_routes())
    ib.main()
    out = capsys.readouterr().out.splitlines()
    assert out == [
        "owner add (409 = already an owner): 204",
        "team install: 201",
        "personal install user-a@tenant.invalid: 201",
        "personal install user-b@tenant.invalid: 201",
    ]
    assert fake.posts_to("/teams/" + TEAM + "/installedApps")[0]["json"] == {
        "teamsApp@odata.bind": "https://graph.microsoft.com/v1.0/appCatalogs/teamsApps/" + APP}
    owner_add = fake.posts_to("/owners/$ref")[0]
    assert owner_add["json"] == {"@odata.id": "https://graph.microsoft.com/v1.0/directoryObjects/" + OWNER_OID}
    assert owner_add["headers"]["Authorization"] == "Bearer tok-123"


def test_already_an_owner_is_reported_not_fatal(env, monkeypatch, capsys):
    _use(monkeypatch, _happy_routes(owner_status=409))
    ib.main()
    assert "owner add (409 = already an owner): 409" in capsys.readouterr().out


def test_one_failed_personal_install_does_not_stop_the_others(env, monkeypatch, capsys):
    fake = _use(monkeypatch, _happy_routes(bad_user="user-a@tenant.invalid"))
    ib.main()
    out = capsys.readouterr().out
    assert "personal install user-a@tenant.invalid: 500 upstream exploded for user-a@tenant.invalid" in out
    assert "personal install user-b@tenant.invalid: 201" in out
    assert len(fake.posts_to("/teamwork/installedApps")) == 2


def test_report_truncates_long_error_bodies(env, monkeypatch, capsys):
    long_body = "x" * 500
    _use(monkeypatch, [
        ("POST", r"login\.microsoftonline\.com", Resp(200, body={"access_token": "t"})),
        ("GET", r"/appCatalogs/teamsApps", Resp(200, body={"value": [{"id": APP, "displayName": "FortiSOAR Lab Bot"}]})),
        ("GET", r"/users/[^/]+$", Resp(200, body={"id": OWNER_OID})),
        ("POST", r"/owners/\$ref", Resp(400, text=long_body)),
        ("POST", r"/teams/.+/installedApps", Resp(201, body={})),
        ("POST", r"/teamwork/installedApps", Resp(201, body={})),
    ])
    ib.main()
    owner_line = capsys.readouterr().out.splitlines()[0]
    assert owner_line == "owner add (409 = already an owner): 400 " + "x" * 160


def test_missing_catalogue_app_exits_and_installs_nothing(env, monkeypatch):
    fake = _use(monkeypatch, [
        ("POST", r"login\.microsoftonline\.com", Resp(200, body={"access_token": "t"})),
        ("GET", r"/appCatalogs/teamsApps", Resp(200, body={"value": []})),
    ])
    with pytest.raises(SystemExit, match="upload the package first"):
        ib.main()
    assert fake.posts_to("installedApps") == []


def test_catalogue_app_name_can_be_overridden(env, monkeypatch, capsys):
    env.setenv("M365_BOT_APP_NAME", "Renamed Bot")
    _use(monkeypatch, [
        ("POST", r"login\.microsoftonline\.com", Resp(200, body={"access_token": "t"})),
        ("GET", r"/appCatalogs/teamsApps", Resp(200, body={"value": [
            {"id": "default-app", "displayName": "FortiSOAR Lab Bot"},
            {"id": "renamed-app", "displayName": "Renamed Bot"}]})),
        ("GET", r"/users/[^/]+$", Resp(200, body={"id": OWNER_OID})),
        ("POST", r"/owners/\$ref", Resp(204)),
        ("POST", r"/teams/.+/installedApps", Resp(201, body={})),
        ("POST", r"/teamwork/installedApps", Resp(201, body={})),
    ])
    ib.main()
    assert "team install: 201" in capsys.readouterr().out


def test_empty_test_user_list_is_rejected_by_require(env, monkeypatch):
    # require() exits on an empty value, so an empty M365_TEST_USER_UPNS stops the run before any install.
    env.setenv("M365_TEST_USER_UPNS", "")
    _use(monkeypatch, _happy_routes())
    with pytest.raises(SystemExit, match="M365_TEST_USER_UPNS"):
        ib.main()
