"""Graph token acquisition and refresh (microsoft_api_auth.py), against a faked token endpoint.

Two flows: app-only client credentials (AUTH_USING_APP) and delegated on-behalf-of-user with an
authorization code, refreshed with its refresh token (AUTH_BEHALF_OF_USER). No request leaves the
process; microsoft_api_auth.request is replaced per test.
"""
from __future__ import annotations

import importlib
import time
from urllib.parse import parse_qs

import pytest

from fakes import Resp

auth_mod = importlib.import_module("microsoft_teams_v2.microsoft_api_auth")
constant = importlib.import_module("microsoft_teams_v2.constant")
ConnectorError = importlib.import_module("connectors.core.connector").ConnectorError
MicrosoftAuth = auth_mod.MicrosoftAuth
INFO = {"connector_name": "microsoft-teams-v2", "connector_version": "4.0.3"}


def _app_config(**extra):
    base = {"config_id": "cfg-1", "client_id": "app-id", "client_secret": "app-secret",
            "tenant_id": "tenant-guid", "resource": "graph.microsoft.com", "verify_ssl": True,
            "auth_type": constant.AUTH_USING_APP}
    base.update(extra)
    return base


def _delegate_config(**extra):
    base = _app_config(auth_type=constant.AUTH_BEHALF_OF_USER, code="auth-code-123")
    base.update(extra)
    return base


class TokenEndpoint:
    """Scripted stand-in for requests.request against the Microsoft identity platform."""

    def __init__(self, *replies):
        self.replies = list(replies)
        self.calls = []

    def __call__(self, method, url, data=None, verify=None, **kwargs):
        self.calls.append({"method": method, "url": url, "data": dict(data or {}), "verify": verify})
        return self.replies.pop(0) if len(self.replies) > 1 else self.replies[0]


@pytest.fixture
def writes(monkeypatch):
    saved = []
    monkeypatch.setattr(auth_mod, "update_connnector_config",
                        lambda name, version, config, config_id: saved.append((dict(config), config_id)))
    return saved


def _endpoint(monkeypatch, *replies):
    endpoint = TokenEndpoint(*replies)
    monkeypatch.setattr(auth_mod, "request", endpoint)
    return endpoint


# ---------------------------------------------------------------------------
# Construction and URLs
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("resource, host", [
    ("graph.microsoft.com", "https://graph.microsoft.com"),
    ("http://graph.example.invalid", "https://graph.example.invalid"),
    ("https://graph.microsoft.com", "https://graph.microsoft.com"),
])
def test_resource_becomes_an_https_host(resource, host):
    assert MicrosoftAuth(_app_config(resource=resource)).host == host


def test_token_url_is_the_configs_tenant():
    ms = MicrosoftAuth(_app_config())
    assert ms.token_url == "https://login.microsoftonline.com/tenant-guid/oauth2/v2.0/token"
    assert ms.auth_url == "https://login.microsoftonline.com/tenant-guid"
    assert ms.scope == "https://graph.microsoft.com/.default offline_access"


def test_delegated_flow_defaults_the_redirect_url():
    ms = MicrosoftAuth(_delegate_config())
    assert ms.redirect_url == constant.DEFAULT_REDIRECT_URL
    assert ms.code == "auth-code-123"
    assert ms.refresh_token == ""


def test_delegated_flow_keeps_a_custom_redirect_url():
    assert MicrosoftAuth(_delegate_config(redirect_url="https://app.example.invalid/cb")).redirect_url == \
        "https://app.example.invalid/cb"


# ---------------------------------------------------------------------------
# App-only client credentials
# ---------------------------------------------------------------------------

def test_client_credentials_token_is_returned_with_an_expiry(monkeypatch):
    endpoint = _endpoint(monkeypatch, Resp(200, {"access_token": "graph-token", "expires_in": 3599}))
    before = time.time()
    token = MicrosoftAuth(_app_config()).generate_token(False)
    assert token["accessToken"] == "graph-token"
    assert "access_token" not in token
    assert before + 3599 <= token["expiresOn"] <= time.time() + 3599
    sent = endpoint.calls[0]
    assert sent["url"] == "https://login.microsoftonline.com/tenant-guid/oauth2/v2.0/token"
    assert sent["data"] == {"grant_type": "client_credentials", "client_id": "app-id",
                            "client_secret": "app-secret",
                            "scope": "https://graph.microsoft.com/.default offline_access"}
    assert sent["verify"] is True


def test_client_credentials_without_expires_in_has_no_expiry(monkeypatch):
    _endpoint(monkeypatch, Resp(200, {"access_token": "t"}))
    token = MicrosoftAuth(_app_config()).generate_token(False)
    assert token["expiresOn"] is None


def test_client_credentials_error_with_a_description_is_reported(monkeypatch):
    _endpoint(monkeypatch, Resp(401, {"error": "invalid_client", "error_description": "Secret expired."}))
    with pytest.raises(ConnectorError) as err:
        MicrosoftAuth(_app_config()).generate_token(False)
    assert "Response 401: Unauthorized" in str(err.value)
    assert "Secret expired." in str(err.value)


def test_client_credentials_error_json_without_an_error_field_still_says_what_failed(monkeypatch):
    _endpoint(monkeypatch, Resp(400, {"message": "bad request shape"}))
    with pytest.raises(ConnectorError) as err:
        MicrosoftAuth(_app_config()).generate_token(False)
    assert "400" in str(err.value) and "bad request shape" in str(err.value)


def test_client_credentials_error_with_a_non_json_body_still_says_what_failed(monkeypatch):
    _endpoint(monkeypatch, Resp(502, text="<html>proxy error</html>", reason="Bad Gateway"))
    with pytest.raises(ConnectorError) as err:
        MicrosoftAuth(_app_config()).generate_token(False)
    assert "502" in str(err.value) and "proxy error" in str(err.value)


def test_client_credentials_error_with_an_empty_body_names_the_status(monkeypatch):
    _endpoint(monkeypatch, Resp(503, text="", reason="Service Unavailable"))
    with pytest.raises(ConnectorError) as err:
        MicrosoftAuth(_app_config()).generate_token(False)
    assert "503:Service Unavailable" in str(err.value)


def test_transport_failure_is_a_connector_error(monkeypatch):
    def down(*a, **k):
        raise ConnectionError("no route to host")

    monkeypatch.setattr(auth_mod, "request", down)
    with pytest.raises(ConnectorError) as err:
        MicrosoftAuth(_app_config()).generate_token(False)
    assert "no route to host" in str(err.value)


# ---------------------------------------------------------------------------
# Delegated: authorization code, then refresh
# ---------------------------------------------------------------------------

def test_authorization_code_exchange_sends_plain_string_grant_type(monkeypatch):
    endpoint = _endpoint(monkeypatch, Resp(200, {"access_token": "user-token", "refresh_token": "rt-1",
                                                 "expires_in": 3600}))
    token = MicrosoftAuth(_delegate_config()).generate_token(False)
    assert token["accessToken"] == "user-token" and token["refresh_token"] == "rt-1"
    data = endpoint.calls[0]["data"]
    assert data["grant_type"] == "authorization_code"
    assert data["code"] == "auth-code-123"
    assert data["redirect_uri"] == constant.DEFAULT_REDIRECT_URL
    assert "refresh_token" not in data


def test_refresh_grant_sends_plain_string_grant_type_and_the_refresh_token(monkeypatch):
    endpoint = _endpoint(monkeypatch, Resp(200, {"access_token": "new-user-token", "expires_in": 3600}))
    ms = MicrosoftAuth(_delegate_config())
    ms.refresh_token = "rt-old"
    ms.generate_token(True)
    data = endpoint.calls[0]["data"]
    assert data["grant_type"] == "refresh_token"
    assert data["refresh_token"] == "rt-old"
    assert "code" not in data


def test_delegated_error_is_reported_like_the_app_flow(monkeypatch):
    _endpoint(monkeypatch, Resp(400, {"error": "invalid_grant", "error_description": "Code expired."}))
    with pytest.raises(ConnectorError) as err:
        MicrosoftAuth(_delegate_config()).generate_token(False)
    assert "Code expired." in str(err.value)


def test_delegated_error_with_a_non_json_body_is_reported(monkeypatch):
    _endpoint(monkeypatch, Resp(500, text="upstream gone", reason="Internal Server Error"))
    with pytest.raises(ConnectorError) as err:
        MicrosoftAuth(_delegate_config()).generate_token(True)
    assert "upstream gone" in str(err.value)


def test_delegated_error_with_an_empty_body_names_the_status(monkeypatch):
    _endpoint(monkeypatch, Resp(429, text="", reason="Too Many Requests"))
    with pytest.raises(ConnectorError) as err:
        MicrosoftAuth(_delegate_config()).generate_token(False)
    assert "429:Too Many Requests" in str(err.value)


# ---------------------------------------------------------------------------
# validate_token: the cache that every operation goes through
# ---------------------------------------------------------------------------

def test_validate_refuses_a_config_with_no_token(writes):
    with pytest.raises(ConnectorError) as err:
        MicrosoftAuth(_app_config()).validate_token(_app_config(), INFO)
    assert "Unauthorized" in str(err.value)


def test_validate_redeems_the_code_of_a_delegated_config_with_no_token(monkeypatch, writes):
    # A delegated configuration has an authorization code and no token until its first redemption. An
    # operation that runs first must redeem the code (it expires), store the tokens and carry on.
    endpoint = _endpoint(monkeypatch, Resp(200, {"access_token": "first-token", "refresh_token": "rt-1",
                                                 "expires_in": 3600}))
    config = _delegate_config()
    assert MicrosoftAuth(config).validate_token(config, INFO) == "Bearer first-token"
    assert endpoint.calls[0]["data"]["grant_type"] == "authorization_code"
    assert endpoint.calls[0]["data"]["code"] == "auth-code-123"
    assert config["accessToken"] == "first-token" and config["refresh_token"] == "rt-1"
    assert config["expiresOn"] > time.time()
    saved_config, config_id = writes[0]
    assert saved_config["accessToken"] == "first-token" and config_id == "cfg-1"


def test_validate_refuses_a_delegated_config_with_no_code_and_no_token(writes):
    config = _delegate_config(code="")
    with pytest.raises(ConnectorError) as err:
        MicrosoftAuth(config).validate_token(config, INFO)
    assert "Unauthorized" in str(err.value)
    assert writes == []


def test_validate_returns_the_cached_bearer_while_valid(monkeypatch, writes):
    def must_not_call(*a, **k):
        raise AssertionError("a valid token must not be refreshed")

    monkeypatch.setattr(auth_mod, "request", must_not_call)
    config = _app_config(accessToken="cached-token", expiresOn=time.time() + 600, refresh_token=None)
    assert MicrosoftAuth(config).validate_token(config, INFO) == "Bearer cached-token"
    assert writes == []


def test_validate_refreshes_an_expired_token_and_saves_it(monkeypatch, writes):
    _endpoint(monkeypatch, Resp(200, {"access_token": "fresh-token", "expires_in": 3600}))
    config = _app_config(accessToken="stale", expiresOn=time.time() - 60, refresh_token=None)
    assert MicrosoftAuth(config).validate_token(config, INFO) == "Bearer fresh-token"
    assert config["accessToken"] == "fresh-token"
    assert config["expiresOn"] > time.time()
    saved_config, config_id = writes[0]
    assert saved_config["accessToken"] == "fresh-token" and config_id == "cfg-1"


def test_validate_refresh_for_delegated_user_uses_the_stored_refresh_token(monkeypatch, writes):
    endpoint = _endpoint(monkeypatch, Resp(200, {"access_token": "fresh", "refresh_token": "rt-new",
                                                 "expires_in": 3600}))
    config = _delegate_config(accessToken="stale", expiresOn=time.time() - 60, refresh_token="rt-old")
    assert MicrosoftAuth(config).validate_token(config, INFO) == "Bearer fresh"
    assert endpoint.calls[0]["data"]["grant_type"] == "refresh_token"
    assert endpoint.calls[0]["data"]["refresh_token"] == "rt-old"
    assert config["refresh_token"] == "rt-new"


def test_convert_ts_epoch_round_trips_to_the_second():
    ms = MicrosoftAuth(_app_config())
    now = time.time()
    assert abs(ms.convert_ts_epoch(now) - int(now)) < 1.0


# ---------------------------------------------------------------------------
# check(): the connector's token entry point
# ---------------------------------------------------------------------------

def test_check_acquires_and_saves_a_token_when_none_is_stored(monkeypatch, writes):
    _endpoint(monkeypatch, Resp(200, {"access_token": "first", "expires_in": 3600}))
    config = _app_config()
    assert auth_mod.check(config, INFO, "cfg-1") is True
    assert config["accessToken"] == "first"
    assert "refresh_token" in config and config["refresh_token"] is None
    assert len(writes) == 1


def test_check_validates_an_existing_token(monkeypatch, writes):
    config = _app_config(accessToken="have-one", expiresOn=time.time() + 600, refresh_token=None)
    assert auth_mod.check(config, INFO, "cfg-1") is True
    assert writes == []


def test_check_wraps_a_failure_as_a_connector_error(monkeypatch, writes):
    _endpoint(monkeypatch, Resp(401, {"error": "invalid_client", "error_description": "wrong secret"}))
    with pytest.raises(ConnectorError) as err:
        auth_mod.check(_app_config(), INFO, "cfg-1")
    assert "wrong secret" in str(err.value)
