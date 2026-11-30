"""Offline tests for tools/seed_teams.py: protected-prefix refusals, idempotent team and channel
ensure, the seed.json write location, and argument handling. The Graph side is a small stateful fake."""
from __future__ import annotations

import json
import re

import pytest

from tools_helpers import FakeClient, install_registry, load, result

seed = load("tools/seed_teams.py", "tools_seed_teams")

OWNER = {"id": "00000000-0000-0000-0000-0000000000a1", "userPrincipalName": "owner-lab@tenant.invalid"}
MEMBER = {"id": "00000000-0000-0000-0000-0000000000a2", "userPrincipalName": "member-lab@tenant.invalid"}
PROD = {"id": "00000000-0000-0000-0000-0000000000b1", "userPrincipalName": "prod-admin@tenant.invalid"}


class Tenant:
    """In-memory Graph: users, groups by displayName, channels per team. Records every create."""

    def __init__(self, users=(OWNER, MEMBER), provision_teams=True, provision_channels=True):
        self.users = list(users)
        self.groups: list[dict] = []
        self.channels: dict[str, list[dict]] = {}
        self.provision_teams = provision_teams
        self.provision_channels = provision_channels
        self.creates: list[tuple[str, dict]] = []
        self._n = 0

    def _id(self, kind):
        self._n += 1
        return "00000000-0000-0000-0000-%012d" % (1000 + self._n)

    def __call__(self, op, params):
        if op == "list_users":
            return result({"value": self.users})
        if op == "create_team":
            self.creates.append((op, params))
            if self.provision_teams:
                self.groups.append({"id": self._id("team"), "displayName": params["displayName"]})
            return result({"status": "success"})
        if op == "create_channel":
            self.creates.append((op, params))
            if self.provision_channels:
                self.channels.setdefault(params["group_id"], []).append(
                    {"id": self._id("chan"), "displayName": params["displayName"]})
            return result({"status": "success"})
        if op == "execute_api_request":
            if params["endpoint"] == "/groups":
                name = re.search(r"displayName eq '(.*)'", params["query"]["$filter"]).group(1)
                return result({"value": [g for g in self.groups if g["displayName"] == name]})
            team = re.match(r"/teams/(.+)/channels$", params["endpoint"]).group(1)
            return result({"value": self.channels.get(team, [])})
        raise AssertionError("unexpected op " + op)


@pytest.fixture
def env(monkeypatch, tmp_path):
    """Clean TEAMS_* env, seed.json redirected into tmp_path, and no real waiting between polls."""
    for name in ("TEAMS_OWNER_PREFIX", "TEAMS_MEMBER_PREFIX", "TEAMS_PROTECTED_PREFIXES", "PYFSR_INSTANCE"):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setattr(seed, "SEED", tmp_path / "scratch" / "seed.json")
    monkeypatch.setattr(seed.time, "sleep", lambda _s: None)
    return tmp_path / "scratch" / "seed.json"


def _set_prefixes(monkeypatch, owner="owner-lab", member="member-lab", protected=""):
    monkeypatch.setenv("TEAMS_OWNER_PREFIX", owner)
    monkeypatch.setenv("TEAMS_MEMBER_PREFIX", member)
    monkeypatch.setenv("TEAMS_PROTECTED_PREFIXES", protected)


def test_instance_is_required_and_has_no_default_box(env, monkeypatch):
    asked = install_registry(monkeypatch, FakeClient())
    with pytest.raises(SystemExit) as err:
        seed.main([])
    assert err.value.code == 2
    assert asked == []


def test_instance_can_come_from_the_environment(env, monkeypatch):
    tenant = Tenant()
    asked = install_registry(monkeypatch, FakeClient(tenant))
    _set_prefixes(monkeypatch)
    monkeypatch.setenv("PYFSR_INSTANCE", "env-box")
    assert seed.main([]) == 0
    assert asked == ["env-box"]


@pytest.mark.parametrize("owner,member", [("", "member-lab"), ("owner-lab", ""), ("", "")])
def test_missing_lab_prefix_is_refused_before_the_box_is_touched(env, monkeypatch, capsys, owner, member):
    asked = install_registry(monkeypatch, FakeClient())
    _set_prefixes(monkeypatch, owner=owner, member=member)
    assert seed.main(["--instance", "lab-box"]) == 2
    assert "TEAMS_OWNER_PREFIX" in capsys.readouterr().err
    assert asked == []


@pytest.mark.parametrize("owner,member,protected", [
    ("prod", "member-lab", "prod"),                 # owner equals a protected prefix
    ("prod-svc", "member-lab", "prod"),             # owner starts with a protected prefix
    ("owner-lab", "prod-admin", "prod-admin"),      # member equals a protected prefix
    ("owner-lab", "Prod-Admin-2", "prod"),          # member, case-insensitive
    ("Prod-svc", "member-lab", " staging , PROD "), # list with spaces and mixed case
    ("owner-lab", "stage-user", "prod, stage"),     # second entry in the list
])
def test_protected_prefix_is_refused_for_owner_and_member(env, monkeypatch, capsys, owner, member, protected):
    asked = install_registry(monkeypatch, FakeClient(Tenant()))
    _set_prefixes(monkeypatch, owner=owner, member=member, protected=protected)
    assert seed.main(["--instance", "lab-box"]) == 2
    assert "protected prefix" in capsys.readouterr().err
    assert asked == []  # refused before any client is created
    assert not env.exists()


def test_a_resolved_user_that_is_protected_is_refused_even_when_the_prefix_is_not(env, monkeypatch, capsys):
    # "prod" does not start with the protected "prod-admin", but the user it resolves to does.
    tenant = Tenant(users=[PROD, MEMBER])
    install_registry(monkeypatch, FakeClient(tenant))
    _set_prefixes(monkeypatch, owner="prod", member="member-lab", protected="prod-admin")
    assert seed.main(["--instance", "lab-box"]) == 2
    assert "a resolved user is protected" in capsys.readouterr().err
    assert tenant.creates == []


def test_missing_lab_user_on_the_tenant_returns_1(env, monkeypatch, capsys):
    tenant = Tenant(users=[OWNER])  # member prefix matches nobody
    install_registry(monkeypatch, FakeClient(tenant))
    _set_prefixes(monkeypatch)
    assert seed.main(["--instance", "lab-box"]) == 1
    assert "not on the tenant" in capsys.readouterr().err
    assert tenant.creates == []


def test_first_run_creates_team_and_channel_and_writes_seed_json(env, monkeypatch, capsys):
    tenant = Tenant()
    install_registry(monkeypatch, FakeClient(tenant))
    _set_prefixes(monkeypatch)
    assert seed.main(["--instance", "lab-box"]) == 0

    ops = [op for op, _ in tenant.creates]
    assert ops == ["create_team", "create_channel"]
    team_params = tenant.creates[0][1]
    assert team_params == {"displayName": seed.TEAM_NAME, "description": "scratch live test",
                           "user_id": OWNER["id"], "visibility": "Private"}
    chan_params = tenant.creates[1][1]
    assert chan_params["displayName"] == seed.CHANNEL_NAME
    assert chan_params["group_id"] == tenant.groups[0]["id"]

    written = json.loads(env.read_text(encoding="utf-8"))
    assert written == {
        "owner_id": OWNER["id"], "owner_upn": OWNER["userPrincipalName"],
        "member_id": MEMBER["id"], "member_upn": MEMBER["userPrincipalName"],
        "team_id": tenant.groups[0]["id"], "team_name": seed.TEAM_NAME,
        "channel_id": tenant.channels[tenant.groups[0]["id"]][0]["id"], "channel_name": seed.CHANNEL_NAME,
    }
    assert "seeded" in capsys.readouterr().out


def test_second_run_is_idempotent_and_creates_nothing(env, monkeypatch):
    tenant = Tenant()
    install_registry(monkeypatch, FakeClient(tenant))
    _set_prefixes(monkeypatch)
    assert seed.main(["--instance", "lab-box"]) == 0
    first = env.read_text(encoding="utf-8")
    creates_after_first = len(tenant.creates)

    assert seed.main(["--instance", "lab-box"]) == 0
    assert len(tenant.creates) == creates_after_first
    assert env.read_text(encoding="utf-8") == first


def test_seed_json_keeps_keys_it_does_not_own(env, monkeypatch):
    env.parent.mkdir(parents=True)
    env.write_text(json.dumps({"unrelated": "keep me", "team_id": "stale"}), encoding="utf-8")
    tenant = Tenant()
    install_registry(monkeypatch, FakeClient(tenant))
    _set_prefixes(monkeypatch)
    assert seed.main(["--instance", "lab-box"]) == 0
    written = json.loads(env.read_text(encoding="utf-8"))
    assert written["unrelated"] == "keep me"
    assert written["team_id"] == tenant.groups[0]["id"]


def test_team_that_never_appears_returns_1_and_writes_nothing(env, monkeypatch, capsys):
    tenant = Tenant(provision_teams=False)
    install_registry(monkeypatch, FakeClient(tenant))
    _set_prefixes(monkeypatch)
    assert seed.main(["--instance", "lab-box"]) == 1
    assert "scratch team was not provisioned" in capsys.readouterr().err
    assert [op for op, _ in tenant.creates] == ["create_team"]
    assert not env.exists()


def test_channel_that_never_appears_returns_1(env, monkeypatch, capsys):
    tenant = Tenant(provision_channels=False)
    install_registry(monkeypatch, FakeClient(tenant))
    _set_prefixes(monkeypatch)
    assert seed.main(["--instance", "lab-box"]) == 1
    assert "scratch channel was not provisioned" in capsys.readouterr().err
    assert not env.exists()


@pytest.mark.parametrize("prefix,expected", [
    ("OWNER-LAB", OWNER),       # case-insensitive
    ("member", MEMBER),
    ("nobody", None),
])
def test_find_user_matches_upn_prefix_case_insensitively(prefix, expected):
    client = FakeClient(Tenant(users=[OWNER, MEMBER]))
    assert seed._find_user(client, prefix) == expected


def test_channel_lookup_is_exact_not_prefix():
    tenant = Tenant()
    tenant.channels["team-1"] = [{"id": "chan-long", "displayName": seed.CHANNEL_NAME + " 2"}]
    client = FakeClient(tenant)
    assert seed._channel_by_name(client, "team-1", seed.CHANNEL_NAME) is None
    tenant.channels["team-1"].append({"id": "chan-exact", "displayName": seed.CHANNEL_NAME})
    assert seed._channel_by_name(client, "team-1", seed.CHANNEL_NAME) == "chan-exact"


def test_data_helper_refuses_a_non_success_status():
    client = FakeClient(lambda op, params: result(None, status="Failure", message="boom"))
    with pytest.raises(SystemExit, match="seed refused: create_team returned boom"):
        seed._data(client, "create_team", {})


def test_data_helper_passes_the_connector_version_and_config():
    client = FakeClient(lambda op, params: result({"value": []}), version="4.0.3")
    seed._data(client, "list_users", {"$top": 50})
    op_call = [c for c in client.connectors.calls if c.get("op") == "list_users"][0]
    assert op_call["version"] == "4.0.3"
    assert op_call["config"] == seed.CONFIG
    assert op_call["connector"] == seed.CONN
