"""Offline tests for tools/capture_live.py: the sanitiser (IDs, mail, tenant domain and display names
never leak; the same input always maps to the same output), capture(), and the main() plan flow that
writes raw captures and sanitised mocks. Mocks are written under a tmp_path ROOT, never the repo."""
from __future__ import annotations

import json
import sys

import pytest

from tools_helpers import FakeClient, install_registry, load, result

cl = load("tools/capture_live.py", "tools_capture_live")

GUID_A = "1b2c3d4e-0000-4000-8000-00000000abcd"
GUID_B = "9f8e7d6c-1111-4222-8333-00000000ef01"
ZERO = "00000000-0000-0000-0000-%012d"


# ---------------------------------------------------------------------------
# Sanitiser
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("raw,must_not_contain,must_contain", [
    (f"object {GUID_A}", GUID_A, ZERO % 1),
    (f"object {GUID_A} and {GUID_A}", GUID_A, ZERO % 1),
    ("contact person-alpha@example.invalid", "person-alpha@example.invalid", "user1@example.com"),
    ("upn person.beta+lab@tenant-a.onmicrosoft.com", "person.beta", "user1@example.com"),
    ("tenant tenant-a.onmicrosoft.com", "tenant-a", "example.onmicrosoft.com"),
    ("channel 19:abc@thread.tacv2", "abc@thread", "user1@example.com"),
])
def test_text_sanitiser_removes_identifiers_and_is_stable(raw, must_not_contain, must_contain):
    san = cl.Sanitiser()
    first = san.text(raw)
    assert must_not_contain not in first
    assert must_contain in first
    assert san.text(raw) == first  # same input, same output, every time


def test_distinct_identifiers_get_distinct_synthetic_values():
    san = cl.Sanitiser()
    assert san.text(GUID_A) == ZERO % 1
    assert san.text(GUID_B) == ZERO % 2
    assert san.text(GUID_A) == ZERO % 1
    assert san.text("a@x.example.org") == "user1@example.com"
    assert san.text("b@x.example.org") == "user2@example.com"
    assert san.text("a@x.example.org") == "user1@example.com"


@pytest.mark.parametrize("key", ["displayName", "name", "subject", "description", "givenName", "surname",
                                 "jobTitle", "officeLocation", "mailNickname", "title"])
def test_named_fields_are_replaced_whatever_their_text(key):
    san = cl.Sanitiser()
    out = san.walk({key: "Example Person, Finance"})
    assert out == {key: "Synthetic %s 1" % key}
    assert san.walk({key: "Example Person, Finance"}) == {key: "Synthetic %s 1" % key}


def test_walk_keeps_structure_and_non_string_values():
    san = cl.Sanitiser()
    node = {"count": 3, "flag": True, "none": None, "ratio": 0.5,
            "items": [{"id": GUID_A, "displayName": "Example Person"}, "plain"]}
    out = san.walk(node)
    assert out["count"] == 3 and out["flag"] is True and out["none"] is None and out["ratio"] == 0.5
    assert out["items"][0]["id"] == ZERO % 1
    assert out["items"][0]["displayName"] == "Synthetic displayName 1"
    assert out["items"][1] == "plain"


def test_no_original_identifier_survives_a_nested_payload():
    san = cl.Sanitiser()
    payload = {
        "value": [
            {"id": GUID_A, "userPrincipalName": "person-alpha@example.invalid",
             "mail": "person-alpha@example.invalid", "displayName": "Person Alpha", "tenant": "tenant-a.onmicrosoft.com"},
            {"id": GUID_B, "userPrincipalName": "person-beta@example.invalid", "displayName": "Person Beta"},
        ],
    }
    dumped = json.dumps(san.walk(payload))
    for original in (GUID_A, GUID_B, "person-alpha@", "person-beta@", "Person Alpha", "Person Beta", "tenant-a.onmicrosoft"):
        assert original not in dumped


# ---------------------------------------------------------------------------
# capture()
# ---------------------------------------------------------------------------

def test_capture_returns_data_and_forwards_op_and_params():
    client = FakeClient(lambda op, params: result({"value": [{"id": "x"}]}), version="4.0.3")
    out = cl.capture(client, "list_users", {"$top": 5})
    assert out == {"ok": True, "data": {"value": [{"id": "x"}]}}
    call = [c for c in client.connectors.calls if c.get("op") == "list_users"][0]
    assert call["connector"] == "microsoft-teams-v2"
    assert call["config"]  # the box configuration name the tool passes
    assert call["params"] == {"$top": 5}


def test_capture_turns_an_exception_into_an_error_record():
    def boom(op, params):
        raise RuntimeError("HTTP 404 Not Found for user " + GUID_A)

    out = cl.capture(FakeClient(boom), "get_users", {})
    assert out["ok"] is False
    assert "HTTP 404 Not Found" in out["error"]


def test_capture_uses_the_version_the_box_serves_not_a_hard_coded_one():
    # Regression: capture() once pinned version "4.0.1" while info.json and live_sweep use the
    # version resolved from the box (4.0.3 here). The call must carry the resolved version.
    client = FakeClient(lambda op, params: result({}), version="4.0.3")
    cl.capture(client, "list_users", {})
    call = [c for c in client.connectors.calls if c.get("op") == "list_users"][0]
    assert call["version"] == "4.0.3"
    assert client.connectors.calls[0] == {"resolve_version": "microsoft-teams-v2"}


# ---------------------------------------------------------------------------
# main(): plan -> raw captures and sanitised mocks
# ---------------------------------------------------------------------------

@pytest.fixture
def repo(tmp_path, monkeypatch):
    """A stand-in repo root with mocks/ops and mocks/errors. main() writes only here."""
    root = tmp_path / "repo"
    (root / "mocks" / "ops").mkdir(parents=True)
    (root / "mocks" / "errors").mkdir(parents=True)
    monkeypatch.setattr(cl, "ROOT", root)
    return root


def _handler(op, params):
    if op == "list_users":
        return result({"value": [{"id": GUID_A, "displayName": "Person Alpha",
                                  "userPrincipalName": "person-alpha@example.invalid"}]})
    if op == "list_user_options":
        return result([{"id": GUID_B, "displayName": "Person Beta"}])  # bare list, wrapped as {"value": ...}
    if op == "get_users":
        raise RuntimeError("HTTP 404 Not Found: user " + GUID_A)
    if op == "missing_op":
        return result({"message": "Not Found"})
    raise AssertionError(op)


def _plan(tmp_path):
    plan = [
        {"op": "list_users", "params": {"$top": 50}},
        {"op": "list_user_options", "params": {}},
        {"op": "get_users", "params": {"id": GUID_A}, "error_name": "get_users-404.json"},
        {"op": "missing_op", "params": {}},
    ]
    path = tmp_path / "plan.json"
    path.write_text(json.dumps(plan), encoding="utf-8")
    return path


def _run_main(monkeypatch, tmp_path, repo, extra):
    client = FakeClient(_handler)
    aliases = install_registry(monkeypatch, client)
    plan = _plan(tmp_path)
    raw = tmp_path / "raw"
    monkeypatch.setattr(sys, "argv", ["capture_live.py", "--raw", str(raw), "--plan", str(plan),
                                      "--instance", "lab-box", *extra])
    cl.main()
    return raw, aliases, client


def test_main_writes_raw_captures_outside_the_repo(repo, tmp_path, monkeypatch, capsys):
    raw, aliases, _ = _run_main(monkeypatch, tmp_path, repo, [])
    assert aliases == ["lab-box"]
    stats = {name: json.loads((raw / f"{name}.json").read_text(encoding="utf-8"))
             for name in ("list_users", "list_user_options", "get_users", "missing_op")}
    assert stats["list_users"]["ok"] is True
    assert stats["get_users"]["ok"] is False
    assert "list_user_options" in stats
    out = capsys.readouterr().out
    assert "list_users: ok" in out
    assert "get_users: error" in out
    assert "missing_op: not-found" in out


def test_without_mocks_flag_nothing_is_written_into_the_repo(repo, tmp_path, monkeypatch):
    _run_main(monkeypatch, tmp_path, repo, [])
    assert list((repo / "mocks" / "ops").iterdir()) == []
    assert list((repo / "mocks" / "errors").iterdir()) == []


def test_mocks_flag_writes_sanitised_success_and_error_mocks(repo, tmp_path, monkeypatch):
    _run_main(monkeypatch, tmp_path, repo, ["--mocks"])
    ops = repo / "mocks" / "ops"
    listed = json.loads((ops / "list_users.json").read_text(encoding="utf-8"))
    assert listed["_meta"] == {"op": "list_users", "provenance": "live-captured", "sanitised": True}
    assert listed["value"][0]["id"] == ZERO % 1
    assert listed["value"][0]["displayName"] == "Synthetic displayName 1"
    assert "person-alpha" not in json.dumps(listed)

    bare = json.loads((ops / "list_user_options.json").read_text(encoding="utf-8"))
    assert bare["value"][0]["id"] == ZERO % 2  # a bare list is wrapped under "value"

    error = json.loads((repo / "mocks" / "errors" / "get_users-404.json").read_text(encoding="utf-8"))
    assert error["error"]["code"] == "live"
    assert GUID_A not in json.dumps(error)
    assert error["_meta"]["provenance"] == "live-captured"


def test_not_found_and_unnamed_failures_do_not_write_success_mocks(repo, tmp_path, monkeypatch):
    _run_main(monkeypatch, tmp_path, repo, ["--mocks"])
    assert not (repo / "mocks" / "ops" / "missing_op.json").exists()
    assert not (repo / "mocks" / "ops" / "get_users.json").exists()  # a failed op never gets a success mock
