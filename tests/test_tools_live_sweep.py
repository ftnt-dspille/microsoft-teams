"""Offline tests for tools/live_sweep.py: the per-run create and delete lifecycle against a stateful
Graph fake, the safety property that only objects created in the run are deleted, the refusal and
unreachable bookkeeping, the outcome helpers, and the --from-json finalise path.
Sleeps are replaced, and mock output is written under a tmp_path ROOT."""
from __future__ import annotations

import json
import re
import sys

import pytest

from tools_helpers import FakeClient, install_registry, load, result

sw_mod = load("tools/live_sweep.py", "tools_live_sweep")

LAB_OWNER = {"id": "00000000-0000-0000-0000-0000000000e1", "userPrincipalName": "owner-lab@tenant.invalid"}
LAB_MEMBER = {"id": "00000000-0000-0000-0000-0000000000e2", "userPrincipalName": "member-lab@tenant.invalid"}
SCRATCH_UID = "00000000-0000-0000-0000-0000000000f1"
GROUP_ID = "00000000-0000-0000-0000-0000000000f2"
TEAM_ID = "00000000-0000-0000-0000-0000000000f3"
CLONE_ID = "00000000-0000-0000-0000-0000000000f4"
MEETING_ID = "00000000-0000-0000-0000-0000000000f5"
CHANNEL_ID = "19:placeholder-channel@thread.tacv2"
ZERO = sw_mod.ZERO_GUID
TAG = "abc123"


class FakeTime:
    def __init__(self):
        self.slept: list[float] = []

    def sleep(self, seconds):
        self.slept.append(seconds)

    def time(self):
        return 0.0


class LiveGraph:
    """A tenant with the lab users. Every create registers an id; every delete is recorded."""

    def __init__(self, refuse=()):
        self.refuse = set(refuse)
        self.log: list[tuple[str, dict]] = []
        self.groups: dict[str, str] = {}
        self.owners: dict[str, set] = {}
        self.deleted: list[tuple[str, str]] = []

    def __call__(self, op, params):
        self.log.append((op, params))
        if op in self.refuse:
            raise RuntimeError("HTTP 403 Forbidden: refused " + op)
        handler = getattr(self, "op_" + op, None)
        return handler(params) if handler else result({})

    def ops(self):
        return [op for op, _ in self.log]

    def op_list_users(self, p):
        return result({"value": [LAB_OWNER, LAB_MEMBER]})

    def op_create_user(self, p):
        return result({"id": SCRATCH_UID, "userPrincipalName": p["userPrincipalName"]})

    def op_create_group(self, p):
        self.groups[GROUP_ID] = p["displayName"]
        return result({"id": GROUP_ID})

    def op_create_team(self, p):
        self.groups[TEAM_ID] = p["displayName"]
        return result({"status": "success"})

    def op_clone_team(self, p):
        self.groups[CLONE_ID] = p["displayName"]
        return result({})

    def op_create_channel(self, p):
        return result({"id": CHANNEL_ID})

    def op_reply_messages(self, p):
        raise RuntimeError("HTTP 404 Not Found: message not found")

    def op_create_meeting(self, p):
        return result({"id": MEETING_ID})

    def op_send_chat(self, p):
        return result({"chatId": "chat-placeholder"})

    def op_get_group_owner(self, p):
        return result({"value": [{"id": u} for u in sorted(self.owners.get(p["group_id"], set()))]})

    def op_add_owner(self, p):
        self.owners.setdefault(p["group_id"], set()).add(p["user_id"])
        return result({})

    def op_remove_group_owner(self, p):
        self.owners.get(p["group_id"], set()).discard(p["owner_id"])
        return result({})

    def op_get_group_member(self, p):
        return result({"id": p["user_id"]})

    def op_execute_api_request(self, p):
        query = p.get("query") or {}
        if p["endpoint"] == "/groups":
            name = re.search(r"displayName eq '(.*)'", query["$filter"]).group(1)
            return result({"value": [{"id": gid, "displayName": n} for gid, n in self.groups.items()
                                     if n == name]})
        if p["endpoint"] == "/users" and query.get("$filter") == "bogus eq":
            raise RuntimeError("HTTP 400 Bad Request: invalid filter")
        if p["endpoint"].startswith("/teams/"):
            raise RuntimeError("HTTP 404 Not Found: no such team")
        if p["method"] == "POST":
            raise RuntimeError("HTTP 405 Method Not Allowed")
        return result({"id": "organization-placeholder"})

    def op_delete_user(self, p):
        self.deleted.append(("delete_user", p["id"]))
        return result({})

    def op_delete_group(self, p):
        self.deleted.append(("delete_group", p["group_id"]))
        return result({})

    def op_get_meeting(self, p):
        return self._meeting(p)

    def op_update_meeting(self, p):
        return self._meeting(p)

    def op_delete_meeting(self, p):
        if p["meeting_id"] == ZERO:
            raise RuntimeError("HTTP 404 Not Found: no such meeting")
        self.deleted.append(("delete_meeting", p["meeting_id"]))
        return result({})

    @staticmethod
    def _meeting(p):
        if p["meeting_id"] == ZERO:
            raise RuntimeError("HTTP 404 Not Found: no such meeting")
        return result({"id": p["meeting_id"]})


@pytest.fixture
def sweep_env(monkeypatch, tmp_path):
    monkeypatch.setattr(sw_mod, "OWNER_PREFIX", "owner-lab")
    monkeypatch.setattr(sw_mod, "MEMBER_PREFIX", "member-lab")
    clock = FakeTime()
    monkeypatch.setattr(sw_mod, "time", clock)
    root = tmp_path / "repo"
    (root / "mocks" / "ops").mkdir(parents=True)
    monkeypatch.setattr(sw_mod, "ROOT", root)
    return clock, root


def _run(graph, tmp_path, tag=TAG):
    scratch = tmp_path / "scratch"
    scratch.mkdir(parents=True, exist_ok=True)  # main() creates this; run() expects it
    res = sw_mod.run(FakeClient(graph), tag, scratch)
    return res, scratch


def _deleted_ids(graph):
    return [target for _, target in graph.deleted]


# ---------------------------------------------------------------------------
# run(): the lifecycle and its safety property
# ---------------------------------------------------------------------------

def test_full_run_deletes_exactly_what_it_created_and_never_a_lab_user(sweep_env, tmp_path):
    graph = LiveGraph()
    res, _ = _run(graph, tmp_path)
    created = {SCRATCH_UID, GROUP_ID, TEAM_ID, CLONE_ID, MEETING_ID}
    assert sorted(_deleted_ids(graph)) == sorted(created)
    assert len(graph.deleted) == len(created)  # each object removed once
    assert {LAB_OWNER["id"], LAB_MEMBER["id"]}.isdisjoint(_deleted_ids(graph))
    assert res["tag"] == TAG


def test_cleanup_runs_last_and_removes_the_team_before_its_owner(sweep_env, tmp_path):
    graph = LiveGraph()
    _run(graph, tmp_path)
    delete_positions = [i for i, (op, _) in enumerate(graph.log) if op.startswith("delete_")]
    first_cleanup = min(p for p in delete_positions if graph.log[p][0] == "delete_group")
    assert all(op != "create_team" for op, _ in graph.log[first_cleanup:])
    # dependency order: clone, team, then the scratch user, then the scratch group
    assert [t for _, t in graph.deleted if t != MEETING_ID] == [CLONE_ID, TEAM_ID, SCRATCH_UID, GROUP_ID]


def test_lab_owner_is_removed_only_after_it_is_listed_on_the_scratch_group(sweep_env, tmp_path):
    graph = LiveGraph()
    _run(graph, tmp_path)
    ops = graph.log
    add = next(i for i, (op, p) in enumerate(ops) if op == "add_owner" and p["user_id"] == LAB_OWNER["id"])
    remove = next(i for i, (op, p) in enumerate(ops) if op == "remove_group_owner")
    assert add < remove
    assert ops[remove][1] == {"group_id": GROUP_ID, "owner_id": LAB_OWNER["id"]}
    assert LAB_OWNER["id"] not in graph.owners[GROUP_ID]


def test_lab_member_is_added_read_and_removed_from_the_scratch_group_only(sweep_env, tmp_path):
    graph = LiveGraph()
    _run(graph, tmp_path)
    member_ops = [(op, p) for op, p in graph.log if p.get("user_id") == LAB_MEMBER["id"]]
    assert [op for op, _ in member_ops] == ["add_member", "get_group_member", "remove_group_member"]
    assert all(p["group_id"] == GROUP_ID for _, p in member_ops)


def test_archive_waits_before_unarchive_and_the_clone_is_cleaned_up(sweep_env, tmp_path):
    clock, _ = sweep_env
    graph = LiveGraph()
    _run(graph, tmp_path)
    assert 90 in clock.slept
    ops = graph.ops()
    assert ops.index("archive_team") < ops.index("unarchive_team") < ops.index("clone_team")
    assert CLONE_ID in _deleted_ids(graph)


def test_every_destructive_call_targets_an_object_this_run_created(sweep_env, tmp_path):
    graph = LiveGraph()
    _run(graph, tmp_path)
    created = {SCRATCH_UID, GROUP_ID, TEAM_ID, CLONE_ID, MEETING_ID}
    for op, params in graph.log:
        if op in ("delete_user", "delete_group", "delete_meeting", "remove_group_owner",
                  "remove_group_member"):
            target = params.get("id") or params.get("group_id") or params.get("meeting_id")
            assert target in created, (op, params)


def test_reply_to_an_unknown_message_is_recorded_as_an_expected_refusal(sweep_env, tmp_path):
    graph = LiveGraph()
    res, _ = _run(graph, tmp_path)
    row = res["ops"]["reply_messages"]
    assert row["status"] == "live-error"
    assert row["reason"].startswith("unknown message id; HTTP 404")
    replies = [p for op, p in graph.log if op == "reply_messages"]
    assert replies[0]["message_id"] == ZERO


def test_refused_meeting_create_falls_back_to_unknown_meeting_ids(sweep_env, tmp_path):
    graph = LiveGraph(refuse=("create_meeting",))
    res, _ = _run(graph, tmp_path)
    for op in ("get_meeting", "update_meeting", "delete_meeting"):
        assert res["ops"][op]["status"] == "live-error"
        assert res["ops"][op]["reason"].startswith("unknown meeting id (create refused)")
    meeting_calls = [p for op, p in graph.log if op in ("get_meeting", "update_meeting", "delete_meeting")]
    assert {p["meeting_id"] for p in meeting_calls} == {ZERO}
    assert all(t != MEETING_ID for _, t in graph.deleted)  # no meeting was created, none deleted


def test_refused_scratch_user_marks_dependent_ops_unreachable_and_deletes_no_user(sweep_env, tmp_path):
    graph = LiveGraph(refuse=("create_user",))
    res, _ = _run(graph, tmp_path)
    assert res["ops"]["delete_user"]["status"] == "unreachable"
    assert res["ops"]["update_user"]["status"] == "unreachable"
    assert res["ops"]["list_users"]["status"] == "pass"  # a pass is never downgraded
    assert "delete_user" not in graph.ops()
    # the team is then owned by the lab owner, and the run still removes what it did create
    assert [p for op, p in graph.log if op == "create_team"][0]["user_id"] == LAB_OWNER["id"]
    assert set(_deleted_ids(graph)) == {GROUP_ID, TEAM_ID, CLONE_ID, MEETING_ID}


def test_refused_group_create_marks_group_ops_unreachable_and_skips_group_calls(sweep_env, tmp_path):
    graph = LiveGraph(refuse=("create_group",))
    res, _ = _run(graph, tmp_path)
    for op in ("add_owner", "add_member", "remove_group_owner", "remove_group_member"):
        assert res["ops"][op]["status"] == "unreachable", op
    assert "add_owner" not in graph.ops() and "add_member" not in graph.ops()
    # the team and clone (owned by the scratch user) are still created and removed
    assert set(_deleted_ids(graph)) == {CLONE_ID, TEAM_ID, SCRATCH_UID, MEETING_ID}


def test_refused_team_create_marks_team_channel_and_archive_ops_unreachable(sweep_env, tmp_path):
    graph = LiveGraph(refuse=("create_team",))
    res, _ = _run(graph, tmp_path)
    for op in ("get_team", "update_team", "create_channel", "get_channel", "send_message",
               "archive_team", "unarchive_team", "clone_team"):
        assert res["ops"][op]["status"] == "unreachable", op
    assert "archive_team" not in graph.ops() and "clone_team" not in graph.ops()
    assert CLONE_ID not in _deleted_ids(graph)


def test_chat_steps_are_unreachable_without_lab_users_or_a_chat_id(sweep_env, tmp_path, monkeypatch):
    monkeypatch.setattr(sw_mod, "OWNER_PREFIX", None)  # no lab user matches: the chat steps are skipped
    graph = LiveGraph()
    res, _ = _run(graph, tmp_path)
    for op in ("send_chat", "get_chat_messages", "get_users_all_messages"):
        assert res["ops"][op]["status"] == "unreachable", op
    assert "send_chat" not in graph.ops()


def test_a_chat_without_a_chat_id_leaves_the_follow_up_unreachable(sweep_env, tmp_path):
    graph = LiveGraph()
    graph.op_send_chat = lambda p: result({})
    res, _ = _run(graph, tmp_path)
    assert res["ops"]["send_chat"]["status"] == "pass"
    assert res["ops"]["get_chat_messages"]["status"] == "unreachable"
    assert "get_chat_messages" not in graph.ops()


def test_run_aborts_when_the_tenant_reports_no_user_domain(sweep_env, tmp_path):
    graph = LiveGraph()
    graph.op_list_users = lambda p: result({"value": []})
    with pytest.raises(SystemExit, match="no domain found from list_users"):
        _run(graph, tmp_path)


def test_outcome_is_written_as_sweep_json_beside_the_scratch_dir(sweep_env, tmp_path):
    _, scratch = _run(LiveGraph(), tmp_path)
    saved = json.loads((scratch / f"sweep-{TAG}.json").read_text(encoding="utf-8"))
    assert saved["tag"] == TAG
    assert saved["ops"]["create_user"]["status"] == "pass"
    assert "passed" in saved and "raw" in saved


# ---------------------------------------------------------------------------
# Sweep: outcome bookkeeping
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("error,expected", [
    ("HTTP 404 Not Found for " + SCRATCH_UID, "HTTP 404: HTTP 404 Not Found for <guid>"),
    ("status 409 conflict on owner@tenant.invalid", "HTTP 409: status 409 conflict on <upn>"),
    ("plain failure with no code", "plain failure with no code"),
])
def test_error_reason_is_cleaned_of_ids_and_carries_the_http_code(error, expected):
    def boom(op, params):
        raise RuntimeError(error)

    sweep = sw_mod.Sweep(FakeClient(boom), TAG)
    assert sweep.call("get_users", {}) is None
    assert sweep.ops["get_users"]["status"] == "live-error"
    assert sweep.ops["get_users"]["reason"] == expected


def test_a_note_is_prefixed_onto_the_error_reason_and_the_reason_is_capped():
    def boom(op, params):
        raise RuntimeError("HTTP 500 " + "x" * 400)

    sweep = sw_mod.Sweep(FakeClient(boom), TAG)
    sweep.call("get_users", {}, note="expected")
    reason = sweep.ops["get_users"]["reason"]
    assert reason.startswith("expected; HTTP 500: ")
    assert len(reason) <= 300


def test_an_unsuccessful_result_is_a_live_error_with_its_message():
    sweep = sw_mod.Sweep(FakeClient(lambda op, params: result(None, ok=False,
                                                              message="denied for " + SCRATCH_UID)), TAG)
    assert sweep.call("get_team", {}) is None
    assert sweep.ops["get_team"]["status"] == "live-error"
    assert sweep.ops["get_team"]["reason"] == "denied for <guid>"


@pytest.mark.parametrize("statuses,final", [
    (["live-error", "pass"], "pass"),
    (["pass", "live-error"], "pass"),
    (["pass", "unreachable"], "pass"),
    (["unreachable", "live-error"], "live-error"),
    (["not-run", "unreachable"], "unreachable"),
])
def test_a_better_status_replaces_a_worse_one_and_never_the_reverse(statuses, final):
    sweep = sw_mod.Sweep(FakeClient(), TAG)
    for status in statuses:
        if status == "pass":
            sweep._note("op_x", "pass", "Success", {})
        else:
            sweep._note("op_x", status, "why")
    assert sweep.ops["op_x"]["status"] == final


def test_poll_returns_the_first_truthy_answer_and_gives_up_after_its_tries(monkeypatch):
    clock = FakeTime()
    monkeypatch.setattr(sw_mod, "time", clock)
    sweep = sw_mod.Sweep(FakeClient(), TAG)

    answers = iter([None, "", "found"])
    assert sweep.poll(lambda: next(answers), tries=5, delay=2.0) == "found"

    calls = []
    assert sweep.poll(lambda: calls.append(1) or None, tries=3, delay=1.0) is None
    assert len(calls) == 3


@pytest.mark.parametrize("data,expected", [
    ({"value": [{"id": "a"}]}, [{"id": "a"}]),
    ({"id": "solo"}, [{"id": "solo"}]),
    ({"value": {"not": "a list"}}, [{"value": {"not": "a list"}}]),
    ([{"id": "b"}], [{"id": "b"}]),
    ("scalar", []),
    (None, []),
])
def test_value_unwraps_graph_collections_and_tolerates_other_shapes(data, expected):
    assert sw_mod.Sweep._value(data) == expected


@pytest.mark.parametrize("raw,expected", [
    ("user " + LAB_OWNER["id"] + " and bob@tenant.invalid", "user <guid> and <upn>"),
    ("nothing to hide", "nothing to hide"),
])
def test_clean_redacts_guids_and_mail_addresses(raw, expected):
    assert sw_mod._clean(raw) == expected


def test_picker_labels_are_replaced_with_synthetic_values_per_kind():
    users = sw_mod._scrub_picker(["Person Delta [id]", "Other"], "list_user_options")
    assert users == ["Synthetic user 1 [00000000-0000-0000-0000-000000000001]",
                     "Synthetic user 2 [00000000-0000-0000-0000-000000000002]"]
    channels = sw_mod._scrub_picker(["General [19:x]"], "list_channel_options")
    assert channels == ["Synthetic channel 1 [19:synthetic-1@thread.tacv2]"]
    teams = sw_mod._scrub_picker(["Ops [id]"], "list_team_options")
    assert teams[0].startswith("Synthetic team 1 [")
    groups = sw_mod._scrub_picker(["Grp"], "list_group_options")
    assert groups[0].startswith("Synthetic group 1 [")
    other = sw_mod._scrub_picker(["x"], "list_other")
    assert other[0].startswith("Synthetic option 1 [")


# ---------------------------------------------------------------------------
# write_mocks and the finalise path
# ---------------------------------------------------------------------------

def test_write_mocks_sanitises_only_ops_that_have_a_synthetic_mock(sweep_env):
    _, root = sweep_env
    ops_dir = root / "mocks" / "ops"
    (ops_dir / "list_users.json").write_text(json.dumps({"value": [{"id": "old"}]}), encoding="utf-8")
    (ops_dir / "get_users.json").write_text(json.dumps({"_meta": {"provenance": "live-captured"},
                                                        "id": "keep"}), encoding="utf-8")
    passed = {
        "list_users": {"value": [{"id": LAB_OWNER["id"], "userPrincipalName": "owner-lab@tenant.invalid",
                                  "displayName": "Person Gamma"}]},
        "get_users": {"id": LAB_MEMBER["id"]},          # already live-captured: untouched
        "get_groups": {"id": GROUP_ID},                  # no mock file: skipped
        "get_team": None,                                 # nothing to write
    }
    (ops_dir / "get_team.json").write_text(json.dumps({"id": "synthetic"}), encoding="utf-8")
    written = sw_mod.write_mocks(passed)
    assert written == ["list_users"]
    body = json.loads((ops_dir / "list_users.json").read_text(encoding="utf-8"))
    assert body["_meta"] == {"op": "list_users", "provenance": "live-captured", "sanitised": True}
    dumped = json.dumps(body)
    assert LAB_OWNER["id"] not in dumped and "owner-lab" not in dumped and "Person Gamma" not in dumped
    assert json.loads((ops_dir / "get_users.json").read_text(encoding="utf-8"))["id"] == "keep"


def test_write_mocks_keeps_graph_collections_as_objects_not_picker_labels(sweep_env):
    # Regression: _scrub_picker was applied to every list_* op, so list_users came out as
    # "Synthetic option N [...]" strings instead of user objects. Only the picker ops are scrubbed.
    _, root = sweep_env
    ops_dir = root / "mocks" / "ops"
    (ops_dir / "list_users.json").write_text(json.dumps({"value": []}), encoding="utf-8")
    written = sw_mod.write_mocks({"list_users": {"value": [
        {"id": LAB_OWNER["id"], "displayName": "Person Gamma"}]}})
    assert written == ["list_users"]
    value = json.loads((ops_dir / "list_users.json").read_text(encoding="utf-8"))["value"]
    assert isinstance(value[0], dict)
    assert value[0]["id"] == "00000000-0000-0000-0000-000000000001"
    assert value[0]["displayName"] == "Synthetic displayName 1"


def test_from_json_finalises_outputs_without_touching_the_box(sweep_env, tmp_path, monkeypatch, capsys):
    _, root = sweep_env
    (root / "info.json").write_text(json.dumps({"operations": [
        {"operation": "list_users"}, {"operation": "list_user_options"}, {"operation": "get_groups"}]}),
        encoding="utf-8")
    (root / "mocks" / "ops" / "list_user_options.json").write_text(json.dumps({"value": []}), encoding="utf-8")
    saved = {"tag": "from-saved", "ops": {"list_user_options": {"op": "list_user_options", "version": "4.0.3",
                                                                "status": "pass", "ref": "from-saved",
                                                                "reason": "Success"}},
             "raw": [], "passed": {"list_user_options": [{"displayName": "Person Delta [" + LAB_OWNER["id"] + "]"}]}}
    sweep_json = tmp_path / "sweep-from-saved.json"
    sweep_json.write_text(json.dumps(saved), encoding="utf-8")
    scratch = tmp_path / "out"
    monkeypatch.setattr(sys, "argv", ["live_sweep.py", "--scratch", str(scratch),
                                      "--from-json", str(sweep_json)])
    install_registry(monkeypatch, FakeClient())  # must not be used on this path
    sw_mod.main()

    record = json.loads((scratch / "live-record-microsoft-teams.json").read_text(encoding="utf-8"))
    rows = {row["op"]: row for row in record["rows"]}
    assert rows["list_user_options"]["status"] == "pass"
    assert rows["list_users"]["status"] == "not-run"
    assert rows["get_groups"]["reason"] == "not reached"
    assert record["mocks_written"] == ["list_user_options"]
    mock = json.loads((root / "mocks" / "ops" / "list_user_options.json").read_text(encoding="utf-8"))
    assert mock["value"] == ["Synthetic user 1 [00000000-0000-0000-0000-000000000001]"]
    summary = json.loads(capsys.readouterr().out)
    assert summary["tag"] == "from-saved" and summary["counts"] == {"pass": 1, "not-run": 2}


def test_no_mocks_flag_keeps_the_repo_mock_directory_unchanged(sweep_env, tmp_path, monkeypatch):
    _, root = sweep_env
    (root / "info.json").write_text(json.dumps({"operations": [{"operation": "list_users"}]}), encoding="utf-8")
    (root / "mocks" / "ops" / "list_users.json").write_text(json.dumps({"value": []}), encoding="utf-8")
    saved = {"tag": "nomock", "ops": {}, "raw": [], "passed": {"list_users": {"value": []}}}
    sweep_json = tmp_path / "sweep.json"
    sweep_json.write_text(json.dumps(saved), encoding="utf-8")
    monkeypatch.setattr(sys, "argv", ["live_sweep.py", "--scratch", str(tmp_path / "o"),
                                      "--from-json", str(sweep_json), "--no-mocks"])
    sw_mod.main()
    assert json.loads((root / "mocks" / "ops" / "list_users.json").read_text(encoding="utf-8")) == {"value": []}


def test_main_without_an_instance_or_saved_json_is_refused(monkeypatch, tmp_path):
    monkeypatch.delenv("PYFSR_INSTANCE", raising=False)
    monkeypatch.setattr(sys, "argv", ["live_sweep.py", "--scratch", str(tmp_path)])
    with pytest.raises(SystemExit) as err:
        sw_mod.main()
    assert err.value.code == 2


def test_main_live_path_runs_the_sweep_and_records_it(sweep_env, tmp_path, monkeypatch, capsys):
    _, root = sweep_env
    (root / "info.json").write_text(json.dumps({"operations": [{"operation": "create_user"}]}), encoding="utf-8")
    graph = LiveGraph()
    asked = install_registry(monkeypatch, FakeClient(graph))
    scratch = tmp_path / "live"
    monkeypatch.setattr(sys, "argv", ["live_sweep.py", "--scratch", str(scratch), "--instance", "lab-box",
                                      "--tag", TAG])
    sw_mod.main()
    assert asked == ["lab-box"]
    assert (scratch / f"sweep-{TAG}.json").exists()
    record = json.loads((scratch / "live-record-microsoft-teams.json").read_text(encoding="utf-8"))
    assert record["rows"] == [{"op": "create_user", "version": "4.0.3", "status": "pass", "ref": TAG,
                               "reason": "Success"}]
    assert json.loads(capsys.readouterr().out)["total"] == 1
