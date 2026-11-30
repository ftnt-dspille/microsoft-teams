"""Offline tests for tools/live_branches.py: the child-prompt answering decision logic (title match,
baseline by id, answer shapes), the run outcome rows, the timeout, and main()'s branch selection.
The playbook engine is a fake that creates child prompts on trigger and finishes once they are all
answered. Time is replaced, so no test waits."""
from __future__ import annotations

import json
import sys
from types import SimpleNamespace

import pytest

from tools_helpers import install_registry, load

lb = load("tools/live_branches.py", "tools_live_branches")

SOC_UUID = "uuid-soc"
NOC_UUID = "uuid-noc"
PROMPT_OPTIONS = {
    "Approve containment of the incident?": ["Approve", "Reject"],
    "Shift handoff note": None,
    "Escalate to the next shift?": None,
}


def _item(item_id, title, options=None):
    mapping = SimpleNamespace(options=[{"option": o} for o in options]) if options else None
    return SimpleNamespace(id=item_id, title=title, input=SimpleNamespace(schema_=SimpleNamespace(title=title)),
                           response_mapping=mapping)


class FakeTime:
    """Replaces the time module inside live_branches. time() advances by ``step`` on each call."""

    def __init__(self, step=1.0):
        self.now = 0.0
        self.step = step
        self.slept: list[float] = []

    def time(self):
        self.now += self.step
        return self.now

    def sleep(self, seconds):
        self.slept.append(seconds)


class FakeBranchClient:
    """Pending prompts from earlier runs (baseline) plus the child prompts a trigger creates."""

    def __init__(self, prompts, pre_existing=(), status_after=None, trigger_error=None, summary=None,
                 playbooks=None, expect=None):
        self.prompts = list(prompts)  # titles a trigger will raise, in order
        self.expect = len(self.prompts) if expect is None else expect  # answers that finish the run
        self.pending = [_item(i + 1, t, PROMPT_OPTIONS.get(t)) for i, t in enumerate(pre_existing)]
        self.next_id = 100
        self.answers: list[dict] = []
        self.triggers: list[tuple] = []
        self.status_after = status_after  # status string forced after the expected prompts are answered
        self.trigger_error = trigger_error
        self.summary = summary or SimpleNamespace(pk=77, steps=[SimpleNamespace(name="step one")])
        self.playbooks_found = playbooks if playbooks is not None else [{"uuid": SOC_UUID}]
        self.manual_input = SimpleNamespace(list=self._list, answer=self._answer)
        self.playbooks = SimpleNamespace(list=self._pb_list, trigger=self._trigger, status=self._status,
                                         wait_for_task=self._wait)
        self._answered = 0

    def _list(self, typed=None, ordering=None, limit=None):
        return sorted(self.pending, key=lambda i: i.id, reverse=True)[:limit]

    def _answer(self, value, input_id=None, option=None, inputs=None):
        self.answers.append({"value": value, "input_id": input_id, "option": option, "inputs": inputs})
        self.pending = [i for i in self.pending if i.id != input_id]
        self._answered += 1

    def _pb_list(self, name=None):
        return self.playbooks_found

    def _trigger(self, uuid, env=None):
        self.triggers.append((uuid, env))
        if self.trigger_error:
            raise self.trigger_error
        for title in self.prompts:
            self.pending.append(_item(self.next_id, title, PROMPT_OPTIONS.get(title)))
            self.next_id += 1
        return SimpleNamespace(task_id=["task-1"])

    def _status(self, task_id):
        if self.status_after:
            return self.status_after
        return "finished" if self._answered >= self.expect else "running"

    def _wait(self, task_id, timeout=None, steps=None):
        return self.summary


@pytest.fixture
def clock(monkeypatch):
    fake = FakeTime()
    monkeypatch.setattr(lb, "time", fake)
    return fake


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("item,expected", [
    (_item(1, "Shift handoff note"), "Shift handoff note"),
    (SimpleNamespace(id=2, title="fallback", input={"schema_": {"title": "From dict"}}, response_mapping=None),
     "From dict"),
    (SimpleNamespace(id=3, title="fallback", input={"schema": {"title": "Legacy key"}}, response_mapping=None),
     "Legacy key"),
    (SimpleNamespace(id=4, title="Only the item title", input={}, response_mapping=None),
     "Only the item title"),
])
def test_prompt_title_reads_the_schema_title_then_falls_back(item, expected):
    assert lb._prompt_title(item) == expected


def test_answer_with_a_dict_spec_sends_option_and_inputs(clock):
    client = FakeBranchClient([])
    handled: set = set()
    item = _item(9, "Approve containment of the incident?", ["Approve", "Reject"])
    lb._answer(client, item, {"option": "Reject", "inputs": {"reason": "scratch reject"}}, handled)
    assert client.answers == [{"value": None, "input_id": 9, "option": "Reject",
                               "inputs": {"reason": "scratch reject"}}]
    assert handled == {9}


def test_answer_with_a_string_that_is_an_option_selects_it(clock):
    client = FakeBranchClient([])
    lb._answer(client, _item(4, "Approve containment of the incident?", ["Approve", "Reject"]),
               "Approve", set())
    assert client.answers[0]["option"] == "Approve"
    assert client.answers[0]["value"] is None


def test_answer_with_free_text_sends_it_as_the_value(clock):
    client = FakeBranchClient([])
    lb._answer(client, _item(5, "Shift handoff note"), "scratch handoff", set())
    assert client.answers[0]["value"] == "scratch handoff"
    assert client.answers[0]["option"] == 0


def test_answer_with_a_bool_sends_it_as_the_value(clock):
    client = FakeBranchClient([])
    lb._answer(client, _item(6, "Escalate to the next shift?"), False, set())
    assert client.answers[0]["value"] is False and client.answers[0]["option"] == 0


# ---------------------------------------------------------------------------
# _run: the decision logic
# ---------------------------------------------------------------------------

def test_run_answers_only_child_prompts_created_after_it_started(clock):
    answers = {
        "Approve containment of the incident?": {"option": "Reject", "inputs": {"reason": "r"}},
        "Shift handoff note": "handoff",
        "Escalate to the next shift?": False,
    }
    client = FakeBranchClient(list(answers), pre_existing=["Shift handoff note"])
    out: list = []
    row = lb._run(client, "soc-reject", SOC_UUID, {"incident_ref": "X"}, answers, out)

    assert row["status"] == "pass" and row["pk"] == "77" and row["steps"] == ["step one"]
    assert out == [row]
    answered_ids = [a["input_id"] for a in client.answers]
    assert 1 not in answered_ids  # the pre-existing prompt (id 1, created before the run) is left alone
    assert sorted(answered_ids) == [100, 101, 102]
    assert client.triggers == [(SOC_UUID, {"incident_ref": "X"})]


def test_run_ignores_prompts_whose_title_is_not_scripted(clock):
    answers = {"Shift handoff note": "handoff"}
    client = FakeBranchClient(["Shift handoff note", "Something unscripted"], expect=1)
    row = lb._run(client, "partial", SOC_UUID, {}, answers, [])
    assert [a["value"] for a in client.answers] == ["handoff"]
    assert row["status"] == "pass"
    assert any(i.title == "Something unscripted" for i in client.pending)


def test_run_reports_a_failed_playbook_run_without_raising(clock):
    client = FakeBranchClient(["Shift handoff note"], status_after="failed")
    row = lb._run(client, "bad", SOC_UUID, {}, {"Shift handoff note": "x"}, [])
    assert row["status"] == "failed"
    assert row["pk"] == "77"  # the summary is still read for the record


def test_run_turns_a_trigger_exception_into_a_failure_row(clock):
    client = FakeBranchClient([], trigger_error=RuntimeError("HTTP 500 trigger rejected"))
    row = lb._run(client, "boom", SOC_UUID, {}, {}, [])
    assert row["status"] == "fail" and row["pk"] is None
    assert row["failure"] == "HTTP 500 trigger rejected"


def test_run_times_out_when_the_run_never_leaves_its_running_state(monkeypatch):
    clock = FakeTime(step=10.0)
    monkeypatch.setattr(lb, "time", clock)
    client = FakeBranchClient([], status_after="running")
    row = lb._run(client, "slow", SOC_UUID, {}, {}, [], timeout=50)
    assert row["status"] == "fail"
    assert row["failure"] == "run still running after 50s"
    assert len(clock.slept) >= 1  # it polled until the budget ran out


def test_run_takes_the_first_task_id_when_several_come_back(clock):
    client = FakeBranchClient([])
    client.playbooks.trigger = lambda uuid, env=None: SimpleNamespace(task_id=["task-a", "task-b"])
    seen = []
    client.playbooks.status = lambda task_id: (seen.append(task_id) or "finished")
    lb._run(client, "multi", SOC_UUID, {}, {}, [])
    assert seen == ["task-a"]


def test_run_sleeps_between_status_checks_when_the_run_is_not_finished_yet(monkeypatch):
    clock = FakeTime(step=0.0)
    monkeypatch.setattr(lb, "time", clock)
    client = FakeBranchClient(["Shift handoff note"])
    statuses = iter(["running", "running", "finished"])
    client.playbooks.status = lambda task_id: next(statuses)
    row = lb._run(client, "poll", SOC_UUID, {}, {"Shift handoff note": "x"}, [])
    assert row["status"] == "pass"
    assert clock.slept == [3, 3]


# ---------------------------------------------------------------------------
# main(): branch selection and outputs
# ---------------------------------------------------------------------------

@pytest.fixture
def seed_file(tmp_path, monkeypatch):
    seed = tmp_path / "scratch" / "seed.json"
    seed.parent.mkdir(parents=True)
    seed.write_text(json.dumps({"team_name": "Scratch Team", "owner_upn": "owner-lab@tenant.invalid"}),
                    encoding="utf-8")
    monkeypatch.setattr(lb, "SEED", seed)
    monkeypatch.setattr(lb, "time", FakeTime())
    return seed


def test_main_requires_an_instance(monkeypatch, tmp_path, seed_file):
    monkeypatch.delenv("PYFSR_INSTANCE", raising=False)
    monkeypatch.setattr(sys, "argv", ["live_branches.py", "--scratch", str(tmp_path / "out")])
    with pytest.raises(SystemExit) as err:
        lb.main()
    assert err.value.code == 2


def test_main_refuses_when_a_branch_playbook_is_not_on_the_box(monkeypatch, tmp_path, seed_file):
    client = FakeBranchClient([], playbooks=[])
    install_registry(monkeypatch, client)
    monkeypatch.setattr(sys, "argv", ["live_branches.py", "--scratch", str(tmp_path / "out"),
                                      "--instance", "lab-box"])
    with pytest.raises(SystemExit, match="playbook not on box"):
        lb.main()
    assert client.triggers == []


def test_main_runs_only_the_selected_branch_and_writes_its_record(monkeypatch, tmp_path, seed_file, capsys):
    prompts = ["Approve containment of the incident?", "Shift handoff note", "Escalate to the next shift?"]
    client = FakeBranchClient(prompts)
    install_registry(monkeypatch, client)
    scratch = tmp_path / "out"
    monkeypatch.setattr(sys, "argv", ["live_branches.py", "--scratch", str(scratch), "--instance", "lab-box",
                                      "--only", "soc-reject"])
    lb.main()

    assert [t[0] for t in client.triggers] == [SOC_UUID]
    assert client.triggers[0][1] == {"incident_ref": "FSR-LIVE-SOC"}
    by_title = {a["input_id"]: a for a in client.answers}
    reject = by_title[100]
    assert reject["option"] == "Reject" and reject["inputs"] == {"reason": "scratch reject"}
    assert by_title[101]["value"] == "scratch handoff"
    assert by_title[102]["value"] is False

    records = list(scratch.glob("branches-*.json"))
    assert len(records) == 1
    rows = json.loads(records[0].read_text(encoding="utf-8"))
    assert [r["branch"] for r in rows] == ["soc-reject"]
    assert rows[0]["status"] == "pass"
    assert json.loads(capsys.readouterr().out.splitlines()[-1]) == {"total": 1, "pass": 1}


def test_main_with_no_filter_runs_every_scripted_branch_against_its_playbook(monkeypatch, tmp_path, seed_file):
    client = FakeBranchClient([], playbooks=[{"uuid": "u"}])
    install_registry(monkeypatch, client)
    monkeypatch.setattr(sys, "argv", ["live_branches.py", "--scratch", str(tmp_path / "out"),
                                      "--instance", "lab-box"])
    lb.main()
    # 4 SOC and 3 NOC branches; each trigger uses the uuid found for its playbook name
    assert len(client.triggers) == 7
    soc = [env["incident_ref"] for _, env in client.triggers if "incident_ref" in env]
    noc = [env["change_ref"] for _, env in client.triggers if "change_ref" in env]
    assert soc == ["FSR-LIVE-SOC"] * 4
    assert noc == ["FSR-LIVE-CHG"] * 3
