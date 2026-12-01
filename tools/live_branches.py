"""Live branch runs for the Teams Forms playbooks on the current version.

Hook for the SOC and NOC Forms branches. pyfsr run_and_wait answers only the prompts listed
under the parent run, so these branches stall on the child workflow prompts (Describe the
action taken, Shift handoff note, Team to notify). This script polls the global pending list
and answers those child prompts by title, restricted to prompts created after the run started.
live.yaml lists these branches as not live-testable. Run it through make:

    make live-branches INSTANCE=<alias> LIVE_ENV=<envrun file> [BRANCHES=soc-reject,...]

The scratch team name and the owner UPN come from scratch/seed.json (make seed). Output goes to
SWEEP_SCRATCH only; it does not write the tracked record docs/live-record.json.
"""
from __future__ import annotations

import argparse
import json
import os
import pathlib
import secrets
import time
import warnings

warnings.filterwarnings("ignore")

CONNECTOR = "microsoft-teams-v2"
CONFIG = "M365 Lab"
ROOT = pathlib.Path(__file__).resolve().parent.parent
VERSION = json.loads((ROOT / "info.json").read_text())["version"]
SEED = ROOT / "scratch" / "seed.json"
COLLECTION = "Sample - Microsoft Teams v2 - 4.1.0"
SOC = "SOC Containment and Handoff"
NOC = "NOC Change and Outage"


def _call(client, op, params):
    return client.connectors.execute(CONNECTOR, op, version=VERSION, config=CONFIG, params=params)


TERMINAL = {"finished", "failed", "error", "cancelled", "aborted"}


def _prompt_title(item) -> str | None:
    """The prompt's schema title: input.schema_.title (typed ManualInputForm or a raw dict)."""
    inp = item.input
    schema = getattr(inp, "schema_", None)
    if schema is None and isinstance(inp, dict):
        schema = inp.get("schema_") or inp.get("schema")
    title = getattr(schema, "title", None)
    if title is None and isinstance(schema, dict):
        title = schema.get("title")
    return title or item.title


def _answer(client, item, spec, handled: set) -> None:
    """Answer one pending prompt of a run by its id (child prompts share the run's task id)."""
    options = [o.get("option") or o.get("display") for o in
               ((item.response_mapping.options if item.response_mapping else None) or [])]
    if isinstance(spec, dict):
        client.manual_input.answer(None, input_id=item.id, option=spec.get("option", 0),
                                   inputs=spec.get("inputs"))
    elif isinstance(spec, str) and spec in options:
        client.manual_input.answer(None, input_id=item.id, option=spec)
    else:
        client.manual_input.answer(spec, input_id=item.id, option=0)
    handled.add(item.id)


def _run(client, name_for_log, uuid, env, answers, out, timeout: float = 420):
    """Trigger one branch and answer its prompts as they appear.

    Child playbook prompts (workflow_reference) are not listed under the parent's task id,
    so prompts are taken from the global pending list, restricted to ids created after this
    run started (ids increase) and to titles scripted for this branch.
    """
    row = {"branch": name_for_log, "pk": None, "status": "fail", "steps": [], "failure": None}
    try:
        newest = client.manual_input.list(ordering="-id", limit=1)
        baseline = max((int(r.id) for r in newest), default=0)
        trig = client.playbooks.trigger(uuid, env=env)
        task_id = trig.task_id
        task_id = task_id[0] if isinstance(task_id, list) else task_id
        handled: set = set()
        status = None
        t0 = time.time()
        while time.time() - t0 < timeout:
            for item in client.manual_input.list(ordering="-id", limit=100):
                if int(item.id) <= baseline or item.id in handled:
                    continue
                title = _prompt_title(item)
                if title in answers:
                    _answer(client, item, answers[title], handled)
            status = str(client.playbooks.status(task_id))
            if status in TERMINAL:
                break
            time.sleep(3)
        if status not in TERMINAL:
            raise TimeoutError(f"run still {status} after {timeout:.0f}s")
        summary = client.playbooks.wait_for_task(task_id, timeout=60, steps=True)
        pk = getattr(summary, "pk", None)
        steps = [getattr(s, "name", None) or str(s) for s in (getattr(summary, "steps", None) or [])]
        ok = status == "finished"
        row.update(pk=str(pk) if pk is not None else None,
                   status="pass" if ok else status, steps=steps)
    except Exception as err:  # keep going; report the failure
        row["failure"] = str(err)[:300]
    out.append(row)
    print(f"{name_for_log}: {row['status']} pk={row['pk']}", flush=True)
    return row


def main() -> None:
    from pyfsr.instances import InstanceRegistry

    ap = argparse.ArgumentParser()
    ap.add_argument("--scratch", required=True)
    ap.add_argument("--instance", default=os.environ.get("PYFSR_INSTANCE", ""),
                    help="pyfsr instance alias (default: PYFSR_INSTANCE)")
    ap.add_argument("--only", default="", help="comma-separated branch names (default: all SOC and NOC)")
    args = ap.parse_args()
    if not args.instance:
        ap.error("needs --instance or PYFSR_INSTANCE (no default box)")
    only = {b.strip() for b in args.only.split(",") if b.strip()}
    seed = json.loads(SEED.read_text(encoding="utf-8"))
    team_name, assignee = seed["team_name"], seed["owner_upn"]
    scratch = pathlib.Path(args.scratch)
    scratch.mkdir(parents=True, exist_ok=True)
    tag = secrets.token_hex(3)
    client = InstanceRegistry.load().client(args.instance)

    uuids = {}
    for name in (SOC, NOC):
        found = client.playbooks.list(name=name)
        if not found:
            raise SystemExit("playbook not on box: " + name)
        uuids[name] = found[0]["uuid"]

    out: list[dict] = []
    soc_env = {"incident_ref": "FSR-LIVE-SOC"}
    soc_cases = {
        "soc-reject": {"Approve containment of the incident?":
                       {"option": "Reject", "inputs": {"reason": "scratch reject"}},
                       "Shift handoff note": "scratch handoff",
                       "Escalate to the next shift?": False},
        "soc-phishing-high-escalate": {"Approve containment of the incident?":
                                       {"option": "Approve", "inputs": {"reason": "scratch"}},
                                       "Phishing verdict for the reported message": "Phishing",
                                       "Describe the action taken": "scratch action",
                                       "Severity and assignee":
                                       {"option": "Save", "inputs": {"severity": "High",
                                                                     "assignee": assignee}},
                                       "Escalation team": {"option": "Save",
                                                           "inputs": {"team_name": team_name}},
                                       "Shift handoff note": "scratch handoff",
                                       "Escalate to the next shift?": True},
        "soc-benign-low": {"Approve containment of the incident?":
                           {"option": "Approve", "inputs": {"reason": "scratch"}},
                           "Phishing verdict for the reported message": "Benign",
                           "Severity and assignee":
                           {"option": "Save", "inputs": {"severity": "Low", "assignee": assignee}},
                           "Shift handoff note": "scratch handoff",
                           "Escalate to the next shift?": False},
        "soc-unsure-critical": {"Approve containment of the incident?":
                                {"option": "Approve", "inputs": {"reason": "scratch"}},
                                "Phishing verdict for the reported message": "Unsure",
                                "Severity and assignee":
                                {"option": "Save", "inputs": {"severity": "Critical",
                                                              "assignee": assignee}},
                                "Escalation team": {"option": "Save",
                                                    "inputs": {"team_name": team_name}},
                                "Shift handoff note": "scratch handoff",
                                "Escalate to the next shift?": False},
    }
    for branch, answers in soc_cases.items():
        if only and branch not in only:
            continue
        _run(client, branch, uuids[SOC], soc_env, answers, out)

    noc_env = {"change_ref": "FSR-LIVE-CHG"}
    window = "2031-01-01T10:00:00Z"
    noc_cases = {
        "noc-reject": {"Maintenance window start": window,
                       "Approve the change in this maintenance window?":
                       {"option": "Reject", "inputs": {"reason": "scratch reject"}}},
        "noc-impact-accept": {"Maintenance window start": window,
                              "Approve the change in this maintenance window?":
                              {"option": "Approve", "inputs": {"reason": "scratch"}},
                              "Acknowledge the outage": "Acknowledge",
                              "ETA for restoration": window,
                              "Customer-facing impact?": True,
                              "Team to notify": {"option": "Save", "inputs": {"team_name": team_name}},
                              "On-call escalation": "Accept",
                              "Minutes to acknowledge": 15},
        "noc-no-impact-decline": {"Maintenance window start": window,
                                  "Approve the change in this maintenance window?":
                                  {"option": "Approve", "inputs": {"reason": "scratch"}},
                                  "Acknowledge the outage": "Acknowledge",
                                  "ETA for restoration": window,
                                  "Customer-facing impact?": False,
                                  "On-call escalation": "Decline",
                                  "Why are you declining?": "scratch decline"},
    }
    for branch, answers in noc_cases.items():
        if only and branch not in only:
            continue
        _run(client, branch, uuids[NOC], noc_env, answers, out)

    (scratch / f"branches-{tag}.json").write_text(json.dumps(out, indent=2, default=str))
    print(json.dumps({"total": len(out), "pass": sum(r["status"] == "pass" for r in out)}))


if __name__ == "__main__":
    main()
