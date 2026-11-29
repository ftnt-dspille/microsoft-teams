"""Live branch runs for the Teams Forms playbooks on the current version.

Runs every branch of the three playbooks in playbooks/playbooks.yaml through
pyfsr run_and_wait, auto-answering each manual input by its prompt title (or the
child's question title). The scratch team used by Team Lookup and Notify Team is
created in the run and deleted at the end.

    envrun <env-file> -- python tools/live_branches.py --scratch DIR [--only BRANCH,...]

--only runs the named branches only (names as in the record) and merges their rows
into docs/live-record.json "branches" without touching the others.

Writes the run pk and visited steps per branch to DIR/branches-<tag>.json and the
pk/status per branch into docs/live-record.json under "branches" (no identifiers).
"""
from __future__ import annotations

import argparse
import json
import pathlib
import secrets
import time
import warnings

warnings.filterwarnings("ignore")

CONNECTOR = "microsoft-teams-v2"
VERSION = "4.0.3"
CONFIG = "M365 Lab"
ROOT = pathlib.Path(__file__).resolve().parent.parent
ASK = "Teams Ask One Question"
SOC = "SOC Containment and Handoff"
NOC = "NOC Change and Outage"
ASK_ANSWERS = {
    "text": "scratch text",
    "textarea": "scratch multi-line\nanswer",
    "integer": 7,
    "email": "scratch@example.com",
    "url": "https://example.com/scratch",
    "checkbox": True,
    "datetime": "2031-01-01T10:00:00Z",
}


def _call(client, op, params):
    return client.connectors.execute(CONNECTOR, op, version=VERSION, config=CONFIG, params=params)


def _group_id(client, name):
    res = _call(client, "execute_api_request", {
        "method": "GET", "endpoint": "/groups",
        "query": {"$filter": f"displayName eq '{name}'", "$select": "id"}})
    rows = (res.data or {}).get("value", []) if isinstance(res.data, dict) else []
    return rows[0].get("id") if rows else None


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
        newest = client.manual_input.list(typed=True, ordering="-id", limit=1)
        baseline = max((int(r.id) for r in newest), default=0)
        trig = client.playbooks.trigger(uuid, env=env)
        task_id = trig.task_id
        task_id = task_id[0] if isinstance(task_id, list) else task_id
        handled: set = set()
        status = None
        t0 = time.time()
        while time.time() - t0 < timeout:
            for item in client.manual_input.list(typed=True, ordering="-id", limit=100):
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
    ap.add_argument("--instance", required=True, help="pyfsr instance alias")
    ap.add_argument("--owner-prefix", required=True, help="UPN prefix of the lab user who owns the scratch team")
    ap.add_argument("--only", default="")
    args = ap.parse_args()
    only = {b.strip() for b in args.only.split(",") if b.strip()}
    scratch = pathlib.Path(args.scratch)
    scratch.mkdir(parents=True, exist_ok=True)
    tag = secrets.token_hex(3)
    client = InstanceRegistry.load().client(args.instance)

    uuids = {}
    for name in (ASK, SOC, NOC):
        found = client.playbooks.list(name=name)
        if not found:
            raise SystemExit(f"playbook not on box: {name}")
        uuids[name] = found[0]["uuid"]

    # Lab identities from the tenant, without printing them.
    users = _call(client, "list_users", {"$top": 50, "$select": "id,userPrincipalName"}).data["value"]
    owner = next(u for u in users if u["userPrincipalName"].lower().startswith(args.owner_prefix.lower()))
    domain = owner["userPrincipalName"].split("@", 1)[1]

    team_name = f"SOC Scratch Branch {tag}"  # the display name the Forms branches ask for
    _call(client, "create_team", {"displayName": team_name, "description": "scratch",
                                  "user_id": owner["id"], "visibility": "Private"})
    tid = None
    for _ in range(12):
        tid = _group_id(client, team_name)
        if tid:
            break
        time.sleep(10)
    if not tid:
        raise SystemExit("scratch branch team not provisioned")

    out: list[dict] = []
    # Standalone child (Teams Ask One Question): one run per answer kind.
    for kind, value in ASK_ANSWERS.items():
        if only:
            break
        title = f"Branch {kind} question"
        _run(client, f"ask-{kind}", uuids[ASK],
             {"question_kind": kind, "question_title": title,
              "question_detail": "scratch", "question_label": "Answer",
              "question_required": "true"},
             {title: value}, out)

    soc_env = {"incident_ref": f"SCRATCH-{tag}"}
    assignee = owner["userPrincipalName"]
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
                                "Shift handoff note": "scratch handoff",
                                "Escalate to the next shift?": False},
    }
    for branch, answers in soc_cases.items():
        if only and branch not in only:
            continue
        _run(client, branch, uuids[SOC], soc_env, answers, out)

    noc_env = {"change_ref": f"CHG-{tag}"}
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

    _call(client, "delete_group", {"group_id": tid})
    (scratch / f"branches-{tag}.json").write_text(json.dumps(out, indent=2, default=str))

    rec_path = ROOT / "docs" / "live-record.json"
    record = json.loads(rec_path.read_text(encoding="utf-8"))
    rows = [{"branch": r["branch"], "version": VERSION, "status": r["status"],
             "ref": r["pk"]} for r in out]
    if only:
        kept = [b for b in record.get("branches", []) if b.get("branch") not in only]
        rows = kept + rows
    record["branches"] = rows
    rec_path.write_text(json.dumps(record, indent=2) + "\n")
    print(json.dumps({"total": len(out), "pass": sum(r["status"] == "pass" for r in out)}))


if __name__ == "__main__":
    main()
