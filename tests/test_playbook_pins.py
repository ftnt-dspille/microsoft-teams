"""Bundled playbooks: pinned to this connector's own version and default configuration.

Reads the committed playbooks/playbooks.json (build output of tools/build_playbooks.py) and the
build helpers. No fsrpb, no box, no tenant.
"""
from __future__ import annotations

import json
import re
from pathlib import Path

from tools_helpers import load

ROOT = Path(__file__).resolve().parent.parent
INFO = json.loads((ROOT / "info.json").read_text(encoding="utf-8"))
PB = json.loads((ROOT / "playbooks" / "playbooks.json").read_text(encoding="utf-8"))
NAME, VERSION = INFO["name"], INFO["version"]
GUID = re.compile(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")


def _own_steps(doc):
    for collection in doc["data"]:
        for workflow in collection["workflows"]:
            for step in workflow["steps"]:
                args = step.get("arguments") or {}
                if args.get("connector") == NAME:
                    yield collection["name"], workflow["name"], step["name"], args


def test_collection_name_carries_connector_version():
    assert len(PB["data"]) == 1
    assert PB["data"][0]["name"] == f"Sample - Microsoft Teams v2 - {VERSION}"


def test_every_own_step_is_pinned_to_connector_version():
    steps = list(_own_steps(PB))
    assert steps, "the sample playbooks call no connector steps"
    for collection, workflow, step, args in steps:
        assert args.get("version") == VERSION, f"{workflow} / {step}: version {args.get('version')!r}"


def test_every_own_step_uses_default_or_run_time_configuration():
    """A step is on the box's default configuration (""), or picks one at run time from a variable."""
    for collection, workflow, step, args in _own_steps(PB):
        config = args.get("config")
        assert config == "" or "{{" in config, f"{workflow} / {step}: config {config!r}"


def test_delegated_steps_take_the_delegated_configuration_variable():
    delegated = {("Open Teams Chat for Alert", "Create Chat"), ("Incident War Room", "Post Incident Card"),
                 ("Incident War Room", "Post Bridge Link"), ("Update War Room Card", "Update Card"),
                 ("Close War Room", "Post Closing Summary"), ("Page On-Call", "Chat On_Call"),
                 ("Page On-Call", "Escalate to Backup")}
    seen = set()
    for collection, workflow, step, args in _own_steps(PB):
        if (workflow, step) in delegated:
            seen.add((workflow, step))
            assert "delegated_config" in args["config"], f"{workflow} / {step}"
    assert seen == delegated


def test_no_box_configuration_uuid_or_lab_config_name_in_bundle():
    text = (ROOT / "playbooks" / "playbooks.json").read_text(encoding="utf-8")
    assert "M365 Lab" not in text
    for collection, workflow, step, args in _own_steps(PB):
        assert not GUID.match(str(args.get("config", ""))), f"{workflow} / {step}"


def test_bundled_playbooks_are_active_and_named():
    names = [w["name"] for w in PB["data"][0]["workflows"]]
    assert len(names) == len(set(names)), "playbook names must be unique in the collection"
    for expected in ("Open Teams Chat for Alert", "Incident War Room", "Update War Room Card",
                     "Close War Room", "Page On-Call"):
        assert expected in names, expected
    for workflow in PB["data"][0]["workflows"]:
        assert workflow["isActive"] is True, workflow["name"]


def test_build_pin_helpers_on_a_synthetic_document():
    build = load("tools/build_playbooks.py", "build_playbooks_under_test")
    doc = {"data": [{"name": "c", "workflows": [{"steps": [
        {"arguments": {"connector": "microsoft-teams-v2", "config": "M365 Lab", "version": "4.0.0"}},
        {"arguments": {"connector": "microsoft-teams-v2", "config": "{{ vars.delegated_config }}"}},
        {"arguments": {"connector": "cyops_utilities", "config": "", "version": "3.7.3"}},
        {"arguments": {}},
    ]}]}]}
    assert build.pin_own_connector(doc, "microsoft-teams-v2", "4.1.0") == 2
    assert build.strip_box_config_ids(doc, "microsoft-teams-v2") == 1
    steps = doc["data"][0]["workflows"][0]["steps"]
    assert steps[1]["arguments"]["config"] == "{{ vars.delegated_config }}", "run-time configuration is kept"
    own, other = steps[0], steps[2]
    assert own["arguments"] == {"connector": "microsoft-teams-v2", "config": "", "version": "4.1.0"}
    assert other["arguments"]["version"] == "3.7.3", "other connectors are not pinned"


def test_build_sync_and_freeze_helpers():
    build = load("tools/build_playbooks.py", "build_playbooks_under_test2")
    doc = {"data": [{"name": "Sample - X - 4.0.0", "workflows": [{"lastModifyDate": 1700000000}]}]}
    build.sync_collection_version(doc, "4.1.0")
    build.freeze_timestamps(doc)
    assert doc["data"][0]["name"] == "Sample - X - 4.1.0"
    assert doc["data"][0]["workflows"][0]["lastModifyDate"] == 0


_STUB_FSRPB = """#!{python}
import json, os, sys
args = sys.argv[1:]
if os.environ.get("STUB_FAIL"):
    sys.stderr.write("boom\\n")
    sys.exit(2)
if "--lax" not in args:
    sys.stdout.write("[unknown_connector] unknown connector: 'microsoft-teams-v2'\\n")
    sys.exit(1)
out = args[args.index("-o") + 1]
doc = {{"type": "workflow_collections", "macros": [], "exported_tags": [], "data": [
    {{"name": "Sample - Microsoft Teams v2 - 0.0.0", "workflows": [
        {{"name": "Only", "isActive": True, "lastModifyDate": 1700000000, "steps": [
            {{"name": "Call", "arguments": {{"connector": "microsoft-teams-v2", "config": "M365 Lab"}}}},
            {{"name": "Other", "arguments": {{"connector": "cyops_utilities", "config": ""}}}},
        ]}}]}}]}}
open(out, "w").write(json.dumps(doc))
"""


def _stub(tmp_path, fail=False):
    import sys
    path = tmp_path / "fsrpb"
    path.write_text(_STUB_FSRPB.format(python=sys.executable))
    path.chmod(0o755)
    return str(path)


def test_build_main_pins_and_writes_with_lax_fallback(tmp_path, monkeypatch, capsys):
    build = load("tools/build_playbooks.py", "build_playbooks_main")
    out = tmp_path / "playbooks.json"
    monkeypatch.setattr(build, "JSON_OUT", out)
    assert build.main(["--fsrpb", _stub(tmp_path)]) == 0
    doc = json.loads(out.read_text())
    assert doc["data"][0]["name"] == f"Sample - Microsoft Teams v2 - {VERSION}"
    own, other = doc["data"][0]["workflows"][0]["steps"]
    assert own["arguments"] == {"connector": "microsoft-teams-v2", "config": "", "version": VERSION}
    assert "version" not in other["arguments"], "other connectors are not pinned"
    assert doc["data"][0]["workflows"][0]["lastModifyDate"] == 0
    assert "catalog does not know 'microsoft-teams-v2'" in capsys.readouterr().err


def test_build_main_reports_compiler_failure(tmp_path, monkeypatch, capsys):
    build = load("tools/build_playbooks.py", "build_playbooks_main2")
    monkeypatch.setattr(build, "JSON_OUT", tmp_path / "unused.json")
    monkeypatch.setenv("STUB_FAIL", "1")
    assert build.main(["--fsrpb", _stub(tmp_path)]) == 1
    assert "boom" in capsys.readouterr().err
    assert not (tmp_path / "unused.json").exists()
