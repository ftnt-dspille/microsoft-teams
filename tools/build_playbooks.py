#!/usr/bin/env python3
"""Build playbooks/playbooks.json (the bundled sample playbooks) from playbooks/playbooks.yaml.

The YAML is the source for people; the JSON is the build output that goes in the connector package.
Steps:
  1. fsrpb compile playbooks/playbooks.yaml (falls back to --lax when the reference store does not
     know this connector yet, and says so).
  2. The sample collection name carries the version from info.json ("Sample - ... - <version>").
  3. Pin this connector's steps to info.json's version (pin_own_connector).
  4. Blank this connector's configuration names and UUIDs to "" so the steps use the box's default
     configuration (strip_box_config_ids). A Jinja config expression is kept (the delegated steps).
  5. Freeze lastModifyDate to 0 so a rebuild with the same sources is byte-identical.

Usage:  python3 tools/build_playbooks.py [--fsrpb fsrpb]
Needs the fsrpb CLI on PATH (or passed with --fsrpb). The offline suite never runs this script; it
checks the committed JSON in tests/test_playbook_pins.py.
"""
from __future__ import annotations

import argparse
import json
import pathlib
import re
import subprocess
import sys
import tempfile

ROOT = pathlib.Path(__file__).resolve().parents[1]
INFO = ROOT / "info.json"
YAML_IN = ROOT / "playbooks" / "playbooks.yaml"
JSON_OUT = ROOT / "playbooks" / "playbooks.json"
VERSION_SUFFIX = re.compile(r"\d+\.\d+\.\d+$")


def _own_steps(doc, connector):
    for collection in doc.get("data", []):
        for workflow in collection.get("workflows", []):
            for step in workflow.get("steps", []):
                args = step.get("arguments") or {}
                if args.get("connector") == connector:
                    yield args


def pin_own_connector(doc, connector, version):
    """Pin every step that calls this connector to its own version. Returns the number of steps pinned."""
    count = 0
    for args in _own_steps(doc, connector):
        args["version"] = version
        count += 1
    return count


def strip_box_config_ids(doc, connector):
    """Blank this connector's configuration names and UUIDs to "" (the box's default configuration).

    A Jinja expression ("{{ vars.delegated_config }}") is kept: the playbook picks the configuration at run
    time (the delegated configuration for the steps that post as a user). Returns the number of steps blanked.
    """
    count = 0
    for args in _own_steps(doc, connector):
        current = args.get("config") or ""
        if "{{" in str(current):
            continue
        args["config"] = ""
        count += 1
    return count


def sync_collection_version(doc, version):
    for collection in doc.get("data", []):
        name = collection.get("name") or ""
        if VERSION_SUFFIX.search(name):
            collection["name"] = VERSION_SUFFIX.sub(version, name)
    return doc


def freeze_timestamps(doc):
    for collection in doc.get("data", []):
        for workflow in collection.get("workflows", []):
            if "lastModifyDate" in workflow:
                workflow["lastModifyDate"] = 0
    return doc


def _compile(fsrpb, src, out, lax):
    cmd = [fsrpb, "compile", str(src), "-o", str(out)]
    if lax:
        cmd.insert(2, "--lax")
    return subprocess.run(cmd, capture_output=True, text=True)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--fsrpb", default="fsrpb", help="path to the fsrpb executable")
    args = ap.parse_args(argv)

    info = json.loads(INFO.read_text(encoding="utf-8"))
    connector, version = info["name"], info["version"]

    with tempfile.TemporaryDirectory() as tmp:
        out = pathlib.Path(tmp) / "compiled.json"
        proc = _compile(args.fsrpb, YAML_IN, out, lax=False)
        if proc.returncode != 0 and "unknown connector" in (proc.stdout + proc.stderr):
            sys.stderr.write(
                f"warning: the fsrpb catalog does not know {connector!r}; compiling with --lax, which also "
                "demotes real typos to warnings. Fix: provision the connector into the reference store.\n")
            proc = _compile(args.fsrpb, YAML_IN, out, lax=True)
        if proc.returncode != 0:
            sys.stderr.write(proc.stdout + proc.stderr)
            return 1
        doc = json.loads(out.read_text(encoding="utf-8"))

    doc = sync_collection_version(doc, version)
    doc = freeze_timestamps(doc)
    pinned = pin_own_connector(doc, connector, version)
    stripped = strip_box_config_ids(doc, connector)
    JSON_OUT.write_text(json.dumps(doc, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    workflows = sum(len(c.get("workflows", [])) for c in doc.get("data", []))
    print(f"wrote {JSON_OUT} ({workflows} playbooks, {pinned} own steps pinned to {version}, "
          f"{stripped} configs blanked)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
