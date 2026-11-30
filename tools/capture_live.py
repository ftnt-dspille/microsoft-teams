"""Capture live responses through the installed connector and sanitise them into mocks.

Run with pyfsr against the appliance (credentials come from the environment, never
from this file). Two outputs:

  --raw DIR       raw responses, kept OUTSIDE the repo (gitignored scratch only)
  --mocks         sanitised copies written to mocks/ops/<op>.json and
                  mocks/errors/<name>.json with provenance "live-captured"

Sanitising replaces every GUID, UPN, mail address, tenant domain and display name
with a stable synthetic value, so the same input always maps to the same output.
"""
from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
GUID = re.compile(r"\b[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\b")
MAIL = re.compile(r"[\w.+-]+@[\w.-]+\.[a-zA-Z]{2,}")
TENANT = re.compile(r"[\w-]+\.onmicrosoft\.com", re.I)


class Sanitiser:
    def __init__(self) -> None:
        self.guids: dict[str, str] = {}
        self.mails: dict[str, str] = {}
        self.names: dict[str, str] = {}

    def _guid(self, value: str) -> str:
        if value not in self.guids:
            self.guids[value] = "00000000-0000-0000-0000-%012d" % (len(self.guids) + 1)
        return self.guids[value]

    def _mail(self, value: str) -> str:
        if value not in self.mails:
            self.mails[value] = "user%d@example.com" % (len(self.mails) + 1)
        return self.mails[value]

    def text(self, value: str) -> str:
        value = GUID.sub(lambda m: self._guid(m.group(0)), value)
        value = MAIL.sub(lambda m: self._mail(m.group(0)), value)
        value = TENANT.sub("example.onmicrosoft.com", value)
        return value

    def walk(self, node, key: str = ""):
        if isinstance(node, dict):
            return {k: self.walk(v, k) for k, v in node.items()}
        if isinstance(node, list):
            return [self.walk(v, key) for v in node]
        if isinstance(node, str):
            if key in ("displayName", "name", "subject", "description", "givenName", "surname",
                       "jobTitle", "officeLocation", "mailNickname", "title"):
                if node not in self.names:
                    self.names[node] = "Synthetic %s %d" % (key, len(self.names) + 1)
                return self.names[node]
            return self.text(node)
        return node


def capture(client, op: str, params: dict):
    try:
        version = client.connectors.resolve_version("microsoft-teams-v2")  # the version the box serves
        result = client.connectors.execute("microsoft-teams-v2", op, version=version,
                                           config="M365 Lab", params=params)
        return {"ok": True, "data": result.data}
    except Exception as err:  # the appliance returns the Graph error text
        return {"ok": False, "error": str(err)}


def main() -> None:
    from pyfsr.instances import InstanceRegistry

    ap = argparse.ArgumentParser()
    ap.add_argument("--raw", required=True, help="directory for raw captures (outside the repo)")
    ap.add_argument("--plan", required=True, help="JSON file: list of {op, params, mock, error_name?}")
    ap.add_argument("--instance", required=True, help="pyfsr instance alias of the appliance")
    ap.add_argument("--mocks", action="store_true", help="write sanitised mocks into the repo")
    args = ap.parse_args()

    raw_dir = Path(args.raw)
    raw_dir.mkdir(parents=True, exist_ok=True)
    plan = json.loads(Path(args.plan).read_text(encoding="utf-8"))
    client = InstanceRegistry.load().client(args.instance)
    san = Sanitiser()
    for step in plan:
        res = capture(client, step["op"], step.get("params", {}))
        (raw_dir / f"{step['op']}.json").write_text(json.dumps(res, indent=2, default=str), encoding="utf-8")
        data = res.get("data")
        not_found = res["ok"] and isinstance(data, dict) and set(data) == {"message"} and data["message"] == "Not Found"
        status = "not-found" if not_found else ("ok" if res["ok"] else "error")
        (raw_dir / f"{step['op']}.json").write_text(json.dumps(res, indent=2, default=str), encoding="utf-8")
        print(f"{step['op']}: {status}")
        if not args.mocks:
            continue
        if res["ok"] and not not_found:
            clean = san.walk(data)
            body = clean if isinstance(clean, dict) else {"value": clean}
            body["_meta"] = {"op": step["op"], "provenance": "live-captured", "sanitised": True}
            (ROOT / "mocks" / "ops" / f"{step['op']}.json").write_text(json.dumps(body, indent=2) + "\n",
                                                                       encoding="utf-8")
        elif step.get("error_name"):
            message = res.get("error") or "Not Found"
            body = {"error": {"code": "live", "message": san.text(message)},
                    "_meta": {"op": step["op"], "provenance": "live-captured", "sanitised": True}}
            (ROOT / "mocks" / "errors" / step["error_name"]).write_text(json.dumps(body, indent=2) + "\n",
                                                                       encoding="utf-8")

if __name__ == "__main__":
    main()
