#!/usr/bin/env python3
"""Seed the Teams live test: ensure one persistent scratch team and channel, idempotently.

Writes scratch/seed.json (gitignored) for the live harness. The file holds object IDs and
UPNs from the lab tenant, so it never goes into tracked files. Re-running changes nothing
that already exists.

Usage (through make, which loads the app credentials with envrun):
    make seed INSTANCE=<pyfsr-alias> TEAMS_OWNER_PREFIX=<upn prefix> TEAMS_MEMBER_PREFIX=<upn prefix> \\
        TEAMS_PROTECTED_PREFIXES=<comma-separated prefixes> [LIVE_ENV=<envrun file>]

Environment:
    PYFSR_INSTANCE / --instance   box alias (required; no default box)
    TEAMS_OWNER_PREFIX            UPN prefix of the lab user who owns the scratch team
    TEAMS_MEMBER_PREFIX           UPN prefix of the lab user added as member and owner for the owner ops
    TEAMS_PROTECTED_PREFIXES      comma-separated UPN prefixes that must never be written to

The seed refuses a protected prefix outright. The team and channel are created once and then
reused by live.yaml; the per-run create and delete lifecycle lives in tools/live_sweep.py.
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
SEED = REPO / "scratch" / "seed.json"
CONN = "microsoft-teams-v2"
CONFIG = "M365 Lab"
TEAM_NAME = "FSR Live Scratch Team"
CHANNEL_NAME = "FSR Live Scratch Channel"


def _data(client, op: str, params: dict):
    version = client.connectors.resolve_version(CONN)
    out = client.connectors.execute(CONN, op, version=version, config=CONFIG, params=params)
    status = getattr(out, "status", None)
    if str(status or "Success").lower() != "success":
        raise SystemExit("seed refused: %s returned %s" % (op, getattr(out, "message", None) or status))
    return getattr(out, "data", out)


def _find_user(client, prefix: str) -> dict | None:
    users = _data(client, "list_users", {"$top": 50, "$select": "id,userPrincipalName"})
    rows = users.get("value", []) if isinstance(users, dict) else []
    for user in rows:
        if str(user.get("userPrincipalName", "")).lower().startswith(prefix.lower()):
            return user
    return None


def _group_by_name(client, name: str) -> str | None:
    data = _data(client, "execute_api_request", {
        "method": "GET", "endpoint": "/groups",
        "query": {"$filter": f"displayName eq '{name}'", "$select": "id,displayName"}})
    rows = data.get("value", []) if isinstance(data, dict) else []
    return rows[0].get("id") if rows else None


def _channel_by_name(client, team_id: str, name: str) -> str | None:
    data = _data(client, "execute_api_request", {
        "method": "GET", "endpoint": f"/teams/{team_id}/channels",
        "query": {"$select": "id,displayName"}})
    rows = data.get("value", []) if isinstance(data, dict) else []
    for row in rows:
        if row.get("displayName") == name:
            return row.get("id")
    return None


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--instance", default=os.environ.get("PYFSR_INSTANCE", ""))
    args = ap.parse_args(argv)
    if not args.instance:
        ap.error("needs --instance or PYFSR_INSTANCE (no default box)")
    owner_prefix = os.environ.get("TEAMS_OWNER_PREFIX", "")
    member_prefix = os.environ.get("TEAMS_MEMBER_PREFIX", "")
    protected = [p.strip().lower() for p in os.environ.get("TEAMS_PROTECTED_PREFIXES", "").split(",") if p.strip()]
    if not owner_prefix or not member_prefix:
        print("seed: set TEAMS_OWNER_PREFIX and TEAMS_MEMBER_PREFIX to the two lab users' UPN prefixes",
              file=sys.stderr)
        return 2
    for prefix in (owner_prefix, member_prefix):
        if any(prefix.lower().startswith(p) for p in protected):
            print("seed refused: a lab prefix is a protected prefix", file=sys.stderr)
            return 2

    from pyfsr.instances import InstanceRegistry

    client = InstanceRegistry.load().client(args.instance)
    owner = _find_user(client, owner_prefix)
    member = _find_user(client, member_prefix)
    if owner is None or member is None:
        print("seed: a lab user with the given prefix is not on the tenant", file=sys.stderr)
        return 1
    if any(str(u["userPrincipalName"]).lower().startswith(p) for u in (owner, member) for p in protected):
        print("seed refused: a resolved user is protected", file=sys.stderr)
        return 2

    team_id = _group_by_name(client, TEAM_NAME)
    if team_id is None:
        _data(client, "create_team", {"displayName": TEAM_NAME, "description": "scratch live test",
                                      "user_id": owner["id"], "visibility": "Private"})
        for _ in range(12):
            team_id = _group_by_name(client, TEAM_NAME)
            if team_id:
                break
            time.sleep(10)
    if team_id is None:
        print("seed: the scratch team was not provisioned", file=sys.stderr)
        return 1

    channel_id = _channel_by_name(client, team_id, CHANNEL_NAME)
    if channel_id is None:
        _data(client, "create_channel", {"group_id": team_id, "displayName": CHANNEL_NAME,
                                         "description": "scratch live test", "membershipType": "Standard"})
        for _ in range(12):
            channel_id = _channel_by_name(client, team_id, CHANNEL_NAME)
            if channel_id:
                break
            time.sleep(10)
    if channel_id is None:
        print("seed: the scratch channel was not provisioned", file=sys.stderr)
        return 1

    seed = json.loads(SEED.read_text(encoding="utf-8")) if SEED.is_file() else {}
    seed.update({
        "owner_id": owner["id"],
        "owner_upn": owner["userPrincipalName"],
        "member_id": member["id"],
        "member_upn": member["userPrincipalName"],
        "team_id": team_id,
        "team_name": TEAM_NAME,
        "channel_id": channel_id,
        "channel_name": CHANNEL_NAME,
    })
    SEED.parent.mkdir(parents=True, exist_ok=True)
    SEED.write_text(json.dumps(seed, indent=2) + "\n", encoding="utf-8")
    print("seeded %s (scratch team, channel, two lab users)" % SEED)
    return 0


if __name__ == "__main__":
    sys.exit(main())
