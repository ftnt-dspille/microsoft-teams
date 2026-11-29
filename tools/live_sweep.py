"""Live sweep: run every microsoft-teams-v2 operation at the installed version.

Run through pyfsr against the appliance. Credentials come from the environment,
never from this file (run without -I so this directory is importable):

    envrun <env-file> -- python tools/live_sweep.py --scratch DIR

Every object the sweep needs is created under a per-run tag (scratch user, Microsoft
365 group, team, channel, cloned team) and removed again at the end. Destructive ops
run only on those objects. Outputs:

  DIR/sweep-<tag>.json          raw outcomes with live identifiers (keep outside the repo)
  DIR/live-record-<connector>.json  timestamped per-op copy (keep outside the repo)
  docs/live-record.json         per-op record: op, version, status, ref, reason (no identifiers, no timestamps)
  mocks/ops/<op>.json           live-captured success mocks for ops that passed live and
                                had only a synthetic-shape mock (sanitised)
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import pathlib
import re
import secrets
import sys
import time
import warnings

warnings.filterwarnings("ignore")
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
from capture_live import Sanitiser  # noqa: E402  (tools/capture_live.py, shared sanitiser)

CONNECTOR = "microsoft-teams-v2"
VERSION = "4.0.2"
CONFIG = "M365 Lab"
ROOT = pathlib.Path(__file__).resolve().parent.parent
ZERO_GUID = "00000000-0000-0000-0000-000000000000"
ERROR_CODE = re.compile(r"\b(400|401|403|404|405|409|429|500|502|503)\b")
GUID = re.compile(r"\b[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\b")
UPN = re.compile(r"[\w.+-]+@[\w.-]+\.[a-zA-Z]{2,}")

# Ops that cannot run on this box, with the reason recorded (none removed from the connector).
UNREACHABLE = {
    "send_message_or_approval_form_to_bot":
        "bot relay path: no listener or relay running on the box; the call fails before "
        "reaching Graph (connector raised a NoneType error with no bot service URL set)",
}


def _clean(text: str) -> str:
    text = GUID.sub("<guid>", text)
    return UPN.sub("<upn>", text)


class Sweep:
    RANK = {"pass": 3, "live-error": 2, "unreachable": 1, "not-run": 0}

    def __init__(self, client, tag: str) -> None:
        self.c = client
        self.tag = tag
        self.ops: dict[str, dict] = {}
        self.raw: list[dict] = []
        self.passed: dict[str, object] = {}

    def _note(self, op: str, status: str, reason: str = "", data=None) -> None:
        self.raw.append({"op": op, "status": status, "reason": reason, "data": data})
        current = self.ops.get(op)
        if current is None or self.RANK[status] > self.RANK[current["status"]]:
            self.ops[op] = {"op": op, "version": VERSION, "status": status,
                            "ref": self.tag, "reason": reason[:300]}

    def call(self, op: str, params: dict, *, note: str = ""):
        """Run one op. Returns the response data on success, None on error."""
        try:
            result = self.c.connectors.execute(CONNECTOR, op, version=VERSION,
                                               config=CONFIG, params=params)
        except Exception as err:  # the appliance returns the Graph error text
            text = _clean(str(err))
            code = ERROR_CODE.search(text)
            reason = (f"HTTP {code.group(1)}: " if code else "") + text[:220]
            if note:
                reason = f"{note}; {reason}"
            self._note(op, "live-error", reason)
            return None
        data = getattr(result, "data", None)
        if getattr(result, "ok", True):
            self._note(op, "pass", note or "Success", data)
            self.passed.setdefault(op, data)
            return data
        self._note(op, "live-error", _clean(str(getattr(result, "message", "failure")))[:220])
        return None

    def unreachable(self, op: str, reason: str) -> None:
        self._note(op, "unreachable", reason)

    @staticmethod
    def _value(data):
        if isinstance(data, dict):
            return data.get("value", [data]) if isinstance(data.get("value", []), list) else [data]
        return data if isinstance(data, list) else []

    def poll(self, fn, tries: int = 12, delay: float = 10.0):
        for _ in range(tries):
            found = fn()
            if found:
                return found
            time.sleep(delay)
        return None


def _group_id_by_name(sw: Sweep, name: str):
    data = sw.call("execute_api_request", {"method": "GET", "endpoint": "/groups",
                                           "query": {"$filter": f"displayName eq '{name}'",
                                                     "$select": "id,displayName"}})
    rows = Sweep._value(data)
    return rows[0].get("id") if rows and isinstance(rows[0], dict) else None


def _group_ready(sw: Sweep, gid: str):
    """Graph returns 404 on group sub-resources for a few seconds after create."""
    return sw.poll(lambda: sw.call("get_group_owner", {"group_id": gid}) is not None,
                   tries=12, delay=10.0)


def run(client, tag: str, scratch: pathlib.Path) -> dict:
    sw = Sweep(client, tag)
    rid = tag
    cleanup: list = []  # (op, params), run in order at the end

    listed = sw._value(sw.call("list_users", {"$top": 50, "$select": "id,userPrincipalName,mail"}))
    domain = next((u["userPrincipalName"].split("@", 1)[1] for u in listed
                   if "@" in u.get("userPrincipalName", "")), None)
    if domain is None:
        raise SystemExit("no domain found from list_users")
    lab = {}
    for u in listed:
        for name, prefix in (("owner", OWNER_PREFIX), ("member", MEMBER_PREFIX)):
            if prefix and u.get("userPrincipalName", "").lower().startswith(prefix.lower()) and name not in lab:
                lab[name] = u

    # 1. Scratch user -----------------------------------------------------
    upn_local = f"soc-scratch-teams-{rid}"
    created = sw.call("create_user", {
        "displayName": f"SOC Scratch Teams {rid}", "accountEnabled": True,
        "mailNickname": upn_local, "userPrincipalName": f"{upn_local}@{domain}",
        "password": secrets.token_urlsafe(18) + "Aa1!", "forceChangePasswordNextSignIn": True,
    })
    uid = created.get("id") if isinstance(created, dict) else None
    if uid:
        cleanup.append(("delete_user", {"based_on": "User ID", "id": uid}))
        sw.call("list_users", {"$filter": f"id eq '{uid}'", "$select": "id,displayName"})
        sw.call("get_users", {"based_on": "User ID", "id": uid})
        sw.call("update_user", {"based_on": "User ID", "id": uid, "jobTitle": "SOC scratch"})
    else:
        for op in ("list_users", "get_users", "update_user", "delete_user"):
            if op not in sw.ops or sw.ops[op]["status"] != "pass":
                sw.unreachable(op, "scratch user not created in this run")
    sw.call("list_user_options", {})

    # 2. Microsoft 365 group for owner and member ops ---------------------
    grp = sw.call("create_group", {"displayName": f"SOC Scratch Group {rid}",
                                   "mailNickname": f"socscratchgrp{rid}", "mailEnabled": True,
                                   "securityEnabled": False, "groupTypes": "Unified",
                                   "description": "scratch"})
    gid = grp.get("id") if isinstance(grp, dict) else None
    if gid:
        cleanup.append(("delete_group", {"group_id": gid}))
        _group_ready(sw, gid)
        sw.call("get_groups", {"group_id": gid})
        sw.call("get_groups", {})
        sw.call("list_group_options", {})
        if uid:
            sw.call("add_owner", {"group_id": gid, "user_id": uid})
        if lab.get("owner"):
            sw.call("add_owner", {"group_id": gid, "user_id": lab["owner"]["id"]})
            sw.call("get_group_owner", {"group_id": gid})
            # Owner adds are applied asynchronously; wait until the owner is listed before
            # removing it. Graph refuses to remove the last owner, so the scratch owner stays.
            aid = lab["owner"]["id"]
            sw.poll(lambda: any(r.get("id") == aid for r in Sweep._value(
                sw.call("get_group_owner", {"group_id": gid}) or {})))
            sw.call("remove_group_owner", {"group_id": gid, "owner_id": aid})
        if lab.get("member"):
            sw.call("add_member", {"group_id": gid, "user_id": lab["member"]["id"]})
            sw.poll(lambda: sw.call("get_group_member", {"group_id": gid,
                                                         "user_id": lab["member"]["id"]}))
            sw.call("get_group_member", {"group_id": gid})
            sw.call("remove_group_member", {"group_id": gid, "user_id": lab["member"]["id"]})
    else:
        for op in ("get_groups", "list_group_options", "add_owner", "get_group_owner",
                   "remove_group_owner", "add_member", "get_group_member", "remove_group_member",
                   "delete_group"):
            sw.unreachable(op, "scratch group not created in this run")

    # 3. Team -------------------------------------------------------------
    owner = uid or (lab.get("owner") or {}).get("id")
    team_name = f"SOC Scratch Team {rid}"
    team_resp = sw.call("create_team", {"displayName": team_name, "description": "scratch",
                                        "user_id": owner, "visibility": "Private"}) if owner else None
    tid = sw.poll(lambda: _group_id_by_name(sw, team_name)) if team_resp else None
    if tid:
        cleanup.insert(0, ("delete_group", {"group_id": tid}))
        sw.call("get_team", {"group_id": tid})
        sw.call("update_team", {"id": tid, "custom_attributes": {"description": "scratch sweep"}})
        sw.call("list_team_options", {})
        sw.call("list_user_joined_teams", {"user_id": owner})
        sw.call("list_channel_options", {"group_id": tid})
    else:
        for op in ("get_team", "update_team", "list_team_options", "list_user_joined_teams",
                   "list_channel_options"):
            sw.unreachable(op, "scratch team not created in this run")

    # 4. Channel and messages ---------------------------------------------
    chan = None
    if tid:
        chan = sw.call("create_channel", {"group_id": tid, "displayName": f"Scratch {rid}",
                                          "description": "scratch", "membershipType": "Standard"})
    cid = chan.get("id") if isinstance(chan, dict) else None
    if tid and cid:
        sw.call("get_channel", {"group_id": tid, "channel_id": cid})
        sw.call("get_channel", {"group_id": tid})
        sw.call("send_message", {"group_id": tid, "channel_id": cid, "message_type": "Text",
                                 "message": f"scratch sweep {rid}"})
        sw.call("get_channel_messages", {"group_id": tid, "channel_id": cid})
        # Channel posts are delegated-only in Graph; with the app token there is no message
        # to reply to, so reply and replies are exercised against an unknown message id.
        sw.call("reply_messages", {"group_id": tid, "channel_id": cid, "message_id": ZERO_GUID,
                                   "message": f"scratch reply {rid}"},
                note="unknown message id")
        sw.call("get_replies_to_channel_message", {"group_id": tid, "channel_id": cid,
                                                   "message_id": ZERO_GUID, "limit": 10},
                note="unknown message id")
        sw.call("get_channel_messages", {"group_id": tid, "channel_id": cid,
                                         "message_id": ZERO_GUID}, note="unknown message id")
        if owner:
            sw.call("messages_mention", {"group_id": tid, "channel_id": cid,
                                         "message": f"scratch mention {rid}", "user_id": owner,
                                         "displayName": f"SOC Scratch {rid}"})
    else:
        for op in ("create_channel", "get_channel", "send_message", "get_channel_messages",
                   "reply_messages", "get_replies_to_channel_message", "messages_mention"):
            sw.unreachable(op, "scratch team or channel not available")

    # 5. Meetings ---------------------------------------------------------
    meet = sw.call("create_meeting", {"subject": f"SOC scratch {rid}", "user_id": owner or ZERO_GUID,
                                      "startDateTime": "2031-01-01T10:00:00Z",
                                      "endDateTime": "2031-01-01T10:30:00Z"}) if owner else None
    mtg = meet.get("id") if isinstance(meet, dict) else None
    if mtg:
        sw.call("get_meeting", {"meeting_id": mtg, "user_id": owner})
        sw.call("update_meeting", {"meeting_id": mtg, "user_id": owner,
                                   "subject": f"SOC scratch {rid} updated"})
        sw.call("delete_meeting", {"meeting_id": mtg, "user_id": owner})
    else:
        # Create was refused; the other three ops run against an unknown id for their live error.
        for op, params in (
            ("get_meeting", {"meeting_id": ZERO_GUID, "user_id": owner or ZERO_GUID}),
            ("update_meeting", {"meeting_id": ZERO_GUID, "user_id": owner or ZERO_GUID,
                                "subject": "scratch"}),
            ("delete_meeting", {"meeting_id": ZERO_GUID, "user_id": owner or ZERO_GUID}),
        ):
            sw.call(op, params, note="unknown meeting id (create refused)")

    # 6. Archive, unarchive, clone ----------------------------------------
    if tid:
        sw.call("archive_team", {"id": tid})
        time.sleep(90)  # archive is applied asynchronously; unarchive right after fails with 400
        sw.call("unarchive_team", {"id": tid})
        clone_name = f"SOC Scratch Clone {rid}"
        cloned = sw.call("clone_team", {"id": tid, "displayName": clone_name,
                                        "mailNickname": f"socscratchclone{rid}",
                                        "partsToClone": "apps,tabs,settings,channels,members",
                                        "visibility": "Private"})
        if cloned is not None:
            cl_id = sw.poll(lambda: _group_id_by_name(sw, clone_name))
            if cl_id:
                cleanup.insert(0, ("delete_group", {"group_id": cl_id}))
    else:
        for op in ("archive_team", "unarchive_team", "clone_team"):
            sw.unreachable(op, "scratch team not created in this run")

    # 7. Chats between the two scratch users -------------------------------
    if lab.get("owner") and lab.get("member"):
        msg = sw.call("send_chat", {"sender_user_email": lab["owner"]["userPrincipalName"],
                                    "receiver_user_email": lab["member"]["userPrincipalName"],
                                    "message_type": "Text", "message": f"scratch chat {rid}"})
        chat_id = msg.get("chatId") if isinstance(msg, dict) else None
        if chat_id:
            sw.call("get_chat_messages", {"chat_id": chat_id})
        else:
            sw.unreachable("get_chat_messages", "send_chat returned no chatId")
        sw.call("get_users_all_messages", {"based_on": "User ID", "user_id": lab["owner"]["id"],
                                           "limit": 5})
    else:
        for op in ("send_chat", "get_chat_messages", "get_users_all_messages"):
            sw.unreachable(op, "scratch users not found")

    # 8. Bot path ---------------------------------------------------------
    sw.unreachable("send_message_or_approval_form_to_bot", UNREACHABLE[
        "send_message_or_approval_form_to_bot"])

    # 9. Raw REST escape hatch --------------------------------------------
    sw.call("execute_api_request", {"method": "GET", "endpoint": "/organization",
                                    "query": {"$select": "id"}})
    sw.call("execute_api_request", {"method": "GET", "endpoint": "/users",
                                    "query": {"$filter": "bogus eq"}}, note="bad filter")
    sw.call("execute_api_request", {"method": "GET", "endpoint": f"/teams/{ZERO_GUID}"},
            note="unknown team")
    sw.call("execute_api_request", {"method": "POST", "endpoint": "/organization"},
            note="wrong method on a collection")

    # 10. Cleanup: remove what this run created (dependency order). --------
    for op, params in cleanup:
        sw.call(op, params)
    if uid:
        sw.call("get_users", {"based_on": "User ID", "id": uid}, note="after delete")

    result = {"tag": tag, "ops": sw.ops, "raw": sw.raw, "passed": sw.passed}
    (scratch / f"sweep-{tag}.json").write_text(json.dumps(result, indent=2, default=str))
    return result


def _scrub_picker(values: list, op: str) -> list:
    """Picker labels are 'Name [id]'. Names are real tenant objects: replace them all."""
    kind = {"list_user_options": "user", "list_group_options": "group",
            "list_team_options": "team", "list_channel_options": "channel"}.get(op, "option")
    out = []
    for i, value in enumerate(values, 1):
        if kind == "channel":
            out.append(f"Synthetic channel {i} [19:synthetic-{i}@thread.tacv2]")
        else:
            out.append(f"Synthetic {kind} {i} [00000000-0000-0000-0000-{i:012d}]")
    return out


def write_mocks(passed: dict) -> list[str]:
    """Live-captured, sanitised success mocks for passing ops that had only a synthetic mock."""
    san = Sanitiser()
    written = []
    for op, data in passed.items():
        path = ROOT / "mocks" / "ops" / f"{op}.json"
        if not path.exists() or data is None:
            continue
        current = json.loads(path.read_text(encoding="utf-8"))
        if current.get("_meta", {}).get("provenance") == "live-captured":
            continue
        clean = san.walk(data)
        body = clean if isinstance(clean, dict) else {"value": clean}
        if isinstance(body.get("value"), list) and op.startswith("list_"):
            body["value"] = _scrub_picker(body["value"], op)
        body["_meta"] = {"op": op, "provenance": "live-captured", "sanitised": True}
        path.write_text(json.dumps(body, indent=2) + "\n", encoding="utf-8")
        written.append(op)
    return written


OWNER_PREFIX = None
MEMBER_PREFIX = None


def main() -> None:
    from pyfsr.instances import InstanceRegistry

    ap = argparse.ArgumentParser()
    ap.add_argument("--scratch", required=True, help="directory outside the repo for raw output")
    ap.add_argument("--instance", required=True, help="pyfsr instance alias")
    ap.add_argument("--owner-prefix", default=None, help="UPN prefix of the lab user who owns teams and sends chat")
    ap.add_argument("--member-prefix", default=None, help="UPN prefix of the lab user who is added as member and receives chat")
    ap.add_argument("--tag", default=None, help="run tag (default: random)")
    ap.add_argument("--no-mocks", action="store_true", help="do not write captured mocks")
    ap.add_argument("--from-json", default=None,
                    help="finalise outputs from a saved sweep-<tag>.json without a live run")
    args = ap.parse_args()
    global OWNER_PREFIX, MEMBER_PREFIX
    OWNER_PREFIX, MEMBER_PREFIX = args.owner_prefix, args.member_prefix

    scratch = pathlib.Path(args.scratch)
    scratch.mkdir(parents=True, exist_ok=True)
    if args.from_json:
        result = json.loads(pathlib.Path(args.from_json).read_text(encoding="utf-8"))
        tag = result["tag"]
    else:
        tag = args.tag or secrets.token_hex(3)
        client = InstanceRegistry.load().client(args.instance)
        result = run(client, tag, scratch)

    info = json.loads((ROOT / "info.json").read_text(encoding="utf-8"))
    all_ops = [o["operation"] for o in info["operations"]]
    rows = [result["ops"].get(op, {"op": op, "version": VERSION, "status": "not-run",
                                   "ref": tag, "reason": "not reached"}) for op in all_ops]
    mocks = [] if args.no_mocks else write_mocks(result["passed"])

    rec_path = ROOT / "docs" / "live-record.json"
    rec_path.parent.mkdir(exist_ok=True)
    previous = {}
    if rec_path.exists():
        loaded = json.loads(rec_path.read_text(encoding="utf-8"))
        previous = loaded if isinstance(loaded, dict) else {}
    tracked = [{k: r[k] for k in ("op", "version", "status", "ref", "reason") if r.get(k) or k in ("op", "version", "status", "ref")}
               for r in rows]
    for row in tracked:
        if row.get("status") == "pass":
            row.pop("reason", None)
    record = {"connector": CONNECTOR, "version": VERSION, "ops": tracked,
              "branches": previous.get("branches", [])}
    rec_path.write_text(json.dumps(record, indent=2) + "\n")
    stamped = {"connector": CONNECTOR, "version": VERSION,
               "captured_at": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
               "rows": rows, "mocks_written": mocks}
    (scratch / "live-record-microsoft-teams.json").write_text(json.dumps(stamped, indent=2))
    counts: dict[str, int] = {}
    for r in rows:
        counts[r["status"]] = counts.get(r["status"], 0) + 1
    print(json.dumps({"tag": tag, "total": len(rows), "counts": counts, "mocks_written": mocks},
                     indent=2))


if __name__ == "__main__":
    main()
