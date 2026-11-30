"""Create the non-default "Teams Delegated" configuration from an existing app config.

Graph only lets a signed-in user post, edit or delete chat and channel messages, so
the card steps in the sample playbooks need a delegated configuration. This copies
resource, tenant, client id and secret from the source configuration on the box,
opens the Microsoft sign-in in the browser, catches the authorization code on a
local listener (http://localhost:8400, which must be a registered redirect URI on the
app), and creates the configuration. The code is never printed.

    .venv/bin/python tools/create_delegated_config.py --instance <alias> [--source "M365 Lab"]
"""

from __future__ import annotations

import argparse
import http.server
import secrets
import subprocess
import sys
import time
import urllib.parse

from pyfsr.instances import InstanceRegistry

CONNECTOR = "microsoft-teams-v2"
PORT = 8400
REDIRECT = f"http://localhost:{PORT}"
SCOPE = "offline_access https://graph.microsoft.com/.default"


def catch_code(authorize_url: str, state: str, timeout: int) -> str:
    """Open the sign-in and wait for Microsoft to redirect back with ?code=."""
    result: dict[str, str] = {}

    class Handler(http.server.BaseHTTPRequestHandler):
        def do_GET(self) -> None:  # noqa: N802 (http.server API)
            query = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
            if query.get("state", [""])[0] != state:
                self.send_response(400)
                self.end_headers()
                return
            if "code" in query:
                result["code"] = query["code"][0]
                body = b"Signed in. You can close this tab and go back to the terminal."
            else:
                result["error"] = query.get("error_description", query.get("error", ["unknown"]))[0]
                body = b"Sign-in failed. Check the terminal."
            self.send_response(200)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, *args: object) -> None:
            pass

    server = http.server.HTTPServer(("127.0.0.1", PORT), Handler)
    server.timeout = 5
    subprocess.run(["open", "-a", "Google Chrome", authorize_url], check=False)
    print("Sign-in opened in Chrome. Pick the lab account; waiting for the redirect...")
    deadline = time.monotonic() + timeout
    while not result and time.monotonic() < deadline:
        server.handle_request()  # also returns on stray requests (favicon) and every 5 s
    server.server_close()
    if "error" in result:
        raise SystemExit("sign-in failed: " + result["error"])
    if "code" not in result:
        raise SystemExit("timed out waiting for the sign-in redirect")
    return result["code"]


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--instance", required=True)
    ap.add_argument("--source", default="M365 Lab")
    ap.add_argument("--name", default="Teams Delegated")
    ap.add_argument("--timeout", type=int, default=300, help="seconds to wait for the sign-in")
    args = ap.parse_args()

    client = InstanceRegistry.load().client(args.instance)
    configs = client.connectors.list_configurations(connector=CONNECTOR)
    src = next((c for c in configs if c["name"] == args.source), None)
    if src is None:
        print(f"no configuration named {args.source!r}", file=sys.stderr)
        return 2
    if any(c["name"] == args.name for c in configs):
        print(f"{args.name!r} already exists; delete it first to redo the sign-in", file=sys.stderr)
        return 2

    base = src["config"]
    state = secrets.token_urlsafe(16)
    authorize_url = (
        f"https://login.microsoftonline.com/{base['tenant_id']}/oauth2/v2.0/authorize?"
        + urllib.parse.urlencode(
            {
                "client_id": base["client_id"],
                "response_type": "code",
                "redirect_uri": REDIRECT,
                "scope": SCOPE,
                "state": state,
                "prompt": "select_account",
            }
        )
    )
    code = catch_code(authorize_url, state, args.timeout)

    config = {
        "auth_type": "On behalf of User - Delegate Permission",
        "resource": base.get("resource"),
        "tenant_id": base.get("tenant_id"),
        "client_id": base.get("client_id"),
        "client_secret": base.get("client_secret"),
        "code": code,
        "redirect_url": REDIRECT,
        "verify_ssl": base.get("verify_ssl", True),
        "enable_teams_bot": False,
    }
    created = client.connectors.create_configuration(CONNECTOR, config, name=args.name, default=False)
    # The connector redeems the code only in its health check; an operation run first
    # fails with "Unauthorized" and the code expires. Run the health check right away.
    health = client.connectors.healthcheck(CONNECTOR, config_id=created["config_id"])
    status = getattr(health, "status", health)
    print(f"created {args.name!r} (not default), health: {status}")
    return 0 if status == "Available" else 1


if __name__ == "__main__":
    sys.exit(main())
