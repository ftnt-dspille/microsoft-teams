#!/usr/bin/env python3
"""Install the uploaded bot app into a test team and into test users' personal scope (lab use).

Steps, all through Graph with the connector app's client-credentials token:
  1. find the bot in the organisation app catalogue by its display name
  2. add an owner to the team (a team created by an app needs a human owner)
  3. install the app into the team (POST /teams/{id}/installedApps)
  4. install the app for each test user (POST /users/{upn}/teamwork/installedApps)

Personal install matters: the Teams client sends card submits only for an app the user
has installed personally, even when the team already has it.

Environment (no secrets in this file):
  M365_TENANT_ID, M365_CLIENT_ID, M365_CLIENT_SECRET   connector app (client credentials)
  M365_TEAM_ID              id of the test team (the team must already exist)
  M365_TEAM_OWNER_UPN       user to add as an owner of the team
  M365_TEST_USER_UPNS       comma-separated users for personal install
  M365_BOT_APP_NAME         catalogue display name (default: FortiSOAR Lab Bot)

Needs TeamsAppInstallation.ReadWriteForTeam.All, TeamsAppInstallation.ReadWriteForUser.All,
AppCatalog.Read.All (or AppCatalog.ReadWrite.All) and Group.ReadWrite.All or TeamMember.ReadWrite.All.
"""
import os
import sys

import requests

GRAPH = "https://graph.microsoft.com/v1.0"


def require(name, default=None):
    value = os.environ.get(name, default)
    if not value:
        sys.exit(f"set {name} (see the header of this file)")
    return value


def token():
    r = requests.post(
        f"https://login.microsoftonline.com/{require('M365_TENANT_ID')}/oauth2/v2.0/token",
        data={"grant_type": "client_credentials", "client_id": require("M365_CLIENT_ID"),
              "client_secret": require("M365_CLIENT_SECRET"),
              "scope": "https://graph.microsoft.com/.default"}, timeout=60).json()
    if "access_token" not in r:
        sys.exit("token request failed: " + str(r.get("error")))
    return r["access_token"]


def report(label, r):
    print(f"{label}: {r.status_code}" + (f" {r.text[:160]}" if r.status_code >= 300 else ""))


def main():
    h = {"Authorization": "Bearer " + token(), "Content-Type": "application/json"}
    team = require("M365_TEAM_ID")
    apps = requests.get(f"{GRAPH}/appCatalogs/teamsApps", headers=h, timeout=60,
                        params={"$filter": "distributionMethod eq 'organization'"}).json().get("value", [])
    name = require("M365_BOT_APP_NAME", "FortiSOAR Lab Bot")
    app = next((a for a in apps if a.get("displayName") == name), None)
    if app is None:
        sys.exit(f"no organisation-catalogue app named {name!r}: upload the package first")
    bind = {"teamsApp@odata.bind": f"{GRAPH}/appCatalogs/teamsApps/{app['id']}"}

    owner = require("M365_TEAM_OWNER_UPN")
    uid = requests.get(f"{GRAPH}/users/{owner}", headers=h, params={"$select": "id"}, timeout=60).json()["id"]
    r = requests.post(f"{GRAPH}/groups/{team}/owners/$ref", headers=h, timeout=60,
                      json={"@odata.id": f"{GRAPH}/directoryObjects/{uid}"})
    report("owner add (409 = already an owner)", r)

    report("team install", requests.post(f"{GRAPH}/teams/{team}/installedApps", headers=h, json=bind, timeout=60))
    for upn in [u.strip() for u in require("M365_TEST_USER_UPNS", "").split(",") if u.strip()]:
        r = requests.post(f"{GRAPH}/users/{upn}/teamwork/installedApps", headers=h, json=bind, timeout=60)
        report(f"personal install {upn}", r)


if __name__ == "__main__":
    main()
