# Microsoft Teams v2 - FortiSOAR connector

Microsoft Teams teams, channels, chats and messages through Microsoft Graph, plus bot-based manual input
(approval and question cards) through the Bot Framework. Version 4.0.x.

## Setting up a test environment

The bot path needs five parts: the Graph app, a bot identity, an Azure Bot with a receiver, the app
package in the catalogue, and a test team. The Graph-only operations need only the first part.

1. Tenant and licences. Microsoft Teams and Exchange Online mailboxes for the test users (Business Premium or
   an E5 trial). The lab used an E5 trial. For the bot path you also need an Azure subscription in the same
   tenant; the bot and the receiver run on free tiers (Azure Bot F0, a consumption Function).
2. Teams admin center > Teams apps > Setup policies (or org-wide app settings): allow custom app upload. A new
   tenant can take up to half an hour before this page works. The lab's upload stayed disabled until then.
3. Connector app: Entra ID > App registrations > New registration (single tenant). Certificates & secrets >
   New client secret. Under API permissions > Microsoft Graph > Application permissions, add the roles for
   the operations you run and Grant admin consent. The lab granted `Team.Create`, `Group.ReadWrite.All`,
   `Team.ReadBasic.All`, `Channel.Create`, `ChannelMessage.Read.All`, `TeamMember.ReadWrite.All`,
   `ChannelMember.ReadWrite.All`, `User.ReadWrite.All` (create user), `Directory.Read.All`,
   `TeamsAppInstallation.ReadWriteForTeam.All` and `TeamsAppInstallation.ReadWriteForUser.All`. These are
   the roles the lab granted; Graph names any missing role in a 403, so add roles from that message. The chat
   operations need the `Chat.*` roles, which the lab also granted.
4. Bot identity: a second app registration, also single tenant, with its own client secret. Keep it separate
   from the connector app. The connector gets its Graph token from the tenant endpoint, and the bot gets its
   token from its own app id and secret.
5. Azure side (needs the subscription from step 1):
   - Create a resource group and an Azure Bot resource with the bot app id, SingleTenant type, pricing tier F0.
   - Enable the Microsoft Teams channel on the bot. The channel's `acceptedTerms` property must be `true`;
     the lab found it false by default and set it to true before its card-click test.
   - Set the bot's messaging endpoint to your receiver URL. The lab receiver is a small Azure Function that
     checks the Bot Framework token (accepting both the Bot Framework and tenant signing keys, because
     single-tenant bots get tenant-signed tokens), then puts the activity on a Storage queue. The Function's
     managed identity needs the Storage Queue Data Message Sender role. The receiver is not part of this
     repository.
6. Build the app package outside the repository:
   `M365_BOT_CLIENT_ID=<bot-client-id> python3 tools/build_app_package.py --out <dir-outside-repo>`. It writes
   `fortisoar-lab-bot.zip` (manifest 1.25, bot scopes personal, team and groupChat).
7. Upload the package to the organisation catalogue. Either use Teams admin center > Manage apps > Upload new
   app, or use Graph. In the lab, app-only Graph upload returned 403 even with `AppCatalog.ReadWrite.All`, so
   the working route was a delegated token: an administrator signed in through the device-code flow on an app
   with "Allow public client flows" enabled, with delegated `AppCatalog.ReadWrite.All` consented. Then
   `POST /appCatalogs/teamsApps?requiresReview=false` returned 201.
8. Create a test team with channels (for example General, alerts and approvals). Create the Microsoft 365 group
   first and then `PUT /groups/{id}/team`. `POST /teams` returned 400 in the lab. The app-created group needs
   a human owner; the install script below adds one.
9. Install the bot: `tools/install_bot.py`, with `M365_TEAM_ID`, `M365_TEAM_OWNER_UPN`, `M365_TEST_USER_UPNS`
   and `M365_BOT_APP_NAME` set. It adds the owner, installs the app in the team, and installs it for each test
   user. The personal install is needed: the Teams client sends card submits only for an app the user has
   installed personally.
10. Configure the connector "M365 Lab": Get Access Token `Without a User - Application Permission`; Server URL
    `https://graph.microsoft.com`; Tenant ID, Client ID and Client Secret of the connector app; Enable Bot
    Communication on; App Service URL left at its default; App ID and App Password of the bot app; Verify SSL
    on. Run Health Check.
11. Single-tenant bot token. The 3.2.0 package hard-codes the `botframework.com` token endpoint, which rejects
    single-tenant bot apps with AADSTS700016. The lab fixed it with a one-line patch to use the configuration's
    own tenant. Check whether your version still has the constant before you rely on it.
12. Card delivery. The connector's own send path needs a relay service on the box, and the lab did not deploy
    one. The lab delivered cards with a separate sender outside the box instead. Plan for either the relay or
    your own sender; the card-click path back to the box is the same either way.
13. Seed data: a test team with the channels above, the installed bot, and a playbook that pauses for manual
    input so there is a live card to click. Note the responder keys (`responder_aad_object_id`,
    `responder_display_name`) that come back on resume, because they identify the clicker.
14. Offline tests: `python3 -m venv .venv`, `uv pip install --python .venv/bin/python -r requirements.txt pytest pydantic pyyaml`,
    then `.venv/bin/python -m pytest -q tests`. Some tests skip in an offline run (the bot listener tests need bot credentials).
15. Live runs: `make seed INSTANCE=<alias> LIVE_ENV=<envrun file> TEAMS_OWNER_PREFIX=<prefix> TEAMS_MEMBER_PREFIX=<prefix> TEAMS_PROTECTED_PREFIXES=<prefixes>`
    writes the scratch team and channel into `scratch/seed.json`; `make live` runs `live.yaml` on the box. See
    "Make targets" below.
16. Known limits. The card-click round trip (click, receiver, queue, resume with responder identity) was proven
    end to end with the lab's standalone listener, not with the connector's own bot path. The delivery matrix
    (group chat, channel, multi-owner assignment) and the approval timeout path were specified but are not
    recorded as run. Version 4.0.x has no live run record for the Forms approval playbooks. The bot listener ships
    a compiled module (`listener/auth_util.so`), which the shared catalogue refuses.

## Make targets

- `make test`: offline suite with the coverage gate (`COV_MIN`, default 45). The offline baseline is about 49%: the bot
  and listener modules run only on the box, and the gate is set to that baseline rather than 80%. No tenant call.
- `make seed INSTANCE=<alias> TEAMS_OWNER_PREFIX=<prefix> TEAMS_MEMBER_PREFIX=<prefix> TEAMS_PROTECTED_PREFIXES=<prefixes>`
  (with `LIVE_ENV=<envrun file>` for the app credentials): ensures one persistent scratch team and channel and
  resolves the two lab users into `scratch/seed.json` (gitignored). It refuses a protected prefix.
- `make live INSTANCE=<alias> LIVE_ENV=<envrun file>`: runs `live.yaml` through `python -m pyfsr.connector_live`
  (operations on the seeded team and users, expected refusals, and the 14 Forms playbook branches).
- `make live-lifecycle INSTANCE=<alias> LIVE_ENV=<envrun file> TEAMS_OWNER_PREFIX=<prefix> TEAMS_MEMBER_PREFIX=<prefix>`:
  runs `tools/live_sweep.py`, the per-run create and delete lifecycle (users, groups, clone, meetings), which
  creates its own objects and removes them at the end. `live.yaml` lists these as not live-testable.
