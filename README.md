# Microsoft Teams v2 - FortiSOAR connector

Microsoft Teams teams, channels, chats and messages through Microsoft Graph, plus bot-based manual input
(approval and question cards) through the Bot Framework. Version 4.1.0.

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
   The 4.1.0 operations need these application roles on top of that list. The lab app has them with admin
   consent: `ChatMember.Read.All`, `ChatMember.ReadWrite.All` (chat membership, listing), `Presence.Read.All`
   (get_user_presence), `ChannelSettings.ReadWrite.All` (archive_channel), `Channel.Delete.All` (delete_channel),
   `TeamsAppInstallation.ReadWriteForChat.All`, and `Chat.Create`, `Chat.ReadWrite.All` and `ChannelMember.ReadWrite.All`
   (the last one covers channel member listing as well as adding). Graph names a missing role in a 403. The
   connector does not change the app registration.
   The post-as-user steps (chat with a first message, channel cards, card edits) need a second configuration on
   "On behalf of User - Delegate Permission" with a signed-in refresh token. The lab app has delegated
   `ChatMessage.Send`, `ChannelMessage.Send`, `Chat.ReadWrite`, `ChannelMessage.ReadWrite` and `offline_access`
   with admin consent. `tools/create_delegated_config.py` creates that configuration with a local sign-in listener.
   The first operation on a delegated configuration redeems its authorization code, because the code expires.
   the app registration.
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
    then `.venv/bin/python -m pytest -q tests`. No test needs a tenant, a box or bot credentials.
15. Live runs: `make seed INSTANCE=<alias> LIVE_ENV=<envrun file> TEAMS_OWNER_PREFIX=<prefix> TEAMS_MEMBER_PREFIX=<prefix> TEAMS_PROTECTED_PREFIXES=<prefixes>`
    writes the scratch team and channel into `scratch/seed.json`; `make live` runs `live.yaml` on the box. See
    "Make targets" below.
16. Known limits. The card-click round trip (click, receiver, queue, resume with responder identity) was proven
    end to end with the lab's standalone listener, not with the connector's own bot path. The delivery matrix
    (group chat, channel, multi-owner assignment) and the approval timeout path were specified but are not
    recorded as run. Version 4.0.4 has no live run record for the Forms approval playbooks. The bot listener ships
    a compiled module (`listener/auth_util.so`), which the shared catalogue refuses.

17. Known limits for 4.1.0. Chat and channel message edits, soft deletes and the chat pin need a delegated
    connection; the playbook card steps fail with the application token until one is configured. Graph v1.0 has no
    channel pin. The update playbook edits a card only when the war room record (written by Incident War Room) can be
    found; otherwise it does nothing.

## Operations added in 4.1.0 and their permission limits

Graph's application permissions decide what each operation can do with the app's own token. Checked against the
Microsoft Graph v1.0 reference when 4.1.0 was written:

| Operation | Graph call | Application permission |
|---|---|---|
| create_chat | POST /chats | `Chat.Create` (group or oneOnOne). The first message is a chat message post, which is not available to applications. |
| add_chat_member | POST /chats/{id}/members | not verified for application permission; the live run decides it |
| list_chat_members | GET /chats/{id}/members | `ChatMember.Read.All` (and wider `Chat.*` roles) |
| list_chats | GET /users/{id}/chats (application needs a user) | `Chat.ReadBasic.All` (and wider) |
| update_message | PATCH /chats or /teams/.../messages/{id} | none (delegated only) |
| delete_message | POST .../messages/{id}/softDelete | none (delegated only). Use this to remove a malicious message with delegated permission. |
| pin_message | POST /chats/{id}/pinnedMessages | not verified; Graph v1.0 documents pins for chats only, not channels |
| add_channel_member | POST /teams/{id}/channels/{id}/members | `ChannelMember.ReadWrite.Group` (least) or `.All`; private and shared channels only |
| list_channel_members | GET /teams/{id}/channels/{id}/members | `ChannelMember.Read.Group` or `.All` |
| archive_channel | POST /teams/{id}/channels/{id}/archive (202, async) | `ChannelSettings.ReadWrite.All` |
| delete_channel | DELETE /teams/{id}/channels/{id} | `Channel.Delete.Group` (resource-specific consent) or `.All` |
| get_user_presence | GET /users/{id}/presence | `Presence.Read.All` |

Channel messages (send_message and the playbook cards) were already refused with an application token. Graph's
application access for online meetings (create_meeting) also needs a tenant application access policy for the app
to create meetings on behalf of a user.

There is no separate "create online meeting" operation: `create_meeting` already does POST
/users/{id}/onlineMeetings and returns the join URL.

## Sample playbooks (4.1.0)

`playbooks/playbooks.yaml` is the source and `playbooks/playbooks.json` is the bundled build output, both
for the collection "Sample - Microsoft Teams v2 - 4.1.0". The five chat and war room playbooks are:

- Open Teams Chat for Alert: alert trigger with an extra-emails input and a soar base URL. The members are the
  assigned analyst plus the extra emails; a member that cannot be resolved goes to a member-not-found comment.
- Incident War Room: private channel in the configured SOC team (team ID input), responders added, incident card
  posted, war room record created. For P1 (the Critical severity value) it also creates an online meeting and posts the
  join link. The card has no pin step: Graph v1.0 has no channel pin.
- Update War Room Card: alert status change edits the card in place. The card's IDs come from the war room record
  (warrooms.collaboration, written by Incident War Room).
- Close War Room: posts the closing summary and archives the channel (channel and team IDs are inputs).
- Page On-Call: checks the on-call analyst's presence. Available or busy opens a one-on-one chat with the on-call
  analyst; otherwise a one-on-one chat with the backup.

Two configurations are used. Steps that create and manage membership, presence and archive run on the default
configuration (config "", the application connection). Steps that post as a user (chat with its first message, channel
cards, card edits, closing summary, page chats) read a delegated configuration name from the `delegated_config`
variable or input (default "Teams Delegated"). Those steps need a configuration on the box that uses "On behalf of
User - Delegate Permission" with a signed-in refresh token; the lab did not have one when 4.1.0 was written, so the live run
shows those steps failing until one is set up. The card path through the bot form operation (send_message_or_approval_form_to_bot)
was considered: it needs the bot relay on the box and the bot installed in the conversation, which the lab does not have
for a new chat or channel, so it was not verified and is not used.

## Make targets

- `make test`: offline suite with the coverage gate (`COV_MIN`, default 80). No tenant or box call: the Graph
  client, the token endpoint, the Bot Framework adapter, the FortiSOAR REST calls and the card-send path are faked.
- `make seed INSTANCE=<alias> TEAMS_OWNER_PREFIX=<prefix> TEAMS_MEMBER_PREFIX=<prefix> TEAMS_PROTECTED_PREFIXES=<prefixes>`
  (with `LIVE_ENV=<envrun file>` for the app credentials): ensures one persistent scratch team and channel and
  resolves the two lab users into `scratch/seed.json` (gitignored). It refuses a protected prefix.
- `make playbooks`: rebuilds `playbooks/playbooks.json` from `playbooks/playbooks.yaml` with the fsrpb CLI
  (`tools/build_playbooks.py`). The YAML is the source; the JSON is the bundled build output and is pinned to
  this connector's version with the default configuration.
- `make live INSTANCE=<alias> LIVE_ENV=<envrun file>`: runs `live.yaml` through `python -m pyfsr.connector_live`
  (operations on the seeded team and users, expected refusals, and the 14 Forms playbook branches).
- `make live-lifecycle INSTANCE=<alias> LIVE_ENV=<envrun file> TEAMS_OWNER_PREFIX=<prefix> TEAMS_MEMBER_PREFIX=<prefix>`:
  runs `tools/live_sweep.py`, the per-run create and delete lifecycle (users, groups, clone, meetings), which
  creates its own objects and removes them at the end. `live.yaml` lists these as not live-testable.

The exact permission each operation needs, with the requests it makes: [docs/permissions.md](docs/permissions.md).
