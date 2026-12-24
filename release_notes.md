# Release notes

## 4.1.10

- The Team, Group and User dropdowns list up to 4,995 entries. Before, they stopped at the first 100.

## 4.1.9

- Send Message or Approval Form to Bot finds a team by name in tenants with more than 100 groups. Before, the message went to no conversation. A group that has the team's name but no channels is skipped.
- Optional bot settings: Bot API URL, Bot Token URL, Bot Listener URL and Bot Listener Secret. Leave them empty for the real services; set them for a mock server or a listener on another host.
- The bot token request follows the Verify SSL setting.

## 4.1.4

- Optional base-URL override fields (leave empty for the real service; set to a mock server for demos and tests). With the fields empty nothing changes.

## 4.1.3

Sample playbooks now cover every operation: 39 per-operation playbooks were added beside the existing use-case playbooks. Each one takes its operation's parameters as typed inputs, makes one connector call and returns a summary. Operations whose fields depend on a type are pinned to their first type in the sample. The sample collection is renamed to "Sample - Microsoft Teams v2 - 4.1.3".

No connector code changed. The contract test now checks that release_notes.md has a section for the info.json version, instead of a pinned version string. The sample playbooks were built with tools/build_playbooks.py. The new playbooks have not been run against a live box.

#### Unreleased (tooling)
- tools/build_app_package.py takes `--icon` (a 192x192 colour PNG shipped as the package's colour icon instead of the generated placeholder - the connector's images/small.png upscaled) and `--version` (manifest version for a re-upload). The lab's org-catalog app was re-uploaded as 1.0.1 with the FortiSOAR icon; 1.0.0 had shipped the generated placeholder, which is why the store showed no FortiSOAR mark.

#### Version 4.1.2 (manual-input form coverage)
- The Teams manual-input card now renders every form field type the product shows, instead of a plain text box or nothing: picklist, multiselectpicklist, lookup, password and richtext/html. A picklist field resolves to an Input.ChoiceSet of the list's real items; a multiselectpicklist the same with isMultiSelect; a lookup either a dropdown of the target module's record IRIs or an explicit IRI text field; password masks input; richtext/html gets a multiline box.
- Picklist choices come from the box at build time and recognise both authoring shapes: the picklist: <name> key API-authored steps write, and the designer's dataSource.query listName__name filter. The fetch is two unfiltered bulk GETs (the picklist name map and every item), cached for the delivery pass, so a batch of cards with picklist fields costs at most two box calls and the box's query-API filter state is irrelevant. Titles use the item's display, falling back to itemValue, in orderIndex order.
- The submitted value shapes are the module storage shapes, which the engine stores verbatim: a picklist submits its itemValue string, a multiselectpicklist a list of itemValue strings, a lookup the record IRI. Live-verified 8.0.1 with a probe playbook: all four shapes (plus a dynamicList control) round-tripped through wfinput_resume into vars.steps.<step>.input.<field> verbatim.
- A multiselectpicklist ships as isMultiSelect with no value key: the Bot Framework activity endpoint rejects a ChoiceSet value that is a list (400 BadSyntax, live-verified), so the default cannot be preselected. The submission still arrives as a list and the resume path forwards it verbatim.
- A lookup fetches one capped page (50 records) of the target module at build time. It renders as a dropdown only when the listing is complete; otherwise the field degrades to free text with a placeholder naming the expected IRI shape, because a partial list would mislead the answerer.
- Every degraded path stays answerable: the option sources are unavailable (the appliance SDK does not import) or resolve to nothing, and the field renders as a free-text input that still resumes, never a dead gate. file and object fields remain unrendered (documented: their Base64EncodedFile / JSON-object values are not consumable by the resume).

#### Version 4.1.1 (approval inbox)
- New sample playbook: Teams Approval Inbox. A reusable approval gate for any record. Called with approver_iri (the approver's FortiSOAR user IRI, /api/3/people/<uuid>), the gate is assigned to that user; called without it, the gate is unassigned and the card goes to the configured channel, where anyone in it can answer. The child is pure ask-and-return: question_title, question_detail and approver_iri in; decision, reason, responder_display_name and responder_aad_object_id out via the child's own set_variable exports, which merge into the caller's vars.steps.<step>.<var>. The caller posts its own audit comment from the returned responder keys, which name who actually clicked.
- Live-verified 8.0.1: the engine copies whatever assignedToPerson value the playbook wrote into the pending row's owners array, and the approval inbox (and the pending-input views) match owners against the caller's FortiSOAR user IRI. A bare email/UPN assignment makes the prompt invisible to everyone and the run stalls forever, so the approver must be written as a user IRI (or a UUID). The named gate is co-owned by the SENDER_OPERATOR_IRI placeholder (substituted at deploy, like CHANNEL_IRI): the pending-input views are scoped to row owners, so the user who runs the Teams sender must own the gate to find and deliver the card; the approver is the first owner and the intended answerer, and the responder identity rides back with the click either way.
- The card's delivery follows the row: a person-assigned row goes to a 1:1 chat with that person (the sender resolves the user IRI through the user's email and the box's own Teams connector get_users, which requires based_on "User Principal Name" plus id); a team-assigned or unassigned row goes to the configured channel. Resolution failure degrades to the channel, never to a dropped card.

#### Version 4.1.0 (chat, message, channel membership and presence)
- New operations (12): create_chat (group or oneOnOne, members by UPN or ID, optional first message), add_chat_member, list_chat_members, list_chats, update_message and delete_message (chat or channel; delete is a soft delete), pin_message (chat), add_channel_member, list_channel_members, archive_channel, delete_channel, get_user_presence.
- Application permission limits (checked against the Microsoft Graph v1.0 reference): update_message and delete_message (soft delete) have no application permission, so they need a delegated connection. create_chat works with application permission but cannot post its first message (chat messages are migration-only for applications). Channel posts (send_message and the playbook cards) were already refused with application permission. pin_message's application permission was not verified; the live run decides it.
- Sample playbooks split the configuration: steps that post as a user read a delegated configuration name from the delegated_config variable or input (default "Teams Delegated"); membership, presence and archive steps use the default (application) configuration. The bot form operation was not used for cards: it needs the bot relay on the box and the bot in the conversation, which is not verified.
- A delegated configuration redeems its authorization code on its first operation when no token is stored yet (it used to be refused as Unauthorized until the configuration check ran, and the code expires).
- create_meeting already creates an online meeting with POST /users/{id}/onlineMeetings and returns joinWebUrl, so no separate create_online_meeting operation was added.
- Five sample playbooks: Open Teams Chat for Alert, Incident War Room, Update War Room Card, Close War Room, Page On-Call. Bundled as playbooks/playbooks.json and pinned to this connector's version with the default configuration.
- The sample collection is named "Sample - Microsoft Teams v2 - 4.1.0" (it was "Teams Forms Lab").
- tools/build_playbooks.py builds playbooks.json from playbooks/playbooks.yaml; tests/test_playbook_pins.py checks the bundle offline.

#### Version 4.0.4 (fixes found by the offline suite)
- Bot listener: `/api/messages` answers 401 for a rejected bot token, 404 for an unconfigured bot and 400 for a malformed activity (all three returned 500).
- Bot listener: `/api/sendCard` answers 400 for an empty payload and 500 when the Bot Framework send fails (it answered 200 with no card sent).
- Bot listener: the invalid-command pause no longer blocks the event loop. `on_error` no longer raises a TypeError.
- Bot commands: a playbook's parameters receive the metadata values (they received the metadata key names). Check the bot playbooks' parameter order on a box before release.
- Bot commands: `availableCommands` with no bot-enabled playbooks says so, instead of a failure message.
- Card resume: a blank optional date resumes as null (it failed the whole resume).
- Manual-input cards: dropdown, URL and checkbox inputs prefill their default values.
- Graph token errors always name the status, including for non-JSON replies. The `grant_type` for the delegated flow is sent as a plain string.
- Graph error replies that are not JSON name the status instead of a JSON parse error. Each request gets its own header dict.
- update_team: a PATCH without custom_attributes no longer raises KeyError, and a non-empty reply reports success.
- Connector bot start: a health check that never confirms the listener no longer loops forever (a 502 from its route did). The stop fallback passes a clean pid.

#### Version 4.0.3
- The bot listener is optional. listener/auth_util is a compiled module; the connector imports it lazily, so the connector loads and every non-bot operation runs without it. The bot relay operation returns a clear error when the listener is not installed.

#### Version 4.0.2
- Dropdowns for Team/Group, Channel and User in the operations that take them. The lists come from Graph (Team/Group, Channel for the Team/Group ID picked, User), shown as "Name [id]". A bare ID still works.
- Four hidden populating operations back the dropdowns: list_team_options, list_group_options, list_user_options, list_channel_options.

#### Version 4.0.1
- A 404 from Microsoft Graph now raises a ConnectorError with the status and the Graph message. It is no longer returned as {"message": "Not Found"}, which playbooks read as a successful result.
- A 429 (throttled) is retried up to 3 times, waiting for the Retry-After seconds (default 5, capped at 60), before it is raised.

#### Version 4.0.0 (v2 rebuild, microsoft-teams-v2)
- Installs alongside 3.x (separate connector name microsoft-teams-v2).
- Every operation has pydantic input and output models (typed/models.py, generated from info.json by scripts/gen_models.py).
- Input validation runs before any request: a missing required field, or a conditionally required field for the chosen "Based On" option, is refused with a clear error.
- New operation: Execute API Request. Sends a request to a relative Microsoft Graph path with the connector's own auth. Absolute URLs, protocol-relative URLs, backslashes and path traversal are refused.
- listener/auth_util.so is the Python 3.12 build (from binaries/py312); the 3.9 build does not load on 8.0.x.
- Offline contract tests: every op has models, a mock, and an offline test. Error mocks cover 401, 403, 404 and 429.

#### Following enhancements have been made to the Microsoft Teams Connector in version 3.2.0:
- Enhanced the connector to be compatible with Python 3.12.