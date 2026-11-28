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