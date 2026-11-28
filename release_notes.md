#### Version 4.0.0 (v2 rebuild, microsoft-teams-v2)
- Installs alongside 3.x (separate connector name microsoft-teams-v2).
- Every operation has pydantic input and output models (typed/models.py, generated from info.json by scripts/gen_models.py).
- Input validation runs before any request: a missing required field, or a conditionally required field for the chosen "Based On" option, is refused with a clear error.
- New operation: Execute API Request. Sends a request to a relative Microsoft Graph path with the connector's own auth. Absolute URLs, protocol-relative URLs, backslashes and path traversal are refused.
- listener/auth_util.so is the Python 3.12 build (from binaries/py312); the 3.9 build does not load on 8.0.x.
- Offline contract tests: every op has models, a mock, and an offline test. Error mocks cover 401, 403, 404 and 429.

#### Following enhancements have been made to the Microsoft Teams Connector in version 3.2.0:
- Enhanced the connector to be compatible with Python 3.12.