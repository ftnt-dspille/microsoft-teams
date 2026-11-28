"""Every operation raises a ConnectorError for each error class (401, 403, 404, 429).

The shared error mocks in mocks/errors/ are replayed through the real dispatch
path for every op, so no op can swallow an auth, permission, not-found or
throttling failure. Bot ops are excluded here: they need a conversation context
and their refusal is covered in test_ops_offline.py.
"""
from __future__ import annotations

import importlib
import json
from pathlib import Path

import pytest

from microsoft_teams_v2.typed.models import OPERATION_MODELS
from test_ops_offline import (  # noqa: F401  (fixtures)
    BOT_OPS, _Resp, _minimal_params, _run, fake_http, no_sleep,
)

ROOT = Path(__file__).resolve().parent.parent
ConnectorError = importlib.import_module("connectors.core.connector").ConnectorError
OPS = sorted(OPERATION_MODELS)
ERROR_CLASSES = {
    401: "teams-401-invalid-token.json",
    403: "teams-403-forbidden.json",
    404: "teams-404-not-found.json",
    429: "teams-429-throttled.json",
}


def _error_body(status: int) -> dict:
    body = json.loads((ROOT / "mocks" / "errors" / ERROR_CLASSES[status]).read_text(encoding="utf-8"))
    body.pop("_meta", None)
    return body


@pytest.mark.parametrize("status", sorted(ERROR_CLASSES))
@pytest.mark.parametrize("op", [o for o in OPS if o not in BOT_OPS])
def test_every_op_raises_on_error_class(op, status, fake_http, no_sleep):
    fake_http["response"] = _Resp(status, _error_body(status))
    if op == "execute_api_request":
        params = {"method": "GET", "endpoint": "/users"}
    elif op == "list_channel_options":
        params = {"group_id": "00000000-0000-0000-0000-000000000001"}
    else:
        params = _minimal_params(op)
    with pytest.raises(ConnectorError):
        _run(op, params)
    assert fake_http["calls"], f"{op} did not reach the HTTP layer for {status}"
