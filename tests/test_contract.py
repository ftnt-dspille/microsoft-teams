"""Contract tests: every op has a model, a mock and a test; no op is added without them.

These do not import the FortiSOAR runtime. They read info.json, the generated
models, the mocks and operations.py (via ast).
"""
from __future__ import annotations

import ast
import json
from pathlib import Path

import pytest

from microsoft_teams_v2.typed.models import OPERATION_MODELS  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
INFO = json.loads((ROOT / "info.json").read_text(encoding="utf-8"))
OPS = [o["operation"] for o in INFO["operations"]]
ERROR_MOCKS = [
    "teams-401-invalid-token.json",
    "teams-403-forbidden.json",
    "teams-404-not-found.json",
    "teams-429-throttled.json",
]


def _operations_map_keys() -> set[str]:
    tree = ast.parse((ROOT / "operations.py").read_text(encoding="utf-8"))
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(getattr(t, "id", "") == "operations" for t in node.targets):
            return {k.value for k in node.value.keys}
    raise AssertionError("operations map not found in operations.py")


def test_info_identity():
    assert INFO["name"] == "microsoft-teams-v2"
    from pathlib import Path

    notes = (Path(__file__).resolve().parents[1] / "release_notes.md").read_text()
    assert "## %s\n" % INFO["version"] in notes, "release_notes.md has no section for the info.json version"


def test_every_op_has_input_and_output_models():
    assert set(OPS) == set(OPERATION_MODELS), "info.json ops and OPERATION_MODELS differ"
    for op, (inp, out) in OPERATION_MODELS.items():
        assert inp.__name__.endswith("Input"), op
        assert out.__name__.endswith("Output"), op


def test_operations_map_matches_info():
    assert set(OPS) == _operations_map_keys()


def test_op_count_is_53():
    # 36 stock ops, execute_api_request, four dropdown option providers and 12 chat/channel/presence ops (4.1.0).
    assert len(OPS) == 53


@pytest.mark.parametrize("op", OPS)
def test_every_op_has_a_success_mock_that_validates(op):
    body = json.loads((ROOT / "mocks" / "ops" / f"{op}.json").read_text(encoding="utf-8"))
    provenance = body.get("_meta", {}).get("provenance")
    assert provenance in ("live-captured", "synthetic-shape"), op
    _, out = OPERATION_MODELS[op]
    payload = {k: v for k, v in body.items() if k != "_meta"}
    out.model_validate(payload)


def test_error_mocks_cover_401_403_404_429():
    for name in ERROR_MOCKS:
        body = json.loads((ROOT / "mocks" / "errors" / name).read_text(encoding="utf-8"))
        assert "error" in body and body["error"]["code"], name


def test_offline_suite_iterates_every_op():
    # tests/test_ops_offline.py parametrizes its per-op tests over its OPS list.
    import test_ops_offline

    assert set(test_ops_offline.OPS) == set(OPS), "an op is missing from the offline suite"


def test_operation_coverage_gate():
    """Every op has a model, a success mock, and is in both offline op-level suites."""
    import test_error_classes
    import test_ops_offline

    assert set(test_error_classes.OPS) == set(OPS), "an op is missing from the error-class suite"
    assert set(test_ops_offline.OPS) == set(OPS), "an op is missing from the offline suite"
    for op in OPS:
        assert op in OPERATION_MODELS, op
        assert (ROOT / "mocks" / "ops" / f"{op}.json").exists(), op
    for status, name in test_error_classes.ERROR_CLASSES.items():
        assert (ROOT / "mocks" / "errors" / name).exists(), status


def test_required_inputs_match_info_json():
    for o in INFO["operations"]:
        inp, _ = OPERATION_MODELS[o["operation"]]
        for p in o.get("parameters", []):
            # Parameter names map to model fields; "$filter" etc. are aliases.
            attr = next(
                (k for k, f in inp.model_fields.items() if (f.alias or k) == p["name"]),
                None,
            )
            assert attr is not None, f"{o['operation']}: {p['name']} missing from model"
            is_required = inp.model_fields[attr].is_required()
            assert is_required == bool(p.get("required")), f"{o['operation']}.{p['name']} required mismatch"
