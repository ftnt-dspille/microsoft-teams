"""Offline tests for scripts/gen_models.py: determinism, compilable and importable output, every op
present, output classification per op, and that the committed typed/models.py is the generator's output.
The generator reads info.json through its module-level INFO path, which the tests point at tmp files."""
from __future__ import annotations

import json
import sys
import types

import pydantic
import pytest

from tools_helpers import ROOT, load

gen = load("scripts/gen_models.py", "tools_gen_models")
ALL_OPS = [o["operation"] for o in json.loads((ROOT / "info.json").read_text(encoding="utf-8"))["operations"]]


def _build_from(monkeypatch, tmp_path, operations):
    info = tmp_path / "info.json"
    info.write_text(json.dumps({"operations": operations}), encoding="utf-8")
    monkeypatch.setattr(gen, "INFO", info)
    return gen.build()


def _exec_models(source: str) -> dict:
    """Execute generated source with the hand-written import replaced by local stand-ins."""
    stub = (
        "class PickerOut(BaseModel):\n"
        "    model_config = ConfigDict(extra=\"allow\")\n"
        "    message: Optional[str] = None\n"
        "class ExecuteApiRequestInput(BaseModel):\n"
        "    model_config = ConfigDict(extra=\"allow\")\n"
        "class ExecuteApiRequestOutput(BaseModel):\n"
        "    model_config = ConfigDict(extra=\"allow\")\n"
    )
    lines = []
    for line in source.splitlines():
        if line.startswith("from .handwritten import"):
            lines.append(stub)
        else:
            lines.append(line)
    # Registered in sys.modules so pydantic can resolve the forward references in the annotations.
    module = types.ModuleType("generated_models")
    sys.modules["generated_models"] = module
    exec(compile("\n".join(lines), "generated_models.py", "exec"), module.__dict__)
    return module.__dict__


@pytest.mark.parametrize("name,expected", [
    ("list_users", "ListUsers"),
    ("send_chat", "SendChat"),
    ("get_groups", "GetGroups"),
    ("x", "X"),
])
def test_camel_case_class_names(name, expected):
    assert gen.camel(name) == expected


@pytest.mark.parametrize("param,expected", [
    ("$top", "top"),
    ("group_id", "group_id"),
    ("class", "class_"),
    ("1st", "1st_"),
    ("a-b.c", "a_b_c"),
    ("$", "field"),
])
def test_field_names_are_valid_python_identifiers(param, expected):
    assert gen.field_name(param) == expected


@pytest.mark.parametrize("param,expected", [
    ({"name": "group_id", "type": "text", "required": True}, "    group_id: str = Field(...)"),
    ({"name": "$top", "type": "integer"},
     '    top: Optional[int] = Field(None, alias="$top")'),
    ({"name": "flag", "type": "checkbox"}, "    flag: Optional[bool] = Field(None)"),
    ({"name": "when", "type": "datetime", "required": True}, "    when: str = Field(...)"),
    ({"name": "body", "type": "json"}, "    body: Optional[Any] = Field(None)"),
    ({"name": "mystery", "type": "unheard-of"}, "    mystery: Optional[Any] = Field(None)"),
    ({"name": "pick", "type": "select", "options": ["A", "B"], "required": True},
     '    pick: Literal["A", "B"] = Field(...)'),
    ({"name": "pick", "type": "select"}, "    pick: Optional[str] = Field(None)"),
])
def test_input_field_maps_ui_types_to_annotations(param, expected):
    assert gen.input_field(param) == expected


def test_build_is_deterministic(monkeypatch, tmp_path):
    first = gen.build()
    second = gen.build()
    assert first == second
    assert first.endswith("\n")


def test_generated_source_compiles():
    compile(gen.build(), "typed/models.py", "exec")


def test_every_operation_has_an_input_and_output_model_registered():
    namespace = _exec_models(gen.build())
    registry = namespace["OPERATION_MODELS"]
    assert set(ALL_OPS) - {"execute_api_request"} <= set(registry)
    assert "execute_api_request" in registry
    for op, (inp, out) in registry.items():
        assert inp.__name__ == gen.camel(op) + "Input" or op == "execute_api_request"
        assert out.__name__ == gen.camel(op) + "Output" or op == "execute_api_request"


@pytest.mark.parametrize("op,base", [
    ("list_users", "CollectionOut"),
    ("delete_user", "EmptyOut"),
    ("add_owner", "EmptyOut"),
    ("list_team_options", "PickerOut"),
    ("create_user", "ResourceOut"),
])
def test_output_base_class_follows_the_op_category(monkeypatch, tmp_path, op, base):
    source = _build_from(monkeypatch, tmp_path, [{"operation": op, "parameters": []}])
    assert f"class {gen.camel(op)}Output({base}):" in source


def test_handwritten_ops_are_skipped(monkeypatch, tmp_path):
    source = _build_from(monkeypatch, tmp_path, [{"operation": "execute_api_request", "parameters": []}])
    assert "class ExecuteApiRequestInput" not in source
    assert '"execute_api_request": (ExecuteApiRequestInput, ExecuteApiRequestOutput),' in source


def test_conditional_fields_are_optional_and_enforced_per_choice(monkeypatch, tmp_path):
    op = {"operation": "create_thing", "parameters": [
        {"name": "mode", "type": "select", "options": ["manual", "auto"], "required": True,
         "onchange": {"manual": [{"name": "reason", "type": "text", "required": True},
                                 {"name": "note", "type": "text"}]}},
    ]}
    source = _build_from(monkeypatch, tmp_path, [op])
    models = _exec_models(source)
    Input = models["CreateThingInput"]

    with pytest.raises(pydantic.ValidationError, match="requires: reason"):
        Input(mode="manual")
    assert Input(mode="manual", reason="because").reason == "because"
    assert Input(mode="auto").reason is None  # not required for another choice
    with pytest.raises(pydantic.ValidationError):
        Input(mode="sideways")  # not one of the select options


def test_input_model_coerces_numbers_and_ignores_unknown_keys(monkeypatch, tmp_path):
    op = {"operation": "get_thing", "parameters": [
        {"name": "limit", "type": "integer", "required": True},
        {"name": "label", "type": "text", "required": True},
    ]}
    models = _exec_models(_build_from(monkeypatch, tmp_path, [op]))
    item = models["GetThingInput"](limit="7", label=42, surplus="ignored")
    assert item.limit == 7  # integer field
    assert item.label == "42"  # text field coerces numbers to str
    assert not hasattr(item, "surplus")


def test_output_models_allow_extra_keys(monkeypatch, tmp_path):
    op = {"operation": "list_users", "parameters": []}
    models = _exec_models(_build_from(monkeypatch, tmp_path, [op]))
    out = models["ListUsersOutput"](value=[{"id": "x"}], extra_graph_field=True)
    assert out.value == [{"id": "x"}]
    assert out.extra_graph_field is True


def test_committed_typed_models_matches_the_generator_output():
    committed = (ROOT / "typed" / "models.py").read_text(encoding="utf-8")
    assert gen.build() == committed, "typed/models.py is stale: run python3 scripts/gen_models.py"

