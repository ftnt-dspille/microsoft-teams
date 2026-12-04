"""FortiSOAR manual-input schema -> Adaptive Card (bot_utils/fsr_msteams_schema_converter.py).

Table-driven over every input form type, the multi-question decision flows (one card, several
questions, one button per response option, each button carrying its own step IRI) and the
dynamic dropdowns. The card these build is what the Teams client renders; the reverse path
(card submit -> playbook resume) is in test_listener_event_handler.py.
"""
from __future__ import annotations

import importlib

import pytest

conv = importlib.import_module("microsoft_teams_v2.bot_utils.fsr_msteams_schema_converter")
generate = conv.generate_msteams_adaptive_cards_schema
to_card = conv.convert_manual_input_schema_to_adaptive_card

TEXT_TYPES = ["filehash", "domain", "ipv4", "ipv6", "text", "phone"]


def _as_list(block):
    return block if isinstance(block, list) else [block]


def _input(block):
    """The Input.* element of a generated block (the one with an id)."""
    items = [b for b in _as_list(block) if b.get("type", "").startswith("Input.")]
    assert len(items) == 1, block
    return items[0]


# ---------------------------------------------------------------------------
# One input at a time
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("form_type", TEXT_TYPES)
def test_text_like_types_become_single_line_text_input(form_type):
    block = generate({"formType": form_type, "name": "q", "label": "Question"})
    assert block[0]["type"] == "TextBlock" and block[0]["text"] == "Question"
    field = _input(block)
    assert field["type"] == "Input.Text" and field["id"] == "q"
    assert "isMultiline" not in field


@pytest.mark.parametrize("form_type", ["integer", "decimal"])
def test_numeric_types_become_number_input(form_type):
    field = _input(generate({"formType": form_type, "name": "n", "label": "N", "defaultValue": 5}))
    assert field["type"] == "Input.Number"
    assert field["value"] == 5


def test_textarea_becomes_multiline_text_input():
    field = _input(generate({"formType": "textarea", "name": "notes", "label": "Notes"}))
    assert field["type"] == "Input.Text" and field["isMultiline"] is True


def test_email_sets_email_input_type():
    field = _input(generate({"formType": "email", "name": "e", "label": "E", "defaultValue": "a@example.com"}))
    assert field["inputType"] == "email"
    assert field["value"] == "a@example.com"


@pytest.mark.parametrize("default, expected", [
    ("https://example.com/ticket", "https://example.com/ticket"),
    (None, ""),
])
def test_url_prefills_its_default(default, expected):
    details = {"formType": "url", "name": "link", "label": "Link"}
    if default is not None:
        details["defaultValue"] = default
    field = _input(generate(details))
    assert field["inputType"] == "url"
    assert field["value"] == expected


@pytest.mark.parametrize("default, expected", [
    (None, ""),
    ("", ""),
    ("prefilled", "prefilled"),
])
def test_text_default_is_blank_when_absent(default, expected):
    details = {"formType": "text", "name": "t", "label": "T"}
    if default is not None:
        details["defaultValue"] = default
    assert _input(generate(details))["value"] == expected


def test_required_adds_marker_and_is_required_on_every_input_type():
    for form_type in ["text", "integer", "textarea", "email", "url", "dynamicList", "checkbox"]:
        details = {"formType": form_type, "name": "x", "label": "X", "required": True, "options": ["a"]}
        block = generate(details)
        label_text = str(_as_list(block)[0].get("text", "")) + str(_as_list(block)[0].get("title", ""))
        assert "*(required)" in label_text, form_type
        assert _input(block)["isRequired"] is True, form_type
        assert _input(block)["errorMessage"] == "This field is required.", form_type


def test_optional_input_is_not_required():
    block = generate({"formType": "text", "name": "x", "label": "X"})
    assert _input(block)["isRequired"] is False
    assert "*(required)" not in block[0]["text"]


@pytest.mark.parametrize("options, default, expected_value", [
    (["Low", "High"], None, "select"),
    (["Low", "High"], "High", "High"),
    (["Low", "High"], "Critical", "select"),
])
def test_dynamic_list_offers_every_option_and_preselects_the_default(options, default, expected_value):
    details = {"formType": "dynamicList", "name": "sev", "label": "Severity", "options": options}
    if default is not None:
        details["defaultValue"] = default
    field = _input(generate(details))
    assert field["type"] == "Input.ChoiceSet"
    assert field["choices"] == [{"title": o, "value": o} for o in options]
    assert field["value"] == expected_value


def test_dynamic_list_with_no_options_has_no_choices():
    field = _input(generate({"formType": "dynamicList", "name": "x", "label": "X"}))
    assert field["choices"] == []


@pytest.mark.parametrize("default, expected", [(True, "true"), ("true", "true"), (False, "false"), (None, "false")])
def test_checkbox_reflects_its_default(default, expected):
    details = {"formType": "checkbox", "name": "ack", "label": "Acknowledge"}
    if default is not None:
        details["defaultValue"] = default
    field = _input(generate(details))
    assert field["type"] == "Input.Toggle"
    assert field["valueOn"] == "true" and field["valueOff"] == "false"
    assert field["value"] == expected


def test_datetime_is_a_date_and_time_pair_with_suffixed_ids():
    block = generate({"formType": "datetime", "name": "when", "label": "When", "required": True})
    columns = block[1]["columns"]
    assert [c["items"][0]["id"] for c in columns] == ["when__fsr_date", "when__fsr_time"]
    assert columns[0]["items"][0]["type"] == "Input.Date"
    assert columns[1]["items"][0]["type"] == "Input.Time"
    assert all(c["items"][0]["isRequired"] is True for c in columns)


def test_date_is_a_single_date_input_with_suffixed_id():
    block = generate({"formType": "date", "name": "due", "label": "Due"})
    assert len(block) == 2
    assert block[1] == {"type": "Input.Date", "id": "due__fsr_date", "title": "Select Date",
                        "isRequired": False, "errorMessage": "This field is required."}


@pytest.mark.parametrize("form_type", ["file", "unknown", "", None])
def test_unknown_form_type_produces_no_block(form_type):
    assert generate({"formType": form_type, "name": "x", "label": "X"}) == []


def test_missing_default_key_is_treated_as_blank_for_textarea():
    field = _input(generate({"formType": "textarea", "name": "n", "label": "N"}))
    assert field["value"] == ""


# ---------------------------------------------------------------------------
# Whole cards: the decision flows
# ---------------------------------------------------------------------------

def _ids(items):
    """Every element id in a card body, descending into ColumnSet columns."""
    found = []
    for item in items:
        if "id" in item:
            found.append(item["id"])
        for column in item.get("columns", []):
            found.extend(_ids(column.get("items", [])))
    return found


def _schema(inputs, title="Containment approval", description="Approve the containment action."):
    return {"title": title, "description": description, "inputVariables": inputs}


def test_card_shell_and_title_block():
    card = to_card(_schema([]), [], "wf_in_step")
    assert card["type"] == "AdaptiveCard"
    assert card["version"] == "1.4"
    assert card["$schema"] == "http://adaptivecards.io/schemas/adaptive-card.json"
    assert card["body"] == [{"type": "TextBlock",
                             "text": "**Containment approval**\n\nApprove the containment action.",
                             "wrap": True}]
    assert card["actions"] == []


def test_inputs_keep_schema_order_and_skip_unknown_types():
    inputs = [
        {"formType": "text", "name": "first", "label": "First"},
        {"formType": "mystery", "name": "skipped", "label": "Skipped"},
        {"formType": "integer", "name": "second", "label": "Second"},
    ]
    body = to_card(_schema(inputs), [], "ctx")["body"]
    ids = [b.get("id") for b in body if "id" in b]
    assert ids == ["first", "second"]
    assert "skipped" not in str(body)


def test_multi_question_decision_flow_one_button_per_option_with_its_own_step():
    inputs = [
        {"formType": "textarea", "name": "reason", "label": "Reason", "required": True},
        {"formType": "dynamicList", "name": "action", "label": "Action", "options": ["Isolate", "Monitor"],
         "required": True},
        {"formType": "datetime", "name": "review_at", "label": "Review at"},
    ]
    options = [
        {"option": "Approve", "step_iri": "/api/3/workflow_steps/approve-step"},
        {"option": "Reject", "step_iri": "/api/3/workflow_steps/reject-step"},
    ]
    card = to_card(_schema(inputs), options, "wf1_input7_step3")

    ids = [i for i in _ids(card["body"]) if not i.endswith("__fsr_time")]
    assert ids == ["reason", "action", "review_at__fsr_date"]
    assert [a["title"] for a in card["actions"]] == ["Approve", "Reject"]
    assert [a["type"] for a in card["actions"]] == ["Action.Submit", "Action.Submit"]
    assert card["actions"][0]["data"] == {"value": "/api/3/workflow_steps/approve-step",
                                          "action_id": "wf1_input7_step3"}
    assert card["actions"][1]["data"] == {"value": "/api/3/workflow_steps/reject-step",
                                          "action_id": "wf1_input7_step3"}


def test_card_without_response_options_has_no_actions():
    card = to_card(_schema([{"formType": "text", "name": "q", "label": "Q"}]), [], "ctx")
    assert card["actions"] == []
    assert any(b.get("id") == "q" for b in card["body"])


def test_card_with_no_inputs_still_carries_its_buttons():
    card = to_card(_schema([]), [{"option": "Acknowledge", "step_iri": "/s/1"}], "ctx")
    assert len(card["body"]) == 1
    assert card["actions"][0]["title"] == "Acknowledge"


def test_action_button_shape_is_action_submit():
    button = conv.convert_action_button_schema("Go", "/s/9", "wf_i_s")
    assert button == {"type": "Action.Submit", "title": "Go",
                      "data": {"value": "/s/9", "action_id": "wf_i_s"}}


def test_text_block_is_small_bold_heading_wrapping():
    block = conv.convert_text_block_schema("Heading")
    assert block == {"type": "TextBlock", "text": "Heading", "size": "small", "wrap": True,
                     "weight": "bolder", "style": "heading"}


@pytest.mark.parametrize("name", ["a", "with_underscore", "UPPER"])
def test_input_ids_are_the_variable_name_verbatim(name):
    block = generate({"formType": "text", "name": name, "label": "L"})
    assert _input(block)["id"] == name


# ---------------------------------------------------------------------------
# Picklists / lookups / password / rich text (options fetched off the box)
# ---------------------------------------------------------------------------

SEVERITY_ITEMS = [
    {"title": "Low", "value": "Low"},
    {"title": "Medium", "value": "Medium"},
    {"title": "High", "value": "High"},
]


def test_picklist_becomes_a_choiceset_from_the_resolved_items():
    block = generate({"formType": "picklist", "name": "sev", "label": "Severity",
                      "picklist": "Severity"},
                     picklist_resolver=lambda name: SEVERITY_ITEMS)
    field = _input(block)
    assert field["type"] == "Input.ChoiceSet"
    assert field["choices"] == SEVERITY_ITEMS
    assert "isMultiSelect" not in field


def test_picklist_default_item_value_is_preselected():
    block = generate({"formType": "picklist", "name": "sev", "label": "Severity",
                      "picklist": "Severity", "defaultValue": {"itemValue": "High"}},
                     picklist_resolver=lambda name: SEVERITY_ITEMS)
    assert _input(block)["value"] == "High"


def test_multiselectpicklist_is_a_multi_choicerset_without_a_value():
    # The Bot Framework activity endpoint rejects a ChoiceSet `value` that is
    # a list, so a multi field ships with isMultiSelect and NO value key.
    block = generate({"formType": "multiselectpicklist", "name": "sevs", "label": "Severities",
                      "picklist": "Severity", "defaultValue": ["Low"]},
                     picklist_resolver=lambda name: SEVERITY_ITEMS)
    field = _input(block)
    assert field["type"] == "Input.ChoiceSet" and field["isMultiSelect"] is True
    assert "value" not in field


def test_picklist_without_a_resolver_renders_an_answerable_text_fallback():
    block = generate({"formType": "picklist", "name": "sev", "label": "Severity",
                      "picklist": "Severity"})
    field = _input(block)
    assert field["type"] == "Input.Text"
    assert "Severity" in field["placeholder"]


def test_picklist_that_resolves_to_nothing_falls_back_to_text():
    block = generate({"formType": "picklist", "name": "sev", "label": "Severity",
                      "picklist": "Missing"},
                     picklist_resolver=lambda name: [])
    assert _input(block)["type"] == "Input.Text"


def test_lookup_with_a_complete_module_listing_is_a_choicerset():
    block = generate({"formType": "lookup", "name": "lead", "label": "Lead", "type": "people"},
                     lookup_resolver=lambda module: (
                         [{"title": "Alicia Archer", "value": "/api/3/people/u1"}], 1))
    field = _input(block)
    assert field["type"] == "Input.ChoiceSet"
    assert field["choices"] == [{"title": "Alicia Archer", "value": "/api/3/people/u1"}]


def test_lookup_with_an_unbounded_module_is_a_text_iri_field():
    block = generate({"formType": "lookup", "name": "lead", "label": "Lead", "type": "indicators"},
                     lookup_resolver=lambda module: (
                         [{"title": "i1", "value": "/api/3/indicators/1"}], 10_000))
    field = _input(block)
    assert field["type"] == "Input.Text"
    assert field["placeholder"] == "Record IRI, e.g. /api/3/indicators/<uuid>"


def test_lookup_without_a_resolver_is_a_text_iri_field():
    block = generate({"formType": "lookup", "name": "lead", "label": "Lead", "type": "people"})
    assert _input(block)["type"] == "Input.Text"


def test_password_is_a_masked_text_input():
    field = _input(generate({"formType": "password", "name": "pw", "label": "Password"}))
    assert field["type"] == "Input.Text" and field["isPassword"] is True


@pytest.mark.parametrize("form_type", ["richtext", "html"])
def test_rich_text_types_are_multiline_text(form_type):
    field = _input(generate({"formType": form_type, "name": "rt", "label": "RT"}))
    assert field["type"] == "Input.Text" and field["isMultiline"] is True


def test_required_picklist_marks_the_fallback_required():
    block = generate({"formType": "picklist", "name": "sev", "label": "Severity",
                      "picklist": "Severity", "required": True})
    assert _input(block)["isRequired"] is True
    assert block[0]["text"] == "Severity *(required)"
