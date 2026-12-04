"""form_option_resolver -- choosing the options for picklist/lookup fields.

The converter renders picklists and lookups as real dropdowns from choices
fetched off the box; these tests pin the pure resolution logic against a fake
``get_page`` (the in-box transport is crudhub, the standalone's is pyfsr --
neither is exercised here).
"""
from __future__ import annotations

import importlib

resolver = importlib.import_module("microsoft_teams_v2.bot_utils.form_option_resolver")


def _page(members, total=None):
    return {"hydra:member": members, "hydra:totalItems": total if total is not None else len(members)}


class FakeBox:
    """A two-page box: picklist names, picklist items, and one module page."""

    def __init__(self, module_members=None, module_total=None):
        self.module_members = module_members if module_members is not None else []
        self.module_total = module_total
        self.calls = []

    def __call__(self, url, params=None):
        self.calls.append((url, params))
        if url.startswith("/api/3/picklist_names"):
            return _page([
                {"@id": "/api/3/picklist_names/sev", "name": "Severity"},
                {"@id": "/api/3/picklist_names/other", "name": "Other"},
            ])
        if url.startswith("/api/3/picklists"):
            return _page([
                {"@id": "/api/3/picklists/h", "itemValue": "High", "display": None,
                 "orderIndex": 3, "listName": "/api/3/picklist_names/sev"},
                {"@id": "/api/3/picklists/m", "itemValue": "Medium", "display": "Med display",
                 "orderIndex": 2, "listName": "/api/3/picklist_names/sev"},
                {"@id": "/api/3/picklists/l", "itemValue": "Low", "display": None,
                 "orderIndex": 1, "listName": "/api/3/picklist_names/sev"},
                {"@id": "/api/3/picklists/x", "itemValue": "Nope", "display": None,
                 "orderIndex": 0, "listName": "/api/3/picklist_names/other"},
            ])
        if url.startswith("/api/3/people"):
            return _page(self.module_members, self.module_total)
        raise AssertionError("unexpected url: " + url)


def test_picklist_name_from_the_api_authoring_key():
    assert resolver.picklist_name_from_variable({"picklist": "Severity"}) == "Severity"


def test_picklist_name_from_the_designer_data_source():
    variable = {"dataSource": {"model": "picklists", "query": {"filters": [
        {"field": "listName__name", "operator": "eq", "value": "Severity"},
        {"field": "orderIndex", "operator": "order", "value": "ASC"},
    ]}}}
    assert resolver.picklist_name_from_variable(variable) == "Severity"


def test_picklist_name_is_none_when_neither_shape_is_there():
    assert resolver.picklist_name_from_variable({"formType": "picklist"}) is None
    assert resolver.picklist_name_from_variable({"picklist": ""}) is None


def test_lookup_module_reads_type_and_refuses_non_modules():
    assert resolver.lookup_module_from_variable({"type": "people"}) == "people"
    assert resolver.lookup_module_from_variable({"type": "lookup"}) is None
    assert resolver.lookup_module_from_variable({"type": "picklists"}) is None
    assert resolver.lookup_module_from_variable({"type": "../evil"}) is None
    assert resolver.lookup_module_from_variable({}) is None


def test_picklist_choices_group_order_and_title_fallback():
    box = FakeBox()
    choices = resolver.picklist_choices("Severity", box)
    assert choices == [
        {"title": "Low", "value": "Low"},
        {"title": "Med display", "value": "Medium"},
        {"title": "High", "value": "High"},
    ]
    # both bulk pages fetched unfiltered (no /api/query/ dependency)
    assert all(url.startswith("/api/3/") for url, _ in box.calls)
    assert not any("/api/query/" in url for url, _ in box.calls)


def test_picklist_choices_empty_list_returns_nothing():
    box = FakeBox()
    assert resolver.picklist_choices("Missing", box) == []


def test_module_record_choices_report_the_total():
    box = FakeBox(
        module_members=[
            {"@id": "/api/3/people/u1", "name": "Alicia Archer", "email": "a@example.com"},
            {"@id": "/api/3/people/u2"},
        ],
        module_total=11,
    )
    choices, total = resolver.module_record_choices("people", box)
    assert total == 11
    assert choices[0] == {"title": "Alicia Archer", "value": "/api/3/people/u1"}
    # a member without name/email falls back to the uuid segment
    assert choices[1]["title"] == "u2"
    assert box.calls[0][0] == "/api/3/people/?format=json"
    assert box.calls[0][1] == {"$limit": resolver.LOOKUP_CAP}


def test_module_record_choices_total_defaults_to_page_size():
    box = FakeBox(module_members=[{"@id": "/api/3/people/u1", "name": "x"}])
    choices, total = resolver.module_record_choices("people", box)
    assert total == 1 and len(choices) == 1


def test_get_page_receiving_none_or_garbage_is_tolerated():
    assert resolver.picklist_choices("Severity", lambda url, params=None: None) == []
    choices, total = resolver.module_record_choices("people", lambda url, params=None: "oops")
    assert choices == [] and total == 0
