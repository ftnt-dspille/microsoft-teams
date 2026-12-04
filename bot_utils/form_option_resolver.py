"""Resolve the choices for form fields whose options do not ride on the row.

A ``picklist`` / ``multiselectpicklist`` manual-input variable names the
managed list it is bound to (``picklist: <name>`` on API-authored steps, or a
``listName__name`` filter inside ``dataSource.query`` on designer-authored
steps); a ``lookup`` variable names the target module in ``type``
(``type: people``). Neither carries the choices on the row, so the card
builder must fetch them from the box at build time to render a real dropdown.

Everything here is pure: callers pass a ``get_page`` callable
(``get_page(url, params) -> {"hydra:member": [...], "hydra:totalItems": n}``)
and the tests pass a fake. The transport (crudhub in-box, pyfsr in the
standalone listener) stays on the caller's side.

Picklists resolve via two UNFILTERED bulk GETs (the picklist-name map, then
every picklist item) and are grouped client-side -- deliberately not via
``/api/query/`` filters, so resolution works regardless of the box's query
API state. A lookup takes one capped page of the target module and reports
the total, so the card builder can decide between a complete dropdown and a
free-text IRI field (an unbounded module would otherwise render a misleading
partial list).
"""

import re

#: The hydra ``$limit`` pyfsr uses for "everything in one page" (int32 max).
BULK_LIMIT = 2147483647

#: How many module records a lookup dropdown is willing to enumerate. A module
#: bigger than this is treated as unbounded and falls back to free text.
LOOKUP_CAP = 50

_MODULE_RE = re.compile(r"^[a-z][a-z0-9_]*$")

#: ``type`` values that are not module names (guards against a malformed row
#: building a bogus URL).
_NON_MODULES = {"lookup", "picklists", "string", "integer", "number",
                "boolean", "array", "object"}


def _members(page):
    """The ``hydra:member`` rows of a page (``[]`` for anything odd)."""
    if not isinstance(page, dict):
        return []
    members = page.get("hydra:member")
    return members if isinstance(members, list) else []


def picklist_name_from_variable(variable):
    """The managed picklist name a variable is bound to, or ``None``.

    Handles both wire shapes: the ``picklist: <name>`` key the API authoring
    path writes, and the designer's ``dataSource.query.filters`` entry
    (``{"field": "listName__name", "operator": "eq", "value": <name>}``).
    """
    if not isinstance(variable, dict):
        return None
    name = variable.get("picklist")
    if isinstance(name, str) and name:
        return name
    source = variable.get("dataSource")
    if isinstance(source, dict):
        query = source.get("query") or {}
        for flt in query.get("filters") or []:
            if isinstance(flt, dict) and flt.get("field") == "listName__name":
                value = flt.get("value")
                if isinstance(value, str) and value:
                    return value
    return None


def lookup_module_from_variable(variable):
    """The target module of a ``lookup`` variable, or ``None``.

    ``type`` carries the module name (``people``, ``alerts``); anything that
    is not a module-shaped name is refused so a malformed row cannot build a
    bad URL.
    """
    if not isinstance(variable, dict):
        return None
    module = variable.get("type")
    if not isinstance(module, str) or module in _NON_MODULES:
        return None
    if not _MODULE_RE.match(module):
        return None
    return module


def picklist_choices(list_name, get_page):
    """``[{"title": ..., "value": <itemValue>}, ...]`` for one managed list.

    ``value`` is the ``itemValue``: that is what the resume path submits and
    what module record fields store, so a picked option round-trips without
    translation. ``title`` prefers the item's ``display`` label when the box
    provides one and falls back to ``itemValue``.
    """
    names_page = get_page("/api/3/picklist_names/?format=json", {"$limit": BULK_LIMIT})
    iri_to_name = {}
    for member in _members(names_page):
        iri, name = member.get("@id"), member.get("name")
        if iri and name:
            iri_to_name[iri] = name

    items = []
    for member in _members(get_page("/api/3/picklists/?format=json", {"$limit": BULK_LIMIT})):
        if iri_to_name.get(member.get("listName")) != list_name:
            continue
        value = member.get("itemValue")
        if not isinstance(value, str) or not value:
            continue
        items.append({
            "title": member.get("display") or value,
            "value": value,
            "order": member.get("orderIndex") if isinstance(member.get("orderIndex"), int) else 0,
        })
    items.sort(key=lambda item: item["order"])
    return [{"title": item["title"], "value": item["value"]} for item in items]


def module_record_choices(module, get_page, limit=LOOKUP_CAP):
    """``([{"title": ..., "value": <IRI>}, ...], total)`` for a lookup module.

    ``value`` is the record's ``@id`` IRI -- the shape FortiSOAR stores for
    lookup fields. ``total`` is the module's full record count, so the caller
    can tell a complete listing from a capped one.
    """
    page = get_page("/api/3/%s/?format=json" % module, {"$limit": limit})
    total = page.get("hydra:totalItems") if isinstance(page, dict) else None
    if not isinstance(total, int):
        total = len(_members(page))
    choices = []
    for member in _members(page):
        iri = member.get("@id")
        if not iri:
            continue
        title = None
        for key in ("name", "email", "itemValue"):
            if isinstance(member.get(key), str) and member.get(key):
                title = member.get(key)
                break
        choices.append({"title": title or iri.rsplit("/", 1)[-1], "value": iri})
    return choices, total
