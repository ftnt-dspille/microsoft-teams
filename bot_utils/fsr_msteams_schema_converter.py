def convert_action_button_schema(button_text, button_value, manual_input_context):
    return {
        "type": "Action.Submit",
        "title": button_text,
        "data": {
            "value": button_value,
            "action_id": manual_input_context
        }
    }


def convert_text_block_schema(label):
    return {
        "type": "TextBlock",
        "text": label,
        "size": "small",
        "wrap": True,
        "weight": "bolder",
        "style": "heading"
    }


def convert_integer_input_schema(name, label, default_value='',required=False):
    text_block = convert_text_block_schema(label)
    return [text_block,
            {
                "type": "Input.Number",
                "placeholder": "Enter Integer",
                "value": default_value,
                "id": name,
                "isRequired": required,
                "errorMessage": "This field is required."
            }]


def convert_text_input_schema(name, label, default_value='', required=False):
    if not default_value:
        default_value = ''
    return [convert_text_block_schema(label),
            {
                "type": "Input.Text",
                "placeholder": "Write something",
                "value": default_value,
                "id": name,
                "isRequired": required,
                "errorMessage": "This field is required."
            }]


def convert_textarea_input_schema(name, label, default_value='',required=False):
    return [
        convert_text_block_schema(label),
        {
            "type": "Input.Text",
            "id": name,
            "placeholder": "Enter text",
            "isMultiline": True,
            "style": "text",
            "value": default_value,
            "isRequired": required,
            "errorMessage": "This field is required."
        }]


def convert_email_input_schema(name, label, default_value='',required=False):
    return [convert_text_block_schema(label),
            {
                "type": "Input.Text",
                "id": name,
                "placeholder": "Enter your email",
                "inputType": "email",
                "value": default_value,
                "isRequired": required,
                "errorMessage": "This field is required."
            }]


def convert_url_input_schema(name, label, default_value='', required=False):
    block = [
        convert_text_block_schema(label),
        {
            "type": "Input.Text",
            "id": name,
            "placeholder": "Enter URL",
            "inputType": "url",
            "value": default_value or '',
            "isRequired": required,
            "errorMessage": "This field is required."
        }]
    return block


def convert_dynamic_list_schema(name, label, options, default_value="", required=False):
    return [
        convert_text_block_schema(label),
        {
            "type": "Input.ChoiceSet",
            "id": name,
            "choices": [{'title': item, 'value': item} for item in options],
            # Preselect the default when it is one of the options; otherwise nothing is preselected.
            "value": default_value if default_value in options else "select",
            "isRequired": required,
            "errorMessage": "This field is required."
        }
    ]


def convert_datetime_input_schema(name, label,required=False, input_type='datetime'):
    if input_type == 'datetime':
        block = [convert_text_block_schema(label),
                 {
                     "type": "ColumnSet",
                     "columns": [
                         {
                             "type": "Column",
                             "width": "stretch",
                             "items": [
                                 {

                                     "type": "Input.Date",
                                     "title": "Select Date",
                                     "id": name + '__fsr_date',
                                     "isRequired": required,
                                     "errorMessage": "This field is required."
                                 }
                             ]
                         },
                         {
                             "type": "Column",
                             "width": "stretch",
                             "items": [
                                 {
                                     "type": "Input.Time",
                                     "title": "Select Time",
                                     "id": name + '__fsr_time',
                                     "placeholder":"Select Time",
                                     "isRequired": required,
                                     "errorMessage": "This field is required."
                                 }
                             ]
                         }
                     ]
                 }

                 ]
        return block

    if input_type == 'date':
        return [
            convert_text_block_schema(label),
            {
                "type": "Input.Date",
                "id": name + '__fsr_date',
                "title": "Select Date",
                "isRequired": required,
                "errorMessage": "This field is required."
            }
        ]


def convert_checkboxes_schema(name, label, default_value=False, required=False):
    checked = default_value is True or str(default_value).lower() == "true"
    return [
            {
                "type": "Input.Toggle",
                "id": name,
                "title": label,
                "valueOn": "true",
                "valueOff": "false",
                "value": "true" if checked else "false",
                "isRequired": required,
                "errorMessage": "This field is required."
            }
            ]


def convert_picklist_input_schema(name, label, items, default_value="", required=False, multi=False):
    """A managed picklist as a real dropdown.

    ``items`` is ``[{"title": ..., "value": <itemValue>}, ...]`` from
    ``form_option_resolver.picklist_choices``. ``value`` is the ``itemValue``
    string the resume path submits -- for ``multi`` (a multiselectpicklist
    field) it is the list of chosen ``itemValue``s, which FortiSOAR stores as
    a list. Preselects the field's default when it is one of the options.
    """
    values = [item["value"] for item in items]
    defaults = _default_item_values(default_value)
    if multi:
        # ``isMultiSelect`` with NO ``value``: the Bot Framework activity
        # endpoint rejects a ChoiceSet ``value`` that is a list (live-verified:
        # 400 BadSyntax "field is in the wrong format: value"), so the default
        # cannot be preselected. The user picks; the submitted value still
        # arrives as a list, which the resume path forwards verbatim.
        field = {
            "type": "Input.ChoiceSet",
            "id": name,
            "choices": items,
            "isMultiSelect": True,
            "isRequired": required,
            "errorMessage": "This field is required."
        }
    else:
        value = defaults[0] if defaults and defaults[0] in values else "select"
        field = {
            "type": "Input.ChoiceSet",
            "id": name,
            "choices": items,
            "value": value,
            "isRequired": required,
            "errorMessage": "This field is required."
        }
    return [convert_text_block_schema(label), field]


def convert_lookup_input_schema(name, label, choices, total, module, required=False):
    """A lookup field.

    A real dropdown when the box gave a complete listing (``total`` fits the
    fetched ``choices``); otherwise a free-text field where the responder
    types the record IRI -- the shape FortiSOAR stores for lookup fields.
    Both paths submit a value the resume path accepts verbatim.
    """
    if choices and total is not None and total <= len(choices):
        return [
            convert_text_block_schema(label),
            {
                "type": "Input.ChoiceSet",
                "id": name,
                "choices": choices,
                "value": "select",
                "isRequired": required,
                "errorMessage": "This field is required."
            }
        ]
    placeholder = "Record IRI, e.g. /api/3/%s/<uuid>" % module
    return [convert_text_block_schema(label),
            {
                "type": "Input.Text",
                "id": name,
                "placeholder": placeholder,
                "value": "",
                "isRequired": required,
                "errorMessage": "This field is required."
            }]


def convert_password_input_schema(name, label, default_value='', required=False):
    return [convert_text_block_schema(label),
            {
                "type": "Input.Text",
                "id": name,
                "placeholder": "Enter value",
                "isPassword": True,
                "value": default_value or '',
                "isRequired": required,
                "errorMessage": "This field is required."
            }]


def convert_richtext_input_schema(name, label, default_value='', required=False):
    """richtext/html: no rich editor exists in Adaptive Cards, so a multiline
    text field carries the (HTML) content verbatim."""
    return [convert_text_block_schema(label),
            {
                "type": "Input.Text",
                "id": name,
                "placeholder": "Enter text",
                "isMultiline": True,
                "style": "text",
                "value": default_value or '',
                "isRequired": required,
                "errorMessage": "This field is required."
            }]


def _default_item_values(default_value):
    """The itemValue(s) a default carries, in the shapes the box emits:
    a plain string, a picklist item object (``itemValue`` key), or a list of
    either (multiselectpicklist defaults)."""
    if default_value is None or default_value == "":
        return []
    if isinstance(default_value, str):
        return [default_value]
    if isinstance(default_value, dict):
        value = default_value.get("itemValue")
        return [value] if isinstance(value, str) and value else []
    if isinstance(default_value, list):
        out = []
        for item in default_value:
            out.extend(_default_item_values(item))
        return out
    return []


def _picklist_field(input_details, picklist_resolver):
    """A picklist/multiselectpicklist field: a dropdown when the box could
    supply its options, else a free-text field that stays answerable (the
    typed value resumes verbatim)."""
    from . import form_option_resolver
    name = input_details.get('name')
    label = _field_label(input_details)
    required = input_details.get('required', False)
    list_name = form_option_resolver.picklist_name_from_variable(input_details)
    items = []
    if list_name and picklist_resolver is not None:
        try:
            items = picklist_resolver(list_name) or []
        except Exception:
            items = []
    if items:
        return convert_picklist_input_schema(
            name, label, items,
            input_details.get('defaultValue', ""),
            required, multi=input_details.get('formType') == 'multiselectpicklist')
    placeholder = "Option value (choices unavailable)" + (
        (" for " + list_name) if list_name else "")
    return [convert_text_block_schema(label),
            {
                "type": "Input.Text",
                "id": name,
                "placeholder": placeholder,
                "value": input_details.get('defaultValue') or '',
                "isRequired": required,
                "errorMessage": "This field is required."
            }]


def _lookup_field(input_details, lookup_resolver):
    """A lookup field: a dropdown for a small module, free text otherwise
    (the responder types the record IRI; the value resumes verbatim)."""
    from . import form_option_resolver
    name = input_details.get('name')
    label = _field_label(input_details)
    required = input_details.get('required', False)
    module = form_option_resolver.lookup_module_from_variable(input_details)
    choices, total = [], None
    if module and lookup_resolver is not None:
        try:
            choices, total = lookup_resolver(module) or ([], None)
        except Exception:
            choices, total = [], None
    return convert_lookup_input_schema(name, label, choices, total, module or 'record', required)


def _field_label(input_details):
    label = input_details.get('label') or ''
    if input_details.get('required', False):
        label = label + " *(required)"
    return label


def generate_msteams_adaptive_cards_schema(input_details, picklist_resolver=None, lookup_resolver=None):
    input_type = input_details.get('formType')
    label = input_details.get('label')
    default_value = input_details.get('defaultValue', "")
    required = input_details.get('required', False)
    if required:
        label = label + " *(required)"
    name = input_details.get('name')
    options = input_details.get('options', [])
    if input_type in ('picklist', 'multiselectpicklist'):
        return _picklist_field(input_details, picklist_resolver)
    elif input_type == 'lookup':
        return _lookup_field(input_details, lookup_resolver)
    elif input_type == 'password':
        return convert_password_input_schema(name, label, default_value, required)
    elif input_type in ('richtext', 'html'):
        return convert_richtext_input_schema(name, label, default_value, required)
    text_inputs = ["filehash", "domain", "ipv4", "ipv6", "text", "phone"]
    if input_type in text_inputs:
        return convert_text_input_schema(name, label, default_value, required)
    elif input_type == 'integer' or input_type == 'decimal':
        return convert_integer_input_schema(name, label, default_value, required)
    elif input_type == 'textarea':
        return convert_textarea_input_schema(name, label, default_value, required)
    elif input_type == 'email':
        return convert_email_input_schema(name, label, default_value, required)
    elif input_type == 'url':
        return convert_url_input_schema(name, label, default_value, required)
    elif input_type == 'dynamicList':
        return convert_dynamic_list_schema(name, label, options, default_value, required)
    elif input_type == 'datetime' or input_type == 'date':
        return convert_datetime_input_schema(name, label,required, input_type=input_type)
    elif input_type == 'checkbox':
        return convert_checkboxes_schema(name, label, default_value, required)
    else:
        return []


def convert_manual_input_schema_to_adaptive_card(input_schema, response_options, manual_input_context,
                                                 picklist_resolver=None, lookup_resolver=None):
    """``picklist_resolver`` / ``lookup_resolver`` fetch the choices for fields
    whose options live on the box (see ``form_option_resolver``); without them
    those fields still render -- as answerable free-text fallbacks."""
    title_block = {
        "type": "TextBlock",
        "text": "",
        "wrap": True
    }
    card_schema = {
        "type": "AdaptiveCard",
        "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
        "version": "1.4",
        "body": [],
        "actions": []
    }
    title_text = "**" + input_schema['title'] + "**" + '\n\n' + input_schema['description']
    title_block['text'] = title_text
    card_schema.get('body', []).append(title_block)
    input_variables = input_schema['inputVariables']
    for input_variable in input_variables:
        input_block = generate_msteams_adaptive_cards_schema(
            input_variable,
            picklist_resolver=picklist_resolver,
            lookup_resolver=lookup_resolver)
        if input_block:
            if type(input_block) is list:
                card_schema.get('body', []).extend(input_block)
            else:
                card_schema.get('body', []).append(input_block)
    for response_input in response_options:
        button_block = convert_action_button_schema(response_input.get(
            'option'), response_input.get('step_iri'), manual_input_context)
        card_schema.get('actions', []).append(button_block)
    return card_schema
