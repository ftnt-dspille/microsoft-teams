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


def generate_msteams_adaptive_cards_schema(input_details):
    input_type = input_details.get('formType')
    label = input_details.get('label')
    default_value = input_details.get('defaultValue', "")
    required = input_details.get('required', False)
    if required:
        label = label + " *(required)"
    name = input_details.get('name')
    options = input_details.get('options', [])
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


def convert_manual_input_schema_to_adaptive_card(input_schema, response_options, manual_input_context):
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
        input_block = generate_msteams_adaptive_cards_schema(input_variable)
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
