""" Copyright start
  Copyright (C) 2008 - 2026 Fortinet Inc.
  All rights reserved.
  FORTINET CONFIDENTIAL & FORTINET PROPRIETARY SOURCE CODE
  Copyright end """


import requests, re
from datetime import datetime
from log_helper import logger
import sys
from os.path import abspath
from config import DefaultConfig as CONFIG
from constants import (MSG_PLAYBOOK_FAILURE, HELP_MESSAGE,
                       PLAYBOOK_RESUME_ERROR_MESSAGE, MSG_BOT_PLAYBOOK_NOT_FOUND, MSG_CMD_ACK,
                       PLAYBOOKS_QUERY_API, TRIGGER_PLAYBOOK_API, RESUME_PLAYBOOK_API, BOT_ENABLE_TAG, STATIC_DOT, WELL_KNOWN_TAGS, MSG_COMMANDS_NOT_AVAILABLE)
sys.path.append(abspath('/opt/cyops-integrations/integrations'))
from integrations.crudhub import make_request


def make_rest_call(method, url, payload=None):
    try:
        return make_request(url, method, body=payload, __async=True, verify=False)
    except requests.exceptions.Timeout:
        logger.error("Request to url {} timed out".format(url))
    except requests.exceptions.RequestException as e:
        logger.exception(e)
    return {"totalItems": 0}


def identify_playbook_containing_required_tags(workflows, tags=[], command=None):
    if not command:
        all_tags = []
        for workflow in workflows:
            for tag in workflow.get('recordTags'):
                if tag == "bot_enabled":
                    pass
                else:
                    all_tags.append(tag)
        return list(set(all_tags))
    for workflow in workflows:
        if all(tag in workflow.get('recordTags') for tag in tags):
            return workflow


def get_bot_enabled_playbooks(command=None):
    tags_list = ['bot_enabled']
    if command:
        tags_list = ['bot_enabled', command]
    payload = {
        "logic": "AND",
        "filters": [
            {
                "type": "primitive",
                "field": "recordTags",
                "value": tags_list,
                "operator": "in"
            },
            {
                "type": "primitive",
                "field": "isActive",
                "value": "True",
                "operator": "eq"
            }
        ],
        "sort": [
            {
                "field": "id",
                "direction": "DESC"
            }
        ]
    }

    response = make_rest_call('POST', PLAYBOOKS_QUERY_API, payload)
    if not response.get('hydra:member', None):
        return None
    return identify_playbook_containing_required_tags(response['hydra:member'], tags_list, command)


def trigger_bot_playbook(playbook, metadata=None):
    url = TRIGGER_PLAYBOOK_API.format(playbook['uuid'])
    payload = {
        "_eval_input_params_from_env": True,
        'env': dict(zip(playbook['parameters'], metadata)),
        "runtime_tags": BOT_ENABLE_TAG
    }
    payload['env']['bot_context'] = metadata

    response = make_rest_call('POST', url, payload)
    return response['task_id']

def convert_datetime_to_epoch(date_key, value,card_response):
    try:
        date_value = datetime.strptime(f"{value} {card_response[date_key + '__fsr_time']}", "%Y-%m-%d %H:%M")
    except:
        date_value = datetime.strptime(f"{value}", "%Y-%m-%d")
    return  date_value.timestamp()

def extract_datetime_and_convert_into_epoch(card_response):
    try:
        date_time_values = {}
        for key, value in list(card_response.items()):
            if key.endswith('__fsr_date'):
                date_key = key.replace('__fsr_date', '')
                date_time_values[date_key] = convert_datetime_to_epoch(date_key, value,card_response)
                card_response.pop(key)
        for key, value in list(card_response.items()):
            if key.endswith('__fsr_time'):
                card_response.pop(key)
        card_response.update(date_time_values)
        return card_response
    except Exception as err:
        logger.warn('failed to converting epoch time: {}'.format(err))

def resume_playbook(action_payload):
    context = action_payload.get("card_values").get("action_id")
    [workflow_id, input_id, step_id] = context.split('_')
    card_data = extract_datetime_and_convert_into_epoch(action_payload.get("card_values",{}))
    step_iri = action_payload.get("card_values").get("value")
    if card_data.get("value"):
        del card_data["value"]
    if card_data.get("action_id"):
        del card_data["action_id"]
    resume_payload = {
        "input": card_data,
        "step_id": step_id,
        "manual_input_id": input_id,
        "step_iri": step_iri
    }
    url = RESUME_PLAYBOOK_API.format(workflow_id)
    response = make_rest_call('POST', url, resume_payload)
    if response.get('totalItems') == 0:
        return PLAYBOOK_RESUME_ERROR_MESSAGE
    logger.debug('Resumed playbook successfully executed')
    return "Input submitted successfully"


def process_command(command, metadata=None):
    try:
        logger.debug("Executing command: " + command)
        playbook_tag = ""
        pattern = r"<at>(.*?)</at>"
        app_name = re.search(pattern, command).group(1) if re.search(pattern, command) else ''
        if "fortisoar" in app_name.lower():
            split_command_list = re.split(pattern, command)
            command = [item.strip() for item in split_command_list[2:] if item.strip()]
        splitter_command = "".join(command).split(" ") if command else None
        command = splitter_command[0].lower() if splitter_command else None
        command_input = " ".join(splitter_command[1:]) if splitter_command and len(splitter_command) > 1 else None
        command = 'help' if not command else command
        if command == "createalert":
            playbook_tag = CONFIG.CREATE_ALERT_TAG
        elif command == "createindicator":
            playbook_tag = CONFIG.CREATE_INDICATOR_TAG
            if command_input:
                metadata["indicator"] = command_input
        elif command == "enrichip":
            playbook_tag = CONFIG.ENRICH_PLAYBOOK_TAG
            if command_input:
                metadata["enrich_ip_input"] = command_input
        elif command == "invokeplaybook":
            playbook_tag = command_input
            if not playbook_tag:
                return "Tag should not be empty or null."
        elif command == "availablecommands":
            bot_enabled_playbooks = get_bot_enabled_playbooks(playbook_tag)
            bot_enabled_playbooks = [ bot_tag_paybook for bot_tag_paybook in bot_enabled_playbooks if not bot_tag_paybook in WELL_KNOWN_TAGS]
            if bot_enabled_playbooks:
                available_commands = "\n\n".join([f"{STATIC_DOT}InvokePlaybook {tag}" for tag in bot_enabled_playbooks])
                return f"**Available Bot Commands** :\n\n{available_commands}"
            else:
                return MSG_COMMANDS_NOT_AVAILABLE
        elif command == "resume_playbook":
            return resume_playbook(metadata)
        elif command == "help":
            return HELP_MESSAGE
        else:
            return "Command not found!"
        logger.debug('Searching for bot playbooks based on tags: {}'.format(playbook_tag))
        playbook = get_bot_enabled_playbooks(playbook_tag)
        if not playbook:
            logger.error(MSG_BOT_PLAYBOOK_NOT_FOUND.format(playbook_tag))
            return MSG_BOT_PLAYBOOK_NOT_FOUND.format(playbook_tag)
        logger.debug(f"Triggering the playbook \"{playbook['name']}\"")
        task_id = trigger_bot_playbook(playbook, metadata=metadata)
        logger.debug(f"Playbook \"{playbook['name']}\" triggered with task_id {task_id}")
        return MSG_CMD_ACK

    except Exception as error:
        logger.exception(error)
        return f"{MSG_PLAYBOOK_FAILURE}"

