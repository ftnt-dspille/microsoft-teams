import json
import re
import random
import string
from time import sleep as _real_sleep

from connectors.core.connector import get_logger, ConnectorError
from requests import exceptions as req_exceptions
from urllib.parse import unquote
from urllib.parse import urlencode as _urlencode

from .bot_handler import get_botframework_token
from .bot_rest_api import make_rest_call
from .bot_utils import form_option_resolver
from .bot_utils.fsr_msteams_schema_converter import convert_manual_input_schema_to_adaptive_card
from .constant import *
from .microsoft_api_auth import *

logger = get_logger('microsoft-teams')


# Throttling: a 429 is retried after the Retry-After delay (seconds). A missing or
# unparseable header falls back to RETRY_DEFAULT_SECONDS; any delay is capped at
# RETRY_CAP_SECONDS. After RETRY_MAX_ATTEMPTS the 429 is raised as a ConnectorError.
RETRY_MAX_ATTEMPTS = 4
RETRY_DEFAULT_SECONDS = 5
RETRY_CAP_SECONDS = 60
_sleep = _real_sleep


def _retry_after_seconds(response):
    headers = getattr(response, 'headers', None) or {}
    try:
        seconds = float(headers.get('Retry-After'))
    except (TypeError, ValueError):
        seconds = RETRY_DEFAULT_SECONDS
    return min(max(seconds, 0.0), RETRY_CAP_SECONDS)


def _graph_error_message(response):
    """'Response [status:reason Details: message]' for a Graph error reply. A body that is not JSON, or
    JSON without error.message, still names the status instead of failing inside the error path."""
    if response.text == "":
        return 'Response [{0}:{1}]'.format(response.status_code, response.reason)
    try:
        failure_msg = (response.json().get('error') or {}).get('message')
    except (ValueError, AttributeError):
        failure_msg = None
    if failure_msg:
        return 'Response [{0}:{1} Details: {2}]'.format(response.status_code, response.reason, failure_msg)
    return 'Response [{0}:{1}]'.format(response.status_code, response.reason)


def api_request(method, endpoint, connector_info, config, params=None, data=None, headers=None, flag=None, is_bot_api=False):
    # A fresh header dict per call: a shared default would carry one call's Authorization into the next.
    headers = dict(headers or {})
    try:
        if is_bot_api:
            # Normalize the join so the base works with or without a trailing slash; bot_api_url lets a
            # mock (or a relocated Bot Service endpoint) stand in without enabling the listener branch.
            base = (config.get("bot_api_url") or config.get("app_service_url") or "").rstrip("/")
            endpoint = base + "/" + endpoint if base else endpoint
            token = get_botframework_token(config, connector_info, config.get('config_id'))
            headers['Authorization'] = token
            headers['Content-Type'] = 'application/json'
            verify_ssl = config.get("verify_ssl")
        else:
            ms = MicrosoftAuth(config)
            endpoint = ms.host + "/" + API_VERSION + endpoint
            token = ms.validate_token(config, connector_info)
            headers['Authorization'] = token
            headers['Content-Type'] = 'application/json'
            headers['consistencylevel'] = 'eventual'
            verify_ssl = ms.verify_ssl
        try:
            attempt = 1
            while True:
                response = request(method, endpoint, headers=headers, params=params, data=data, verify=verify_ssl)
                logger.debug("API Status Code: {}".format(response.status_code))
                if response.status_code != 429 or attempt >= RETRY_MAX_ATTEMPTS:
                    break
                wait = _retry_after_seconds(response)
                logger.warning("Throttled (429), retry {} of {} in {}s".format(attempt, RETRY_MAX_ATTEMPTS - 1, wait))
                _sleep(wait)
                attempt += 1
            if response.status_code in [200, 201, 202, 204]:
                if response.text != "":
                    return response.json()
                else:
                    return dict()
            elif flag:
                flag = None
                raise ConnectorError("{0}".format(response.content))
            else:
                error_msg = _graph_error_message(response)
                logger.error(error_msg)
                raise ConnectorError(error_msg)
        except req_exceptions.SSLError:
            logger.error('An SSL error occurred')
            raise ConnectorError('An SSL error occurred')
        except req_exceptions.ConnectionError:
            logger.error('A connection error occurred')
            raise ConnectorError('A connection error occurred')
        except req_exceptions.Timeout:
            logger.error('The request timed out')
            raise ConnectorError('The request timed out')
        except req_exceptions.RequestException:
            logger.error('There was an error while handling the request')
            raise ConnectorError('There was an error while handling the request')
        except Exception as err:
            raise ConnectorError(str(err))
    except Exception as err:
        raise ConnectorError(str(err))


def check_payload(payload):
    updated_payload = {}
    for key, value in payload.items():
        if isinstance(value, dict):
            nested = check_payload(value)
            if len(nested.keys()) > 0:
                updated_payload[key] = nested
        elif value != '' and value is not None:
            updated_payload[key] = value
    return updated_payload


def create_user(config, params, connector_info):
    payload = {
        'accountEnabled': params.get('accountEnabled'),
        'displayName': params.get('displayName'),
        'mailNickname': params.get('mailNickname'),
        'userPrincipalName': params.get('userPrincipalName'),
        'passwordProfile': {
            'forceChangePasswordNextSignIn': params.get('forceChangePasswordNextSignIn'),
            'password': params.get('password')
        }
    }
    custom_attributes = params.get('custom_attributes')
    if custom_attributes:
        payload.update(custom_attributes)
    payload = check_payload(payload)
    response = api_request("POST", "/users", connector_info, config, data=json.dumps(payload))
    return response


def list_users(config, params, connector_info):
    search = params.get('$search')
    if search:
        search = '\"{0}\"'.format(search)
    payload = {
        '$filter': params.get('$filter'),
        '$search': search,
        '$select': params.get('$select'),
        '$orderBy': params.get('$orderBy'),
        '$top': params.get('$top'),
        '$count': 'true'
    }
    custom_attributes = params.get('custom_attributes')
    if custom_attributes:
        payload.update(custom_attributes)
    payload = check_payload(payload)
    response = api_request("GET", "/users", connector_info, config, params=payload)
    return response


def get_user_details(config, params, connector_info):
    endpoint = "/users/{0}".format(params.get('id'))
    response = api_request("GET", endpoint, connector_info, config)
    return response


def update_user(config, params, connector_info):
    id = params.pop('id')
    based_on = params.pop('based_on')
    endpoint = "/users/{0}".format(id)
    custom_attributes = params.pop('custom_attributes', '')
    if custom_attributes:
        params.update(custom_attributes)
    payload = check_payload(params)
    response = api_request("PATCH", endpoint, connector_info, config, data=json.dumps(payload))
    if response.get('message'):
        return response
    else:
        return {"message": "Successfully updated user {0}".format(id)}


def delete_user(config, params, connector_info):
    endpoint = "/users/{0}".format(params.get('id'))
    response = api_request("DELETE", endpoint, connector_info, config)
    if response.get('message'):
        return response
    else:
        return {"message": "Successfully deleted user {0}".format(params.get('id'))}


def create_group(config, params, connector_info):
    group_type = params.get('groupTypes')
    payload = {
        'mailEnabled': params.get('mailEnabled'),
        'displayName': params.get('displayName'),
        'securityEnabled': params.get('securityEnabled'),
        'mailNickname': params.get('mailNickname'),
        'description': params.get('description'),
        'visibility': params.get('visibility'),
        'groupTypes': group_type.split(",") if group_type else []
    }
    custom_attributes = params.get('custom_attributes')
    if custom_attributes:
        payload.update(custom_attributes)
    payload = check_payload(payload)
    response = api_request("POST", "/groups", connector_info, config, data=json.dumps(payload))
    return response


def get_groups(config, params, connector_info):
    group_id = params.pop('group_id', '')
    if group_id:
        endpoint = '/groups/{0}'.format(group_id)
    else:
        endpoint = '/groups'
    custom_attributes = params.pop('custom_attributes', '')
    if custom_attributes:
        params.update(custom_attributes)
    payload = check_payload(params)
    response = api_request("GET", endpoint, connector_info, config, params=payload)
    return response


def delete_group(config, params, connector_info):
    endpoint = "/groups/{0}".format(params.get('group_id'))
    response = api_request("DELETE", endpoint, connector_info, config)
    if response.get('message'):
        return response
    else:
        return {"message": "Successfully deleted group {0}".format(params.get('group_id'))}


def add_owner(config, params, connector_info):
    group_id = params.get('group_id')
    user_id = params.get('user_id')
    odata_id = 'https://graph.microsoft.com/v1.0/users/{0}'.format(user_id)
    data = {'@odata.id': odata_id}
    endpoint = '/groups/{0}/owners/$ref'.format(group_id)
    resp = api_request("POST", endpoint, connector_info, config, data=json.dumps(data))
    if resp.get('message'):
        return resp
    else:
        return {'status': 'success', 'message': 'Owner successfully added',
                'result': {'group_id': group_id, 'user_id': user_id}}


def get_group_owner(config, params, connector_info):
    payload = {}
    group_id = params.get('group_id')
    endpoint = '/groups/{0}/owners'.format(group_id)
    custom_attributes = params.get('custom_attributes')
    if custom_attributes:
        payload.update(custom_attributes)
    payload = check_payload(payload)
    return api_request("GET", endpoint, connector_info, config, params=payload)


def remove_group_owner(config, params, connector_info):
    group_id = params.get('group_id')
    user_id = params.get('owner_id')
    endpoint = '/groups/{0}/owners/{1}/$ref'.format(group_id, user_id)
    resp = api_request("DELETE", endpoint, connector_info, config)
    if resp.get('message'):
        return resp
    else:
        return {'status': 'success', 'message': 'Owner successfully removed',
                'result': {'group_id': group_id, 'owner_id': user_id}}


def add_member(config, params, connector_info):
    group_id = params.get('group_id')
    user_id = params.get('user_id')
    odata_id = 'https://graph.microsoft.com/v1.0/users/{0}'.format(user_id)
    data = {'@odata.id': odata_id}
    endpoint = '/groups/{0}/members/$ref'.format(group_id)
    resp = api_request("POST", endpoint, connector_info, config, data=json.dumps(data))
    if resp.get('message'):
        return resp
    else:
        return {'status': 'success', 'message': 'Member successfully added',
                'result': {'group_id': group_id, 'user_id': user_id}}


def get_group_member(config, params, connector_info):
    payload = {}
    group_id = params.get('group_id')
    member_id = params.get('user_id')
    if member_id:
        endpoint = '/groups/{0}/members/{1}'.format(group_id, member_id)
    else:
        endpoint = '/groups/{0}/members'.format(group_id)
    custom_attributes = params.get('custom_attributes')
    if custom_attributes:
        payload.update(custom_attributes)
    payload = check_payload(payload)
    response = api_request("GET", endpoint, connector_info, config, params=payload)
    return response


def remove_group_member(config, params, connector_info):
    group_id = params.get('group_id')
    user_id = params.get('user_id')
    endpoint = '/groups/{0}/members/{1}/$ref'.format(group_id, user_id)
    resp = api_request("DELETE", endpoint, connector_info, config)
    if resp.get('message'):
        return resp
    else:
        return {'status': 'success', 'message': 'Member successfully removed',
                'result': {'group_id': group_id, 'user_id': user_id}}


def create_channel(config, params, connector_info):
    group_id = params.pop('group_id')
    membership_type = params.get('membershipType')
    params.update({'membershipType': membership_type.lower()})
    custom_attributes = params.pop('custom_attributes', '')
    if custom_attributes:
        params.update(custom_attributes)
    payload = check_payload(params)
    endpoint = '/teams/{0}/channels'.format(group_id)
    return api_request("POST", endpoint, connector_info, config, data=json.dumps(payload))


def get_channel(config, params, connector_info):
    payload = {}
    group_id = params.get('group_id')
    channel_id = params.get('channel_id')
    if channel_id:
        endpoint = '/teams/{0}/channels/{1}'.format(group_id, channel_id)
    else:
        endpoint = '/teams/{0}/channels'.format(group_id)
    custom_attributes = params.get('custom_attributes')
    if custom_attributes:
        payload.update(custom_attributes)
    payload = check_payload(payload)
    resp = api_request("GET", endpoint, connector_info, config, params=payload)
    return {'value': [resp]} if isinstance(resp, dict) and 'value' not in resp else resp


def get_channel_messages(config, params, connector_info):
    group_id = params.get('group_id')
    channel_id = params.get('channel_id')
    message_id = params.get('message_id')
    if message_id:
        endpoint = '/teams/{0}/channels/{1}/messages/{2}'.format(group_id, channel_id, message_id)
    else:
        endpoint = '/teams/{0}/channels/{1}/messages'.format(group_id, channel_id)
    return api_request("GET", endpoint, connector_info, config)


def send_message(config, params, connector_info):
    group_id = params.get('group_id')
    channel_id = params.get('channel_id')
    message = params.get('message')
    message_type = params.get('message_type', '')
    if message_type.lower() == 'text':
        payload = {'body': {'content': message}}
    else:
        attachment_id = ''.join(random.choices(string.ascii_lowercase +
                                               string.digits, k=32))
        adaptive_card_schema = params.get('adaptive_card_schema')
        payload = {'body': {
            'content': "<attachment id=\"" + attachment_id + "\"></attachment>",
            'contentType': 'html'
        },
            "attachments": [
                {
                    "id": attachment_id,
                    "contentType": "application/vnd.microsoft.card.adaptive",
                    "content": json.dumps(adaptive_card_schema)
                }
            ]

        }
    endpoint = '/teams/{0}/channels/{1}/messages'.format(group_id, channel_id)
    return api_request("POST", endpoint, connector_info, config, data=json.dumps(payload))


def reply_messages(config, params, connector_info):
    group_id = params.get('group_id')
    channel_id = params.get('channel_id')
    message_id = params.get('message_id')
    message = params.get('message')
    data = {'body': {'content': message}}
    endpoint = '/teams/{0}/channels/{1}/messages/{2}/replies'.format(group_id,
                                                                     channel_id, message_id)
    return api_request("POST", endpoint, connector_info, config, data=json.dumps(data))


def messages_mention(config, params, connector_info):
    group_id = params.get('group_id')
    channel_id = params.get('channel_id')
    message = params.get('message')
    user_id = params.get('user_id')
    displayName = params.get('displayName')
    data = {
        'body': {
            'contentType': 'html',
            'content': str(message) + ' ' + '<at id=\"0\">' + displayName + '</at>'
        },
        'mentions': [
            {
                'id': 0,
                'mentionText': displayName,
                'mentioned': {
                    'user': {
                        'id': user_id,
                        'displayName': displayName,
                        'userIdentityType': 'aadUser'
                    }
                }
            }
        ]
    }
    endpoint = '/teams/{0}/channels/{1}/messages'.format(group_id, channel_id)
    return api_request("POST", endpoint, connector_info, config, data=json.dumps(data))


def create_team(config, params, connector_info):
    user_id = params.pop('user_id', '')
    if config.get('auth_type') == 'Without a User - Application Permission':
        member_data = {
            "members": [
                {
                    "@odata.type": "#microsoft.graph.aadUserConversationMember",
                    "roles": [
                        "owner"
                    ],
                    "user@odata.bind": "https://graph.microsoft.com/v1.0/users('{0}')".format(user_id)
                }
            ]
        }
        params.update(member_data)
    template = params.get('teamsTemplates') if params.get('teamsTemplates') else 'standard'
    if template:
        template = "https://graph.microsoft.com/v1.0/teamsTemplates('{0}')".format(template)
        params.update({'template@odata.bind': template})
        params.pop('teamsTemplates', '')
    custom_attributes = params.pop('custom_attributes', '')
    if custom_attributes:
        params.update(custom_attributes)
    data = check_payload(params)
    endpoint = '/teams'
    resp = api_request("POST", endpoint, connector_info, config, data=json.dumps(data))
    if resp.get('message'):
        return resp
    else:
        return {'status': 'success', 'message': 'Team successfully created', 'displayName': params.get('displayName')}


def list_user_joined_teams(config, params, connector_info):
    user_id = params.get('user_id')
    if config.get('auth_type') == 'Without a User - Application Permission':
        endpoint = '/users/{0}/joinedTeams'.format(user_id)
    else:
        endpoint = '/me/joinedTeams'
    return api_request("GET", endpoint, connector_info, config)


def get_team(config, params, connector_info):
    group_id = params.pop('group_id')
    endpoint = '/teams/{0}'.format(group_id)
    custom_attributes = params.pop('custom_attributes', '')
    if custom_attributes:
        params.update(custom_attributes)
    data = check_payload(params)
    return api_request("GET", endpoint, connector_info, config, params=data)


def update_team(config, params, connector_info):
    team_id = params.pop('id')
    custom_attributes = params.pop('custom_attributes', None)
    if custom_attributes:
        params.update(custom_attributes)
    data = check_payload(params)
    endpoint = '/teams/{0}'.format(team_id)
    resp = api_request("PATCH", endpoint, connector_info, config, data=json.dumps(data))
    if resp == {}:
        endpoint = '/teams/{0}'.format(team_id)
        resp = api_request("GET", endpoint, connector_info, config)
        if resp.get('message'):
            return resp
        else:
            return {'status': 'success', 'message': 'User properties successfully updated', 'result': resp}
    elif resp.get('message'):
        return resp
    else:
        return {'status': 'success', 'message': 'User properties successfully updated', 'result': resp}


def archive_team(config, params, connector_info):
    team_id = params.get('id')
    endpoint = '/teams/{0}/archive'.format(team_id)
    resp = api_request("POST", endpoint, connector_info, config)
    if resp.get('message'):
        return resp
    else:
        return {'status': 'success', 'message': 'Team successfully archived'}


def unarchive_team(config, params, connector_info):
    team_id = params.get('id')
    endpoint = '/teams/{0}/unarchive'.format(team_id)
    resp = api_request("POST", endpoint, connector_info, config)
    if resp.get('message'):
        return resp
    else:
        return {'status': 'success', 'message': 'Team successfully restore an archived'}


def clone_team(config, params, connector_info):
    team_id = params.pop('id')
    visibility = params.get('visibility')
    if visibility:
        params.update({'visibility': visibility.lower()})
    endpoint = '/teams/{0}/clone'.format(team_id)
    resp = api_request("POST", endpoint, connector_info, config, data=json.dumps(params))
    if resp.get('message'):
        return resp
    else:
        return {'status': 'success', 'message': 'Team successfully cloned'}


def create_meeting(config, params, connector_info):
    user_id = params.pop('user_id', '')
    custom_attributes = params.pop('custom_attributes', '')
    if custom_attributes:
        params.update(custom_attributes)
    data = check_payload(params)
    if config.get('auth_type') == 'Without a User - Application Permission':
        endpoint = '/users/{0}/onlineMeetings'.format(user_id)
    else:
        endpoint = '/me/onlineMeetings'
    resp = api_request("POST", endpoint, connector_info, config, data=json.dumps(data))
    return resp


def get_meeting(config, params, connector_info):
    payload = {}
    if config.get('auth_type') == 'Without a User - Application Permission':
        endpoint = '/users/{0}/onlineMeetings/{1}'.format(params.get('user_id'), params.get('meeting_id'))
    else:
        endpoint = '/me/onlineMeetings/{0}'.format(params.get('meeting_id'))
    custom_attributes = params.get('custom_attributes')
    if custom_attributes:
        payload.update(custom_attributes)
    payload = check_payload(payload)
    resp = api_request("GET", endpoint, connector_info, config, params=payload)
    return resp


def update_meeting(config, params, connector_info):
    user_id = params.pop('user_id', '')
    meeting_id = params.pop('meeting_id')
    custom_attributes = params.pop('custom_attributes', '')
    if custom_attributes:
        params.update(custom_attributes)
    data = check_payload(params)
    if config.get('auth_type') == 'Without a User - Application Permission':
        endpoint = '/users/{0}/onlineMeetings/{1}'.format(user_id, meeting_id)
    else:
        endpoint = '/me/onlineMeetings/{0}'.format(meeting_id)
    resp = api_request("PATCH", endpoint, connector_info, config, data=json.dumps(data))
    return resp


def delete_meeting(config, params, connector_info):
    if config.get('auth_type') == 'Without a User - Application Permission':
        endpoint = '/users/{0}/onlineMeetings/{1}'.format(params.get('user_id'), params.get('meeting_id'))
    else:
        endpoint = '/me/onlineMeetings/{0}'.format(params.get('meeting_id'))
    resp = api_request("DELETE", endpoint, connector_info, config)
    if resp.get('message'):
        return resp
    else:
        return {'message': 'Successfully deleted meeting: {0}'.format(params.get('meeting_id'))}


def get_user(config, params, connector_info):
    user_email = params.get('email')
    payload = {
        "$filter": "mail eq '{0}'".format(user_email)
    }
    response = api_request("GET", "/users", connector_info, config, params=payload)
    return {'value': [response]} if isinstance(response, dict) and 'value' not in response else response


def send_chat(config, params, connector_info):
    user_email = params.get('receiver_user_email')
    source_user_email = params.get('sender_user_email')
    try:
        userPrincipalName = get_user(config, {"email": user_email}, connector_info).get('value')[0].get(
            "userPrincipalName")
        userPrincipalNameSource = get_user(config, {"email": source_user_email}, connector_info).get('value')[0].get(
            "userPrincipalName")
    except:
        raise ConnectorError('No user found with the specified email address')
    endpoint = '/chats'
    data = {
        "chatType": "oneOnOne",
        "members": [
            {
                "@odata.type": "#microsoft.graph.aadUserConversationMember",
                "roles": ["owner"],
                "user@odata.bind": "https://graph.microsoft.com/v1.0/users('{0}')".format(userPrincipalNameSource)
            },
            {
                "@odata.type": "#microsoft.graph.aadUserConversationMember",
                "roles": ["owner"],
                "user@odata.bind": "https://graph.microsoft.com/v1.0/users('{0}')".format(userPrincipalName)
            }
        ]
    }
    try:
        chat_id = api_request("POST", endpoint, connector_info, config, data=json.dumps(data))["id"]
    except:
        raise ConnectorError('Failed to initiate a chat with a user')
    message_type = params.get('message_type')
    message = params.get('message')
    if message_type.lower() == "text":
        data = {
            'body':
                {
                    'content': message
                }
        }
    else:
        attachment_id = ''.join(random.choices(string.ascii_lowercase +
                                               string.digits, k=32))
        if message_type.lower() == "custom card":
            data = {
                "body": {
                    "contentType": "html",
                    "content": f"<attachment id=\"{attachment_id}\"></attachment>"
                },

                "attachments": [
                    {
                        "id": attachment_id,
                        "contentType": "application/vnd.microsoft.card.adaptive",
                        "content": json.dumps(params.get("card_definition", {}))
                    }
                ]
            }

        else:
            subject = params.get("subject")
            title = params.get("title")
            subtitle = params.get("subtitle")
            body = params.get("body")
            buttons = params.get("buttons")
            attachment = {
                "id": attachment_id,
                "contentType": "application/vnd.microsoft.card.thumbnail",
                "content": json.dumps({"title": title, "subtitle": subtitle, "text": body, "buttons": buttons})
            }
            data = {
                "subject": subject,
                "body": {"content": "<attachment id=\"" + attachment_id + "\"></attachment>", "contentType": "html"},
                "attachments": [attachment]
            }
    endpoint = '/chats/{0}/messages'.format(chat_id)
    return api_request("POST", endpoint, connector_info, config, data=json.dumps(data))


def get_chat_messages(config, params, connector_info):
    endpoint = '/chats/{0}/messages'.format(params.get('chat_id'))
    return api_request("GET", endpoint, connector_info, config)


def _box_page_getter():
    """``get_page(url, params) -> hydra page`` against this appliance's own
    ``/api/3``, via the integrations SDK -- the in-box transport for
    ``form_option_resolver``. Returns ``None`` when the SDK is unavailable
    (tests, partial installs); the converter then renders answerable
    free-text fallbacks instead of dropdowns.
    """
    try:
        from integrations.crudhub import make_request
    except ImportError:
        return None

    def get_page(url, params=None):
        if params:
            url = url + ("&" if "?" in url else "?") + _urlencode(params)
        response = make_request(url, "GET", __async=True, verify=False)
        return response if isinstance(response, dict) else {}

    return get_page


def get_bot_message_payload(params):
    input_data = params.get('input', {})
    message = params.get('message')
    response_mapping = input_data.get('response_mapping', {}).get('options')
    payload = {}
    if message:
        payload.update({'message': message})
    else:
        input_id = input_data.get('id')
        step_id = input_data.get('step_id')
        workflow_id = input_data.get('workflow')
        manual_input_context = f"{workflow_id}_{input_id}_{step_id}"
        schema = input_data.get('input', {}).get('schema')
        get_page = _box_page_getter()
        adaptive_card_schema = convert_manual_input_schema_to_adaptive_card(
            schema, response_mapping, manual_input_context,
            picklist_resolver=(lambda list_name: form_option_resolver.picklist_choices(list_name, get_page)
                               if get_page else None),
            lookup_resolver=(lambda module: form_option_resolver.module_record_choices(module, get_page)
                             if get_page else None))
        payload.update({'adaptive_card_schema': adaptive_card_schema})
    return payload


def get_conversation_id(config, params, connector_info):
    try:
        input_data = params.get('input', {})
        conversation_id = params.get('conversation_id', None)
        bot_context = input_data.get('input', {}).get('bot_context', {})
        if bot_context.get('conversation_id'):
            conversation_id = bot_context.get('conversation_id')
        external_conversation_id = input_data.get('owner_details', {}).get('externalRecipients', '') or input_data.get(
            'owner_details', {}).get('emailRecipients', '')
        if external_conversation_id:
            conversation_id = external_conversation_id
        if not conversation_id:
            raise ConnectorError("Provided conversation details empty or missing")
        return extract_conversation_id(config, params, connector_info, conversation_id)
    except Exception as err:
        logger.error("An Exception occurred for {0}".format(str(err)))
        raise ConnectorError(str(err))


def send_message_or_approval_form_to_bot(config, params, connector_info):
    try:
        conversation_id = get_conversation_id(config, params, connector_info)
        logger.info(f"Conversation id: {conversation_id}")
        payload = get_bot_message_payload(params)
        input_data = params.get('input', {})
        bot_context = input_data.get('input', {}).get('bot_context', {})
        service_url = bot_context.get('service_url') or config.get('bot_api_url') or config.get('app_service_url')
        params = {
            'conversation_id': conversation_id,
            'app_id': config.get('app_id'),
            'app_pass': config.get('app_pass'),
            'service_url': service_url
        }
        # The listener host and its shared secret are configurable so a mock (or a relocated listener)
        # can stand in for the hardcoded https://localhost default.
        endpoint = (config.get('bot_listener_url') or BOT_HOST) + BOT_SEND_MESSAGE_API
        secret = config.get('bot_listener_secret')
        headers = {'Content-Type': 'application/json', 'Authorization': 'Bearer {0}'.format(secret)} if secret else None
        return make_rest_call(endpoint, method='POST', params=params, data=json.dumps(payload), headers=headers,
                              secret_override=secret)
    except Exception as err:
        raise ConnectorError(str(err))


def extract_conversation_id(config, params, connector_info, conversation_id):
    c_id = get_conversation_id_from_link(conversation_id)
    logger.debug(f"Conversation id return by functon get_conversation_id_from_link: {c_id}")
    if c_id:
        return c_id
    c_id = get_conversation_id_from_mail_id(config, params, connector_info, conversation_id)
    logger.debug(f"Conversation id return by functon get_conversation_id_from_mail_id: {c_id}")
    if c_id:
        return c_id
    c_id = get_conversation_id_from_channel(config, params, connector_info, conversation_id)
    logger.debug(f"Conversation id return by functon get_conversation_id_from_channel: {c_id}")
    if c_id:
        return c_id
    return conversation_id


def get_conversation_id_from_link(conversation_id):
    try:
        pos = 0
        find_str = ["/channel/", "/conversations/", "/message/", "/team/"]
        for s in find_str:
            if s in conversation_id:
                pos = conversation_id.find(s)
                pos += len(s)
                break
        if pos == 0:
            return
        elif s == "/conversations/":
            return conversation_id[pos:].split("/")[0].split("?")[0]
        elif s == "/message/":
            return conversation_id[pos:].split("?")[0].replace("/", ";messageid=")
        else:
            return conversation_id[pos:].split("/")[0]
    except Exception as err:
        logger.debug(f"Channel details not found: {conversation_id}")
        return


def get_conversation_id_from_mail_id(config, params, connector_info, conversation_id):
    try:
        params.update({"id": conversation_id})
        user_details = get_user_details(config, params, connector_info)
        if user_details.get("message") != "Not Found":
            data = {
                "bot": {
                    "id": config.get("app_id")
                },
                "members": [
                    {
                        "id": user_details.get("id")
                    }
                ],
                "channelData": {
                    "tenant": {"id": config.get("tenant_id")}
                }
            }
            c_id = api_request("POST", GET_CONVERSATIONS, connector_info, config, data=json.dumps(data),
                               is_bot_api=True)
            if c_id.get("id"):
                return unquote(c_id.get("id"))
        logger.info(f"Mail id not found: {conversation_id}")
        return
    except Exception as err:
        logger.debug(f"Mail id not found: {conversation_id}")
        return


def get_conversation_id_from_channel(config, params, connector_info, conversation_id):
    try:
        conversation = []
        if "/" in conversation_id:
            conversation = conversation_id.split("/")
        if len(conversation) == 2:
            group_name = conversation[0]
            channel_name = conversation[1]
        else:
            group_name = conversation_id
            channel_name = "General"
        # Ask for the name: a plain list stops at Graph's first page (100 groups). A group without a team can
        # carry the same name, so teams come first and every match is tried.
        name = group_name.replace("'", "''")
        group_details = get_groups(config, {'custom_attributes': {'$filter': f"displayName eq '{name}'"}}, connector_info)
        groups = [g for g in group_details.get("value") or [] if g.get("displayName") == group_name]
        groups.sort(key=lambda g: "Team" not in (g.get("resourceProvisioningOptions") or []))
        logger.debug(f"Groups named {group_name}: {[g.get('id') for g in groups]}")
        for group in groups:
            try:
                channel_details = get_channel(config, {"group_id": group.get("id")}, connector_info)
            except Exception as err:
                logger.debug(f"No channels in group {group.get('id')}: {err}")
                continue
            for channel in channel_details.get("value") or []:
                if channel.get("displayName") == channel_name:
                    return channel.get("id")
        logger.debug(f"Channel details not found: {conversation_id}")
        return
    except Exception as err:
        logger.debug(f"Channel details not found: {conversation_id}")
        return


def get_users_all_messages(config, params, connector_info):
    user_id = params.get('user_id')
    query_string = params.get('query_string')
    limit = params.get('limit')
    query_payload = {}
    endpoint = f'/users/{user_id}/chats/getAllMessages'
    if query_string:
        query_payload.update({'$filter': query_string})
    if limit:
        query_payload.update({'$top': limit})
    return api_request("GET", endpoint, connector_info, config, params=query_payload)


def get_replies_to_channel_message(config, params, connector_info):
    group_id = params.get('group_id')
    channel_id = params.get('channel_id')
    message_id = params.get('message_id')
    limit = params.get('limit')
    query_payload = {}
    endpoint = f'/teams/{group_id}/channels/{channel_id}/messages/{message_id}/replies'
    if limit:
        query_payload.update({'$top': limit})
    return api_request("GET", endpoint, connector_info, config, params=query_payload)


# ---------------------------------------------------------------------------
# Chats, chat and channel messages, channel membership, presence (v4.1.0).
# Application permission limits are in each description and in README.md.
# ---------------------------------------------------------------------------
GRAPH_USER_BIND = "https://graph.microsoft.com/v1.0/users('{0}')"


def _split_members(raw):
    """'a@x.com, b@x.com' -> ['a@x.com', 'b@x.com']; blanks and duplicates dropped, order kept."""
    seen, members = set(), []
    for part in str(raw or '').split(','):
        value = part.strip()
        if value and value.lower() not in seen:
            seen.add(value.lower())
            members.append(value)
    return members


def _member_payload(member, owner):
    return {
        '@odata.type': '#microsoft.graph.aadUserConversationMember',
        'roles': ['owner'] if owner else [],
        'user@odata.bind': GRAPH_USER_BIND.format(member),
    }


def _is_app_auth(config):
    return config.get('auth_type') == AUTH_USING_APP


def create_chat(config, params, connector_info):
    chat_type = params.get('chat_type')
    members = _split_members(params.get('members'))
    if not members:
        raise ConnectorError('At least one member is required to create a chat')
    if chat_type == 'oneOnOne' and len(members) != 2:
        raise ConnectorError('A oneOnOne chat needs exactly two members, got {0}'.format(len(members)))
    payload = {'chatType': chat_type, 'members': []}
    for index, member in enumerate(members):
        # oneOnOne: both members own the chat (the same shape send_chat uses). group: the first is the owner.
        owner = chat_type == 'oneOnOne' or index == 0
        payload['members'].append(_member_payload(member, owner))
    topic = params.get('topic')
    if topic and chat_type == 'group':
        payload['topic'] = topic
    chat = api_request('POST', '/chats', connector_info, config, data=json.dumps(payload))
    first_message = params.get('first_message')
    message_id = None
    if first_message:
        body = {'body': {'contentType': 'text', 'content': first_message}}
        message = api_request('POST', '/chats/{0}/messages'.format(chat.get('id')), connector_info, config,
                              data=json.dumps(body))
        message_id = message.get('id')
    return {'id': chat.get('id'), 'chatType': chat.get('chatType', chat_type), 'topic': chat.get('topic'),
            'webUrl': chat.get('webUrl'), 'firstMessageId': message_id}


def add_chat_member(config, params, connector_info):
    chat_id = params.get('chat_id')
    member = (params.get('member') or '').strip()
    if not member:
        raise ConnectorError('A member is required')
    payload = _member_payload(member, bool(params.get('owner')))
    return api_request('POST', '/chats/{0}/members'.format(chat_id), connector_info, config,
                       data=json.dumps(payload))


def list_chat_members(config, params, connector_info):
    return api_request('GET', '/chats/{0}/members'.format(params.get('chat_id')), connector_info, config)


def list_chats(config, params, connector_info):
    user_id = (params.get('user_id') or '').strip()
    if user_id:
        endpoint = '/users/{0}/chats'.format(user_id)
    elif _is_app_auth(config):
        raise ConnectorError('user_id is required to list chats with application permission')
    else:
        endpoint = '/me/chats'
    return api_request('GET', endpoint, connector_info, config)


def _message_path(params):
    """Chat or channel message path for update and soft-delete. Chat soft delete is user-scoped in Graph."""
    message_id = params.get('message_id')
    if params.get('scope') == 'chat':
        return '/chats/{0}/messages/{1}'.format(params.get('chat_id'), message_id)
    return '/teams/{0}/channels/{1}/messages/{2}'.format(params.get('team_id'), params.get('channel_id'),
                                                       message_id)


def update_message(config, params, connector_info):
    body = {'body': {'content': params.get('message')}}
    api_request('PATCH', _message_path(params), connector_info, config, data=json.dumps(body))
    return {'status': 'success', 'message': 'Message updated', 'messageId': params.get('message_id')}


def delete_message(config, params, connector_info):
    message_id = params.get('message_id')
    if params.get('scope') == 'chat':
        endpoint = '/users/{0}/chats/{1}/messages/{2}/softDelete'.format(
            params.get('user_id'), params.get('chat_id'), message_id)
    else:
        endpoint = '/teams/{0}/channels/{1}/messages/{2}/softDelete'.format(
            params.get('team_id'), params.get('channel_id'), message_id)
    api_request('POST', endpoint, connector_info, config)
    return {'message': 'Message soft-deleted', 'messageId': message_id}


def pin_message(config, params, connector_info):
    chat_id = params.get('chat_id')
    message_id = params.get('message_id')
    body = {'message@odata.bind': "https://graph.microsoft.com/v1.0/chats('{0}')/messages('{1}')".format(
        chat_id, message_id)}
    return api_request('POST', '/chats/{0}/pinnedMessages'.format(chat_id), connector_info, config,
                       data=json.dumps(body))


def add_channel_member(config, params, connector_info):
    member = (params.get('member') or '').strip()
    if not member:
        raise ConnectorError('A member is required')
    endpoint = '/teams/{0}/channels/{1}/members'.format(params.get('team_id'), params.get('channel_id'))
    return api_request('POST', endpoint, connector_info, config,
                       data=json.dumps(_member_payload(member, bool(params.get('owner')))))


def list_channel_members(config, params, connector_info):
    endpoint = '/teams/{0}/channels/{1}/members'.format(params.get('team_id'), params.get('channel_id'))
    return api_request('GET', endpoint, connector_info, config)


def archive_channel(config, params, connector_info):
    endpoint = '/teams/{0}/channels/{1}/archive'.format(params.get('team_id'), params.get('channel_id'))
    api_request('POST', endpoint, connector_info, config)
    return {'status': 'success', 'message': 'Channel archive started'}


def delete_channel(config, params, connector_info):
    endpoint = '/teams/{0}/channels/{1}'.format(params.get('team_id'), params.get('channel_id'))
    api_request('DELETE', endpoint, connector_info, config)
    return {'status': 'success', 'message': 'Channel deleted'}


def get_user_presence(config, params, connector_info):
    return api_request('GET', '/users/{0}/presence'.format(params.get('user_id')), connector_info, config)


def execute_api_request(config, params, connector_info):
    from .typed.handwritten import ExecuteApiRequestInput
    validated = ExecuteApiRequestInput.model_validate(params or {})
    method = validated.method
    data = None
    if validated.body is not None and method in ("POST", "PATCH", "PUT"):
        data = json.dumps(validated.body)
    return api_request(method, validated.endpoint, connector_info, config,
                       params=validated.query or None, data=data)


def login(config, params, connector_info):
    response = api_request("GET", '/users', connector_info, config, params={}, flag=1)
    return response


def _check_health(config, connector_info={}, config_id=None):
    try:
        if not config_id:
            config_id = config.get("config_id")
        if check(config, connector_info, config_id) and login(config, params={}, connector_info=connector_info):
            if config.get('enable_teams_bot'):
                botframework_token = get_botframework_token(config, connector_info, config_id)
            return True
    except Exception as err:
        raise ConnectorError(str(err))



# ---------------------------------------------------------------------------
# Dropdown option providers (apiOperation). Each returns a plain list of
# "Display name [id]" strings. Actions strip the "[id]" back out (a bare id
# is accepted as well), see _accept_picker_value.
# ---------------------------------------------------------------------------
PICKER_OPS = {"list_team_options", "list_group_options", "list_user_options", "list_channel_options"}
_PICKER_ID_RE = re.compile(r'^(?P<name>.*\S)\s*\[(?P<id>[^\[\]]+)\]$')
_PICKER_PARAM_KEYS = ("group_id", "channel_id", "user_id", "owner_id", "id")
_PICKER_LIMIT = 999  # Graph's largest page of groups or users; the default page holds 100
_PICKER_PAGES = 5  # a dropdown with more entries than this is of no use: type the id instead


def _picker_items(endpoint, config, connector_info, params):
    """The entries of a Graph list, following @odata.nextLink (an absolute URL that carries the query)."""
    items = []
    for _page in range(_PICKER_PAGES):
        resp = api_request("GET", endpoint, connector_info, config, params=params)
        if not isinstance(resp, dict):
            break
        items.extend(resp.get('value') or [])
        endpoint, params = resp.get('@odata.nextLink', '').partition('/' + API_VERSION)[2], None
        if not endpoint:
            break
    return items


def _picker_labels(items):
    labels = []
    for item in items:
        if not isinstance(item, dict) or not item.get('id'):
            continue
        name = item.get('displayName') or item.get('userPrincipalName') or item['id']
        labels.append('{0} [{1}]'.format(name, item['id']))
    return labels


def list_team_options(config, params, connector_info):
    items = _picker_items("/groups", config, connector_info, params={
        '$filter': "resourceProvisioningOptions/Any(x:x eq 'Team')",
        '$select': 'id,displayName', '$top': _PICKER_LIMIT})
    return _picker_labels(items)


def list_group_options(config, params, connector_info):
    items = _picker_items("/groups", config, connector_info, params={
        '$select': 'id,displayName', '$top': _PICKER_LIMIT})
    return _picker_labels(items)


def list_user_options(config, params, connector_info):
    items = _picker_items("/users", config, connector_info, params={
        '$select': 'id,displayName,userPrincipalName', '$top': _PICKER_LIMIT})
    return _picker_labels(items)


def list_channel_options(config, params, connector_info):
    # Cascading: the UI passes the sibling Team/Group ID in params (apiOnchange).
    group_id = _accept_picker_value(dict(params or {})).get('group_id')
    if not group_id:
        return []
    items = _picker_items('/teams/{0}/channels'.format(group_id), config, connector_info, params={
        '$select': 'id,displayName'})
    return _picker_labels(items)


def _accept_picker_value(params):
    for key in _PICKER_PARAM_KEYS:
        value = params.get(key)
        if isinstance(value, str):
            match = _PICKER_ID_RE.match(value.strip())
            if match:
                params[key] = match.group('id')
    return params


def _picker_tolerant(fn):
    def wrapper(config, params, connector_info):
        return fn(config, _accept_picker_value(dict(params or {})), connector_info)
    wrapper.__name__ = fn.__name__
    return wrapper

operations = {
    'create_user': create_user,
    'list_users': list_users,
    'get_users': get_user_details,
    'update_user': update_user,
    'delete_user': delete_user,
    'create_group': create_group,
    'get_groups': get_groups,
    'delete_group': delete_group,
    'add_owner': add_owner,
    'get_group_owner': get_group_owner,
    'remove_group_owner': remove_group_owner,
    'add_member': add_member,
    'get_group_member': get_group_member,
    'remove_group_member': remove_group_member,
    'create_channel': create_channel,
    'get_channel': get_channel,
    'get_channel_messages': get_channel_messages,
    'send_message': send_message,
    'messages_mention': messages_mention,
    'reply_messages': reply_messages,
    'create_team': create_team,
    'list_user_joined_teams': list_user_joined_teams,
    'get_team': get_team,
    'update_team': update_team,
    'archive_team': archive_team,
    'unarchive_team': unarchive_team,
    'clone_team': clone_team,
    'create_meeting': create_meeting,
    'get_meeting': get_meeting,
    'update_meeting': update_meeting,
    'delete_meeting': delete_meeting,
    'send_chat': send_chat,
    'get_chat_messages': get_chat_messages,
    'send_message_or_approval_form_to_bot': send_message_or_approval_form_to_bot,
    'get_users_all_messages': get_users_all_messages,
    'get_replies_to_channel_message': get_replies_to_channel_message,
    'create_chat': create_chat,
    'add_chat_member': add_chat_member,
    'list_chat_members': list_chat_members,
    'list_chats': list_chats,
    'update_message': update_message,
    'delete_message': delete_message,
    'pin_message': pin_message,
    'add_channel_member': add_channel_member,
    'list_channel_members': list_channel_members,
    'archive_channel': archive_channel,
    'delete_channel': delete_channel,
    'get_user_presence': get_user_presence,
    'execute_api_request': execute_api_request,
    'list_team_options': list_team_options,
    'list_group_options': list_group_options,
    'list_user_options': list_user_options,
    'list_channel_options': list_channel_options,
}

# Action ops accept a picker's 'Name [id]' value as well as a bare id.
operations = {k: (v if k in PICKER_OPS else _picker_tolerant(v)) for k, v in operations.items()}
