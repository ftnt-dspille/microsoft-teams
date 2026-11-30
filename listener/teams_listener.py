import json
import ssl
import sys
import traceback
from datetime import datetime, timezone
from http import HTTPStatus
from typing import Dict

from aiohttp import web
from aiohttp.web import Request, Response, json_response
from botbuilder.core import (
    BotFrameworkAdapterSettings,
    TurnContext,
    BotFrameworkAdapter,
)
from botbuilder.core.integration import aiohttp_error_middleware
from botbuilder.schema import Activity, ActivityTypes, ConversationReference

import bot_activity_handler
from config import DefaultConfig as CONFIG
from constants import (CERT_FILE_PATH, CERT_KEY_FILE_PATH, MSG_ERROR_CONFIG_PARAM_MISSING, MSG_SUCCESS_CONFIG_ADD,
                       MSG_INVALID_CONFIG_TYPE, MSG_FAILED_TO_AUTHENTICATE)
from auth_util import is_valid_secret
from log_helper import logger

BOT_CONFIG_DICT = {}

def get_app_id_without_prefix(app_id):
    return app_id.split(":")[1] if ":" in app_id else app_id

# Catch-all for errors.
async def on_error(context: TurnContext, error: Exception):
    logger.error(f"\n [on_turn_error] unhandled error: {error}")
    logger.error(traceback.format_exc())

    # Send a message to the user
    await context.send_activity(
        "The bot encountered an error or bug. \n  To continue to run this bot, please fix the bot error.")
    # Send a trace activity if we're talking to the Bot Framework Emulator
    if context.activity.channel_id == "emulator":
        # Create a trace activity that contains the error object
        trace_activity = Activity(
            label="TurnError",
            name="on_turn_error Trace",
            timestamp=datetime.now(timezone.utc),
            type=ActivityTypes.trace,
            value=f"{error}",
            value_type="https://www.botframework.com/schemas/error",
        )
        # Send a trace activity, which will be displayed in Bot Framework Emulator
        await context.send_activity(trace_activity)


async def messages(req: Request) -> Response:
    # Main bot message handler. Each refusal gets a status the Bot Framework acts on: 415 for a body
    # that is not JSON, 400 for a malformed activity, 404 for a bot with no configuration, 401 when the
    # adapter rejects the bearer token, and 500 for anything else.
    if "application/json" not in req.headers.get("Content-Type", ""):
        return Response(status=HTTPStatus.UNSUPPORTED_MEDIA_TYPE)
    try:
        body = await req.json()
        activity = Activity().deserialize(body)
        app_id = get_app_id_without_prefix(activity.recipient.id)
    except Exception as err:
        logger.error("Malformed activity: {}".format(err))
        return Response(status=HTTPStatus.BAD_REQUEST)
    app_pass = BOT_CONFIG_DICT.get(app_id, {}).get('app_pass')
    tenant_id = BOT_CONFIG_DICT.get(app_id, {}).get('tenant_id')
    if not app_pass and not tenant_id:
        logger.error(MSG_ERROR_CONFIG_PARAM_MISSING)
        return Response(status=HTTPStatus.NOT_FOUND, text=MSG_ERROR_CONFIG_PARAM_MISSING)
    auth_header = req.headers.get("Authorization", "")
    setting = BotFrameworkAdapterSettings(app_id, app_pass)
    adapter = BotFrameworkAdapter(setting)
    adapter.on_turn_error = on_error
    conversation_references: Dict[str, ConversationReference] = dict()
    bot = bot_activity_handler.BotActivityHandler(conversation_references, app_id, app_pass, tenant_id)
    try:
        response = await adapter.process_activity(activity, auth_header, bot.on_turn)
    except PermissionError as err:
        logger.error("Activity rejected: {}".format(err))
        return Response(status=HTTPStatus.UNAUTHORIZED)
    except Exception as err:
        logger.error("Failed: {}".format(err))
        return Response(status=HTTPStatus.INTERNAL_SERVER_ERROR)
    if response:
        return json_response(data=response.body, status=response.status)
    return Response(status=HTTPStatus.OK)

async def send_card(req: Request) -> Response:
    try:
        conversation_id = req.query.get("conversation_id")
        app_id = req.query.get("app_id")
        service_url = req.query.get("service_url")
        app_pass = BOT_CONFIG_DICT.get(app_id, {}).get('app_pass')
        tenant_id = BOT_CONFIG_DICT.get(app_id, {}).get('tenant_id')
        content_type = req.headers.get("Content-Type", "")
        secret_key = req.headers.get('Authorization', '').replace('Bearer ', '')
        if not is_valid_secret(secret_key):
            logger.error(MSG_FAILED_TO_AUTHENTICATE)
            return Response(status=HTTPStatus.UNAUTHORIZED, text=json.dumps({'status': MSG_FAILED_TO_AUTHENTICATE}),
                            content_type='application/json')
        if "application/json" in content_type:
            body = await req.json()
        else:
            return Response(status=HTTPStatus.UNSUPPORTED_MEDIA_TYPE, text=MSG_ERROR_CONFIG_PARAM_MISSING)
        if not body.get('adaptive_card_schema') and not body.get('message'):
            return Response(status=HTTPStatus.BAD_REQUEST, text='Nothing to send: no adaptive_card_schema or message')
        conversation_references: Dict[str, ConversationReference] = dict()
        bot = bot_activity_handler.BotActivityHandler(conversation_references, app_id, app_pass, tenant_id)
        response = bot.send_visitor_notification(conversation_id, body, app_id, app_pass, service_url)
        # A failed delivery is an error to the caller, not a silent success.
        if response is None:
            return Response(status=HTTPStatus.INTERNAL_SERVER_ERROR, text='Card delivery failed')
        return Response(status=HTTPStatus.OK, text=response)
    except Exception as Err:
        logger.error("API Execution Failed: " + str(Err))
        return Response(status=HTTPStatus.BAD_REQUEST)

async def store_config_in_memory(config_list):
    global BOT_CONFIG_DICT
    new_configs = {
        config['app_id']: {
            'app_pass': config['app_pass'],
            'tenant_id': config['tenant_id'],
        }
        for config in config_list
    }
    BOT_CONFIG_DICT.update(new_configs)
    logger.debug("Total bot configuration count: {}".format(len(BOT_CONFIG_DICT)))

async def add_bot_config(req: Request) -> Response:
    try:
        content_type = req.headers.get("Content-Type", "")
        secret_key = req.headers.get('Authorization', '').replace('Bearer ', '')
        if not is_valid_secret(secret_key):
            if not req.headers.get("is_debug_mode"):
                logger.error(MSG_FAILED_TO_AUTHENTICATE)
            return Response(status=HTTPStatus.UNAUTHORIZED, text=json.dumps({'status': MSG_FAILED_TO_AUTHENTICATE}),
                            content_type='application/json')
        if "application/json" not in content_type:
            return Response(status=HTTPStatus.BAD_REQUEST)
        config = await req.json()
        if not config:
            return Response(status=HTTPStatus.BAD_REQUEST, text='Bot configuration is empty')
        if not isinstance(config, (dict, list)):
            return Response(status=HTTPStatus.BAD_REQUEST, text=MSG_INVALID_CONFIG_TYPE)
        await store_config_in_memory([config] if isinstance(config, dict) else config)
        return Response(status=HTTPStatus.OK, text=MSG_SUCCESS_CONFIG_ADD)
    except Exception as errr:
        logger.error("API Execution Failed: " + str(errr))
        return Response(status=HTTPStatus.BAD_REQUEST, text=str(errr))

async def delete_bot_config(req: Request):
    content_type = req.headers.get("Content-Type", "")
    secret_key = req.headers.get('Authorization', '').replace('Bearer ', '')
    if not is_valid_secret(secret_key):
        logger.error(MSG_FAILED_TO_AUTHENTICATE)
        return Response(status=HTTPStatus.UNAUTHORIZED, text=json.dumps({'status': MSG_FAILED_TO_AUTHENTICATE}),
                        content_type='application/json')
    if "application/json" not in content_type:
        return Response(status=HTTPStatus.UNSUPPORTED_MEDIA_TYPE)
    config = await req.json()
    app_id = config.get('app_id')
    if not app_id:
        logger.error(MSG_ERROR_CONFIG_PARAM_MISSING)
        return Response(status=HTTPStatus.BAD_REQUEST, text=MSG_ERROR_CONFIG_PARAM_MISSING)
    BOT_CONFIG_DICT.pop(app_id, None)
    logger.debug("Configuration removed successfully with App ID: {}".format(app_id))
    config_count = len(BOT_CONFIG_DICT)
    json_string = json.dumps({'total_config': config_count})
    logger.debug(f'Total number of available bot configurations: {config_count}')
    return Response(status=HTTPStatus.OK, text=json_string, content_type='application/json')


APP = web.Application(middlewares=[aiohttp_error_middleware])
APP.router.add_post("/api/messages", messages)
APP.router.add_post("/api/sendCard", send_card)
APP.router.add_post("/api/addConfig", add_bot_config)
APP.router.add_delete("/api/deleteConfig", delete_bot_config)

if __name__ == "__main__":
    try:
        ssl_context = ssl.create_default_context(ssl.Purpose.CLIENT_AUTH)
        ssl_context.load_cert_chain(CERT_FILE_PATH, CERT_KEY_FILE_PATH)
        logger.debug("Bot service start running on host: {} and port: {}".format(CONFIG.HOST, CONFIG.PORT))
        web.run_app(APP, host=CONFIG.HOST, port=CONFIG.PORT, ssl_context=ssl_context)
        logger.info("Bot service stopped.")
    except Exception as error:
        logger.error("Failed to start Bot service: " + str(error))
        sys.exit(0)
