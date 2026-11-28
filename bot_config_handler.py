""" Copyright start
  Copyright (C) 2008 - 2026 Fortinet Inc.
  All rights reserved.
  FORTINET CONFIDENTIAL & FORTINET PROPRIETARY SOURCE CODE
  Copyright end """

import json
from .operations import _check_health
from connectors.core.connector import Connector, get_logger, ConnectorError
from .constant import BOT_HOST, BOT_ADD_CONFIG_API, BOT_DELETE_CONFIG_API
from .bot_handler import stop_listener
from .bot_rest_api import make_rest_call
logger = get_logger('microsoft-teams')


def get_bot_required_config(config):
    bot_required_config_keys = ['tenant_id', 'app_id', 'app_pass', 'config_id', 'verify_ssl']
    return {key: value for key, value in config.items() if key in bot_required_config_keys}

def add_bot_config(config):
    try:
        endpoint = BOT_HOST + BOT_ADD_CONFIG_API
        bot_config = get_bot_required_config(config) if isinstance(config, dict) else config
        resp = make_rest_call(endpoint, 'POST', data=json.dumps(bot_config))
        logger.debug('{}'.format(resp))
        return resp
    except Exception as err:
        logger.error("failed to add_bot_config: {}".format(err))

def remove_bot_config(config):
    endpoint = BOT_HOST + BOT_DELETE_CONFIG_API
    bot_config = get_bot_required_config(config) if isinstance(config, dict) else config
    resp = make_rest_call(endpoint, 'DELETE', data=json.dumps(bot_config))
    total_config = resp.get('total_config')
    logger.debug("Configuration deleted successfully.")
    if not total_config:
        stop_listener()
        logger.debug("Bot service stopped successfully")
    else:
        logger.debug('Total no of Bot configuration available: {}'.format(total_config))


def get_list_bot_config_params(config, connector_info):
    try:
        is_teams_bot_enable = False
        list_bot_configs = []
        if isinstance(config, dict):
            is_teams_bot_enable = config.get('enable_teams_bot')
            return is_teams_bot_enable, get_bot_required_config(config)
        if isinstance(config, list):
            for each_config in config:
                try:
                    if each_config.get('enable_teams_bot') and _check_health(each_config, connector_info):
                        is_teams_bot_enable = True
                        list_bot_configs.append(get_bot_required_config(each_config))
                except:
                    # health checks are not available of any configuration, only pass the exceptions
                    pass
        return is_teams_bot_enable, list_bot_configs
    except Exception as err:
        logger.error('error while retrieving all bot config: {}'.format(err))
        raise ConnectorError(err)

