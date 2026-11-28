""" Copyright start
  Copyright (C) 2008 - 2026 Fortinet Inc.
  All rights reserved.
  FORTINET CONFIDENTIAL & FORTINET PROPRIETARY SOURCE CODE
  Copyright end """


from connectors.core.connector import Connector, get_logger, ConnectorError
from connectors.core.utils import update_connnector_config
from .bot_handler import start_listener, stop_listener
from .bot_config_handler import add_bot_config, remove_bot_config, get_list_bot_config_params
from .constant import AUTH_BEHALF_OF_USER
from pydantic import ValidationError
from .operations import operations, _check_health
from .typed.models import OPERATION_MODELS

logger = get_logger('microsoft-teams')


class MicrosoftTeams(Connector):
    def execute(self, config, operation, params, **kwargs):
        try:
            connector_info = {"connector_name": self._info_json.get('name'),
                              "connector_version": self._info_json.get('version')}
            models = OPERATION_MODELS.get(operation)
            if models is None:
                raise ConnectorError('Unknown operation: {}'.format(operation))
            try:
                models[0].model_validate(params or {})
            except ValidationError as err:
                raise ConnectorError('Invalid input for {}: {}'.format(operation, err.errors(include_url=False)))
            operation = operations.get(operation)
            return operation(config, params, connector_info)
        except Exception as err:
            logger.exception(err)
            raise ConnectorError(err)

    def check_health(self, config):
        logger.info('starting health check')
        connector_info = {"connector_name": self._info_json.get('name'),
                          "connector_version": self._info_json.get('version')}
        _check_health(config, connector_info=connector_info)
        logger.info('Completed health check and no errors found')

    def on_update_config(self, old_config, new_config, active):
        connector_info = {"connector_name": self._info_json.get('name'),
                          "connector_version": self._info_json.get('version')}

        # to handle Delegate Permission selected in connector configuration
        # use this config_id for update configuration.
        config_id = new_config.get('config_id')
        if new_config.get('auth_type', '') == AUTH_BEHALF_OF_USER:
            old_auth_code = old_config.get('code')
            new_auth_code = new_config.get('code')
            if old_auth_code != new_auth_code:
                # pop to generate new Token
                new_config.pop('accessToken', '')
            else:
                new_config['accessToken'] = old_config.get('accessToken')
                new_config['refresh_token'] = old_config.get('refresh_token')
                new_config['expiresOn'] = old_config.get('expiresOn')
                update_connnector_config(connector_info['connector_name'], connector_info['connector_version'],
                                         new_config, config_id)
        else:
            # When a new permission is applied to the azure app, it is not reflected immediately. so removed the existing access token from the database.
            new_config.pop('accessToken', '')
            new_config.pop('expiresOn','')
        if old_config.get('enable_teams_bot') and not new_config.get('enable_teams_bot'):
            remove_bot_config(old_config)
        elif active and new_config.get('enable_teams_bot') and _check_health(new_config, connector_info, config_id):
            try:
                start_listener()
                add_bot_config(new_config)
            except Exception as e:
                logger.exception(e)

    def on_add_config(self, config, active):
        connector_info = {"connector_name": self._info_json.get('name'),
                          "connector_version": self._info_json.get('version')}

        if active and config.get('enable_teams_bot') and _check_health(config, connector_info):
            try:
                start_listener()
                add_bot_config(config)
            except Exception as e:
                logger.exception(e)

    def on_app_start(self, config, active):
        connector_info = {"connector_name": self._info_json.get('name'),
                          "connector_version": self._info_json.get('version')}
        if active:
            config_list = list(config.values())
            is_teams_bot_enable, list_bot_configs = get_list_bot_config_params(config_list, connector_info)
            try:
                if is_teams_bot_enable and list_bot_configs:
                    start_listener()
                    add_bot_config(list_bot_configs)
            except Exception as e:
                logger.error(e)

    def on_activate(self, config):
        connector_info = {"connector_name": self._info_json.get('name'),
                          "connector_version": self._info_json.get('version')}
        config_list = list(config.values())
        is_teams_bot_enable, list_bot_configs = get_list_bot_config_params(config_list, connector_info)
        try:
            if is_teams_bot_enable and list_bot_configs:
                start_listener()
                add_bot_config(list_bot_configs)
        except Exception as e:
            logger.error(e)

    def on_delete_config(self, config):
        enable_teams_bot = config.get('enable_teams_bot')
        if enable_teams_bot:
            remove_bot_config(config)

    def on_deactivate(self, config):
        try:
            stop_listener()
        except Exception as e:
            logger.error(e)

    def teardown(self, config):
        logger.debug('on teardown')
        self.on_deactivate(config)
