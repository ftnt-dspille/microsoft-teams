import os
import subprocess
import time
import signal
import requests
import sys
from datetime import datetime
from .constant import (TOKEN_SERVICE_URL, TOKEN_ENDPOINT, BOT_DEFAULT_SCOPE, MAX_RETRIES, SLEEP_TIME, BOT_HOST, BOT_ADD_CONFIG_API)
from .listener.config import DefaultConfig as CONFIG
from .listener.constants import MSG_FAILED_TO_AUTHENTICATE
from .bot_rest_api import make_rest_call, bot_listener_secret, BOT_LISTENER_MISSING_MSG
from connectors.core.connector import get_logger, ConnectorError
from connectors.core.utils import update_connnector_config

logger = get_logger('microsoft-teams')

listener_path = os.path.join(os.path.dirname(__file__), 'listener', 'teams_listener.py')
try:
    import uwsgi

    _python_path = uwsgi.opt['virtualenv'].decode('utf-8') + '/bin/python'
except:
    # when run locally
    _python_path = str(sys.executable)


def generate_botframework_token(config, connector_info, config_id):
    try:
        # Single-tenant bot apps cannot get tokens from the botframework.com
    # pseudo-tenant (AADSTS700016): use the config's own tenant instead.
        # The fallback keeps multi-tenant bots on the shipped behavior.
        tenant = config.get('tenant_id') or 'botframework.com'
        # A configurable token host lets a mock/appliance endpoint stand in for login.microsoftonline.com
        # (the shipped default keeps the constant).
        token_base = config.get('bot_token_url') or TOKEN_SERVICE_URL
        token_url = '{}/{}/oauth2/v2.0/token'.format(token_base, tenant)
        headers = {'Content-Type': 'application/x-www-form-urlencoded'}
        app_id = config.get('app_id')
        app_client_secret = config.get('app_pass')
        payload = {'grant_type': 'client_credentials','client_id': app_id,'client_secret': app_client_secret, 'scope': BOT_DEFAULT_SCOPE}
        ts_now = time.time() - 30
        # Honor the connector's SSL toggle like the Graph path does (the shipped default stays verification on).
        resp = requests.request("POST", token_url, headers=headers, data=payload,
                                verify=config.get("verify_ssl", True))
        json_resp = resp.json()
        if resp.ok:
            config['botframeworkAccessToken'] = json_resp.get('access_token')
            config['botframeworkExpiresOn'] = json_resp.get('expires_in', 0.0) + ts_now
            update_connnector_config(connector_info['connector_name'], connector_info['connector_version'], config,
                                     config_id)
            return "Bearer {0}".format(json_resp.get('access_token'))
        else:
            error_description = json_resp.get('error_description', resp.text)
            colon_index = error_description.find(':')
            slash_index = error_description.find('\r')
            if colon_index != -1 and slash_index != -1:
                error_description = error_description[colon_index + 2:slash_index]
            raise ConnectorError(error_description)
    except Exception as err:
        logger.error(err)
        raise ConnectorError(err)


def get_botframework_token(connector_config, connector_info, config_id):
    try:
        ts_now = time.time()
        if "botframeworkAccessToken" not in connector_config:
            logger.debug("Generating access token for bot")
            return generate_botframework_token(connector_config, connector_info, config_id)
        expires = connector_config['botframeworkExpiresOn']
        expires_ts = datetime.fromtimestamp(expires).strftime('%c')
        if ts_now >= expires:
            logger.info("Token expired at {0}".format(expires_ts))
            return generate_botframework_token(connector_config, connector_info, config_id)
        else:
            logger.info("Token is valid till {0}".format(expires_ts))
            return "Bearer {0}".format(connector_config.get('botframeworkAccessToken'))
    except Exception as err:
        logger.error("get_botframework_token Error: {0}".format(err))
        raise ConnectorError("get_botframework_token Error: {0}".format(err))


def is_listener_running():
    # Every pass that does not confirm the listener (no process yet, a 502 from the route, an
    # unexpected reply) counts as one retry and waits SLEEP_TIME before the next.
    retries = 0
    while MAX_RETRIES > retries:
        try:
            args = ['/usr/sbin/lsof', '-titcp:' + str(CONFIG.PORT)]
            pid = subprocess.check_output(args=args, shell=False).decode("utf-8")
        except subprocess.CalledProcessError:
            retries += 1
            logger.debug("Bot service not started, retry attempts: {}".format(retries))
            time.sleep(SLEEP_TIME)
            continue
        logger.info("Bot service successfully started with PID: {}".format(pid))
        endpoint = BOT_HOST + BOT_ADD_CONFIG_API
        try:
            resp = make_rest_call(endpoint, 'POST', headers={'is_debug_mode': 'True'})
            # This condition applies when the RESP API successfully establishes the nginx route
            if resp == MSG_FAILED_TO_AUTHENTICATE:
                return True
        except Exception as err:
            # This condition applies when the RESP API successfully establishes the nginx route
            if MSG_FAILED_TO_AUTHENTICATE in str(err):
                return True
            elif "Bad Gateway" not in str(err):
                raise ConnectorError(err)
            logger.debug("Bot service health check failed. retry count: {} out of: {}".format(retries, MAX_RETRIES))
        retries += 1
        time.sleep(SLEEP_TIME)
    logger.error("Bot service not running, max retries limit exceeded")
    return False


def start_listener():
    if bot_listener_secret() is None:
        raise ConnectorError(BOT_LISTENER_MISSING_MSG)
    try:
        args = ['/usr/sbin/lsof', '-titcp:' + str(CONFIG.PORT)]
        pid = subprocess.check_output(args=args, shell=False).decode("utf-8")
        logger.debug("Bot service is already running with pid: {}".format(pid))
    except subprocess.CalledProcessError:
        logger.debug("Bot service is already not running. Starting...")
        subprocess.Popen([_python_path, listener_path])
        # Wait for Bot service to start
        if is_listener_running():
            return True
        try:
            args = ['/usr/sbin/lsof', '-titcp:' + str(CONFIG.PORT)]
            pid = subprocess.check_output(args=args, shell=False).decode("utf-8")
            logger.debug("Bot service successfully started with PID: {}".format(pid))
        except subprocess.CalledProcessError as err:
            logger.error('Error starting Bot service: %s', str(err))
            raise ConnectorError("Error starting Bot service: {}".format(err))


def stop_listener():
    try:
        args = ['/usr/sbin/lsof', '-titcp:' + str(CONFIG.PORT)]
        pid = subprocess.check_output(args=args, shell=False).decode("utf-8").strip()
    except subprocess.CalledProcessError:
        logger.debug("Bot service is not running; nothing to stop.")
        return
    try:
        logger.debug('Stopping Bot service with pid {0}'.format(pid))
        os.kill(int(pid), signal.SIGKILL)
        logger.debug("Bot Service successfully Stopped.")
    except Exception:
        try:
            # during connector uninstall or upgrade, the command is run with nginx user, hence os.kill fails
            subprocess.run(['sudo', '-u', 'fsr-integrations', '/bin/kill', '-9', pid], stdout=subprocess.DEVNULL,
                           stderr=subprocess.STDOUT, timeout=20)
            logger.debug("Bot Service successfully Stopped(using sudo kill)")
        except Exception as err:
            logger.exception("Failed to stop the Bot service with sudo kill also: {}".format(err))
    logger.info("Bot service is not up.")
