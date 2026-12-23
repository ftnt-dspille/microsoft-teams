import requests
from connectors.core.connector import  get_logger, ConnectorError

logger = get_logger('microsoft-teams')

BOT_LISTENER_MISSING_MSG = (
    'The Teams bot listener is not installed in this connector package. The bot relay operation '
    'and the bot listener need listener/auth_util, a compiled module that is not part of this package. '
    'The other operations work without it.'
)


def bot_listener_secret():
    """Return the listener's SECRET_KEY, or None when the compiled listener is not installed.

    The import is lazy so the connector loads, and every non-bot operation runs, without auth_util.so.
    """
    try:
        from .listener.auth_util import SECRET_KEY
    except ImportError:
        return None
    return SECRET_KEY


def make_rest_call(endpoint, method, params=None, data=None, json_data=None, headers=None, secret_override=None):
    if secret_override:
        # A caller that owns the auth (e.g. the config-driven bot_listener_secret) supplies its own secret;
        # shipped callers never pass this, so their behavior is unchanged.
        headers = dict(headers or {})
        headers.setdefault('Content-Type', 'application/json')
        headers['Authorization'] = f'Bearer {secret_override}'
    else:
        secret = bot_listener_secret()
        if secret is None:
            raise ConnectorError(BOT_LISTENER_MISSING_MSG)
        headers = headers if headers else {'Content-Type': 'application/json', 'Authorization': f'Bearer {secret}'}
    try:
        response = requests.request(method, endpoint, headers=headers, params=params,
                                    data=data, json=json_data, verify=False)
        if response.ok:
            try:
                return response.json(strict=False)
            except Exception:
                return response.text or response.content
        else:
            error_msg = response.text
            if not headers.get("is_debug_mode"):
                logger.error(error_msg)
            raise ConnectorError(error_msg)
    except requests.exceptions.SSLError as e:
        logger.error(e)
        raise ConnectorError('SSL certificate validation failed')
    except requests.exceptions.ConnectTimeout as e:
        logger.error(e)
        raise ConnectorError('The request timed out while trying to connect to the server')
    except requests.exceptions.ReadTimeout as e:
        logger.error(e)
        raise ConnectorError('The server did not send any data in the allotted amount of time')
    except requests.exceptions.ConnectionError as e:
        logger.error(e)
        raise ConnectorError('Invalid endpoint or credentials')
    except Exception as err:
        raise ConnectorError(str(err))
