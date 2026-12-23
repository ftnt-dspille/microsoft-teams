from requests import request
from urllib.parse import urlsplit
from time import time, ctime
from datetime import datetime
from connectors.core.connector import get_logger, ConnectorError
from .constant import AUTH_BEHALF_OF_USER, AUTH_USING_APP, REFRESH_TOKEN_FLAG, DEFAULT_REDIRECT_URL, \
    CLIENT_CREDENTIALS, AUTHORIZATION_CODE, REFRESH_TOKEN
from connectors.core.utils import update_connnector_config

logger = get_logger('microsoft-teams')


def _token_error_message(resp):
    """The message for a failed token call. Never empty, and never a JSON-parse error:
    an empty body names the status; a JSON error shows its description; anything else shows the body."""
    if not resp.text:
        return '{0}:{1}'.format(resp.status_code, resp.reason)
    try:
        err_resp = resp.json()
    except ValueError:
        err_resp = None
    if isinstance(err_resp, dict) and 'error' in err_resp:
        detail = err_resp.get('error_description') or ''
    else:
        detail = resp.text
    return 'Response {0}: {1} \n Error Message: {2}'.format(resp.status_code, resp.reason, detail)


def override_base(value, default, label):
    """The base URL of an optional override field. Empty means the real service (``default``); anything else
    must be an http(s) URL with no credentials, query or fragment, so a mock server or proxy can stand in."""
    value = str(value or '').strip()
    if not value:
        return default
    try:
        parts = urlsplit(value)
        valid = (parts.scheme in ('http', 'https') and bool(parts.hostname) and not parts.username
                 and not parts.password and not parts.query and not parts.fragment)
    except ValueError:
        valid = False
    if not valid:
        raise ConnectorError('%s must be an http or https URL without credentials, query or fragment: %r'
                             % (label, value))
    return value.rstrip('/')


class MicrosoftAuth:

    def __init__(self, config):
        self.client_id = config.get("client_id")
        self.client_secret = config.get("client_secret")
        self.verify_ssl = config.get('verify_ssl')
        self.scope = "https://graph.microsoft.com/.default offline_access"
        self.host = config.get("resource")
        if self.host[:7] == "http://":
            self.host = self.host.replace('http://', 'https://')
        elif self.host[:8] == "https://":
            self.host = "{0}".format(self.host)
        else:
            self.host = "https://{0}".format(self.host)
        # Optional overrides (empty = the real Microsoft hosts) so a mock server can stand in for demos and tests.
        self.host = override_base(config.get('api_base_url'), self.host, 'API base URL (override)')
        login_host = override_base(config.get('auth_base_url'), 'https://login.microsoftonline.com', 'Authority base URL (override)')
        tenant_id = config.get('tenant_id')
        self.auth_url = '{0}/{1}'.format(login_host, tenant_id)
        self.auth_type = config.get("auth_type")
        self.token_url = "{0}/{1}/oauth2/v2.0/token".format(login_host, tenant_id)
        if self.auth_type == AUTH_BEHALF_OF_USER:
            self.refresh_token = ""
            self.code = config.get("code")
            if not config.get("redirect_url"):
                self.redirect_url = DEFAULT_REDIRECT_URL
            else:
                self.redirect_url = config.get("redirect_url")

    def convert_ts_epoch(self, ts):
        datetime_object = datetime.strptime(ctime(ts), "%a %b %d %H:%M:%S %Y")
        return datetime_object.timestamp()

    def generate_token(self, REFRESH_TOKEN_FLAG):
        try:
            if not self.auth_type == AUTH_BEHALF_OF_USER:
                resp = self.acquire_token_with_client_credentials()
                ts_now = time()
                resp['expiresOn'] = (ts_now + resp['expires_in']) if resp.get("expires_in") else None
                resp['accessToken'] = resp.get("access_token")
                resp.pop("access_token")
                return resp
            else:
                resp = self.acquire_token_on_behalf_of_user(REFRESH_TOKEN_FLAG)
                ts_now = time()
                resp['expiresOn'] = (ts_now + resp['expires_in']) if resp.get("expires_in") else None
                resp['accessToken'] = resp.get("access_token")
                resp.pop("access_token")
                return resp
        except Exception as err:
            logger.error("{0}".format(err))
            raise ConnectorError("{0}".format(err))

    def _store_tokens(self, connector_config, connector_info, token_resp):
        connector_config['accessToken'] = token_resp.get('accessToken')
        connector_config['expiresOn'] = token_resp.get('expiresOn')
        connector_config['refresh_token'] = token_resp.get('refresh_token')
        update_connnector_config(connector_info['connector_name'], connector_info['connector_version'],
                                 connector_config, connector_config.get('config_id'))

    def validate_token(self, connector_config, connector_info):
        ts_now = time()
        if not connector_config.get('accessToken'):
            # A delegated configuration has an authorization code but no token until its first redemption.
            # check() redeems it at configuration check; an operation that runs first redeems it here, because
            # the code expires. Application-only configurations have no code and stay refused.
            if self.auth_type == AUTH_BEHALF_OF_USER and connector_config.get('code'):
                token_resp = self.generate_token(False)  # False: authorization_code grant
                self._store_tokens(connector_config, connector_info, token_resp)
                return "Bearer {0}".format(connector_config.get('accessToken'))
            logger.error('Error occurred while connecting server: Unauthorized')
            raise ConnectorError('Error occurred while connecting server: Unauthorized')
        expires = connector_config['expiresOn']
        expires_ts = self.convert_ts_epoch(expires)
        if ts_now > float(expires_ts):
            REFRESH_TOKEN_FLAG = True
            logger.info("Token expired at {0}".format(expires))
            self.refresh_token = connector_config["refresh_token"]
            token_resp = self.generate_token(REFRESH_TOKEN_FLAG)
            connector_config['accessToken'] = token_resp['accessToken']
            connector_config['expiresOn'] = token_resp['expiresOn']
            connector_config['refresh_token'] = token_resp.get('refresh_token')
            update_connnector_config(connector_info['connector_name'], connector_info['connector_version'],
                                     connector_config,
                                     connector_config['config_id'])

            return "Bearer {0}".format(connector_config.get('accessToken'))
        else:
            logger.info("Token is valid till {0}".format(expires))
            return "Bearer {0}".format(connector_config.get('accessToken'))

    def acquire_token_with_client_credentials(self):
        try:
            data = {
                "grant_type": CLIENT_CREDENTIALS,
                "client_id": self.client_id,
                "client_secret": self.client_secret,
                "scope": self.scope
            }
            res = request("POST", self.token_url, data=data, verify=self.verify_ssl)
            if res.status_code in [200, 204, 201]:
                return res.json()
            raise ConnectorError(_token_error_message(res))
        except Exception as err:
            logger.error("{0}".format(err))
            raise ConnectorError("{0}".format(err))

    def acquire_token_on_behalf_of_user(self, REFRESH_TOKEN_FLAG):
        try:
            data = {
                "client_id": self.client_id,
                "scope": self.scope,
                "client_secret": self.client_secret,
                "redirect_uri": self.redirect_url
            }

            if not REFRESH_TOKEN_FLAG:
                data["grant_type"] = AUTHORIZATION_CODE
                data["code"] = self.code
            else:
                data['grant_type'] = REFRESH_TOKEN
                data['refresh_token'] = self.refresh_token

            response = request("POST", self.token_url, data=data, verify=self.verify_ssl)
            if response.status_code in [200, 204, 201]:
                return response.json()
            raise ConnectorError(_token_error_message(response))

        except Exception as err:
            logger.error("{0}".format(err))
            raise ConnectorError("{0}".format(err))


def check(config, connector_info, config_id):
    try:
        ms = MicrosoftAuth(config)
        if not 'accessToken' in config:
            token_resp = ms.generate_token(REFRESH_TOKEN_FLAG)
            config['accessToken'] = token_resp.get('accessToken')
            config['expiresOn'] = token_resp.get('expiresOn')
            config['refresh_token'] = token_resp.get('refresh_token')
            update_connnector_config(connector_info['connector_name'], connector_info['connector_version'], config,
                                     config_id)
            return True
        else:
            token_resp = ms.validate_token(config, connector_info)
            return True
    except Exception as err:
        raise ConnectorError(str(err))
