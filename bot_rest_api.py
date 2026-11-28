""" Copyright start
  Copyright (C) 2008 - 2026 Fortinet Inc.
  All rights reserved.
  FORTINET CONFIDENTIAL & FORTINET PROPRIETARY SOURCE CODE
  Copyright end """

import requests
from connectors.core.connector import  get_logger, ConnectorError
from .listener.auth_util import SECRET_KEY

logger = get_logger('microsoft-teams')

def make_rest_call(endpoint, method, params=None, data=None, json_data=None, headers=None):
    try:
        headers = headers if headers else {'Content-Type': 'application/json', 'Authorization': f'Bearer {SECRET_KEY}'}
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
