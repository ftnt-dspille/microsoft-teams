""" Copyright start
  Copyright (C) 2008 - 2026 Fortinet Inc.
  All rights reserved.
  FORTINET CONFIDENTIAL & FORTINET PROPRIETARY SOURCE CODE
  Copyright end """

import os
# authorization types
AUTH_BEHALF_OF_USER = "On behalf of User - Delegate Permission"
AUTH_USING_APP = "Without a User - Application Permission"

REFRESH_TOKEN_FLAG = False

# redirect url
DEFAULT_REDIRECT_URL = 'https://localhost/myapp'

# grant types
CLIENT_CREDENTIALS = 'client_credentials'
AUTHORIZATION_CODE = 'authorization_code'
REFRESH_TOKEN = 'refresh_token'

# apiversion

API_VERSION = "v1.0"


# BOT Endpoint

BOT_HOST = 'https://localhost'
BOT_SEND_MESSAGE_API = "/msteamsbot/api/sendCard"
BOT_ADD_CONFIG_API = "/msteamsbot/api/addConfig"
BOT_DELETE_CONFIG_API = "/msteamsbot/api/deleteConfig"

# Listener constant
TOKEN_SERVICE_URL = 'https://login.microsoftonline.com'
TOKEN_ENDPOINT = '/botframework.com/oauth2/v2.0/token'
BOT_DEFAULT_SCOPE = 'https://api.botframework.com/.default'
MAX_RETRIES = 5
SLEEP_TIME = 2

# botframework APIs
GET_CONVERSATIONS = "v3/conversations"