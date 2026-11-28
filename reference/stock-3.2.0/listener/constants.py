""" Copyright start
  Copyright (C) 2008 - 2026 Fortinet Inc.
  All rights reserved.
  FORTINET CONFIDENTIAL & FORTINET PROPRIETARY SOURCE CODE
  Copyright end """

# DEFAULTS #
import os

MSG_CMD_ACK = "Your request is queued. The command result will be displayed shortly."
PLAYBOOK_RESUME_ERROR_MESSAGE = "This input request is already submitted or the relevant playbook is terminated!"
MSG_PLAYBOOK_FAILURE = "Ah! The playbook failed to trigger. Check your FortiSOAR system logs for more information."
MSG_BOT_PLAYBOOK_NOT_FOUND = "Playbook with specified tag '{}' not found."
MSG_COMMANDS_NOT_AVAILABLE = 'No commands available'
MSG_INVALID_BOT_COMMAND = 'Invalid bot command'
HELP_MESSAGE = "Hey there 👋  I'm your FortiSOAR bot for Teams. I'm here to help you leverage the power of FortiSOAR" \
               " in your daily communications and threat investigation routines.<br>There are few ways to quickly " \
               "get started:<br><b>createAlert</b>: Create an alert in FortiSOAR through an alert creation form." \
               "<br><b>createIndicator [indicator value]</b>: Create an indicator in FortiSOAR through an indicator " \
               "creation form or provided indicator value.<br><b>enrichIP [IP Address]</b>: Trigger a enrichIP playbook " \
               "in FortiSOAR.<br><b>availableCommands</b>: This command brings up list of all available tags that can be used " \
               "to trigger a playbook in FortiSOAR. <br><b>invokePlaybook [playbook tag]</b>: Invokes a playbook in FortiSOAR using the specified tag." \
               "<br><b>help</b>: Shows available actions and more details about their usage.<br>"
BOT_ENABLE_TAG = ["bot_command"]
WELL_KNOWN_TAGS = ['enrich_ip_msteams', 'create_alert_msteams', 'create_indicator_msteams']
STATIC_DOT = "• "
MSG_SUCCESS_CONFIG_ADD = 'Bot configuration successfully added.'
MSG_FAILED_TO_AUTHENTICATE = 'Failed to authenticate'
MSG_INVALID_CONFIG_TYPE = 'The configuration object must be of type list or dict'
MSG_ERROR_CONFIG_PARAM_MISSING = "Bot configuration is missing."

# PLAYBOOKS API ENDPOINTS #
PLAYBOOKS_QUERY_API = "/api/query/workflows"
TRIGGER_PLAYBOOK_API = "/api/triggers/1/notrigger/{}"
RESUME_PLAYBOOK_API = "/api/wf/api/workflows/{}/wfinput_resume/"
CERT_FILE_PATH = os.path.join(os.path.dirname(__file__), 'cert_files', 'server-cert.pem')
CERT_KEY_FILE_PATH = os.path.join(os.path.dirname(__file__), 'cert_files', 'server-key.pem')

