""" Copyright start
  Copyright (C) 2008 - 2026 Fortinet Inc.
  All rights reserved.
  FORTINET CONFIDENTIAL & FORTINET PROPRIETARY SOURCE CODE
  Copyright end """


from os import path, makedirs
import logging
LOG_DIR_PATH = '/var/log/cyops/cyops-integrations/microsoft-teams/'
LOG_FILE_PATH = path.join(LOG_DIR_PATH, 'teams_listener.log')
makedirs(LOG_DIR_PATH, exist_ok=True)
logger = logging.getLogger(__name__)
logger.setLevel(logging.ERROR)
formatter = logging.Formatter('%(asctime)s : %(process)d : %(levelname)s : %(message)s')
handler = logging.FileHandler(LOG_FILE_PATH)
handler.setFormatter(formatter)
logger.addHandler(handler)
