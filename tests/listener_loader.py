"""Loads the bot listener (listener/*.py) for the offline suite.

The listener is a standalone aiohttp service: its modules import each other by top-level
name, the Bot Framework SDK, the FortiSOAR crudhub client and a logger that writes under
/var/log. Here the SDK and crudhub are fakes (tests/fakes.py) and the logger is a plain
logging.Logger, so the real handler, routing and resume code runs without the box.
"""
from __future__ import annotations

import importlib
import logging
import sys
import types
from pathlib import Path
from types import SimpleNamespace

import fakes

ROOT = Path(__file__).resolve().parent.parent
LISTENER_DIR = ROOT / "listener"

_LOADED = None


def _install_listener_stubs() -> None:
    fakes.install_bot_stubs()

    log_helper = types.ModuleType("log_helper")
    log_helper.logger = logging.getLogger("teams-listener-offline")
    sys.modules["log_helper"] = log_helper

    # auth_util is imported top-level by teams_listener and package-relative by bot_rest_api.
    # Both names must be the same stand-in module (see conftest).
    auth = sys.modules["microsoft_teams_v2.listener.auth_util"]
    sys.modules["auth_util"] = auth

    integrations = types.ModuleType("integrations")
    integrations.__path__ = []
    crudhub = types.ModuleType("integrations.crudhub")

    def make_request(*_args, **_kwargs):  # replaced per test with a FakeSoar
        raise ConnectionError("no FortiSOAR in the offline suite")

    crudhub.make_request = make_request
    integrations.crudhub = crudhub
    sys.modules["integrations"] = integrations
    sys.modules["integrations.crudhub"] = crudhub


def load():
    """Import the listener modules once and return them as a namespace."""
    global _LOADED
    if _LOADED is not None:
        return _LOADED
    _install_listener_stubs()
    sys.path.insert(0, str(LISTENER_DIR))
    try:
        mods = {name: importlib.import_module(name) for name in (
            "constants", "config", "log_helper", "event_handler", "bot_activity_handler", "teams_listener")}
    finally:
        sys.path.remove(str(LISTENER_DIR))
    _LOADED = SimpleNamespace(**mods)
    return _LOADED
