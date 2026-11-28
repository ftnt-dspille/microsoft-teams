"""Shared test setup.

The connector uses package-relative imports and the FortiSOAR runtime
(connectors.core). Offline tests load the repo as the package
``microsoft_teams_v2`` and stub connectors.core when the runtime is absent.
"""
from __future__ import annotations

import sys
import types
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def _stub_runtime() -> None:
    if "connectors.core.connector" in sys.modules:
        return
    try:
        import connectors.core.connector  # noqa: F401
        return
    except Exception:
        pass
    import logging

    class Connector:
        _info_json: dict = {}

    class ConnectorError(Exception):
        pass

    core = types.ModuleType("connectors.core.connector")
    core.Connector = Connector
    core.ConnectorError = ConnectorError
    core.get_logger = lambda name: logging.getLogger(name)
    utils = types.ModuleType("connectors.core.utils")
    utils.update_connnector_config = lambda *a, **k: None
    pkg = types.ModuleType("connectors")
    pkg.__path__ = []
    corepkg = types.ModuleType("connectors.core")
    corepkg.__path__ = []
    sys.modules.update({
        "connectors": pkg,
        "connectors.core": corepkg,
        "connectors.core.connector": core,
        "connectors.core.utils": utils,
    })


def _load_package() -> None:
    name = "microsoft_teams_v2"
    if name in sys.modules:
        return
    pkg = types.ModuleType(name)
    pkg.__path__ = [str(ROOT)]
    sys.modules[name] = pkg


def _stub_auth_util() -> None:
    """listener/auth_util.so is a compiled appliance binary (x86-64 ELF); offline tests
    never call it, so a placeholder module stands in for it."""
    name = "microsoft_teams_v2.listener.auth_util"
    if name in sys.modules:
        return
    mod = types.ModuleType(name)
    mod.SECRET_KEY = "offline-test-placeholder"
    mod.is_valid_secret = lambda *a, **k: False
    sys.modules[name] = mod


_stub_runtime()
_load_package()
_stub_auth_util()
