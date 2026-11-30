"""Helpers for the offline tests of tools/ and scripts/. No network, no tenant, no box.

- load(): imports a tool file by path under a stable module name (the tools are scripts, not a package).
- FakeClient: a pyfsr-client stand-in with connectors.resolve_version and connectors.execute. The
  execute handler receives (op, params) and returns a result object or raises.
- result(): the result object pyfsr returns (data, status, message, ok).
- install_registry(): replaces pyfsr's InstanceRegistry so main() gets the fake client.
"""
from __future__ import annotations

import importlib.util
import sys
from pathlib import Path
from types import SimpleNamespace

ROOT = Path(__file__).resolve().parent.parent


def load(relpath: str, name: str):
    """Import ROOT/relpath as module ``name`` once; later calls return the same module object."""
    if name in sys.modules:
        return sys.modules[name]
    spec = importlib.util.spec_from_file_location(name, ROOT / relpath)
    module = importlib.util.module_from_spec(spec)
    sys.modules[name] = module
    spec.loader.exec_module(module)
    return module


def result(data=None, status="Success", message=None, ok=True):
    return SimpleNamespace(data=data, status=status, message=message, ok=ok)


class FakeConnectors:
    def __init__(self, handler, version="4.0.3"):
        self.handler = handler
        self.version = version
        self.calls: list[dict] = []

    def resolve_version(self, name):
        self.calls.append({"resolve_version": name})
        return self.version

    def execute(self, connector, op, version=None, config=None, params=None):
        params = dict(params or {})
        self.calls.append({"connector": connector, "op": op, "version": version, "config": config,
                           "params": params})
        return self.handler(op, params)

    def ops(self) -> list[str]:
        return [c["op"] for c in self.calls if "op" in c]


class FakeClient:
    def __init__(self, handler=None, version="4.0.3"):
        self.connectors = FakeConnectors(handler or (lambda op, params: result({})), version)


def install_registry(monkeypatch, client) -> list[str]:
    """Route pyfsr's InstanceRegistry.load().client(alias) to ``client``. Returns the aliases asked for."""
    import pyfsr.instances as instances

    asked: list[str] = []

    class _Registry:
        @classmethod
        def load(cls):
            return cls()

        def client(self, alias):
            asked.append(alias)
            return client

    monkeypatch.setattr(instances, "InstanceRegistry", _Registry)
    return asked
