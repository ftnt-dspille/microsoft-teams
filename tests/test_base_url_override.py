"""The base-URL override fields: empty keeps the real Microsoft hosts, a URL sends Graph and login calls to a stub server.
The Bot Framework token host is not covered by the override."""

import importlib
import importlib.util
import json
import logging
import re
import sys
import threading
import types
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import pytest

PACKAGE_DIR = Path(__file__).resolve().parent.parent
ALIAS = 'connector_under_test'


def _install_sdk_stub():
    if 'connectors.core.connector' in sys.modules:
        return

    class ConnectorError(Exception):
        pass

    class Connector:
        def __init__(self, *args, **kwargs):
            pass

    module = types.ModuleType('connectors.core.connector')
    module.Connector = Connector
    module.ConnectorError = ConnectorError
    module.get_logger = logging.getLogger
    utils = types.ModuleType('connectors.core.utils')
    utils.update_connnector_config = lambda *args, **kwargs: None
    for name in ('connectors', 'connectors.core'):
        sys.modules.setdefault(name, types.ModuleType(name))
    sys.modules['connectors.core.connector'] = module
    sys.modules['connectors.core.utils'] = utils



@pytest.fixture(scope='session')
def package():
    """The connector package imported under a fixed name (its folder name has dashes)."""
    _install_sdk_stub()  # here, not at import: the other test modules install their own stand-in first
    spec = importlib.util.spec_from_file_location(
        ALIAS, PACKAGE_DIR / '__init__.py' if (PACKAGE_DIR / '__init__.py').exists() else PACKAGE_DIR / 'connector.py',
        submodule_search_locations=[str(PACKAGE_DIR)])
    module = importlib.util.module_from_spec(spec)
    sys.modules[ALIAS] = module
    spec.loader.exec_module(module)
    return module


class StubServer:
    """Records every request; routes are (method, path regex) -> (status, json body)."""

    def __init__(self):
        self.requests = []
        self.routes = []
        outer = self

        class Handler(BaseHTTPRequestHandler):
            def _serve(self):
                length = int(self.headers.get('Content-Length') or 0)
                body = self.rfile.read(length).decode() if length else ''
                outer.requests.append({'method': self.command, 'path': self.path.split('?')[0], 'query': self.path,
                                       'headers': dict(self.headers), 'body': body})
                for method, pattern, status, payload in outer.routes:
                    if method == self.command and re.fullmatch(pattern, self.path.split('?')[0]):
                        data = json.dumps(payload).encode()
                        self.send_response(status)
                        self.send_header('Content-Type', 'application/json')
                        self.send_header('Content-Length', str(len(data)))
                        self.end_headers()
                        self.wfile.write(data)
                        return
                self.send_response(404)
                self.send_header('Content-Length', '0')
                self.end_headers()

            do_GET = do_POST = do_PUT = do_PATCH = do_DELETE = _serve

            def log_message(self, *args):
                pass

        self.httpd = ThreadingHTTPServer(('127.0.0.1', 0), Handler)
        self.url = 'http://127.0.0.1:%d' % self.httpd.server_address[1]
        threading.Thread(target=self.httpd.serve_forever, daemon=True).start()

    def route(self, method, pattern, payload, status=200):
        self.routes.append((method, pattern, status, payload))

    def paths(self):
        return [(r['method'], r['path']) for r in self.requests]

    def close(self):
        self.httpd.shutdown()
        self.httpd.server_close()


@pytest.fixture
def stub():
    server = StubServer()
    server.route('POST', r'.*/oauth2/v2\.0/token', {'access_token': 'stub-token', 'expires_in': 3600, 'token_type': 'Bearer'})
    yield server
    server.close()


CONFIG = {'auth_type': 'Without a User - Application Permission', 'resource': 'https://graph.microsoft.com',
          'tenant_id': 'tenant-1', 'client_id': 'app', 'client_secret': 'secret-1', 'verify_ssl': True, 'config_id': 'cfg'}
INFO = {'connector_name': 'stub', 'connector_version': '0'}


def _mod(package, name):
    return importlib.import_module(package.__name__ + '.' + name)


def _with_token(auth, config):
    token = auth.MicrosoftAuth(config).generate_token(False)
    return {**config, 'accessToken': token['accessToken'], 'expiresOn': token['expiresOn'],
            'refresh_token': token.get('refresh_token')}


def test_defaults_unchanged_without_override_fields(package):
    auth = _mod(package, 'microsoft_api_auth')
    ms = auth.MicrosoftAuth(dict(CONFIG))
    assert ms.host == 'https://graph.microsoft.com'
    assert ms.token_url == 'https://login.microsoftonline.com/tenant-1/oauth2/v2.0/token'
    assert ms.auth_url == 'https://login.microsoftonline.com/tenant-1'
    blank = auth.MicrosoftAuth({**CONFIG, 'api_base_url': '', 'auth_base_url': '  '})
    assert (blank.host, blank.token_url, blank.auth_url) == (ms.host, ms.token_url, ms.auth_url)


def test_operation_reaches_stub_server(package, stub):
    auth, ops = _mod(package, 'microsoft_api_auth'), _mod(package, 'operations')
    stub.route('GET', r'/graph/v1\.0/teams', {'value': [{'id': 't1'}]})
    config = _with_token(auth, {**CONFIG, 'auth_base_url': stub.url + '/login', 'api_base_url': stub.url + '/graph/'})
    assert ops.api_request('GET', '/teams', INFO, config) == {'value': [{'id': 't1'}]}
    assert stub.paths() == [('POST', '/login/tenant-1/oauth2/v2.0/token'), ('GET', '/graph/v1.0/teams')]
    assert stub.requests[1]['headers']['Authorization'] == 'Bearer stub-token'


def test_error_from_stub_surfaces(package, stub):
    from connectors.core.connector import ConnectorError
    auth, ops = _mod(package, 'microsoft_api_auth'), _mod(package, 'operations')
    stub.route('GET', r'/graph/v1\.0/teams', {'error': {'code': 'Forbidden', 'message': 'no access'}}, status=403)
    config = _with_token(auth, {**CONFIG, 'auth_base_url': stub.url + '/login', 'api_base_url': stub.url + '/graph'})
    with pytest.raises(ConnectorError, match='403|Forbidden'):
        ops.api_request('GET', '/teams', INFO, config)


@pytest.mark.parametrize('field', ['api_base_url', 'auth_base_url'])
@pytest.mark.parametrize('bad', ['ftp://host', 'http://user' + ':pw@host', 'http://host/?a=b', 'not a url', 'http://host/#x'])
def test_malformed_override_rejected(package, field, bad):
    from connectors.core.connector import ConnectorError
    auth = _mod(package, 'microsoft_api_auth')
    with pytest.raises(ConnectorError):
        auth.MicrosoftAuth({**CONFIG, field: bad})
