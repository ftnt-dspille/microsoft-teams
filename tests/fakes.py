"""Shared fakes for the offline Teams suite. No network, no tenant, no box.

- Resp: a requests-like HTTP response (status_code, ok, text, headers, json()).
- Bot Framework stand-ins (botbuilder.* and botframework.*): an activity model that
  deserialises Teams camelCase JSON, a TurnContext that records sent and deleted
  activities, an ActivityHandler that dispatches on activity type, and an adapter
  that refuses a bad Authorization header the way the real JWT check does.
- FakeSoar: the FortiSOAR REST calls the listener makes (crudhub make_request),
  routed by URL so tests read like the box's responses.
"""
from __future__ import annotations

import json
import re
import sys
import types
from pathlib import Path

FIXTURES = Path(__file__).resolve().parent / "fixtures"
VALID_BOT_TOKEN = "valid-bot-token"

REASONS = {200: "OK", 201: "Created", 202: "Accepted", 204: "No Content", 400: "Bad Request",
           401: "Unauthorized", 403: "Forbidden", 404: "Not Found", 415: "Unsupported Media Type",
           429: "Too Many Requests", 500: "Internal Server Error", 502: "Bad Gateway"}


class Resp:
    """A requests.Response stand-in. Pass body (dict/list) or text (raw string)."""

    def __init__(self, status=200, body=None, text=None, headers=None, reason=None):
        self.status_code = status
        self.ok = status < 400
        self.reason = reason if reason is not None else REASONS.get(status, "")
        if text is None:
            text = "" if body is None else json.dumps(body)
        self.text = text
        self.content = text.encode("utf-8")
        self.headers = dict(headers or {})

    def json(self, **_kwargs):
        return json.loads(self.text)


def load_fixture(name: str) -> dict:
    """Load a JSON fixture from tests/fixtures and drop its _meta block."""
    data = json.loads((FIXTURES / name).read_text(encoding="utf-8"))
    data.pop("_meta", None)
    return data


# ---------------------------------------------------------------------------
# Bot Framework stand-ins
# ---------------------------------------------------------------------------

class Bag:
    """Attribute bag standing in for a Bot Framework model."""

    def __init__(self, **kwargs):
        self.__dict__.update(kwargs)

    def __repr__(self):
        return "Bag({})".format(", ".join("{}={!r}".format(k, v) for k, v in self.__dict__.items()))


_CAMEL = re.compile(r"(?<!^)(?=[A-Z])")


def _snake(key: str) -> str:
    return _CAMEL.sub("_", key).lower()


def _to_bag(value):
    if isinstance(value, dict):
        return Bag(**{("from_property" if k == "from" else _snake(k)): _to_bag(v) for k, v in value.items()})
    if isinstance(value, list):
        return [_to_bag(v) for v in value]
    return value


class ChannelAccount(Bag):
    """Teams account. As in the SDK, every field exists; absent ones (aad_object_id for a guest) are None."""

    @classmethod
    def of(cls, value):
        fields = {"id": None, "name": None, "aad_object_id": None, "role": None}
        fields.update({_snake(k): v for k, v in value.items()})
        return cls(**fields)


class Activity(Bag):
    """Activity model: snake_case attributes, deserialised from Teams camelCase JSON.

    ``value`` (the card data of a submit) stays a plain dict, as the real SDK keeps it,
    so the listener can add keys to it.
    """

    def __init__(self, **kwargs):
        defaults = dict(id=None, type=None, text=None, value=None, reply_to_id=None, channel_id=None,
                        service_url=None, recipient=None, from_property=None, conversation=None,
                        channel_data=None, attachments=None)
        defaults.update(kwargs)
        super().__init__(**defaults)

    def deserialize(self, body: dict):
        for key, value in body.items():
            if key in ("from", "recipient"):
                setattr(self, "from_property" if key == "from" else "recipient", ChannelAccount.of(value))
            elif key in ("value", "channelData"):
                setattr(self, _snake(key), value)
            else:
                setattr(self, _snake(key), _to_bag(value))
        return self


class ActivityTypes:
    message = "message"
    trace = "trace"
    invoke = "invoke"


class ConversationReference(Bag):
    pass


class MessageFactory:
    @staticmethod
    def text(text, *_args, **_kwargs):
        return Activity(type="message", text=text)


class CardFactory:
    @staticmethod
    def adaptive_card(schema):
        return Bag(content_type="application/vnd.microsoft.card.adaptive", content=schema)


class TurnContext:
    def __init__(self, activity, adapter=None):
        self.activity = activity
        self.adapter = adapter
        self.sent: list = []
        self.deleted: list = []
        self.fail_send = None  # set to an exception to make send_activity raise

    async def send_activity(self, activity):
        if self.fail_send is not None:
            raise self.fail_send
        self.sent.append(activity)
        return Bag(id="sent-{}".format(len(self.sent)))

    async def delete_activity(self, activity_id):
        self.deleted.append(activity_id)

    @staticmethod
    def get_conversation_reference(activity):
        return ConversationReference(
            activity_id=activity.id,
            user=activity.from_property,
            bot=activity.recipient,
            conversation=activity.conversation,
            channel_id=activity.channel_id,
            service_url=activity.service_url,
        )


class ActivityHandler:
    """Dispatches a turn on activity type, as the SDK base class does."""

    async def on_turn(self, turn_context):
        if turn_context.activity.type == ActivityTypes.message:
            return await self.on_message_activity(turn_context)
        return None

    async def on_message_activity(self, turn_context):  # pragma: no cover - overridden
        return None


class BotFrameworkAdapterSettings:
    def __init__(self, app_id, app_password):
        self.app_id = app_id
        self.app_password = app_password


class BotFrameworkAdapter:
    """Refuses any Authorization header other than the valid bot token (the JWT check)."""

    def __init__(self, settings):
        self.settings = settings
        self.on_turn_error = None

    async def process_activity(self, activity, auth_header, logic):
        if auth_header != "Bearer " + VALID_BOT_TOKEN:
            raise PermissionError("Unauthorized: token validation failed")
        context = TurnContext(activity, self)
        try:
            await logic(context)
        except Exception as err:
            if self.on_turn_error is not None:
                await self.on_turn_error(context, err)
            raise
        return None


class _ConversationsStub:
    def __init__(self, client):
        self._client = client

    def send_to_conversation(self, conversation_id, activity):
        return self._client.send(conversation_id, activity)


class ConnectorClient:
    """Stands in for the Bot Framework REST client; replace per test with a recording double."""

    def __init__(self, credentials, base_url):
        self.credentials = credentials
        self.base_url = base_url
        self.conversations = _ConversationsStub(self)

    def send(self, conversation_id, activity):  # pragma: no cover - replaced per test
        raise ConnectionError("no Bot Framework service in the offline suite")


class MicrosoftAppCredentials:
    def __init__(self, app_id, app_pass):
        self.app_id = app_id
        self.app_pass = app_pass


def _make_error_middleware():
    from aiohttp import web

    @web.middleware
    async def aiohttp_error_middleware(request, handler):
        try:
            return await handler(request)
        except web.HTTPException:
            raise
        except Exception:
            return web.json_response({"status": 500, "error": "unhandled"}, status=500)

    return aiohttp_error_middleware


def install_bot_stubs() -> None:
    """Register fake botbuilder.* and botframework.* modules (idempotent)."""
    if getattr(sys.modules.get("botbuilder.core"), "_fake", False):
        return
    core = types.ModuleType("botbuilder.core")
    core._fake = True
    core.ActivityHandler = ActivityHandler
    core.MessageFactory = MessageFactory
    core.TurnContext = TurnContext
    core.CardFactory = CardFactory
    core.BotFrameworkAdapterSettings = BotFrameworkAdapterSettings
    core.BotFrameworkAdapter = BotFrameworkAdapter
    integration = types.ModuleType("botbuilder.core.integration")
    integration.aiohttp_error_middleware = _make_error_middleware()
    schema = types.ModuleType("botbuilder.schema")
    schema.Activity = Activity
    schema.ActivityTypes = ActivityTypes
    schema.ConversationReference = ConversationReference
    connector = types.ModuleType("botframework.connector")
    connector.ConnectorClient = ConnectorClient
    auth = types.ModuleType("botframework.connector.auth")
    auth.MicrosoftAppCredentials = MicrosoftAppCredentials
    bb = types.ModuleType("botbuilder")
    bf = types.ModuleType("botframework")
    bf_conn = connector
    sys.modules.update({
        "botbuilder": bb, "botbuilder.core": core, "botbuilder.core.integration": integration,
        "botbuilder.schema": schema, "botframework": bf, "botframework.connector": bf_conn,
        "botframework.connector.auth": auth,
    })
