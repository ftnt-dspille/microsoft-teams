"""BotActivityHandler (listener/bot_activity_handler.py) driven with recorded-shape Teams activities.

The activities come from tests/fixtures/teams_activities.json (synthetic shapes, placeholder IDs).
The Bot Framework turn context and connector are fakes; command routing is replaced by a recorder
so these tests check what the handler does with each activity, and test_listener_event_handler.py
checks what the commands do.
"""
from __future__ import annotations

import asyncio
import copy
import time
from types import SimpleNamespace

import pytest

import fakes
import listener_loader

L = listener_loader.load()
BAH = L.bot_activity_handler
C = L.constants
ACTIVITIES = fakes.load_fixture("teams_activities.json")


def _activity(name, **overrides):
    raw = copy.deepcopy(ACTIVITIES[name])
    raw.update(overrides)
    return fakes.Activity().deserialize(raw)


@pytest.fixture
def commands(monkeypatch):
    """Replace process_command with a recorder; the reply is the command text, upper-cased."""
    calls = []

    def fake(command, metadata=None):
        calls.append({"command": command, "metadata": copy.deepcopy(metadata)})
        return "reply to " + str(command).upper()

    monkeypatch.setattr(BAH, "process_command", fake)
    return calls


@pytest.fixture
def no_real_sleep(monkeypatch):
    """The handler must not block the event loop: a time.sleep call fails the test."""
    def forbidden(seconds):
        raise AssertionError("time.sleep({}) would block the bot's event loop".format(seconds))

    monkeypatch.setattr(time, "sleep", forbidden)
    recorded = []

    async def fake_async_sleep(seconds, *_a, **_k):
        recorded.append(seconds)

    monkeypatch.setattr(asyncio, "sleep", fake_async_sleep)
    return recorded


def _handler(store=None):
    return BAH.BotActivityHandler(store if store is not None else {}, "app-id", "app-pass", "tenant-id")


def _turn(activity):
    context = fakes.TurnContext(activity)
    return context


def _run(coro):
    return asyncio.run(coro)


# ---------------------------------------------------------------------------
# Typed messages
# ---------------------------------------------------------------------------

def test_typed_mention_is_routed_as_a_command_and_answered(commands):
    handler, context = _handler(), _turn(_activity("message_mention_help"))
    _run(handler.on_turn(context))
    assert commands[0]["command"] == "<at>FortiSOAR</at> help"
    assert context.sent[-1].text == "reply to <AT>FORTISOAR</AT> HELP"


def test_plain_command_text_is_stripped_and_routed(commands):
    raw = copy.deepcopy(ACTIVITIES["message_plain_command"])
    raw["text"] = "  createIndicator 198.51.100.7  "
    context = _turn(fakes.Activity().deserialize(raw))
    _run(_handler().on_turn(context))
    assert commands[0]["command"] == "createIndicator 198.51.100.7"


def test_message_stores_the_conversation_reference_by_user_and_aad_identity(commands):
    store = {}
    handler = _handler(store)
    _run(handler.on_turn(_turn(_activity("message_mention_help"))))
    assert "29:user-a" in store
    assert store["29:user-a"].conversation.id == "19:conv-example@thread.v2"
    assert handler.user_map_ids == {"00000000-0000-0000-0000-00000000000a": "29:user-a"}


def test_store_bot_info_records_the_bot_channel_and_service_url(commands):
    handler = _handler()
    _run(handler.on_turn(_turn(_activity("message_mention_help"))))
    assert handler.bot_id == "28:00000000-0000-0000-0000-0000000000b0"
    assert handler.channel_id == "msteams"
    assert handler.service_url == "https://smba.example.invalid/teams/"


def test_metadata_sent_to_the_command_names_the_conversation_and_source(commands):
    _run(_handler().on_turn(_turn(_activity("message_mention_help"))))
    metadata = commands[0]["metadata"]
    assert metadata == {"service_url": "https://smba.example.invalid/teams/",
                        "conversation_id": "19:conv-example@thread.v2", "source": "Microsoft Teams"}


def test_empty_message_gets_the_invalid_notice_then_help(commands, no_real_sleep):
    context = _turn(_activity("message_empty"))
    _run(_handler().on_turn(context))
    texts = [a.text for a in context.sent]
    assert texts[0] == C.MSG_INVALID_BOT_COMMAND
    assert commands[0]["command"] == "help"
    assert no_real_sleep == [2]


def test_conversation_update_is_not_a_message(commands):
    context = _turn(_activity("conversation_update"))
    assert _run(_handler().on_turn(context)) is None
    assert commands == [] and context.sent == []


def test_failure_inside_the_handler_is_logged_and_not_raised(monkeypatch):
    def boom(command, metadata=None):
        raise RuntimeError("command router down")

    monkeypatch.setattr(BAH, "process_command", boom)
    context = _turn(_activity("message_plain_command"))
    assert _run(_handler().on_turn(context)) is None
    assert context.sent == []


def test_a_send_failure_is_logged_and_not_raised(commands):
    context = _turn(_activity("message_mention_help"))
    context.fail_send = ConnectionError("service unreachable")
    assert _run(_handler().on_turn(context)) is None


def test_store_bot_info_survives_an_activity_without_a_recipient(commands):
    handler = _handler()
    bad = fakes.Activity(type="message", text="help", recipient=None, conversation=None,
                         from_property=None, service_url="x", channel_id="msteams")
    handler.store_bot_info(_turn(bad))  # logged, not raised
    assert handler.bot_id == ""


def test_conversation_reference_failure_is_logged_not_raised():
    handler = _handler()
    handler._add_conversation_reference(fakes.Activity(from_property=None))  # no user to key on


# ---------------------------------------------------------------------------
# Card submits (Action.Submit): the clicker's identity rides into the resume
# ---------------------------------------------------------------------------

def test_card_submit_is_a_resume_that_deletes_the_card(commands):
    context = _turn(_activity("card_submit_approval"))
    _run(_handler().on_turn(context))
    assert commands[0]["command"] == "resume_playbook"
    assert context.deleted == ["card-message-1"]
    assert context.sent[-1].text == "reply to RESUME_PLAYBOOK"


def test_card_submit_carries_the_clicker_identity(commands):
    _run(_handler().on_turn(_turn(_activity("card_submit_approval"))))
    card = commands[0]["metadata"]["card_values"]
    assert card["responder_aad_object_id"] == "00000000-0000-0000-0000-00000000000b"
    assert card["responder_display_name"] == "Example Approver"
    assert card["reason"] == "Confirmed phishing"
    assert card["action_id"] == "wf-1111_in-2222_st-3333"


def test_card_submit_from_an_identity_without_aad_id_keeps_the_name_only(commands):
    _run(_handler().on_turn(_turn(_activity("card_submit_no_aad_identity"))))
    card = commands[0]["metadata"]["card_values"]
    assert "responder_aad_object_id" not in card
    assert card["responder_display_name"] == "Guest Responder"


def test_card_submit_with_no_display_name_keeps_only_the_aad_id(commands):
    raw = copy.deepcopy(ACTIVITIES["card_submit_approval"])
    raw["from"].pop("name")
    _run(_handler().on_turn(_turn(fakes.Activity().deserialize(raw))))
    card = commands[0]["metadata"]["card_values"]
    assert card["responder_aad_object_id"] == "00000000-0000-0000-0000-00000000000b"
    assert "responder_display_name" not in card


# ---------------------------------------------------------------------------
# Outbound card or message (the /api/sendCard path)
# ---------------------------------------------------------------------------

class _Recorder:
    def __init__(self, fail=None):
        self.sent = []
        self.fail = fail

    def connector_factory(self, credentials, base_url):
        recorder = self

        def send_to_conversation(conversation_id, activity):
            if recorder.fail is not None:
                raise recorder.fail
            recorder.sent.append({"conversation_id": conversation_id, "activity": activity,
                                  "base_url": base_url})

        return SimpleNamespace(conversations=SimpleNamespace(send_to_conversation=send_to_conversation))


def test_send_visitor_notification_posts_an_adaptive_card(monkeypatch):
    recorder = _Recorder()
    monkeypatch.setattr(BAH, "ConnectorClient", recorder.connector_factory)
    schema = {"type": "AdaptiveCard", "version": "1.4", "body": []}
    out = _handler().send_visitor_notification("conv-1", {"adaptive_card_schema": schema},
                                               "app-id", "app-pass", "https://svc/")
    assert out == "ok"
    sent = recorder.sent[0]
    assert sent["conversation_id"] == "conv-1" and sent["base_url"] == "https://svc/"
    attachment = sent["activity"].attachments[0]
    assert attachment.content == schema


def test_send_visitor_notification_posts_plain_text(monkeypatch):
    recorder = _Recorder()
    monkeypatch.setattr(BAH, "ConnectorClient", recorder.connector_factory)
    out = _handler().send_visitor_notification("conv-1", {"message": "hello"}, "a", "p", "https://svc/")
    assert out == "ok"
    assert recorder.sent[0]["activity"].text == "hello"


def test_send_visitor_notification_with_nothing_to_send_is_refused(monkeypatch):
    recorder = _Recorder()
    monkeypatch.setattr(BAH, "ConnectorClient", recorder.connector_factory)
    assert _handler().send_visitor_notification("conv-1", {}, "a", "p", "https://svc/") is None
    assert recorder.sent == []


def test_send_visitor_notification_delivery_failure_returns_none(monkeypatch):
    recorder = _Recorder(fail=ConnectionError("service unreachable"))
    monkeypatch.setattr(BAH, "ConnectorClient", recorder.connector_factory)
    assert _handler().send_visitor_notification("conv-1", {"message": "x"}, "a", "p", "https://svc/") is None
