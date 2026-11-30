"""Bot command routing and playbook resume (listener/event_handler.py).

FortiSOAR is faked at the crudhub boundary (FakeSoar below): the playbook query, the
trigger endpoint and the manual-input resume endpoint, routed by URL. The resume tests
are the reverse of the schema converter tests: a card submit goes in, the playbook
resume payload comes out.
"""
from __future__ import annotations

import requests
from datetime import datetime

import pytest

import listener_loader

L = listener_loader.load()
EH = L.event_handler
C = L.constants
CONFIG = L.config.DefaultConfig


class FakeSoar:
    """The FortiSOAR REST endpoints the command handler calls, as the box answers them."""

    def __init__(self):
        self.calls = []
        self.workflows = []          # playbooks returned by the bot-enabled query
        self.trigger_response = {"task_id": "task-1"}
        self.resume_response = {"totalItems": 1}
        self.fail_with = None        # exception raised for every call when set

    def __call__(self, url, method, body=None, **_kwargs):
        self.calls.append({"url": url, "method": method, "body": body})
        if self.fail_with is not None:
            raise self.fail_with
        if url == C.PLAYBOOKS_QUERY_API:
            return {"hydra:member": list(self.workflows)} if self.workflows else {}
        if url.startswith("/api/triggers/1/notrigger/"):
            return dict(self.trigger_response)
        if url.startswith("/api/wf/api/workflows/") and url.endswith("/wfinput_resume/"):
            return dict(self.resume_response)
        raise AssertionError("unexpected FortiSOAR call: {} {}".format(method, url))

    def calls_to(self, fragment):
        return [c for c in self.calls if fragment in c["url"]]


@pytest.fixture
def soar(monkeypatch):
    fake = FakeSoar()
    monkeypatch.setattr(EH, "make_request", fake)
    return fake


def _playbook(name, tags, uuid="pb-uuid-1", parameters=("alert_name", "bot_context")):
    return {"uuid": uuid, "name": name, "recordTags": list(tags), "parameters": list(parameters),
            "isActive": True}


def _metadata():
    return {"service_url": "https://smba.example.invalid/teams/", "conversation_id": "19:conv@thread",
            "source": "Microsoft Teams"}


# ---------------------------------------------------------------------------
# process_command: routing of typed commands
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("text", ["help", "HELP", "", "   ", "<at>FortiSOAR</at> help"])
def test_help_and_blank_commands_show_the_help_text(text, soar):
    assert EH.process_command(text, metadata=_metadata()) == C.HELP_MESSAGE
    assert soar.calls == []


def test_unknown_command_is_reported_without_touching_fortisoar(soar):
    assert EH.process_command("frobnicate now", metadata=_metadata()) == "Command not found!"
    assert soar.calls == []


def test_mention_of_another_app_is_not_treated_as_a_command(soar):
    assert EH.process_command("<at>Someone Else</at> help", metadata=_metadata()) == "Command not found!"


def test_create_alert_triggers_the_tagged_playbook(soar):
    soar.workflows = [_playbook("Create alert", [CONFIG.CREATE_ALERT_TAG, "bot_enabled"], uuid="pb-alert")]
    result = EH.process_command("createAlert", metadata=_metadata())
    assert result == C.MSG_CMD_ACK
    trigger = soar.calls_to("/api/triggers/1/notrigger/pb-alert")[0]
    assert trigger["method"] == "POST"
    assert trigger["body"]["runtime_tags"] == ["bot_command"]
    assert trigger["body"]["_eval_input_params_from_env"] is True


def test_trigger_payload_maps_playbook_parameters_to_metadata_and_adds_bot_context(soar):
    soar.workflows = [_playbook("Create alert", [CONFIG.CREATE_ALERT_TAG, "bot_enabled"], uuid="pb-alert",
                                parameters=("alert_name", "conversation"))]
    metadata = {"service_url": "https://svc", "conversation_id": "conv-1", "source": "Microsoft Teams"}
    EH.process_command("createAlert", metadata=metadata)
    env = soar.calls_to("notrigger")[0]["body"]["env"]
    assert env["alert_name"] == "https://svc"
    assert env["conversation"] == "conv-1"
    assert env["bot_context"] == metadata


def test_playbook_query_filters_on_bot_enabled_tag_and_active_state(soar):
    soar.workflows = [_playbook("Create alert", [CONFIG.CREATE_ALERT_TAG, "bot_enabled"])]
    EH.process_command("createAlert", metadata=_metadata())
    query = soar.calls_to(C.PLAYBOOKS_QUERY_API)[0]["body"]
    assert query["logic"] == "AND"
    assert {"field": "recordTags", "value": ["bot_enabled", CONFIG.CREATE_ALERT_TAG],
            "operator": "in"} in [{k: v for k, v in f.items() if k != "type"} for f in query["filters"]]
    assert {"field": "isActive", "value": "True", "operator": "eq"} in \
        [{k: v for k, v in f.items() if k != "type"} for f in query["filters"]]


def test_create_indicator_carries_the_typed_value_into_metadata(soar):
    soar.workflows = [_playbook("Create indicator", [CONFIG.CREATE_INDICATOR_TAG, "bot_enabled"])]
    metadata = _metadata()
    assert EH.process_command("createIndicator 198.51.100.7", metadata=metadata) == C.MSG_CMD_ACK
    assert metadata["indicator"] == "198.51.100.7"


def test_create_indicator_without_a_value_does_not_add_one(soar):
    soar.workflows = [_playbook("Create indicator", [CONFIG.CREATE_INDICATOR_TAG, "bot_enabled"])]
    metadata = _metadata()
    EH.process_command("createIndicator", metadata=metadata)
    assert "indicator" not in metadata


def test_enrich_ip_carries_the_address_into_metadata(soar):
    soar.workflows = [_playbook("Enrich IP", [CONFIG.ENRICH_PLAYBOOK_TAG, "bot_enabled"])]
    metadata = _metadata()
    assert EH.process_command("enrichIP 192.0.2.10", metadata=metadata) == C.MSG_CMD_ACK
    assert metadata["enrich_ip_input"] == "192.0.2.10"


def test_invoke_playbook_uses_the_given_tag(soar):
    soar.workflows = [_playbook("Custom", ["my_tag", "bot_enabled"], uuid="pb-custom")]
    assert EH.process_command("invokePlaybook my_tag", metadata=_metadata()) == C.MSG_CMD_ACK
    assert soar.calls_to("/api/triggers/1/notrigger/pb-custom")


def test_invoke_playbook_without_a_tag_is_refused(soar):
    assert EH.process_command("invokePlaybook", metadata=_metadata()) == "Tag should not be empty or null."
    assert soar.calls == []


def test_missing_playbook_for_a_tag_says_so(soar):
    assert EH.process_command("invokePlaybook nothing_here", metadata=_metadata()) == \
        C.MSG_BOT_PLAYBOOK_NOT_FOUND.format("nothing_here")
    assert soar.calls_to("notrigger") == []


def test_playbook_must_carry_every_requested_tag(soar):
    # The query may return a playbook with only one of the two tags; it must not be picked.
    soar.workflows = [_playbook("Half", ["my_tag"], uuid="pb-half")]
    assert EH.process_command("invokePlaybook my_tag", metadata=_metadata()) == \
        C.MSG_BOT_PLAYBOOK_NOT_FOUND.format("my_tag")


def test_trigger_failure_is_reported_as_a_playbook_failure(soar):
    soar.workflows = [_playbook("Create alert", [CONFIG.CREATE_ALERT_TAG, "bot_enabled"])]
    soar.trigger_response = {}  # no task_id: the trigger reply is malformed
    assert EH.process_command("createAlert", metadata=_metadata()) == C.MSG_PLAYBOOK_FAILURE


def test_fortisoar_unreachable_on_the_playbook_query_reports_not_found(soar, monkeypatch):
    monkeypatch.setattr(EH, "make_rest_call", lambda *a, **k: {"totalItems": 0})
    assert EH.process_command("createAlert", metadata=_metadata()) == \
        C.MSG_BOT_PLAYBOOK_NOT_FOUND.format(CONFIG.CREATE_ALERT_TAG)


# ---------------------------------------------------------------------------
# availableCommands
# ---------------------------------------------------------------------------

def test_available_commands_lists_tags_except_the_well_known_ones(soar):
    soar.workflows = [
        _playbook("Ask", ["ask_one", "bot_enabled"], uuid="p1"),
        _playbook("Alert", [CONFIG.CREATE_ALERT_TAG, "bot_enabled"], uuid="p2"),
        _playbook("Report", ["report_now", "bot_enabled"], uuid="p3"),
    ]
    out = EH.process_command("availableCommands", metadata=_metadata())
    assert out.startswith("**Available Bot Commands**")
    assert "InvokePlaybook ask_one" in out and "InvokePlaybook report_now" in out
    assert CONFIG.CREATE_ALERT_TAG not in out


def test_available_commands_with_no_bot_playbooks_says_none_are_available(soar):
    assert EH.process_command("availableCommands", metadata=_metadata()) == C.MSG_COMMANDS_NOT_AVAILABLE


def test_available_commands_when_only_well_known_playbooks_exist(soar):
    soar.workflows = [_playbook("Alert", [CONFIG.CREATE_ALERT_TAG, "bot_enabled"])]
    assert EH.process_command("availableCommands", metadata=_metadata()) == C.MSG_COMMANDS_NOT_AVAILABLE


# ---------------------------------------------------------------------------
# Playbook lookup helpers
# ---------------------------------------------------------------------------

def test_tags_without_a_command_are_the_union_minus_bot_enabled(soar):
    soar.workflows = [
        _playbook("A", ["bot_enabled", "t1", "t2"], uuid="a"),
        _playbook("B", ["bot_enabled", "t2"], uuid="b"),
    ]
    assert sorted(EH.get_bot_enabled_playbooks()) == ["t1", "t2"]


def test_no_bot_playbooks_gives_none(soar):
    assert EH.get_bot_enabled_playbooks("nope") is None


def test_identify_playbook_returns_the_first_playbook_with_all_tags():
    workflows = [{"recordTags": ["a"]}, {"recordTags": ["a", "b"], "name": "ab"}]
    assert EH.identify_playbook_containing_required_tags(workflows, ["a", "b"], command="x") == \
        {"recordTags": ["a", "b"], "name": "ab"}
    assert EH.identify_playbook_containing_required_tags(workflows, ["c"], command="x") is None


def test_trigger_bot_playbook_posts_env_and_runtime_tags(soar):
    playbook = _playbook("P", ["bot_enabled"], uuid="pb-9", parameters=("x",))
    task = EH.trigger_bot_playbook(playbook, metadata={"k": "v"})
    assert task == "task-1"
    body = soar.calls[-1]["body"]
    assert body["env"] == {"x": "v", "bot_context": {"k": "v"}}
    assert body["runtime_tags"] == ["bot_command"]


# ---------------------------------------------------------------------------
# make_rest_call: transport failures become a "no playbooks" reply, not a crash
# ---------------------------------------------------------------------------

def test_timeout_from_fortisoar_is_an_empty_reply(monkeypatch):
    def boom(*_a, **_k):
        raise requests.exceptions.Timeout("slow")
    monkeypatch.setattr(EH, "make_request", boom)
    assert EH.make_rest_call("POST", C.PLAYBOOKS_QUERY_API, {}) == {"totalItems": 0}


def test_request_error_from_fortisoar_is_an_empty_reply(monkeypatch):
    def boom(*_a, **_k):
        raise requests.exceptions.ConnectionError("refused")
    monkeypatch.setattr(EH, "make_request", boom)
    assert EH.make_rest_call("POST", C.PLAYBOOKS_QUERY_API, {}) == {"totalItems": 0}


def test_successful_reply_is_passed_through(soar):
    soar.workflows = [_playbook("A", ["bot_enabled"])]
    assert "hydra:member" in EH.make_rest_call("POST", C.PLAYBOOKS_QUERY_API, {})


# ---------------------------------------------------------------------------
# Resume: card submit -> playbook resume payload
# ---------------------------------------------------------------------------

def _card(**values):
    base = {"action_id": "wf-1_in-2_st-3", "value": "/api/3/workflow_steps/approve"}
    base.update(values)
    return {"card_values": base}


def test_resume_posts_the_input_to_the_workflow_named_in_the_action_id(soar):
    out = EH.resume_playbook(_card(reason="Confirmed"))
    assert out == "Input submitted successfully"
    call = soar.calls_to("/api/wf/api/workflows/wf-1/wfinput_resume/")[0]
    assert call["method"] == "POST"
    assert call["body"] == {"input": {"reason": "Confirmed"}, "step_id": "st-3", "manual_input_id": "in-2",
                            "step_iri": "/api/3/workflow_steps/approve"}


def test_resume_drops_the_routing_keys_from_the_input(soar):
    payload = _card(reason="x")["card_values"]
    assert "value" in payload and "action_id" in payload
    EH.resume_playbook({"card_values": payload})
    assert "value" not in payload and "action_id" not in payload
    assert payload["reason"] == "x"


def test_resume_passes_responder_identity_through_to_the_input(soar):
    EH.resume_playbook(_card(responder_aad_object_id="00000000-0000-0000-0000-00000000000b",
                             responder_display_name="Example Approver"))
    body = soar.calls_to("wfinput_resume")[0]["body"]
    assert body["input"]["responder_aad_object_id"] == "00000000-0000-0000-0000-00000000000b"
    assert body["input"]["responder_display_name"] == "Example Approver"


def test_resume_already_submitted_or_terminated_is_reported(soar):
    soar.resume_response = {"totalItems": 0}
    assert EH.resume_playbook(_card(reason="late")) == C.PLAYBOOK_RESUME_ERROR_MESSAGE


def test_resume_transport_failure_is_reported_as_already_submitted(monkeypatch):
    def boom(*_a, **_k):
        raise requests.exceptions.Timeout("slow")
    monkeypatch.setattr(EH, "make_request", boom)
    assert EH.resume_playbook(_card(reason="x")) == C.PLAYBOOK_RESUME_ERROR_MESSAGE


def test_resume_with_a_malformed_action_id_is_a_failure_not_a_resume(soar):
    with pytest.raises(ValueError):
        EH.resume_playbook({"card_values": {"action_id": "wf1_in2", "value": "/s"}})
    assert soar.calls == []


def test_datetime_pair_becomes_one_epoch_value(soar):
    EH.resume_playbook(_card(review_at__fsr_date="2026-12-02", review_at__fsr_time="09:30"))
    body = soar.calls_to("wfinput_resume")[0]["body"]
    assert body["input"]["review_at"] == datetime(2026, 12, 2, 9, 30).timestamp()
    assert "review_at__fsr_date" not in body["input"]
    assert "review_at__fsr_time" not in body["input"]


def test_date_without_time_becomes_midnight(soar):
    EH.resume_playbook(_card(due__fsr_date="2026-12-01"))
    assert soar.calls_to("wfinput_resume")[0]["body"]["input"]["due"] == datetime(2026, 12, 1).timestamp()


def test_date_with_an_unset_time_falls_back_to_midnight(soar):
    EH.resume_playbook(_card(due__fsr_date="2026-12-01", due__fsr_time=""))
    assert soar.calls_to("wfinput_resume")[0]["body"]["input"]["due"] == datetime(2026, 12, 1).timestamp()


def test_optional_date_left_empty_resumes_with_null(soar):
    # An optional Date that the reviewer leaves blank arrives as "" and must not break the resume.
    out = EH.resume_playbook(_card(reason="ok", due__fsr_date="", due__fsr_time=""))
    assert out == "Input submitted successfully"
    assert soar.calls_to("wfinput_resume")[0]["body"]["input"] == {"reason": "ok", "due": None}


def test_malformed_date_is_refused_before_the_resume(soar):
    with pytest.raises(ValueError):
        EH.resume_playbook(_card(due__fsr_date="next tuesday"))
    assert soar.calls_to("wfinput_resume") == []


def test_extract_datetime_leaves_plain_fields_alone():
    card = {"reason": "x", "count": "3"}
    assert EH.extract_datetime_and_convert_into_epoch(card) == {"reason": "x", "count": "3"}


def test_command_path_turns_a_card_submit_into_a_resume(soar):
    out = EH.process_command("resume_playbook", metadata=_card(reason="via command"))
    assert out == "Input submitted successfully"
    assert soar.calls_to("wfinput_resume")
