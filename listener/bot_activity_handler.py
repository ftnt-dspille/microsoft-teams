import asyncio
from typing import Dict

from botbuilder.core import (ActivityHandler, MessageFactory,
                             TurnContext, CardFactory)
from botbuilder.schema import (ConversationReference, Activity, ActivityTypes)
from botframework.connector import ConnectorClient
from botframework.connector.auth import MicrosoftAppCredentials
from log_helper import logger
from event_handler import process_command
from constants import MSG_INVALID_BOT_COMMAND

class BotActivityHandler(ActivityHandler):
    """
        BotActivityHandler class handle's bot related activities.

        .. remarks::
            Derive from this class to handle particular activity types.
            Yon can add pre and post processing of activities by calling the base class
            in the derived class.
        """

    def __init__(self, conversation_references: Dict[str, ConversationReference], app_id, app_pass, tenant_id):
        self.conversation_references = conversation_references
        self.user_map_ids = {}
        self.service_url = ""
        self.bot_id = ""
        self.channel_id = ""
        self.app_id = app_id
        self.app_pass = app_pass
        self.tenant_id = tenant_id

    async def on_message_activity(self, turn_context: TurnContext):
        try:
            logger.debug('invoke on_message_activity function')
            self._add_conversation_reference(turn_context.activity)
            self.store_bot_info(turn_context)
            conversation_reference = TurnContext.get_conversation_reference(turn_context.activity)
            member = conversation_reference.user
            azure_id = member.aad_object_id
            user_bot_id = member.id
            self.user_map_ids[azure_id] = user_bot_id

            teams_metadata = {
                "service_url": self.service_url,
                "conversation_id": conversation_reference.conversation.id,
                "source": 'Microsoft Teams'
            }
            delete_adaptive_card = False
            if turn_context.activity.text:
                command = str(turn_context.activity.text).strip()
            elif turn_context.activity.value:
                command = "resume_playbook"
                teams_metadata.update({"card_values": turn_context.activity.value})
                # Carry the submitter's identity into the resume payload. The
                # Bot Framework hands us the clicker on every card-submit
                # activity (conversation_reference.user == activity.from);
                # upstream builds the resume payload from the card data only,
                # so FortiSOAR records the resume against the integrations
                # service principal and nothing in the playbook can tell who
                # answered. These keys ride the card data (activity.value)
                # into wfinput_resume's `input`, which stores keys beyond the
                # step's inputVariables verbatim into
                # vars.steps.<step>.input (verified on 8.0.1).
                if member is not None:
                    aad_id = getattr(member, "aad_object_id", None)
                    if aad_id:
                        teams_metadata["card_values"]["responder_aad_object_id"] = aad_id
                    display_name = getattr(member, "name", None)
                    if display_name:
                        teams_metadata["card_values"]["responder_display_name"] = display_name
                delete_adaptive_card = True
            else:
                await turn_context.send_activity(MessageFactory.text(MSG_INVALID_BOT_COMMAND))
                command = 'help'
                # Send an invalid command error message and wait for a help command response.
                # asyncio.sleep: a blocking sleep would stall the listener's event loop for every chat.
                await asyncio.sleep(2)
            logger.debug("Bot command: " + command)

            response = str(process_command(command, metadata=teams_metadata))
            if delete_adaptive_card:
                logger.debug("Removing adaptive card. Activity Id: " + turn_context.activity.reply_to_id)
                await turn_context.delete_activity(turn_context.activity.reply_to_id)
            return await turn_context.send_activity(MessageFactory.text(response))
        except Exception as err:
            logger.exception("Error in on_message_activity: {}".format(err))

    def send_visitor_notification(self, conversation_id, req_payload, app_id, app_pass, service_url):
        try:
            credentials = MicrosoftAppCredentials(app_id, app_pass)
            connector = ConnectorClient(credentials, base_url=service_url)
            adaptive_card_schema = req_payload.get('adaptive_card_schema')
            message = req_payload.get('message')
            card_message = None
            if adaptive_card_schema:
                card_message = Activity(
                    text="",
                    type=ActivityTypes.message,
                    attachments=[CardFactory.adaptive_card(adaptive_card_schema)]
                )
            if message:
                card_message = Activity(
                    text=req_payload.get("message"),
                    type="message"
                )
            if card_message is None:
                logger.error('send_visitor_notification: no adaptive_card_schema or message to send')
                return None
            connector.conversations.send_to_conversation(conversation_id, card_message)
            logger.debug("Message/Adaptive Card send successfully")
            return "ok"
        except Exception as err:
            logger.exception('Error in send_visitor_notification: {}'.format(err))

    def store_bot_info(self, turn_context: TurnContext):
        try:
            conversation_reference = TurnContext.get_conversation_reference(turn_context.activity)
            bot = conversation_reference.bot
            self.bot_id = bot.id
            self.channel_id = turn_context.activity.channel_id
            self.service_url = turn_context.activity.service_url
            logger.debug('conversational reference details successfully stored')
        except Exception as err:
            logger.error('error in store_bot_info: {}'.format(err))

    def _add_conversation_reference(self, activity: Activity):
        try:
            """
            This populates the shared Dictionary that holds conversation references. In this sample,
            this dictionary is used to send a message to members when /api/notify is hit.
            :param activity:
            :return:
            """
            conversation_reference = TurnContext.get_conversation_reference(activity)
            self.conversation_references[
                conversation_reference.user.id
            ] = conversation_reference
        except Exception as err:
            logger.error('Error in _add_conversation_reference: {}'.format(err))
