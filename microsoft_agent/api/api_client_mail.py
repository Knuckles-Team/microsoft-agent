from typing import Any

from scion_sdk.mcp.destructive import destructive_operation

from microsoft_agent.api._graph_models import (
    chat_message_from_dict,
    graph_model_from_dict,
)
from microsoft_agent.api._graph_requests import request_configuration
from microsoft_agent.api.api_client_base import MicrosoftGraphApiBase
from microsoft_agent.tool_effects import http_verb


class MicrosoftGraphApiMail(MicrosoftGraphApiBase):
    async def list_mail_messages(self, params: dict | None = None) -> dict[str, Any]:
        """List mail messages."""

        request_config = request_configuration(self.client.me.messages, params)

        try:
            native_response = await self.client.me.messages.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_mail_folders(self, params: dict | None = None) -> dict[str, Any]:
        """List mail folders."""

        request_config = request_configuration(self.client.me.mail_folders, params)
        try:
            native_response = await self.client.me.mail_folders.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_mail_folder_messages(
        self, mailFolder_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List messages in a specific folder."""

        request_config = request_configuration(
            self.client.me.mail_folders.by_mail_folder_id(mailFolder_id).messages,
            params,
        )
        try:
            native_response = await self.client.me.mail_folders.by_mail_folder_id(
                mailFolder_id
            ).messages.get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_mail_message(
        self, message_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific message."""

        request_config = request_configuration(
            self.client.me.messages.by_message_id(message_id), params
        )
        try:
            native_response = await self.client.me.messages.by_message_id(
                message_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def send_mail(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Send mail."""
        from msgraph.generated.models.message import Message
        from msgraph.generated.users.item.send_mail.send_mail_post_request_body import (
            SendMailPostRequestBody,
        )

        request_config = request_configuration(
            self.client.me.send_mail, params, "Post", native=False
        )
        try:
            request_body = SendMailPostRequestBody()
            request_body.message = graph_model_from_dict(
                data.get("message", {}), Message
            )
            request_body.save_to_sent_items = data.get("saveToSentItems", True)

            await self.client.me.send_mail.post(
                request_body, request_configuration=request_config
            )
            return {"status": "success"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_draft_email(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create draft email."""
        from msgraph.generated.models.message import Message

        request_config = request_configuration(self.client.me.messages, params, "Post")
        try:
            message = graph_model_from_dict(data, Message)

            native_response = await self.client.me.messages.post(
                message, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_mail_message(
        self, message_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete a message."""
        request_config = request_configuration(
            self.client.me.messages.by_message_id(message_id),
            params,
            "Delete",
            native=False,
        )
        try:
            await self.client.me.messages.by_message_id(message_id).delete(
                request_configuration=request_config
            )
            return {"status": "success"}
        except Exception:
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def move_mail_message(
        self, message_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Move a message to a folder."""
        from msgraph.generated.users.item.messages.item.move.move_post_request_body import (
            MovePostRequestBody,
        )

        request_config = request_configuration(
            self.client.me.messages.by_message_id(message_id).move, params, "Post"
        )
        try:
            request_body = graph_model_from_dict(data, MovePostRequestBody)

            native_response = await self.client.me.messages.by_message_id(
                message_id
            ).move.post(request_body, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_mail_message(
        self, message_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update a message."""
        from msgraph.generated.models.message import Message

        message = graph_model_from_dict(data, Message)

        request_config = request_configuration(
            self.client.me.messages.by_message_id(message_id), params, "Patch"
        )

        try:
            native_response = await self.client.me.messages.by_message_id(
                message_id
            ).patch(message, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception:
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def add_mail_attachment(
        self, message_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Add attachment to message."""
        import base64

        from msgraph.generated.models.file_attachment import FileAttachment

        request_config = request_configuration(
            self.client.me.messages.by_message_id(message_id).attachments,
            params,
            "Post",
        )
        try:
            attachment = FileAttachment()
            attachment.name = data.get("name")
            attachment.content_type = data.get("contentType")

            content_bytes = data.get("contentBytes")
            if content_bytes:
                attachment.content_bytes = base64.b64decode(content_bytes)

            native_response = await self.client.me.messages.by_message_id(
                message_id
            ).attachments.post(attachment, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_mail_attachments(
        self, message_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List attachments."""

        request_config = request_configuration(
            self.client.me.messages.by_message_id(message_id).attachments, params
        )
        try:
            native_response = await self.client.me.messages.by_message_id(
                message_id
            ).attachments.get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_mail_attachment(
        self, message_id: str, attachment_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get attachment."""

        request_config = request_configuration(
            self.client.me.messages.by_message_id(
                message_id
            ).attachments.by_attachment_id(attachment_id),
            params,
        )
        try:
            native_response = (
                await self.client.me.messages.by_message_id(message_id)
                .attachments.by_attachment_id(attachment_id)
                .get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_mail_attachment(
        self, message_id: str, attachment_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete attachment."""
        request_config = request_configuration(
            self.client.me.messages.by_message_id(
                message_id
            ).attachments.by_attachment_id(attachment_id),
            params,
            "Delete",
            native=False,
        )
        try:
            await (
                self.client.me.messages.by_message_id(message_id)
                .attachments.by_attachment_id(attachment_id)
                .delete(request_configuration=request_config)
            )
            return {"status": "success"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_shared_mailbox_messages(
        self, user_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List messages in a shared mailbox."""

        request_config = request_configuration(
            self.client.users.by_user_id(user_id).messages, params
        )
        try:
            native_response = await self.client.users.by_user_id(user_id).messages.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_shared_mailbox_folder_messages(
        self, user_id: str, mailFolder_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List messages in a shared mailbox folder."""

        request_config = request_configuration(
            self.client.users.by_user_id(user_id)
            .mail_folders.by_mail_folder_id(mailFolder_id)
            .messages,
            params,
        )
        try:
            native_response = (
                await self.client.users.by_user_id(user_id)
                .mail_folders.by_mail_folder_id(mailFolder_id)
                .messages.get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_shared_mailbox_message(
        self, user_id: str, message_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a message from a shared mailbox."""

        request_config = request_configuration(
            self.client.users.by_user_id(user_id).messages.by_message_id(message_id),
            params,
        )
        try:
            native_response = (
                await self.client.users.by_user_id(user_id)
                .messages.by_message_id(message_id)
                .get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def send_shared_mailbox_mail(
        self, user_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Send mail from a shared mailbox."""
        from msgraph.generated.models.message import Message
        from msgraph.generated.users.item.send_mail.send_mail_post_request_body import (
            SendMailPostRequestBody,
        )

        request_config = request_configuration(
            self.client.users.by_user_id(user_id).send_mail,
            params,
            "Post",
            native=False,
        )
        try:
            request_body = SendMailPostRequestBody()
            request_body.message = graph_model_from_dict(
                data.get("message", {}), Message
            )
            request_body.save_to_sent_items = data.get("saveToSentItems", True)

            await self.client.users.by_user_id(user_id).send_mail.post(
                request_body, request_configuration=request_config
            )

            return {"status": "success"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_chat_messages(
        self, chat_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List chat messages."""

        request_config = request_configuration(
            self.client.chats.by_chat_id(chat_id).messages, params
        )
        try:
            native_response = await self.client.chats.by_chat_id(chat_id).messages.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_chat_message(
        self, chat_id: str, chatMessage_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get chat message."""

        request_config = request_configuration(
            self.client.chats.by_chat_id(chat_id).messages.by_chat_message_id(
                chatMessage_id
            ),
            params,
        )
        try:
            native_response = (
                await self.client.chats.by_chat_id(chat_id)
                .messages.by_chat_message_id(chatMessage_id)
                .get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def send_chat_message(
        self, chat_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Send chat message."""

        try:
            message = chat_message_from_dict(data)
        except ValueError as exc:
            return {"error": str(exc)}

        request_config = request_configuration(
            self.client.chats.by_chat_id(chat_id).messages, params, "Post"
        )
        try:
            native_response = await self.client.chats.by_chat_id(chat_id).messages.post(
                message, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_channel_messages(
        self, team_id: str, channel_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List channel messages."""

        request_config = request_configuration(
            self.client.teams.by_team_id(team_id)
            .channels.by_channel_id(channel_id)
            .messages,
            params,
        )
        try:
            native_response = (
                await self.client.teams.by_team_id(team_id)
                .channels.by_channel_id(channel_id)
                .messages.get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_channel_message(
        self,
        team_id: str,
        channel_id: str,
        chatMessage_id: str,
        params: dict | None = None,
    ) -> dict[str, Any]:
        """Get channel message."""

        request_config = request_configuration(
            self.client.teams.by_team_id(team_id)
            .channels.by_channel_id(channel_id)
            .messages.by_chat_message_id(chatMessage_id),
            params,
        )
        try:
            native_response = (
                await self.client.teams.by_team_id(team_id)
                .channels.by_channel_id(channel_id)
                .messages.by_chat_message_id(chatMessage_id)
                .get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def send_channel_message(
        self,
        team_id: str,
        channel_id: str,
        data: dict[str, Any],
        params: dict | None = None,
    ) -> dict[str, Any]:
        """Send channel message."""

        try:
            message = chat_message_from_dict(data)
        except ValueError as exc:
            return {"error": str(exc)}

        request_config = request_configuration(
            self.client.teams.by_team_id(team_id)
            .channels.by_channel_id(channel_id)
            .messages,
            params,
            "Post",
        )
        try:
            native_response = (
                await self.client.teams.by_team_id(team_id)
                .channels.by_channel_id(channel_id)
                .messages.post(message, request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_chat_message_replies(
        self, chat_id: str, chatMessage_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List chat message replies."""

        request_config = request_configuration(
            self.client.chats.by_chat_id(chat_id)
            .messages.by_chat_message_id(chatMessage_id)
            .replies,
            params,
        )
        try:
            native_response = (
                await self.client.chats.by_chat_id(chat_id)
                .messages.by_chat_message_id(chatMessage_id)
                .replies.get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def reply_to_chat_message(
        self,
        chat_id: str,
        chatMessage_id: str,
        data: dict[str, Any],
        params: dict | None = None,
    ) -> dict[str, Any]:
        """Reply to a chat message."""

        try:
            message = chat_message_from_dict(data)
        except ValueError as exc:
            return {"error": str(exc)}

        request_config = request_configuration(
            self.client.chats.by_chat_id(chat_id)
            .messages.by_chat_message_id(chatMessage_id)
            .replies,
            params,
            "Post",
        )
        try:
            native_response = (
                await self.client.chats.by_chat_id(chat_id)
                .messages.by_chat_message_id(chatMessage_id)
                .replies.post(message, request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_service_update_messages(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List service update messages."""

        request_config = request_configuration(
            self.client.admin.service_announcement.messages, params
        )
        try:
            native_response = await self.client.admin.service_announcement.messages.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @destructive_operation
    async def get_service_update_message(
        self, message_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific service update message."""

        request_config = request_configuration(
            self.client.admin.service_announcement.messages.by_service_update_message_id(
                message_id
            ),
            params,
        )
        try:
            native_response = await self.client.admin.service_announcement.messages.by_service_update_message_id(
                message_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_email_activity_report(
        self, period: str = "D7", params: dict | None = None
    ) -> dict[str, Any]:
        """Get email activity user detail report."""

        request_config = request_configuration(
            self.client.reports.get_email_activity_user_detail_with_period(period),
            params,
        )
        try:
            native_response = (
                await self.client.reports.get_email_activity_user_detail_with_period(
                    period
                ).get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return {"content": native_response.text}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_mailbox_usage_report(
        self, period: str = "D7", params: dict | None = None
    ) -> dict[str, Any]:
        """Get mailbox usage detail report."""

        request_config = request_configuration(
            self.client.reports.get_mailbox_usage_detail_with_period(period), params
        )
        try:
            native_response = (
                await self.client.reports.get_mailbox_usage_detail_with_period(
                    period
                ).get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return {"content": native_response.text}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_channel_message_replies(
        self,
        team_id: str,
        channel_id: str,
        chatMessage_id: str,
        params: dict | None = None,
    ) -> dict[str, Any]:
        """List replies to a Teams channel message."""

        replies = (
            self.client.teams.by_team_id(team_id)
            .channels.by_channel_id(channel_id)
            .messages.by_chat_message_id(chatMessage_id)
            .replies
        )
        request_config = request_configuration(replies, params)
        try:
            native_response = await replies.get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def reply_to_channel_message(
        self,
        team_id: str,
        channel_id: str,
        chatMessage_id: str,
        data: dict[str, Any],
        params: dict | None = None,
    ) -> dict[str, Any]:
        """Reply to a Teams channel message."""

        try:
            message = chat_message_from_dict(data)
        except ValueError as exc:
            return {"error": str(exc)}

        replies = (
            self.client.teams.by_team_id(team_id)
            .channels.by_channel_id(channel_id)
            .messages.by_chat_message_id(chatMessage_id)
            .replies
        )
        request_config = request_configuration(replies, params, "Post")
        try:
            native_response = await replies.post(
                message, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}
