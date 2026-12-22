from typing import Any

from scion_sdk.mcp.destructive import destructive_operation

from microsoft_agent.api._graph_models import (
    graph_model_from_dict,
)
from microsoft_agent.api._graph_requests import request_configuration
from microsoft_agent.api.api_client_base import MicrosoftGraphApiBase
from microsoft_agent.tool_effects import http_verb


class MicrosoftGraphApiDirectory(MicrosoftGraphApiBase):
    async def list_users(self, params: dict | None = None) -> dict[str, Any]:
        """List users."""

        request_config = request_configuration(self.client.users, params)

        try:
            native_response = await self.client.users.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_chats(self, params: dict | None = None) -> dict[str, Any]:
        """List user chats."""

        request_config = request_configuration(self.client.me.chats, params)
        try:
            native_response = await self.client.me.chats.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_chat(
        self, chat_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get chat."""

        request_config = request_configuration(
            self.client.chats.by_chat_id(chat_id), params
        )
        try:
            native_response = await self.client.chats.by_chat_id(chat_id).get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_joined_teams(self, params: dict | None = None) -> dict[str, Any]:
        """List joined teams."""

        request_config = request_configuration(self.client.me.joined_teams, params)
        try:
            native_response = await self.client.me.joined_teams.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_team(
        self, team_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get team."""

        request_config = request_configuration(
            self.client.teams.by_team_id(team_id), params
        )
        try:
            native_response = await self.client.teams.by_team_id(team_id).get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_team_channels(
        self, team_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List team channels."""

        request_config = request_configuration(
            self.client.teams.by_team_id(team_id).channels, params
        )
        try:
            native_response = await self.client.teams.by_team_id(team_id).channels.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_team_channel(
        self, team_id: str, channel_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get team channel."""

        request_config = request_configuration(
            self.client.teams.by_team_id(team_id).channels.by_channel_id(channel_id),
            params,
        )
        try:
            native_response = (
                await self.client.teams.by_team_id(team_id)
                .channels.by_channel_id(channel_id)
                .get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_team_members(
        self, team_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List team members."""

        request_config = request_configuration(
            self.client.teams.by_team_id(team_id).members, params
        )
        try:
            native_response = await self.client.teams.by_team_id(team_id).members.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_groups(self, params: dict | None = None) -> dict[str, Any]:
        """List all Microsoft 365 groups and security groups."""

        request_config = request_configuration(self.client.groups, params)
        try:
            native_response = await self.client.groups.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_group(
        self, group_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific group."""

        request_config = request_configuration(
            self.client.groups.by_group_id(group_id), params
        )
        try:
            native_response = await self.client.groups.by_group_id(group_id).get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_group(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create a new group."""
        from msgraph.generated.models.group import Group

        request_config = request_configuration(self.client.groups, params, "Post")
        try:
            group = graph_model_from_dict(
                {"mailEnabled": False, "securityEnabled": True, **data}, Group
            )
            native_response = await self.client.groups.post(
                group, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_group(
        self, group_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update a group."""
        from msgraph.generated.models.group import Group

        request_config = request_configuration(
            self.client.groups.by_group_id(group_id), params, "Patch"
        )
        try:
            group = graph_model_from_dict(data, Group)
            native_response = await self.client.groups.by_group_id(group_id).patch(
                group, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_group(
        self, group_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete a group."""

        request_config = request_configuration(
            self.client.groups.by_group_id(group_id), params, "Delete"
        )
        try:
            native_response = await self.client.groups.by_group_id(group_id).delete(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return {"status": "deleted"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_group_members(
        self, group_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List group members."""

        request_config = request_configuration(
            self.client.groups.by_group_id(group_id).members, params
        )
        try:
            native_response = await self.client.groups.by_group_id(
                group_id
            ).members.get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def add_group_member(
        self, group_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Add a member to a group."""
        from msgraph.generated.models.reference_create import ReferenceCreate

        request_config = request_configuration(
            self.client.groups.by_group_id(group_id).members.ref, params, "Post"
        )
        try:
            reference_data = {
                "@odata.id": data.get(
                    "@odata.id",
                    "https://graph.microsoft.com/v1.0/directoryObjects/"
                    f"{data.get('userId', data.get('id', ''))}",
                )
            }
            ref = graph_model_from_dict(reference_data, ReferenceCreate)
            native_response = await self.client.groups.by_group_id(
                group_id
            ).members.ref.post(ref, request_configuration=request_config)
            native_response.raise_for_status()
            return {"status": "member added"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def remove_group_member(
        self, group_id: str, member_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Remove a member from a group."""

        request_config = request_configuration(
            self.client.groups.by_group_id(group_id)
            .members.by_directory_object_id(member_id)
            .ref,
            params,
            "Delete",
        )
        try:
            native_response = (
                await self.client.groups.by_group_id(group_id)
                .members.by_directory_object_id(member_id)
                .ref.delete(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return {"status": "member removed"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_group_owners(
        self, group_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List group owners."""

        request_config = request_configuration(
            self.client.groups.by_group_id(group_id).owners, params
        )
        try:
            native_response = await self.client.groups.by_group_id(group_id).owners.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_group_conversations(
        self, group_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List group conversations."""

        request_config = request_configuration(
            self.client.groups.by_group_id(group_id).conversations, params
        )
        try:
            native_response = await self.client.groups.by_group_id(
                group_id
            ).conversations.get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_presences(self, params: dict | None = None) -> dict[str, Any]:
        """List presence information for users."""

        request_config = request_configuration(
            self.client.communications.presences, params
        )
        try:
            native_response = await self.client.communications.presences.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_presence(
        self, user_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get presence for a specific user."""

        request_config = request_configuration(
            self.client.communications.presences.by_presence_id(user_id), params
        )
        try:
            native_response = await self.client.communications.presences.by_presence_id(
                user_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_my_presence(self, params: dict | None = None) -> dict[str, Any]:
        """Get current user's presence."""

        request_config = request_configuration(self.client.me.presence, params)
        try:
            native_response = await self.client.me.presence.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_office365_active_users(
        self, period: str = "D7", params: dict | None = None
    ) -> dict[str, Any]:
        """Get Office 365 active user detail report."""

        request_config = request_configuration(
            self.client.reports.get_office365_active_user_detail_with_period(period),
            params,
        )
        try:
            native_response = (
                await self.client.reports.get_office365_active_user_detail_with_period(
                    period
                ).get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return {"content": native_response.text}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_teams_user_activity(
        self, period: str = "D7", params: dict | None = None
    ) -> dict[str, Any]:
        """Get Teams user activity detail report."""

        request_config = request_configuration(
            self.client.reports.get_teams_user_activity_user_detail_with_period(period),
            params,
        )
        try:
            native_response = await self.client.reports.get_teams_user_activity_user_detail_with_period(
                period
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return {"content": native_response.text}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_risky_users(self, params: dict | None = None) -> dict[str, Any]:
        """List risky users."""

        request_config = request_configuration(
            self.client.identity_protection.risky_users, params
        )
        try:
            native_response = await self.client.identity_protection.risky_users.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_risky_user(
        self, user_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific risky user."""

        request_config = request_configuration(
            self.client.identity_protection.risky_users.by_risky_user_id(user_id),
            params,
        )
        try:
            native_response = (
                await self.client.identity_protection.risky_users.by_risky_user_id(
                    user_id
                ).get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    @destructive_operation
    async def dismiss_risky_user(
        self, user_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Dismiss a risky user."""
        from msgraph.generated.identity_protection.risky_users.dismiss.dismiss_post_request_body import (
            DismissPostRequestBody,
        )

        request_config = request_configuration(
            self.client.identity_protection.risky_users.dismiss, params, "Post"
        )
        try:
            body = DismissPostRequestBody()
            body.user_ids = [user_id]
            native_response = (
                await self.client.identity_protection.risky_users.dismiss.post(
                    body, request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return {"status": "dismissed"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_education_users(self, params: dict | None = None) -> dict[str, Any]:
        """List education users."""

        request_config = request_configuration(self.client.education.users, params)
        try:
            native_response = await self.client.education.users.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}
