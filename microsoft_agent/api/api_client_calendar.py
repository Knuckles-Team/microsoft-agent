from typing import Any

from microsoft_agent.api._graph_models import (
    graph_model_from_dict,
)
from microsoft_agent.api._graph_requests import request_configuration
from microsoft_agent.api.api_client_base import MicrosoftGraphApiBase
from microsoft_agent.tool_effects import http_verb


class MicrosoftGraphApiCalendar(MicrosoftGraphApiBase):
    async def list_calendar_events(
        self, params: dict | None = None, timezone: str | None = None
    ) -> dict[str, Any]:
        """List calendar events."""

        request_config = request_configuration(self.client.me.events, params)
        try:
            if timezone:
                request_config.headers.add("Prefer", f'outlook.timezone="{timezone}"')

            native_response = await self.client.me.events.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_calendar_event(
        self,
        event_id: str,
        params: dict | None = None,
        timezone: str | None = None,
    ) -> dict[str, Any]:
        """Get calendar event."""

        request_config = request_configuration(
            self.client.me.events.by_event_id(event_id), params
        )
        try:
            if timezone:
                request_config.headers.add("Prefer", f'outlook.timezone="{timezone}"')

            native_response = await self.client.me.events.by_event_id(event_id).get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_calendar_event(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create calendar event."""
        from msgraph.generated.models.event import Event

        request_config = request_configuration(self.client.me.events, params, "Post")
        try:
            event = graph_model_from_dict(data, Event)

            native_response = await self.client.me.events.post(
                event, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_calendar_event(
        self, event_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update calendar event."""
        from msgraph.generated.models.event import Event

        request_config = request_configuration(
            self.client.me.events.by_event_id(event_id), params, "Patch"
        )
        try:
            event = graph_model_from_dict(data, Event)

            native_response = await self.client.me.events.by_event_id(event_id).patch(
                event, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_calendar_event(
        self, event_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete calendar event."""
        request_config = request_configuration(
            self.client.me.events.by_event_id(event_id), params, "Delete", native=False
        )
        try:
            await self.client.me.events.by_event_id(event_id).delete(
                request_configuration=request_config
            )
            return {"status": "success"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_calendars(self, params: dict | None = None) -> dict[str, Any]:
        """List calendars."""

        request_config = request_configuration(self.client.me.calendars, params)
        try:
            native_response = await self.client.me.calendars.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_calendar_view(
        self, params: dict | None = None, timezone: str | None = None
    ) -> dict[str, Any]:
        """Get calendar view."""

        request_config = request_configuration(self.client.me.calendar_view, params)
        try:
            if timezone:
                request_config.headers.add("Prefer", f'outlook.timezone="{timezone}"')

            native_response = await self.client.me.calendar_view.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_specific_calendar_events(
        self,
        calendar_id: str,
        params: dict | None = None,
        timezone: str | None = None,
    ) -> dict[str, Any]:
        """List events for a specific calendar."""

        request_config = request_configuration(
            self.client.me.calendars.by_calendar_id(calendar_id).events, params
        )
        try:
            if timezone:
                request_config.headers.add("Prefer", f'outlook.timezone="{timezone}"')

            native_response = await self.client.me.calendars.by_calendar_id(
                calendar_id
            ).events.get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_specific_calendar_event(
        self,
        calendar_id: str,
        event_id: str,
        params: dict | None = None,
        timezone: str | None = None,
    ) -> dict[str, Any]:
        """Get specific calendar event."""

        request_config = request_configuration(
            self.client.me.calendars.by_calendar_id(calendar_id).events.by_event_id(
                event_id
            ),
            params,
        )
        try:
            if timezone:
                request_config.headers.add("Prefer", f'outlook.timezone="{timezone}"')

            native_response = (
                await self.client.me.calendars.by_calendar_id(calendar_id)
                .events.by_event_id(event_id)
                .get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_specific_calendar_event(
        self, calendar_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create specific calendar event."""
        from msgraph.generated.models.event import Event

        request_config = request_configuration(
            self.client.me.calendars.by_calendar_id(calendar_id).events, params, "Post"
        )
        try:
            event = graph_model_from_dict(data, Event)

            native_response = await self.client.me.calendars.by_calendar_id(
                calendar_id
            ).events.post(event, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_specific_calendar_event(
        self,
        calendar_id: str,
        event_id: str,
        data: dict[str, Any],
        params: dict | None = None,
    ) -> dict[str, Any]:
        """Update specific calendar event."""
        from msgraph.generated.models.event import Event

        request_config = request_configuration(
            self.client.me.calendars.by_calendar_id(calendar_id).events.by_event_id(
                event_id
            ),
            params,
            "Patch",
        )
        try:
            event = graph_model_from_dict(data, Event)

            native_response = (
                await self.client.me.calendars.by_calendar_id(calendar_id)
                .events.by_event_id(event_id)
                .patch(event, request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_specific_calendar_event(
        self, calendar_id: str, event_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete specific calendar event."""
        request_config = request_configuration(
            self.client.me.calendars.by_calendar_id(calendar_id).events.by_event_id(
                event_id
            ),
            params,
            "Delete",
            native=False,
        )
        try:
            await (
                self.client.me.calendars.by_calendar_id(calendar_id)
                .events.by_event_id(event_id)
                .delete(request_configuration=request_config)
            )
            return {"status": "success"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def find_meeting_times(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Find meeting times."""
        from msgraph.generated.users.item.find_meeting_times.find_meeting_times_post_request_body import (
            FindMeetingTimesPostRequestBody,
        )

        request_config = request_configuration(
            self.client.me.find_meeting_times, params, "Post"
        )
        try:
            request_body = graph_model_from_dict(data, FindMeetingTimesPostRequestBody)

            native_response = await self.client.me.find_meeting_times.post(
                request_body, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_outlook_contacts(self, params: dict | None = None) -> dict[str, Any]:
        """List Outlook contacts."""

        request_config = request_configuration(self.client.me.contacts, params)
        try:
            native_response = await self.client.me.contacts.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_outlook_contact(
        self, contact_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get Outlook contact."""

        request_config = request_configuration(
            self.client.me.contacts.by_contact_id(contact_id), params
        )
        try:
            native_response = await self.client.me.contacts.by_contact_id(
                contact_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_outlook_contact(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create Outlook contact."""
        from msgraph.generated.models.contact import Contact

        request_config = request_configuration(self.client.me.contacts, params, "Post")
        try:
            contact = graph_model_from_dict(data, Contact)

            native_response = await self.client.me.contacts.post(
                contact, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_outlook_contact(
        self, contact_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update Outlook contact."""
        from msgraph.generated.models.contact import Contact

        request_config = request_configuration(
            self.client.me.contacts.by_contact_id(contact_id), params, "Patch"
        )
        try:
            contact = graph_model_from_dict(data, Contact)

            native_response = await self.client.me.contacts.by_contact_id(
                contact_id
            ).patch(contact, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_outlook_contact(
        self, contact_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete Outlook contact."""
        request_config = request_configuration(
            self.client.me.contacts.by_contact_id(contact_id),
            params,
            "Delete",
            native=False,
        )
        try:
            await self.client.me.contacts.by_contact_id(contact_id).delete(
                request_configuration=request_config
            )
            return {"status": "success"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_online_meetings(self, params: dict | None = None) -> dict[str, Any]:
        """List online meetings for the current user."""

        request_config = request_configuration(self.client.me.online_meetings, params)
        try:
            native_response = await self.client.me.online_meetings.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_online_meeting(
        self, meeting_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific online meeting."""

        request_config = request_configuration(
            self.client.me.online_meetings.by_online_meeting_id(meeting_id), params
        )
        try:
            native_response = await self.client.me.online_meetings.by_online_meeting_id(
                meeting_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_online_meeting(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create a new online meeting."""
        from msgraph.generated.models.online_meeting import OnlineMeeting

        request_config = request_configuration(
            self.client.me.online_meetings, params, "Post"
        )
        try:
            meeting = graph_model_from_dict(data, OnlineMeeting)
            native_response = await self.client.me.online_meetings.post(
                meeting, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_online_meeting(
        self, meeting_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update an online meeting."""
        from msgraph.generated.models.online_meeting import OnlineMeeting

        request_config = request_configuration(
            self.client.me.online_meetings.by_online_meeting_id(meeting_id),
            params,
            "Patch",
        )
        try:
            meeting = graph_model_from_dict(data, OnlineMeeting)
            native_response = await self.client.me.online_meetings.by_online_meeting_id(
                meeting_id
            ).patch(meeting, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_online_meeting(
        self, meeting_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete an online meeting."""

        request_config = request_configuration(
            self.client.me.online_meetings.by_online_meeting_id(meeting_id),
            params,
            "Delete",
        )
        try:
            native_response = await self.client.me.online_meetings.by_online_meeting_id(
                meeting_id
            ).delete(request_configuration=request_config)
            native_response.raise_for_status()
            return {"status": "deleted"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_virtual_events(self, params: dict | None = None) -> dict[str, Any]:
        """List virtual event townhalls."""

        request_config = request_configuration(
            self.client.solutions.virtual_events.townhalls, params
        )
        try:
            native_response = await self.client.solutions.virtual_events.townhalls.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}
