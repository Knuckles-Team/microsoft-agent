"""Closed output models for the configuration and credential-capable reads.

CONCEPT:AU-ECO.mcp.fastmcp-middleware

Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005

Every model is an allowlist: it names the fields that are served, so a new
upstream field cannot leak. The hand-written configuration tools return their
model directly. The Graph reads return lists of picked records, and
``tool_effects.align_served_effects`` serves the record model as their schema.
A failed Graph read raises :class:`GraphReadError`: an error object would not
match the served schema.
"""

from __future__ import annotations

from typing import Any
from urllib.parse import urlsplit

from pydantic import BaseModel, ConfigDict, Field, field_validator

from microsoft_agent.api._graph_errors import graph_error_facts
from microsoft_agent.intune_service import ActionCapability

__all__ = [
    "DeviceConfiguration",
    "DomainDnsRecord",
    "GraphReadError",
    "IntuneConfiguration",
    "LearningProvider",
    "PowerPlatformConfiguration",
    "Subscription",
    "WindowsCompanionConfiguration",
    "WindowsCompanionDevice",
    "pick_page",
    "pick_record",
]


class GraphReadError(RuntimeError):
    """A modelled Graph read failed; the message carries no upstream content."""

    def __init__(self, operation: str, cause: Exception) -> None:
        facts = [f"{k} {v}" for k, v in graph_error_facts(cause).items()]
        super().__init__(
            f"{operation} failed: {', '.join(facts) or type(cause).__name__}"
        )


class _GraphRecord(BaseModel):
    """One picked upstream record: the field aliases are the allowlist."""

    model_config = ConfigDict(
        extra="ignore",
        frozen=True,
        json_schema_extra={"additionalProperties": False},
    )


class LearningProvider(_GraphRecord):
    """A Viva Learning provider: what a consumer needs to identify and link it."""

    id: str
    display_name: str | None = Field(None, validation_alias="displayName")
    is_course_activity_sync_enabled: bool | None = Field(
        None, validation_alias="isCourseActivitySyncEnabled"
    )
    login_web_url: str | None = Field(None, validation_alias="loginWebUrl")


class DeviceConfiguration(_GraphRecord):
    """An Intune device configuration: kind, identity and versioning.

    The setting values stay out: a custom profile carries free-form values
    that can hold keys.
    """

    id: str
    kind: str | None = Field(None, validation_alias="@odata.type")
    display_name: str | None = Field(None, validation_alias="displayName")
    description: str | None = None
    version: int | None = None
    created_date_time: str | None = Field(None, validation_alias="createdDateTime")
    last_modified_date_time: str | None = Field(
        None, validation_alias="lastModifiedDateTime"
    )


class DomainDnsRecord(_GraphRecord):
    """A DNS record the domain owner publishes, with the value of its kind."""

    id: str
    label: str | None = None
    record_type: str | None = Field(None, validation_alias="recordType")
    supported_service: str | None = Field(None, validation_alias="supportedService")
    ttl: int | None = None
    is_optional: bool | None = Field(None, validation_alias="isOptional")
    canonical_name: str | None = Field(None, validation_alias="canonicalName")
    mail_exchange: str | None = Field(None, validation_alias="mailExchange")
    preference: int | None = None
    text: str | None = None
    name_target: str | None = Field(None, validation_alias="nameTarget")
    port: int | None = None
    priority: int | None = None
    protocol: str | None = None
    service: str | None = None
    weight: int | None = None


class Subscription(_GraphRecord):
    """A change-notification subscription without its ``clientState`` secret.

    The notification address is served as its host only: the path and query
    of a webhook address commonly carry an access key.
    """

    id: str
    resource: str | None = None
    change_type: str | None = Field(None, validation_alias="changeType")
    expiration_date_time: str | None = Field(
        None, validation_alias="expirationDateTime"
    )
    application_id: str | None = Field(None, validation_alias="applicationId")
    creator_id: str | None = Field(None, validation_alias="creatorId")
    include_resource_data: bool | None = Field(
        None, validation_alias="includeResourceData"
    )
    notification_host: str | None = Field(None, validation_alias="notificationUrl")

    @field_validator("notification_host", mode="before")
    @classmethod
    def host_only(cls, value: Any) -> str | None:
        """Keep the host of the webhook address and nothing else."""
        return urlsplit(value).hostname if isinstance(value, str) else None


def pick_record(payload: Any, model: type[_GraphRecord]) -> dict[str, Any]:
    """One Graph record reduced to ``model``."""
    return model.model_validate(payload).model_dump(mode="json")


def pick_page(payload: Any, model: type[_GraphRecord]) -> dict[str, Any]:
    """The first page of a Graph collection, each record reduced to ``model``.

    ``truncated`` says that Graph holds more records than the page. A reply
    that is not a collection is an error, never an empty page.
    """
    return {
        "value": [pick_record(item, model) for item in payload["value"]],
        "truncated": "@odata.nextLink" in payload,
    }


class PowerPlatformConfiguration(BaseModel):
    """The closed configuration view of the Power Platform integration."""

    model_config = ConfigDict(extra="forbid", frozen=True)

    configured: bool
    environment_host: str | None
    lifecycle_changes_enabled: bool
    desktop_flow_runs_enabled: bool
    desktop_flow_cancellations_enabled: bool
    named_flows: list[str]
    named_desktop_flows: list[str]


class WindowsCompanionDevice(BaseModel):
    """One configured companion device alias."""

    model_config = ConfigDict(extra="forbid", frozen=True)

    display_name: str | None
    enabled: bool
    allowed_actions: list[str]


class WindowsCompanionConfiguration(BaseModel):
    """The closed configuration view of the Windows companion integration."""

    model_config = ConfigDict(extra="forbid", frozen=True)

    configured: bool
    connection_mode: str | None
    devices: dict[str, WindowsCompanionDevice]


class IntuneConfiguration(BaseModel):
    """The closed configuration view of the Intune integration."""

    model_config = ConfigDict(extra="forbid", frozen=True)

    configured: bool
    allowed_device_count: int
    allowed_actions: list[str]
    tenant_detected_apps_enabled: bool
    capabilities: list[ActionCapability]
