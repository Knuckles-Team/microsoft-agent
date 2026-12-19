"""Closed output models for the configuration and credential-capable reads.

CONCEPT:AU-ECO.mcp.fastmcp-middleware

Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005

Every field set here is an allowlist. :func:`pick_record` copies only the
allowlisted fields out of one upstream record — never by stripping a
denylist — so a new upstream field cannot leak into a served response.

The three hand-written configuration tools return the pydantic models below
directly; FastMCP serves their closed schema (fixed fields, no
``additionalProperties``). The four Graph configuration tools serve plain
lists of picked records: the SDK serves only plain-JSON return hints as the
output schema, and FastMCP serves a list result as a closed top-level object
(one fixed ``result`` field), so the served schema is closed at the top
level while :func:`collection_values` plus the per-type pick helpers keep
every record closed at the field level.
"""

from __future__ import annotations

from collections.abc import Mapping
from typing import Any

from pydantic import BaseModel, ConfigDict

from microsoft_agent.intune_service import ActionCapability

__all__ = [
    "DEVICE_CONFIGURATION_ALLOWLIST",
    "DOMAIN_DNS_RECORD_ALLOWLIST",
    "LEARNING_PROVIDER_ALLOWLIST",
    "IntuneConfiguration",
    "PowerPlatformConfiguration",
    "WindowsCompanionConfiguration",
    "WindowsCompanionDevice",
    "collection_values",
    "pick_device_configurations",
    "pick_domain_service_configuration_records",
    "pick_learning_provider",
    "pick_learning_providers",
    "pick_record",
]


#: Viva Learning provider: the fields a consumer needs to identify and link
#: the provider. Logo and catalog collections stay out of the served surface.
#: Each allowlist maps the Graph wire field to the served model field.
LEARNING_PROVIDER_ALLOWLIST: dict[str, str] = {
    "id": "id",
    "displayName": "display_name",
    "isCourseActivitySyncEnabled": "is_course_activity_sync_enabled",
    "loginWebUrl": "login_web_url",
}

#: Device configuration (Intune): identity and versioning only.
DEVICE_CONFIGURATION_ALLOWLIST: dict[str, str] = {
    "id": "id",
    "displayName": "display_name",
    "description": "description",
    "version": "version",
    "createdDateTime": "created_date_time",
    "lastModifiedDateTime": "last_modified_date_time",
}

#: Domain service configuration DNS record: the record's routing fields.
DOMAIN_DNS_RECORD_ALLOWLIST: dict[str, str] = {
    "id": "id",
    "label": "label",
    "recordType": "record_type",
    "supportedService": "supported_service",
    "ttl": "ttl",
    "isOptional": "is_optional",
}


def pick_record(
    record: Mapping[str, Any], allowlist: Mapping[str, str]
) -> dict[str, Any]:
    """Copy only the allowlisted fields out of one upstream record."""
    return {
        model_field: record[wire_field]
        for wire_field, model_field in allowlist.items()
        if wire_field in record
    }


def collection_values(payload: Any) -> list[dict[str, Any]]:
    """The record list inside a Graph collection envelope (or a bare list)."""
    if isinstance(payload, dict):
        values = payload.get("value")
        if isinstance(values, list):
            return [item for item in values if isinstance(item, dict)]
        return []
    if isinstance(payload, list):
        return [item for item in payload if isinstance(item, dict)]
    return []


def pick_learning_providers(payload: Any) -> list[dict[str, Any]]:
    """Every provider of the list response as one closed record each."""
    return [
        pick_record(item, LEARNING_PROVIDER_ALLOWLIST)
        for item in collection_values(payload)
    ]


def pick_learning_provider(payload: Any) -> list[dict[str, Any]]:
    """The one requested provider as a single closed record.

    The served schema for a list result is FastMCP's closed top-level object
    (one fixed ``result`` field), so the single record is served as a
    one-record list.
    """
    if isinstance(payload, dict):
        return [pick_record(payload, LEARNING_PROVIDER_ALLOWLIST)]
    return []


def pick_device_configurations(payload: Any) -> list[dict[str, Any]]:
    """Every device configuration as one closed record each."""
    return [
        pick_record(item, DEVICE_CONFIGURATION_ALLOWLIST)
        for item in collection_values(payload)
    ]


def pick_domain_service_configuration_records(payload: Any) -> list[dict[str, Any]]:
    """Every DNS record of the domain as one closed record each."""
    return [
        pick_record(item, DOMAIN_DNS_RECORD_ALLOWLIST)
        for item in collection_values(payload)
    ]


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
