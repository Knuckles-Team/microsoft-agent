"""Every served tool declares its served effect; configuration reads serve closed models.

The enumeration table below is the served surface's effect declaration: every
served tool appears in it with the annotation pair it serves, and every served
write tool's Api method carries the explicit destructive declaration the
import-time loop or an explicit decorator earned. The configuration and
credential-capable reads serve closed named output models with the asserted
fixed field names, and a fake upstream payload's extra secret-like fields
(minted at run time) are dropped by the modeled tools.

Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
"""

from __future__ import annotations

import asyncio
import importlib
import inspect
import json
import pkgutil
import secrets
from datetime import UTC, datetime, timedelta
from typing import Any
from unittest.mock import AsyncMock, MagicMock, patch

import pytest
from _served import served_tools as _served_tools
from fastmcp import Client
from mcp.shared.exceptions import MCPError
from scion_sdk.connector import build_server
from scion_sdk.mcp.destructive import is_declared_destructive

from microsoft_agent.api_client import MicrosoftGraphApi
from microsoft_agent.settings import get_settings

ROW = "CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005"

TOOL_EFFECTS: dict[str, tuple[bool, bool | None]] = {
    "activate_power_automate_flow": (False, True),
    "add_powerpoint_slide_in_office": (False, True),
    "cancel_power_automate_desktop_flow_run": (False, True),
    "create_office_pairing": (False, True),
    "deactivate_power_automate_flow": (False, True),
    "delete_powerpoint_slide_in_office": (False, True),
    "generate_and_upload_powerpoint_presentation": (False, True),
    "generate_and_upload_word_document": (False, True),
    "generate_powerpoint_presentation": (False, True),
    "generate_word_document": (False, True),
    "get_document_capabilities": (True, None),
    "get_intune_configuration": (True, None),
    "get_intune_managed_device": (True, None),
    "get_office_command_result": (True, None),
    "get_power_automate_desktop_flow_outputs": (False, True),
    "get_power_automate_desktop_flow_run": (False, True),
    "get_power_automate_desktop_flow_schema": (True, None),
    "get_power_automate_flow": (True, None),
    "get_power_platform_configuration": (True, None),
    "get_windows_action_result": (True, None),
    "get_windows_companion_configuration": (True, None),
    "get_windows_device_health": (True, None),
    "get_word_selection_from_office": (True, None),
    "insert_powerpoint_text_box_in_office": (False, True),
    "list_intune_detected_apps": (True, None),
    "list_intune_managed_devices": (True, None),
    "list_microsoft_ingestion_projection": (True, None),
    "list_office_sessions": (True, None),
    "list_power_automate_desktop_flows": (True, None),
    "list_power_automate_flows": (True, None),
    "list_powerpoint_slides_in_office": (True, None),
    "login_power_platform": (False, True),
    "login_windows_companion": (False, True),
    "microsoft_add_application_password": (False, True),
    "microsoft_add_group_member": (False, True),
    "microsoft_add_mail_attachment": (False, True),
    "microsoft_create_agreement": (False, True),
    "microsoft_create_application": (False, True),
    "microsoft_create_booking_appointment": (False, True),
    "microsoft_create_calendar_event": (False, True),
    "microsoft_create_conditional_access_policy": (False, True),
    "microsoft_create_domain": (False, True),
    "microsoft_create_draft_email": (False, True),
    "microsoft_create_excel_chart": (False, True),
    "microsoft_create_external_connection": (False, True),
    "microsoft_create_file_storage_container": (False, True),
    "microsoft_create_group": (False, True),
    "microsoft_create_invitation": (False, True),
    "microsoft_create_onenote_page": (False, True),
    "microsoft_create_online_meeting": (False, True),
    "microsoft_create_outlook_contact": (False, True),
    "microsoft_create_planner_task": (False, True),
    "microsoft_create_print_document_upload_session": (False, True),
    "microsoft_create_print_job": (False, True),
    "microsoft_create_role_assignment": (False, True),
    "microsoft_create_service_principal": (False, True),
    "microsoft_create_specific_calendar_event": (False, True),
    "microsoft_create_subject_rights_request": (False, True),
    "microsoft_create_subscription": (False, True),
    "microsoft_create_todo_task": (False, True),
    "microsoft_delete_agreement": (False, True),
    "microsoft_delete_application": (False, True),
    "microsoft_delete_calendar_event": (False, True),
    "microsoft_delete_conditional_access_policy": (False, True),
    "microsoft_delete_device": (False, True),
    "microsoft_delete_domain": (False, True),
    "microsoft_delete_external_connection": (False, True),
    "microsoft_delete_group": (False, True),
    "microsoft_delete_mail_attachment": (False, True),
    "microsoft_delete_mail_message": (False, True),
    "microsoft_delete_onedrive_file": (False, True),
    "microsoft_delete_online_meeting": (False, True),
    "microsoft_delete_outlook_contact": (False, True),
    "microsoft_delete_service_principal": (False, True),
    "microsoft_delete_specific_calendar_event": (False, True),
    "microsoft_delete_subscription": (False, True),
    "microsoft_delete_todo_task": (False, True),
    "microsoft_dismiss_risky_user": (False, True),
    "microsoft_download_onedrive_file_content": (True, False),
    "microsoft_find_meeting_times": (False, True),
    "microsoft_format_excel_range": (False, True),
    "microsoft_get_access_review": (True, False),
    "microsoft_get_admin_consent_policy": (True, False),
    "microsoft_get_admin_sharepoint": (True, False),
    "microsoft_get_agreement": (True, False),
    "microsoft_get_application": (True, False),
    "microsoft_get_authorization_policy": (True, False),
    "microsoft_get_booking_business": (True, False),
    "microsoft_get_calendar_event": (True, False),
    "microsoft_get_calendar_view": (True, False),
    "microsoft_get_call_record": (True, False),
    "microsoft_get_channel_message": (True, False),
    "microsoft_get_chat": (True, False),
    "microsoft_get_chat_message": (True, False),
    "microsoft_get_conditional_access_policy": (True, False),
    "microsoft_get_delegated_admin_relationship": (True, False),
    "microsoft_get_device": (True, False),
    "microsoft_get_directory_audit": (True, False),
    "microsoft_get_directory_object": (True, False),
    "microsoft_get_directory_role": (True, False),
    "microsoft_get_domain": (True, False),
    "microsoft_get_drive_root_item": (True, False),
    "microsoft_get_education_class": (True, False),
    "microsoft_get_education_school": (True, False),
    "microsoft_get_email_activity_report": (True, False),
    "microsoft_get_excel_range": (True, False),
    "microsoft_get_excel_table": (True, False),
    "microsoft_get_excel_workbook": (True, False),
    "microsoft_get_excel_worksheet": (True, False),
    "microsoft_get_external_connection": (True, False),
    "microsoft_get_file_storage_container": (True, False),
    "microsoft_get_group": (True, False),
    "microsoft_get_learning_provider": (True, False),
    "microsoft_get_mail_attachment": (True, False),
    "microsoft_get_mail_message": (True, False),
    "microsoft_get_mailbox_usage_report": (True, False),
    "microsoft_get_managed_device": (True, False),
    "microsoft_get_me": (True, False),
    "microsoft_get_my_presence": (True, False),
    "microsoft_get_office365_active_users": (True, False),
    "microsoft_get_onedrive_usage_report": (True, False),
    "microsoft_get_onenote_page_content": (True, False),
    "microsoft_get_online_meeting": (True, False),
    "microsoft_get_org_branding": (True, False),
    "microsoft_get_organization": (True, False),
    "microsoft_get_outlook_contact": (True, False),
    "microsoft_get_place": (True, False),
    "microsoft_get_planner_plan": (True, False),
    "microsoft_get_planner_task": (True, False),
    "microsoft_get_presence": (True, False),
    "microsoft_get_printer": (True, False),
    "microsoft_get_risk_detection": (True, False),
    "microsoft_get_risky_user": (True, False),
    "microsoft_get_role_assignment": (True, False),
    "microsoft_get_role_definition": (True, False),
    "microsoft_get_security_alert": (True, False),
    "microsoft_get_security_incident": (True, False),
    "microsoft_get_sensitivity_label": (True, False),
    "microsoft_get_service_health": (True, False),
    "microsoft_get_service_health_issue": (True, False),
    "microsoft_get_service_principal": (True, False),
    "microsoft_get_service_update_message": (False, True),
    "microsoft_get_shared_mailbox_message": (True, False),
    "microsoft_get_sharepoint_activity_report": (True, False),
    "microsoft_get_sharepoint_site_by_path": (True, False),
    "microsoft_get_sharepoint_site_list_item": (True, False),
    "microsoft_get_sharepoint_sites_delta": (True, False),
    "microsoft_get_sign_in_log": (False, True),
    "microsoft_get_site": (True, False),
    "microsoft_get_site_drive_by_id": (True, False),
    "microsoft_get_site_item": (True, False),
    "microsoft_get_site_list": (True, False),
    "microsoft_get_specific_calendar_event": (True, False),
    "microsoft_get_subject_rights_request": (False, True),
    "microsoft_get_subscription": (True, False),
    "microsoft_get_team": (True, False),
    "microsoft_get_team_channel": (True, False),
    "microsoft_get_teams_user_activity": (True, False),
    "microsoft_get_threat_intelligence_host": (True, False),
    "microsoft_get_todo_task": (True, False),
    "microsoft_list_access_reviews": (True, False),
    "microsoft_list_accounts": (True, False),
    "microsoft_list_agreements": (True, False),
    "microsoft_list_applications": (True, False),
    "microsoft_list_booking_appointments": (True, False),
    "microsoft_list_booking_businesses": (True, False),
    "microsoft_list_calendar_events": (True, False),
    "microsoft_list_calendars": (True, False),
    "microsoft_list_call_records": (True, False),
    "microsoft_list_channel_message_replies": (True, False),
    "microsoft_list_channel_messages": (True, False),
    "microsoft_list_chat_message_replies": (True, False),
    "microsoft_list_chat_messages": (True, False),
    "microsoft_list_chats": (True, False),
    "microsoft_list_conditional_access_policies": (True, False),
    "microsoft_list_delegated_admin_relationships": (True, False),
    "microsoft_list_deleted_items": (True, False),
    "microsoft_list_device_compliance_policies": (True, False),
    "microsoft_list_device_configurations": (True, False),
    "microsoft_list_devices": (True, False),
    "microsoft_list_directory_audits": (True, False),
    "microsoft_list_directory_objects": (True, False),
    "microsoft_list_directory_role_templates": (True, False),
    "microsoft_list_directory_roles": (True, False),
    "microsoft_list_domain_service_configuration_records": (True, False),
    "microsoft_list_domains": (True, False),
    "microsoft_list_drives": (True, False),
    "microsoft_list_education_assignments": (True, False),
    "microsoft_list_education_classes": (True, False),
    "microsoft_list_education_schools": (True, False),
    "microsoft_list_education_users": (True, False),
    "microsoft_list_entitlement_access_packages": (True, False),
    "microsoft_list_excel_tables": (True, False),
    "microsoft_list_excel_worksheets": (True, False),
    "microsoft_list_external_connections": (True, False),
    "microsoft_list_file_storage_containers": (True, False),
    "microsoft_list_folder_files": (True, False),
    "microsoft_list_group_conversations": (True, False),
    "microsoft_list_group_drives": (True, False),
    "microsoft_list_group_members": (True, False),
    "microsoft_list_group_owners": (True, False),
    "microsoft_list_groups": (True, False),
    "microsoft_list_joined_teams": (True, False),
    "microsoft_list_learning_course_activities": (True, False),
    "microsoft_list_learning_providers": (True, False),
    "microsoft_list_lifecycle_workflows": (True, False),
    "microsoft_list_mail_attachments": (True, False),
    "microsoft_list_mail_folder_messages": (True, False),
    "microsoft_list_mail_folders": (True, False),
    "microsoft_list_mail_messages": (True, False),
    "microsoft_list_managed_devices": (True, False),
    "microsoft_list_onenote_notebook_sections": (True, False),
    "microsoft_list_onenote_notebooks": (True, False),
    "microsoft_list_onenote_section_pages": (True, False),
    "microsoft_list_online_meetings": (True, False),
    "microsoft_list_organization": (True, False),
    "microsoft_list_outlook_contacts": (True, False),
    "microsoft_list_permission_grant_policies": (True, False),
    "microsoft_list_plan_tasks": (True, False),
    "microsoft_list_planner_tasks": (True, False),
    "microsoft_list_presences": (True, False),
    "microsoft_list_print_jobs": (True, False),
    "microsoft_list_print_shares": (True, False),
    "microsoft_list_printers": (True, False),
    "microsoft_list_provisioning_logs": (True, False),
    "microsoft_list_risk_detections": (True, False),
    "microsoft_list_risky_users": (True, False),
    "microsoft_list_role_assignments": (True, False),
    "microsoft_list_role_definitions": (True, False),
    "microsoft_list_room_lists": (True, False),
    "microsoft_list_rooms": (True, False),
    "microsoft_list_secure_scores": (True, False),
    "microsoft_list_security_alerts": (True, False),
    "microsoft_list_security_incidents": (True, False),
    "microsoft_list_sensitivity_labels": (True, False),
    "microsoft_list_service_health": (True, False),
    "microsoft_list_service_health_issues": (True, False),
    "microsoft_list_service_principals": (True, False),
    "microsoft_list_service_update_messages": (True, False),
    "microsoft_list_shared_mailbox_folder_messages": (True, False),
    "microsoft_list_shared_mailbox_messages": (True, False),
    "microsoft_list_sharepoint_site_list_items": (True, False),
    "microsoft_list_sign_in_logs": (True, False),
    "microsoft_list_site_drives": (True, False),
    "microsoft_list_site_items": (True, False),
    "microsoft_list_site_lists": (True, False),
    "microsoft_list_sites": (True, False),
    "microsoft_list_specific_calendar_events": (True, False),
    "microsoft_list_subject_rights_requests": (True, False),
    "microsoft_list_subscriptions": (True, False),
    "microsoft_list_team_channels": (True, False),
    "microsoft_list_team_members": (True, False),
    "microsoft_list_threat_intelligence_hosts": (True, False),
    "microsoft_list_todo_task_lists": (True, False),
    "microsoft_list_todo_tasks": (True, False),
    "microsoft_list_token_issuance_policies": (True, False),
    "microsoft_list_token_lifetime_policies": (True, False),
    "microsoft_list_users": (True, False),
    "microsoft_list_virtual_events": (True, False),
    "microsoft_login": (False, True),
    "microsoft_logout": (False, True),
    "microsoft_move_mail_message": (False, True),
    "microsoft_remove_application_password": (False, True),
    "microsoft_remove_group_member": (False, True),
    "microsoft_reply_to_channel_message": (False, True),
    "microsoft_reply_to_chat_message": (False, True),
    "microsoft_restore_deleted_item": (False, True),
    "microsoft_retire_managed_device": (False, True),
    "microsoft_run_hunting_query": (False, True),
    "microsoft_search_query": (False, True),
    "microsoft_search_tools": (True, False),
    "microsoft_send_channel_message": (False, True),
    "microsoft_send_chat_message": (False, True),
    "microsoft_send_mail": (False, True),
    "microsoft_send_shared_mailbox_mail": (False, True),
    "microsoft_sort_excel_range": (False, True),
    "microsoft_start_print_job": (False, True),
    "microsoft_submit_print_document": (False, True),
    "microsoft_update_admin_sharepoint": (False, True),
    "microsoft_update_application": (False, True),
    "microsoft_update_calendar_event": (False, True),
    "microsoft_update_conditional_access_policy": (False, True),
    "microsoft_update_group": (False, True),
    "microsoft_update_mail_message": (False, True),
    "microsoft_update_online_meeting": (False, True),
    "microsoft_update_org_branding": (False, True),
    "microsoft_update_organization": (False, True),
    "microsoft_update_outlook_contact": (False, True),
    "microsoft_update_place": (False, True),
    "microsoft_update_planner_task": (False, True),
    "microsoft_update_planner_task_details": (False, True),
    "microsoft_update_security_alert": (False, True),
    "microsoft_update_security_incident": (False, True),
    "microsoft_update_service_principal": (False, True),
    "microsoft_update_specific_calendar_event": (False, True),
    "microsoft_update_subscription": (False, True),
    "microsoft_update_todo_task": (False, True),
    "microsoft_upload_file_content": (False, True),
    "microsoft_verify_domain": (False, True),
    "microsoft_verify_login": (False, True),
    "microsoft_wipe_managed_device": (False, True),
    "reboot_intune_device": (False, True),
    "remote_lock_intune_device": (False, True),
    "replace_word_placeholders_in_office": (False, True),
    "run_power_automate_desktop_flow": (False, True),
    "run_power_automate_flow": (False, True),
    "scan_intune_device_with_defender": (False, True),
    "shut_down_intune_device": (False, True),
    "submit_windows_action": (False, True),
    "sync_intune_device": (False, True),
    "write_word_selection_in_office": (False, True),
}

#: The configuration and credential-capable reads and the exact top-level
#: fields their closed named output models serve. The Graph list reads serve
#: a closed page of records; the record fields are listed below.
CLOSED_READ_MODELS: dict[str, frozenset[str]] = {
    "get_intune_configuration": frozenset(
        {
            "allowed_actions",
            "allowed_device_count",
            "capabilities",
            "configured",
            "tenant_detected_apps_enabled",
        }
    ),
    "get_power_platform_configuration": frozenset(
        {
            "configured",
            "desktop_flow_cancellations_enabled",
            "desktop_flow_runs_enabled",
            "environment_host",
            "lifecycle_changes_enabled",
            "named_desktop_flows",
            "named_flows",
        }
    ),
    "get_windows_companion_configuration": frozenset(
        {"configured", "connection_mode", "devices"}
    ),
    "microsoft_list_device_configurations": frozenset({"value", "truncated"}),
    "microsoft_list_domain_service_configuration_records": frozenset(
        {"value", "truncated"}
    ),
    "microsoft_list_learning_providers": frozenset({"value", "truncated"}),
    "microsoft_list_subscriptions": frozenset({"value", "truncated"}),
}

#: The record fields each Graph configuration read's allowlist pick serves.
PICKED_RECORD_FIELDS: dict[str, frozenset[str]] = {
    "microsoft_get_learning_provider": frozenset(
        {"id", "display_name", "is_course_activity_sync_enabled", "login_web_url"}
    ),
    "microsoft_list_device_configurations": frozenset(
        {
            "id",
            "kind",
            "display_name",
            "description",
            "version",
            "created_date_time",
            "last_modified_date_time",
        }
    ),
    "microsoft_list_domain_service_configuration_records": frozenset(
        {
            "id",
            "label",
            "record_type",
            "supported_service",
            "ttl",
            "is_optional",
            "canonical_name",
            "mail_exchange",
            "preference",
            "text",
            "name_target",
            "port",
            "priority",
            "protocol",
            "service",
            "weight",
        }
    ),
    "microsoft_list_learning_providers": frozenset(
        {"id", "display_name", "is_course_activity_sync_enabled", "login_web_url"}
    ),
    "microsoft_get_subscription": frozenset(
        {
            "id",
            "resource",
            "change_type",
            "expiration_date_time",
            "application_id",
            "creator_id",
            "include_resource_data",
            "notification_host",
        }
    ),
    "microsoft_list_subscriptions": frozenset(
        {
            "id",
            "resource",
            "change_type",
            "expiration_date_time",
            "application_id",
            "creator_id",
            "include_resource_data",
            "notification_host",
        }
    ),
}

FORBIDDEN_FIELD_WORDS = ("secret", "token", "password", "key", "credential")


def _api_method_tables() -> tuple[dict[str, Any], dict[str, Any]]:
    """The Api method tables the served surface resolves tools against.

    The same first-wins module scan the served surface uses: public methods
    in ``methods``, underscore methods in ``privates`` keyed without the
    underscore.
    """
    methods: dict[str, Any] = {}
    privates: dict[str, Any] = {}
    import microsoft_agent.api as api_pkg

    for module in pkgutil.iter_modules(api_pkg.__path__):
        mod = importlib.import_module(f"microsoft_agent.api.{module.name}")
        for _class_name, cls in inspect.getmembers(mod, inspect.isclass):
            if cls.__module__ != mod.__name__:
                continue
            for mname, fn in vars(cls).items():
                if not callable(fn):
                    continue
                if mname.startswith("_"):
                    privates.setdefault(mname[1:], fn)
                else:
                    methods.setdefault(mname, fn)
    return methods, privates


def _owner_for(tool: str, methods: dict[str, Any], privates: dict[str, Any]) -> Any:
    """The Api method one served tool resolves to, or ``None``."""
    meth = next((mn for mn in methods if tool.endswith("_" + mn) or tool == mn), None)
    if meth is not None:
        return methods[meth]
    pm = next((mn for mn in privates if tool.endswith("_" + mn) or tool == mn), None)
    return privates[pm] if pm is not None else None


def _served_functions() -> dict[str, Any]:
    """The function behind each served tool, by tool name."""

    server = build_server("microsoft_agent", command_args=[])[1]
    return {
        component.name: component.fn
        for key, component in server.local_provider._components.items()
        if key.startswith("tool:")
    }


def _native_response(payload: Any) -> MagicMock:
    """A fake kiota native response carrying one upstream body."""
    response = MagicMock()
    response.raise_for_status.return_value = None
    response.json.return_value = payload
    return response


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
@pytest.mark.spec(ROW)
def test_every_served_tool_declares_its_effect() -> None:
    """The enumeration table covers every served tool with its served effect."""
    served = {tool.name: tool for tool in _served_tools()}
    undeclared = sorted(set(served) - set(TOOL_EFFECTS))
    stale = sorted(set(TOOL_EFFECTS) - set(served))
    assert not undeclared, f"served tools with no declared effect: {undeclared}"
    assert not stale, f"declared tools that are not served: {stale}"
    methods, privates = _api_method_tables()
    functions = _served_functions()
    for name, tool in sorted(served.items()):
        read_only, destructive = TOOL_EFFECTS[name]
        annotations = tool.annotations
        assert annotations is not None, name
        assert (annotations.read_only_hint, annotations.destructive_hint) == (
            read_only,
            destructive,
        ), name
        if destructive is not True:
            continue
        if not name.startswith("microsoft_"):
            assert is_declared_destructive(functions[name]), name
            continue
        owner = _owner_for(name, methods, privates)
        assert owner is not None, f"{name} resolves to no Api method"
        assert is_declared_destructive(owner), f"{name} is not declared destructive"


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
@pytest.mark.spec(ROW)
def test_configuration_reads_serve_closed_named_models() -> None:
    """Every configuration read serves a closed named model with fixed fields."""
    served = {tool.name: tool for tool in _served_tools()}
    for name, expected_fields in sorted(CLOSED_READ_MODELS.items()):
        tool = served[name]
        annotations = tool.annotations
        assert annotations is not None, name
        assert annotations.read_only_hint is True, name
        schema = tool.output_schema or {}
        props = schema.get("properties") or schema.get("$defs")
        assert props, f"{name} serves no closed model: {schema}"
        assert schema.get("additionalProperties") is not True, name
        assert frozenset(schema.get("properties") or {}) == expected_fields, name
        fields = set(expected_fields)
        for definition in (schema.get("$defs") or {}).values():
            fields |= set(definition.get("properties") or {})
        for field in sorted(fields):
            assert not any(word in field for word in FORBIDDEN_FIELD_WORDS), (
                name,
                field,
            )
    # Each Graph read serves its record model as the item schema, closed too.
    for name, expected_fields in sorted(PICKED_RECORD_FIELDS.items()):
        schema = served[name].output_schema
        if name.startswith("microsoft_list_"):
            assert schema["additionalProperties"] is False, name
            (value,) = schema["properties"]["value"]["allOf"]
            record = value["items"]
        else:
            record = schema
        assert frozenset(record["properties"]) == expected_fields, name
        assert record["additionalProperties"] is False, name
    for fields in PICKED_RECORD_FIELDS.values():
        for field in sorted(fields):
            assert not any(word in field for word in FORBIDDEN_FIELD_WORDS), field


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
@pytest.mark.spec(ROW)
@pytest.mark.asyncio
async def test_modeled_tools_drop_upstream_secret_like_fields(
    mock_auth_manager,
) -> None:
    """A fake upstream payload's extra secret-like fields are dropped."""
    mock_auth_manager.get_token.return_value = "test_token"
    mock_auth_manager.get_current_account.return_value = {
        "username": "test@example.com"
    }
    minted = {
        word: secrets.token_hex(16)
        for word in ("secret", "api_key", "credential", "password", "token")
    }
    with (
        patch("microsoft_agent.api.api_client_base.GraphServiceClient"),
        patch("microsoft_agent.api.api_client_base.AuthManagerCredential"),
    ):
        api = MicrosoftGraphApi(mock_auth_manager)

        provider = {
            "id": "provider-1",
            "displayName": "Example Learning",
            "isCourseActivitySyncEnabled": True,
            "loginWebUrl": "https://learn.example.test",
            "logoSet": {"large": "https://cdn.example.test/logo.png"},
            **minted,
        }
        api.client.employee_experience.learning_providers.get = AsyncMock(
            return_value=_native_response({"value": [provider]})
        )
        api.client.employee_experience.learning_providers.by_learning_provider_id.return_value.get = AsyncMock(
            return_value=_native_response(provider)
        )
        providers = await api.list_learning_providers()
        one_provider = await api.get_learning_provider("provider-1")

        configuration = {
            "id": "config-1",
            "displayName": "Baseline configuration",
            "description": "A baseline device configuration.",
            "@odata.type": "#microsoft.graph.windows10GeneralConfiguration",
            "version": 3,
            "createdDateTime": "2026-01-01T00:00:00Z",
            "lastModifiedDateTime": "2026-01-02T00:00:00Z",
            "settingCount": 42,
            **minted,
        }
        api.client.device_management.device_configurations.get = AsyncMock(
            return_value=_native_response({"value": [configuration]})
        )
        configurations = await api.list_device_configurations()

        dns_record = {
            "id": "record-1",
            "label": "@",
            "recordType": "Txt",
            "text": "v=spf1 include:spf.example.test -all",
            "supportedService": "email",
            "ttl": 3600,
            "isOptional": False,
            "flags": "0x0000",
            **minted,
        }
        api.client.domains.by_domain_id.return_value.service_configuration_records.get = AsyncMock(
            return_value=_native_response({"value": [dns_record]})
        )
        records = await api.list_domain_service_configuration_records("example.test")

        subscription = {
            "id": "subscription-1",
            "resource": "me/messages",
            "changeType": "created",
            "clientState": minted["secret"],
            "notificationUrl": f"https://hook.example.test/in?code={minted['token']}",
            "expirationDateTime": "2026-01-02T00:00:00Z",
            **minted,
        }
        api.client.subscriptions.get = AsyncMock(
            return_value=_native_response(
                {
                    "value": [subscription],
                    "@odata.nextLink": f"https://graph.example.test/?t={minted['token']}",
                }
            )
        )
        api.client.subscriptions.by_subscription_id.return_value.get = AsyncMock(
            return_value=_native_response(subscription)
        )
        subscriptions = await api.list_subscriptions()
        one_subscription = await api.get_subscription("subscription-1")

    expected = [
        (providers, PICKED_RECORD_FIELDS["microsoft_list_learning_providers"]),
        (one_provider, PICKED_RECORD_FIELDS["microsoft_get_learning_provider"]),
        (
            configurations,
            PICKED_RECORD_FIELDS["microsoft_list_device_configurations"],
        ),
        (
            records,
            PICKED_RECORD_FIELDS["microsoft_list_domain_service_configuration_records"],
        ),
        (subscriptions, PICKED_RECORD_FIELDS["microsoft_list_subscriptions"]),
        (one_subscription, PICKED_RECORD_FIELDS["microsoft_get_subscription"]),
    ]
    for result, fields in expected:
        records_of = result["value"] if "value" in result else [result]
        assert records_of, result
        for item in records_of:
            assert set(item) == set(fields), item
        dumped = json.dumps(result)
        for value in minted.values():
            assert value not in dumped
    # The allowed fields really are picked out of the upstream body.
    assert providers["value"][0]["display_name"] == "Example Learning"
    assert one_provider["id"] == "provider-1"
    assert configurations["value"][0]["display_name"] == "Baseline configuration"
    assert records["value"][0]["text"] == "v=spf1 include:spf.example.test -all"
    assert subscriptions["value"][0]["notification_host"] == "hook.example.test"
    assert subscriptions["truncated"] is True
    assert providers["truncated"] is False


def _call(tool: str, arguments: dict[str, Any]) -> Any:
    """One call through the served connector, from a client that cannot confirm."""

    async def run() -> Any:
        server = build_server("microsoft_agent", command_args=[])[1]
        async with Client(server) as caller:
            return await caller.call_tool(tool, arguments, raise_on_error=False)

    return asyncio.run(run())


def _evidence(action: str) -> dict[str, Any]:
    now = datetime.now(UTC)
    return {
        "confirmation_id": _ID,
        "device_id": _ID,
        "action": action,
        "approved": True,
        "confirmed_by": "operator",
        "reason": "requested in a test",
        "confirmed_at": now.isoformat(),
        "expires_at": (now + timedelta(minutes=5)).isoformat(),
        "idempotency_key": _ID,
        "correlation_id": _ID,
    }


_ID = "00000000-0000-4000-8000-000000000000"
#: The tools that change a device or an open document, or return free-form
#: values, each with a complete valid call that carries no confirmation.
UNCONFIRMED_CALLS: dict[str, dict[str, Any]] = {
    "generate_powerpoint_presentation": {
        "request": {"artifact": {"delivery": "file", "output_path": "deck.pptx"}}
    },
    "generate_word_document": {
        "request": {"artifact": {"delivery": "file", "output_path": "note.docx"}}
    },
    "get_power_automate_desktop_flow_outputs": {"flow_session_id": _ID},
    "insert_powerpoint_text_box_in_office": {
        "session_id": _ID,
        "slide_number": 1,
        "text": "text",
        "left": 0,
        "top": 0,
        "width": 10,
        "height": 10,
    },
    "remote_lock_intune_device": {
        "device_id": _ID,
        "confirmation": _evidence("remoteLock"),
    },
    "replace_word_placeholders_in_office": {
        "session_id": _ID,
        "placeholder": "name",
        "replacement": "value",
    },
    "scan_intune_device_with_defender": {
        "device_id": _ID,
        "quick_scan": True,
        "confirmation": _evidence("windowsDefenderScan"),
    },
}


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
@pytest.mark.spec(ROW)
@pytest.mark.parametrize("tool", sorted(UNCONFIRMED_CALLS))
def test_an_unconfirmed_write_changes_nothing(tool, monkeypatch) -> None:
    """Without a confirmation the call is refused before any backend is reached."""
    reached: list[str] = []
    for backend in ("_document_service", "_power_platform_client", "_intune_service"):
        monkeypatch.setattr(
            f"microsoft_agent.integration_tools.{backend}",
            lambda backend=backend: reached.append(backend),
        )

    async def dispatch(*_args: Any, **_kwargs: Any) -> dict[str, Any]:
        reached.append("office")
        return {}

    monkeypatch.setattr("microsoft_agent.office_bridge._dispatch_and_wait", dispatch)
    monkeypatch.setenv("MICROSOFT_ALLOW_WRITES", "true")
    get_settings.cache_clear()
    try:
        with pytest.raises(MCPError, match="approval_required"):
            _call(tool, UNCONFIRMED_CALLS[tool])
    finally:
        get_settings.cache_clear()
    assert reached == []


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
@pytest.mark.spec(ROW)
@pytest.mark.parametrize("fails", [False, True])
def test_a_modeled_read_replies_in_its_schema_or_fails(
    fails, mock_auth_manager, monkeypatch
) -> None:
    """The served reply matches the closed schema; a failed read is an error."""
    mock_auth_manager.get_token.return_value = "test_token"
    mock_auth_manager.get_current_account.return_value = {"username": "tester"}
    with (
        patch("microsoft_agent.api.api_client_base.GraphServiceClient"),
        patch("microsoft_agent.api.api_client_base.AuthManagerCredential"),
    ):
        api = MicrosoftGraphApi(mock_auth_manager)
    api.close = AsyncMock()
    body = {"error": {"code": "Forbidden"}} if fails else {"value": [{"id": "s-1"}]}
    api.client.subscriptions.get = AsyncMock(return_value=_native_response(body))
    monkeypatch.setattr("microsoft_agent.auth.get_client", AsyncMock(return_value=api))
    result = _call("microsoft_list_subscriptions", {})
    assert result.is_error is fails, result
    if not fails:
        (record,) = result.structured_content["value"]
        assert set(record) == PICKED_RECORD_FIELDS["microsoft_list_subscriptions"]
    api.close.assert_awaited_once_with()


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
@pytest.mark.spec(ROW)
def test_every_hand_written_destructive_tool_asks_for_confirmation() -> None:
    """A hand-written tool is confirmable exactly when it is served destructive."""
    for tool in _served_tools():
        if tool.name.startswith("microsoft_"):
            continue
        confirmable = "confirm" in tool.input_schema["properties"]
        assert confirmable is (TOOL_EFFECTS[tool.name][1] is True), tool.name


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
@pytest.mark.spec(ROW)
def test_a_disabled_tool_group_still_builds_the_server(monkeypatch) -> None:
    """A deployment without one group serves the others, and drift still fails."""
    from fastmcp import FastMCP

    from microsoft_agent.mcp_server import register_extra_surface
    from microsoft_agent.tool_effects import align_served_effects

    monkeypatch.setenv("MICROSOFT_ENABLED_TOOL_GROUPS", "documents,intune")
    get_settings.cache_clear()
    try:
        server = FastMCP("groups")
        register_extra_surface(server)
        names = {tool.name for tool in asyncio.run(server.list_tools())}
        assert "sync_intune_device" in names
        assert "run_power_automate_flow" not in names
        with pytest.raises(RuntimeError, match="is not served"):
            align_served_effects(server)

        @server.tool(annotations={"readOnlyHint": True})
        def undeclared_tool() -> str:
            return ""

        with pytest.raises(RuntimeError, match="undeclared_tool declares no effect"):
            align_served_effects(server, all_groups=False)
    finally:
        get_settings.cache_clear()


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
def test_every_data_resource_has_an_ontology_class():
    """A resource without a class would make the connector pack unbuildable."""

    async def read():
        server = build_server("microsoft_agent", command_args=[])[1]
        async with Client(server) as client:
            return await client.read_resource("connector://resources")

    document = json.loads(asyncio.run(read())[0].text)
    unmapped = [
        item["name"] for item in document["descriptors"] if not item["ontology_class"]
    ]
    assert unmapped == []
