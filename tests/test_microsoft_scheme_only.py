"""CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R013: every tool is served in the microsoft_ scheme, once."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from _served import served_tools

pytestmark = pytest.mark.spec("CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R013")

#: the tools that were served without the prefix before the rename
UNPREFIXED = (
    "list_microsoft_ingestion_projection",
    "get_document_capabilities",
    "generate_word_document",
    "generate_powerpoint_presentation",
    "generate_and_upload_word_document",
    "generate_and_upload_powerpoint_presentation",
    "create_office_pairing",
    "list_office_sessions",
    "get_office_command_result",
    "get_word_selection_from_office",
    "write_word_selection_in_office",
    "replace_word_placeholders_in_office",
    "list_powerpoint_slides_in_office",
    "add_powerpoint_slide_in_office",
    "delete_powerpoint_slide_in_office",
    "insert_powerpoint_text_box_in_office",
    "get_power_platform_configuration",
    "login_power_platform",
    "list_power_automate_flows",
    "get_power_automate_flow",
    "activate_power_automate_flow",
    "deactivate_power_automate_flow",
    "run_power_automate_flow",
    "list_power_automate_desktop_flows",
    "get_power_automate_desktop_flow_schema",
    "run_power_automate_desktop_flow",
    "get_power_automate_desktop_flow_run",
    "get_power_automate_desktop_flow_outputs",
    "cancel_power_automate_desktop_flow_run",
    "get_windows_companion_configuration",
    "login_windows_companion",
    "get_windows_device_health",
    "submit_windows_action",
    "get_windows_action_result",
    "get_intune_configuration",
    "list_intune_managed_devices",
    "get_intune_managed_device",
    "list_intune_detected_apps",
    "sync_intune_device",
    "reboot_intune_device",
    "remote_lock_intune_device",
    "shut_down_intune_device",
    "scan_intune_device_with_defender",
)
PACKAGE = Path(__file__).resolve().parents[1] / "microsoft_agent"


def _renamed(name: str) -> str:
    if name == "list_microsoft_ingestion_projection":
        return "microsoft_list_ingestion_projection"
    return f"microsoft_{name}"


def test_every_served_tool_is_in_the_microsoft_scheme() -> None:
    served = {tool.name for tool in served_tools()}
    assert sorted(name for name in served if not name.startswith("microsoft_")) == []
    assert sorted(served & set(UNPREFIXED)) == []
    assert sorted(_renamed(name) for name in UNPREFIXED if _renamed(name) not in served) == []


def test_no_prompt_or_contract_names_an_unprefixed_tool() -> None:
    text = (PACKAGE / "connector_contracts.py").read_text(encoding="utf-8")
    for prompt in sorted((PACKAGE / "prompts").glob("*.json")):
        text += json.dumps(json.loads(prompt.read_text(encoding="utf-8")))
    assert [name for name in UNPREFIXED if f'"{name}"' in text] == []
