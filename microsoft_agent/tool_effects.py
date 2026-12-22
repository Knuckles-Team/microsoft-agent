"""The one served-effect mechanism: verb declarations, the declaration loop, alignment.

CONCEPT:AU-ECO.mcp.fastmcp-middleware

Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005

Three declared pieces live in this module and nowhere else:

* :func:`http_verb` — the per-method declaration of the HTTP verb one Api
  method sends (the ``__http_method__`` attribute the SDK's ``operation_verb``
  reads), applied in ``microsoft_agent/api/api_client_*.py``;
* the import-time loop at the bottom of this module — every Api method whose
  own declared verb is POST, PUT, PATCH or DELETE receives the SDK's one
  destructive declaration
  (:func:`scion_sdk.mcp.destructive.destructive_operation`), so every served
  write tool carries the MCP ``destructiveHint`` and the SDK runtime
  confirmation gate. The loop is idempotent; the operations that already
  carry the declaration keep theirs;
* :data:`HAND_WRITTEN_EFFECTS` with :func:`align_served_effects` — the
  explicit post-registration alignment table. The hand-written tools carry
  no Api method whose declaration the loop could apply, so their served
  effect is declared here and aligned at the end of ``register_extra_surface``:
  every listed tool must be served with exactly the table's annotation pair,
  and no served tool may carry the contradictory read-only and destructive
  pair. A divergence is a registration error, never a silence.

Importing ``microsoft_agent`` imports this module first, so every declaration
lands before ``register_tool_surface`` computes annotations. Name tokens are
never a declaration: a tool is destructive only because its method declared a
write verb or an explicit ``@destructive_operation``.
"""

from __future__ import annotations

from collections.abc import Callable
from typing import Any, TypeVar

from pydantic import BaseModel, ConfigDict, create_model
from scion_sdk.mcp.destructive import destructive_operation

from microsoft_agent.output_models import (
    DeviceConfiguration,
    DomainDnsRecord,
    LearningProvider,
    Subscription,
)

__all__ = [
    "CLOSED_GRAPH_READS",
    "HAND_WRITTEN_EFFECTS",
    "HTTP_VERBS",
    "WRITE_VERBS",
    "align_served_effects",
    "closed_schema",
    "declare_write_verbs",
    "http_verb",
]

#: The HTTP verbs the SDK's ``operation_verb`` accepts in ``__http_method__``.
HTTP_VERBS = frozenset({"GET", "HEAD", "POST", "PUT", "PATCH", "DELETE"})
#: The verbs that change state; a method declaring one declares destructive.
WRITE_VERBS = frozenset({"POST", "PUT", "PATCH", "DELETE"})

_F = TypeVar("_F", bound=Callable[..., Any])


def http_verb(verb: str) -> Callable[[_F], _F]:
    """Declare the HTTP verb one Api method sends.

    The declaration is the method's own ``__http_method__`` attribute, read by
    the SDK's ``operation_verb`` and by :func:`declare_write_verbs`. It is a
    declaration of what the method sends, never a guess from the method name.
    """
    declared = str(verb).upper()
    if declared not in HTTP_VERBS:
        raise ValueError(f"{verb!r} is not an HTTP verb this mechanism declares")

    def decorate(fn: _F) -> _F:
        fn.__http_method__ = declared
        return fn

    return decorate


def declare_write_verbs() -> None:
    """Declare every write-verb Api method destructive, once, at import.

    The import-time loop: for every public method of the composed Graph
    client whose own declared ``__http_method__`` is POST, PUT, PATCH or
    DELETE, apply the SDK's one declaration
    (:func:`scion_sdk.mcp.destructive.destructive_operation`). The declaration
    is idempotent, so methods that already carry it are untouched.
    """
    from microsoft_agent.api_client import MicrosoftGraphApi

    for name in dir(MicrosoftGraphApi):
        if name.startswith("_"):
            continue
        member = getattr(MicrosoftGraphApi, name, None)
        if not callable(member) or isinstance(member, type):
            continue
        declared = str(getattr(member, "__http_method__", "")).upper()
        if declared in WRITE_VERBS:
            destructive_operation(member)


#: The explicit post-registration alignment table: every hand-written served
#: tool mapped to the served annotation pair (``read_only_hint``,
#: ``destructiveHint``) its decorator declares. ``None`` is the unset
#: ``destructiveHint``. The Api-backed tools need no entry: their effect is
#: carried by the declaration the import-time loop applied, and
#: :func:`align_served_effects` refuses the contradictory pair on every
#: served tool.
HAND_WRITTEN_EFFECTS: dict[str, tuple[bool, bool | None]] = {
    # Writes and the free-form value reads: served destructive, confirmed at call time.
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
    "get_power_automate_desktop_flow_outputs": (False, True),
    "get_power_automate_desktop_flow_run": (False, True),
    "insert_powerpoint_text_box_in_office": (False, True),
    "login_power_platform": (False, True),
    "login_windows_companion": (False, True),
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
    # Reads.
    "get_document_capabilities": (True, None),
    "get_intune_configuration": (True, None),
    "get_intune_managed_device": (True, None),
    "get_office_command_result": (True, None),
    "get_power_automate_desktop_flow_schema": (True, None),
    "get_power_automate_flow": (True, None),
    "get_power_platform_configuration": (True, None),
    "get_windows_action_result": (True, None),
    "get_windows_companion_configuration": (True, None),
    "get_windows_device_health": (True, None),
    "get_word_selection_from_office": (True, None),
    "list_intune_detected_apps": (True, None),
    "list_intune_managed_devices": (True, None),
    "list_microsoft_ingestion_projection": (True, None),
    "list_office_sessions": (True, None),
    "list_power_automate_desktop_flows": (True, None),
    "list_power_automate_flows": (True, None),
    "list_powerpoint_slides_in_office": (True, None),
}

#: The Graph reads served as closed models: the record model, and whether the
#: reply is one record or a page of them. The SDK derives an open schema from
#: the method's return hint; :func:`align_served_effects` replaces it.
CLOSED_GRAPH_READS: dict[str, tuple[type[BaseModel], bool]] = {
    "microsoft_get_learning_provider": (LearningProvider, False),
    "microsoft_get_subscription": (Subscription, False),
    "microsoft_list_device_configurations": (DeviceConfiguration, True),
    "microsoft_list_domain_service_configuration_records": (DomainDnsRecord, True),
    "microsoft_list_learning_providers": (LearningProvider, True),
    "microsoft_list_subscriptions": (Subscription, True),
}


def closed_schema(model: type[BaseModel], *, page: bool) -> dict[str, Any]:
    """The served schema of a record or a page of records, closed at every level."""
    if page:
        model = create_model(
            f"{model.__name__}Page",
            __config__=ConfigDict(extra="forbid"),
            value=(list[model], ...),
            truncated=(bool, ...),
        )
    return model.model_json_schema(mode="serialization")


#: Field names from which the SDK recognises a record.
_RECORD_KEYS = frozenset({"id", "key", "name", "number", "slug", "uuid"})


def tool_only_schema(schema: dict[str, Any]) -> dict[str, Any]:
    """The same schema, not offered to the graph as a data resource.

    The SDK turns every read whose schema describes keyed records into a data
    resource, and refuses the connector pack when no ontology class matches.
    A closed reply is for the caller; publishing its records to the graph is a
    separate decision. ``allOf`` with one member means the same to a client and
    keeps the read out of that derivation.
    """
    properties = {
        name: {"allOf": [value]}
        if value.get("type") == "array" or name in _RECORD_KEYS or name.endswith("_id")
        else value
        for name, value in schema["properties"].items()
    }
    return {**schema, "properties": properties}


def align_served_effects(server: Any, *, all_groups: bool = True) -> None:
    """Hold the served surface to the declared effects and close the Graph reads.

    Runs at the end of ``register_extra_surface``, after every tool is
    registered, on both serve paths (the declared connector and the
    stand-alone server). A hand-written tool that is not in
    :data:`HAND_WRITTEN_EFFECTS`, or that is served with another annotation
    pair, is an error at registration, as is any tool served with the
    contradictory ``read_only_hint=True`` and ``destructive_hint=True`` pair.
    ``all_groups`` is false when the deployment disabled a tool group; only
    then may a declared tool be absent.
    """
    served = {
        component.name: component
        for key, component in server.local_provider._components.items()
        if str(key).startswith("tool:")
    }
    if all_groups:
        for tool in sorted(set(HAND_WRITTEN_EFFECTS) - set(served)):
            raise RuntimeError(f"aligned effect tool is not served: {tool}")
    for tool, component in sorted(served.items()):
        annotations = component.annotations
        actual = (
            (annotations.read_only_hint, annotations.destructive_hint)
            if annotations is not None
            else None
        )
        if actual == (True, True):
            raise RuntimeError(
                f"tool {tool} serves the contradictory read-only and destructive pair"
            )
        expected = HAND_WRITTEN_EFFECTS.get(tool)
        if expected is None and not tool.startswith("microsoft_"):
            raise RuntimeError(f"hand-written tool {tool} declares no effect")
        if expected is not None and actual != expected:
            raise RuntimeError(
                f"aligned effect tool {tool} serves {actual}, "
                f"the table declares {expected}"
            )
        if expected is not None and expected[1] is True:
            destructive_operation(component.fn)
        if tool in CLOSED_GRAPH_READS:
            model, page = CLOSED_GRAPH_READS[tool]
            component.output_schema = tool_only_schema(closed_schema(model, page=page))


declare_write_verbs()
