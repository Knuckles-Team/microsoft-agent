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

from scion_sdk.mcp.destructive import destructive_operation

__all__ = [
    "HAND_WRITTEN_EFFECTS",
    "HTTP_VERBS",
    "WRITE_VERBS",
    "align_served_effects",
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
    # Writes: served destructive, confirmed at call time.
    "activate_power_automate_flow": (False, True),
    "add_powerpoint_slide_in_office": (False, True),
    "cancel_power_automate_desktop_flow_run": (False, True),
    "create_office_pairing": (False, True),
    "deactivate_power_automate_flow": (False, True),
    "delete_powerpoint_slide_in_office": (False, True),
    "generate_and_upload_powerpoint_presentation": (False, True),
    "generate_and_upload_word_document": (False, True),
    "get_power_automate_desktop_flow_run": (False, True),
    "login_power_platform": (False, True),
    "login_windows_companion": (False, True),
    "reboot_intune_device": (False, True),
    "run_power_automate_desktop_flow": (False, True),
    "run_power_automate_flow": (False, True),
    "shut_down_intune_device": (False, True),
    "submit_windows_action": (False, True),
    "sync_intune_device": (False, True),
    "write_word_selection_in_office": (False, True),
    # Reads that state the destructive hint explicitly as False.
    "generate_powerpoint_presentation": (True, False),
    "generate_word_document": (True, False),
    "insert_powerpoint_text_box_in_office": (True, False),
    "remote_lock_intune_device": (True, False),
    "replace_word_placeholders_in_office": (True, False),
    "scan_intune_device_with_defender": (True, False),
    # Reads whose decorator sets only the read-only hint.
    "get_document_capabilities": (True, None),
    "get_intune_configuration": (True, None),
    "get_intune_managed_device": (True, None),
    "get_office_command_result": (True, None),
    "get_power_automate_desktop_flow_outputs": (True, None),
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


def align_served_effects(server: Any) -> None:
    """Align the served annotations with the declared effects.

    Runs at the end of ``register_extra_surface``, after every tool is
    registered, on both serve paths (the declared connector and the
    stand-alone server). Every tool in :data:`HAND_WRITTEN_EFFECTS` must be
    served with exactly the table's annotation pair, and no served tool may
    carry the contradictory ``read_only_hint=True`` with
    ``destructive_hint=True`` pair. Anything else is an error at
    registration, so the served surface can never drift from the declared
    effects silently.
    """
    components = server.local_provider._components
    served: dict[str, Any] = {}
    for component in components.values():
        name = getattr(component, "name", None)
        if name is not None:
            served[name] = getattr(component, "annotations", None)
    for tool, expected in sorted(HAND_WRITTEN_EFFECTS.items()):
        if tool not in served:
            raise RuntimeError(f"aligned effect tool is not served: {tool}")
        annotations = served[tool]
        actual = (
            (annotations.read_only_hint, annotations.destructive_hint)
            if annotations is not None
            else None
        )
        if actual != expected:
            raise RuntimeError(
                f"aligned effect tool {tool} serves {actual}, "
                f"the table declares {expected}"
            )
    for tool, annotations in sorted(served.items()):
        if (
            annotations is not None
            and annotations.read_only_hint is True
            and annotations.destructive_hint is True
        ):
            raise RuntimeError(
                f"tool {tool} serves the contradictory read-only and destructive pair"
            )


declare_write_verbs()
