"""What Microsoft 365 provides to the core (SCION-CONNECTOR-CONTROL-R075.9).

Declared in typed code; the served ``connector://resources`` is derived from it.
"""

from __future__ import annotations

from scion_sdk.manifest.connector_declaration import (
    CapabilityClaim,
    ConnectorDeclaration,
)

DECLARATION = ConnectorDeclaration(
    title="Microsoft 365",
    capabilities=(
        CapabilityClaim(id="email", tool="microsoft_list_mail_messages"),
        CapabilityClaim(id="calendar", tool="microsoft_list_calendars"),
        CapabilityClaim(id="docs", tool="microsoft_generate_word_document"),
        CapabilityClaim(id="drive", tool="microsoft_list_drives"),
        CapabilityClaim(id="files", tool="microsoft_list_drives"),
        CapabilityClaim(id="sheets", tool="microsoft_get_excel_range"),
        CapabilityClaim(id="messaging", tool="microsoft_get_chat"),
    ),
)
