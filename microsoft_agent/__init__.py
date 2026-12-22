"""Microsoft Agent.

CONCEPT:AU-ECO.mcp.fastmcp-middleware
"""

from scion_sdk.connector import Connector
from scion_sdk.connector_hooks import RegistrationContext

# Imported first on purpose: importing microsoft_agent runs the effect
# declaration mechanism (microsoft_agent/tool_effects.py), whose import-time
# loop declares every write-verb Api method destructive before
# register_tool_surface computes the served annotations.
from microsoft_agent import tool_effects
from microsoft_agent._version import __version__
from microsoft_agent.api_client import MicrosoftGraphApi
from microsoft_agent.auth import RequestScopedGraphClient


def _register_extras(context: RegistrationContext) -> None:
    """Register the non-Graph tools and the side-effect policy through the SDK hook."""
    from microsoft_agent.mcp_server import register_extra_surface

    register_extra_surface(context.server)


connector = Connector(
    instructions="microsoft-agent MCP Server: one typed tool per Microsoft Graph operation.",
    api=MicrosoftGraphApi,
    get_client=RequestScopedGraphClient,
    extra_registrations=(_register_extras,),
)

__all__ = ["__version__", "connector", "tool_effects"]
