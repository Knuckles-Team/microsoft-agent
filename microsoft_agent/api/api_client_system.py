"""Account operations: they work before anyone is signed in."""

import sys
from typing import Any

from scion_sdk.mcp.destructive import destructive_operation

from microsoft_agent.auth import AuthManager
from microsoft_agent.settings import get_settings


def _show_login_prompt(message: str) -> None:
    """Show a device-login prompt; stdout belongs to the MCP transport."""
    print(message, file=sys.stderr)


# Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007
class MicrosoftGraphApiSystem:
    """Sign in, sign out and list accounts. No Graph client is needed."""

    def __init__(self, auth_manager: AuthManager):
        self.auth_manager = auth_manager

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @destructive_operation
    def login(self, force: bool = False) -> str:
        """Authenticate with Microsoft."""
        if not force:
            token = self.auth_manager.get_token()
            if token:
                return "Already authenticated."

        return self.auth_manager.login(
            method=get_settings().login_method, callback=_show_login_prompt
        )

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @destructive_operation
    def logout(self) -> str:
        """Logout."""
        self.auth_manager.logout()
        return "Logged out."

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @destructive_operation
    def verify_login(self) -> str:
        """Verify login status."""
        token = self.auth_manager.get_token()
        if token:
            account = self.auth_manager.get_current_account()
            if account:
                return f"Authenticated as {account.get('username', 'Unknown')}"
            return "Authenticated with workload identity"
        return "Not authenticated."

    def list_accounts(self) -> dict[str, Any]:
        """List the signed-in accounts and how many there are."""
        accounts = self.auth_manager.list_accounts()
        return {"accounts": accounts, "count": len(accounts)}

    def search_tools(self, query: str, limit: int = 10) -> dict[str, Any]:
        """Search the operations by name; ``truncated`` says the limit was reached."""

        from microsoft_agent.api_client import MicrosoftGraphApi

        matches = []
        for name in dir(MicrosoftGraphApi):
            if name.startswith("_"):
                continue
            if query.lower() in name.lower():
                matches.append(name)
            if len(matches) >= limit:
                break
        return {"matches": matches, "truncated": len(matches) >= limit}
