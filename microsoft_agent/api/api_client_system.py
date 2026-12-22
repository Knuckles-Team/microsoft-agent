from typing import Any

from scion_sdk.mcp.destructive import destructive_operation

from microsoft_agent.api.api_client_base import MicrosoftGraphApiBase


class MicrosoftGraphApiSystem(MicrosoftGraphApiBase):
    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @destructive_operation
    def login(self, force: bool = False) -> str:
        """Authenticate with Microsoft."""
        if not force:
            token = self.auth_manager.get_token()
            if token:
                return "Already authenticated."

        return self.auth_manager.login()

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

        matches = []
        for name in dir(self):
            if name.startswith("_"):
                continue
            if query.lower() in name.lower():
                matches.append(name)
            if len(matches) >= limit:
                break
        return {"matches": matches, "truncated": len(matches) >= limit}
