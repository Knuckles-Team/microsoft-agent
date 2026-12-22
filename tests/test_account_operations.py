"""The account operations work before anyone is signed in."""

from __future__ import annotations

import asyncio
from unittest.mock import MagicMock

import pytest
from fastmcp import Client
from scion_sdk.connector import build_server
from scion_sdk.mcp.call_context import APPROVAL_META_KEY

from microsoft_agent.auth import AuthenticationRequiredError, RequestScopedGraphClient
from microsoft_agent.settings import get_settings

pytestmark = [
    pytest.mark.spec("CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007"),
]


@pytest.fixture
def signed_out(mock_auth_manager, monkeypatch) -> MagicMock:
    """A connector without a token, where building a Graph client fails."""
    mock_auth_manager.get_token.return_value = None
    monkeypatch.setattr(
        "microsoft_agent.auth.get_auth_manager", lambda: mock_auth_manager
    )
    monkeypatch.setattr(
        "microsoft_agent.api.api_client_base.build_http_client",
        MagicMock(side_effect=AssertionError("a Graph client was built")),
    )
    get_settings.cache_clear()
    yield mock_auth_manager
    get_settings.cache_clear()


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007
def test_the_served_login_signs_in_from_a_signed_out_state(
    signed_out, monkeypatch, capsys
) -> None:
    """The served tool reaches the configured login; the prompt is not on stdout."""

    def sign_in(*, method, callback) -> str:
        callback("Enter the code")
        return f"Authentication successful: {method.value}"

    signed_out.login.side_effect = sign_in
    monkeypatch.setenv("MICROSOFT_LOGIN_METHOD", "device_code")
    get_settings.cache_clear()

    async def call() -> object:
        server = build_server("microsoft_agent", command_args=[])[1]
        async with Client(server) as caller:
            capsys.readouterr()
            return await caller.call_tool(
                "microsoft_login",
                {"confirm": True},
                raise_on_error=False,
                meta={APPROVAL_META_KEY: "approval-1"},
            )

    result = asyncio.run(call())
    assert not result.is_error, result
    assert "Authentication successful: device_code" in str(result.content)
    captured = capsys.readouterr()
    assert "Enter the code" in captured.err
    assert "Enter the code" not in captured.out


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007
def test_the_other_account_operations_answer_when_signed_out(signed_out) -> None:
    """Each one answers with the signed-out state instead of an error."""
    client = RequestScopedGraphClient()
    assert client.verify_login() == "Not authenticated."
    assert client.list_accounts() == {"accounts": [], "count": 0}
    assert "list_users" in client.search_tools("list_users")["matches"]
    assert client.logout() == "Logged out."
    signed_out.logout.assert_called_once_with()


# spec: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007
def test_a_graph_operation_still_needs_a_sign_in(signed_out) -> None:
    """Only the account operations are open to a signed-out caller."""
    with pytest.raises(AuthenticationRequiredError, match="login tool"):
        asyncio.run(RequestScopedGraphClient().list_users())
