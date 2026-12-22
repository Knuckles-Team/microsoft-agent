from urllib.parse import urlparse

import httpx
from kiota_authentication_azure.azure_identity_authentication_provider import (
    AzureIdentityAuthenticationProvider,
)
from msgraph import GraphServiceClient
from scion_sdk.exceptions import AuthError
from scion_sdk.http.client import build_http_client
from scion_sdk.http.options import HttpClientOptions
from scion_sdk.http.retry import RetryPolicy
from scion_sdk.tls.profile import ResolvedTLSProfile
from scion_sdk.tls.resolve import resolve_tls_profile

from microsoft_agent.api._graph_requests import SignedInUserAdapter
from microsoft_agent.api.api_client_system import MicrosoftGraphApiSystem
from microsoft_agent.auth import AuthManager
from microsoft_agent.credential_adapter import AuthManagerCredential


class MicrosoftGraphApiBase(MicrosoftGraphApiSystem):
    """The account operations plus a signed-in Graph client."""

    def __init__(self, auth_manager: AuthManager):
        super().__init__(auth_manager)
        self.credential = AuthManagerCredential(auth_manager)
        status = self.verify_login()
        if "Not authenticated" in status:
            raise AuthError(f"Microsoft authentication failed: {status}")

        endpoint_host = urlparse(auth_manager.graph_base_url).hostname
        if endpoint_host is None:
            raise ValueError("Microsoft Graph endpoint is invalid")
        self.tls_profile: ResolvedTLSProfile | None = resolve_tls_profile(
            "microsoft_graph",
            profile_name=auth_manager.graph_tls_profile,
            profile_ref=auth_manager.graph_tls_profile_ref,
        )
        try:
            authentication_provider = AzureIdentityAuthenticationProvider(
                self.credential,
                scopes=auth_manager.scopes,
                allowed_hosts=[endpoint_host],
            )
            self._http_client = build_http_client(
                HttpClientOptions(
                    base_url=auth_manager.graph_base_url,
                    timeout=httpx.Timeout(30.0),
                    retry=RetryPolicy(max_attempts=1),
                    tls=self.tls_profile,
                    limits=httpx.Limits(
                        max_connections=64,
                        max_keepalive_connections=16,
                    ),
                    pin_egress=True,
                ),
                async_=True,
            )
        except Exception:
            self.tls_profile.cleanup()
            self.tls_profile = None
            raise
        request_adapter = SignedInUserAdapter(
            authentication_provider,
            client=self._http_client,
        )
        request_adapter.base_url = auth_manager.graph_base_url
        self.client = GraphServiceClient(request_adapter=request_adapter)

    async def close(self) -> None:
        """Release the provider transport and materialized TLS profile."""

        profile, self.tls_profile = self.tls_profile, None
        if profile is None:
            return
        try:
            await self._http_client.aclose()
        finally:
            profile.cleanup()
