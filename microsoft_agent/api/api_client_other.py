from __future__ import annotations

from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from microsoft_agent.power_platform import AsyncHttpTransport

from scion_sdk.mcp.destructive import destructive_operation

from microsoft_agent.api._graph_models import (
    decode_graph_base64,
    graph_model_from_dict,
)
from microsoft_agent.api._graph_requests import request_configuration
from microsoft_agent.api.api_client_base import MicrosoftGraphApiBase
from microsoft_agent.output_models import (
    DeviceConfiguration,
    GraphReadError,
    LearningProvider,
    Subscription,
    pick_page,
    pick_record,
)
from microsoft_agent.tool_effects import http_verb


class MicrosoftGraphApiOther(MicrosoftGraphApiBase):
    async def get_me(self, params: dict | None = None) -> dict[str, Any]:
        """Get the current user."""

        request_config = request_configuration(self.client.me, params)
        try:
            native_response = await self.client.me.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def search_query(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Search query."""
        from msgraph.generated.search.query.query_post_request_body import (
            QueryPostRequestBody,
        )

        request_config = request_configuration(self.client.search.query, params, "Post")
        try:
            body = graph_model_from_dict(data, QueryPostRequestBody)

            native_response = await self.client.search.query.post(
                body, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_org_branding(
        self, org_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get organization branding."""

        request_config = request_configuration(
            self.client.organization.by_organization_id(org_id).branding, params
        )
        try:
            native_response = await self.client.organization.by_organization_id(
                org_id
            ).branding.get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_org_branding(
        self, org_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update organization branding."""
        from msgraph.generated.models.organizational_branding import (
            OrganizationalBranding,
        )

        request_config = request_configuration(
            self.client.organization.by_organization_id(org_id).branding,
            params,
            "Patch",
        )
        try:
            branding = graph_model_from_dict(data, OrganizationalBranding)
            native_response = await self.client.organization.by_organization_id(
                org_id
            ).branding.patch(branding, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    # Closed model: an allowlist pick, never a raw upstream body.
    async def list_subscriptions(self, params: dict | None = None) -> dict[str, Any]:
        """List active webhook subscriptions."""

        request_config = request_configuration(self.client.subscriptions, params)
        try:
            native_response = await self.client.subscriptions.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return pick_page(native_response.json(), Subscription)
        except Exception as e:
            raise GraphReadError("list_subscriptions", e) from None

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    # Closed model: an allowlist pick, never a raw upstream body.
    async def get_subscription(
        self, subscription_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific subscription."""

        request_config = request_configuration(
            self.client.subscriptions.by_subscription_id(subscription_id), params
        )
        try:
            native_response = await self.client.subscriptions.by_subscription_id(
                subscription_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return pick_record(native_response.json(), Subscription)
        except Exception as e:
            raise GraphReadError("get_subscription", e) from None

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_subscription(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create a subscription for change notifications."""
        from msgraph.generated.models.subscription import Subscription

        request_config = request_configuration(
            self.client.subscriptions, params, "Post"
        )
        try:
            subscription = graph_model_from_dict(data, Subscription)
            native_response = await self.client.subscriptions.post(
                subscription, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_subscription(
        self, subscription_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update/renew a subscription."""
        from msgraph.generated.models.subscription import Subscription

        request_config = request_configuration(
            self.client.subscriptions.by_subscription_id(subscription_id),
            params,
            "Patch",
        )
        try:
            subscription = graph_model_from_dict(data, Subscription)
            native_response = await self.client.subscriptions.by_subscription_id(
                subscription_id
            ).patch(subscription, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_subscription(
        self, subscription_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete a subscription."""

        request_config = request_configuration(
            self.client.subscriptions.by_subscription_id(subscription_id),
            params,
            "Delete",
        )
        try:
            native_response = await self.client.subscriptions.by_subscription_id(
                subscription_id
            ).delete(request_configuration=request_config)
            native_response.raise_for_status()
            return {"status": "deleted"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_call_records(self, params: dict | None = None) -> dict[str, Any]:
        """List call records."""

        request_config = request_configuration(
            self.client.communications.call_records, params
        )
        try:
            native_response = await self.client.communications.call_records.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_call_record(
        self, call_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific call record."""

        request_config = request_configuration(
            self.client.communications.call_records.by_call_record_id(call_id), params
        )
        try:
            native_response = (
                await self.client.communications.call_records.by_call_record_id(
                    call_id
                ).get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_invitation(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create an invitation for a guest user."""
        from msgraph.generated.models.invitation import Invitation

        request_config = request_configuration(self.client.invitations, params, "Post")
        try:
            invitation = graph_model_from_dict(
                {"inviteRedirectUrl": "https://myapps.microsoft.com", **data},
                Invitation,
            )
            native_response = await self.client.invitations.post(
                invitation, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_secure_scores(self, params: dict | None = None) -> dict[str, Any]:
        """List secure scores."""

        request_config = request_configuration(
            self.client.security.secure_scores, params
        )
        try:
            native_response = await self.client.security.secure_scores.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_threat_intelligence_hosts(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List threat intelligence hosts."""

        request_config = request_configuration(
            self.client.security.threat_intelligence.hosts, params
        )
        try:
            native_response = await self.client.security.threat_intelligence.hosts.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_threat_intelligence_host(
        self, host_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific threat intelligence host."""

        request_config = request_configuration(
            self.client.security.threat_intelligence.hosts.by_host_id(host_id), params
        )
        try:
            native_response = (
                await self.client.security.threat_intelligence.hosts.by_host_id(
                    host_id
                ).get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_sign_in_logs(self, params: dict | None = None) -> dict[str, Any]:
        """List sign-in logs."""

        request_config = request_configuration(self.client.audit_logs.sign_ins, params)
        try:
            native_response = await self.client.audit_logs.sign_ins.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @destructive_operation
    async def get_sign_in_log(
        self, sign_in_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific sign-in log entry."""

        request_config = request_configuration(
            self.client.audit_logs.sign_ins.by_sign_in_id(sign_in_id), params
        )
        try:
            native_response = await self.client.audit_logs.sign_ins.by_sign_in_id(
                sign_in_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_provisioning_logs(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List provisioning logs."""

        request_config = request_configuration(
            self.client.audit_logs.provisioning, params
        )
        try:
            native_response = await self.client.audit_logs.provisioning.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_applications(self, params: dict | None = None) -> dict[str, Any]:
        """List app registrations."""

        request_config = request_configuration(self.client.applications, params)
        try:
            native_response = await self.client.applications.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_application(
        self, app_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific application."""

        request_config = request_configuration(
            self.client.applications.by_application_id(app_id), params
        )
        try:
            native_response = await self.client.applications.by_application_id(
                app_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    @destructive_operation
    async def create_application(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create an application registration."""
        from msgraph.generated.models.application import Application

        request_config = request_configuration(self.client.applications, params, "Post")
        try:
            app = graph_model_from_dict(data, Application)
            native_response = await self.client.applications.post(
                app, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_application(
        self, app_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update an application."""
        from msgraph.generated.models.application import Application

        request_config = request_configuration(
            self.client.applications.by_application_id(app_id), params, "Patch"
        )
        try:
            app = graph_model_from_dict(data, Application)
            native_response = await self.client.applications.by_application_id(
                app_id
            ).patch(app, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_application(
        self, app_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete an application."""

        request_config = request_configuration(
            self.client.applications.by_application_id(app_id), params, "Delete"
        )
        try:
            native_response = await self.client.applications.by_application_id(
                app_id
            ).delete(request_configuration=request_config)
            native_response.raise_for_status()
            return {"status": "deleted"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    @destructive_operation
    async def add_application_password(
        self, app_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Add a password credential to an application."""
        from msgraph.generated.applications.item.add_password.add_password_post_request_body import (
            AddPasswordPostRequestBody,
        )

        request_config = request_configuration(
            self.client.applications.by_application_id(app_id).add_password,
            params,
            "Post",
        )
        try:
            body = graph_model_from_dict(
                {"passwordCredential": data}, AddPasswordPostRequestBody
            )
            native_response = await self.client.applications.by_application_id(
                app_id
            ).add_password.post(body, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def remove_application_password(
        self, app_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Remove a password credential from an application."""
        from msgraph.generated.applications.item.remove_password.remove_password_post_request_body import (
            RemovePasswordPostRequestBody,
        )

        request_config = request_configuration(
            self.client.applications.by_application_id(app_id).remove_password,
            params,
            "Post",
        )
        try:
            body = graph_model_from_dict(data, RemovePasswordPostRequestBody)
            native_response = await self.client.applications.by_application_id(
                app_id
            ).remove_password.post(body, request_configuration=request_config)
            native_response.raise_for_status()
            return {"status": "password removed"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_service_principals(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List service principals."""

        request_config = request_configuration(self.client.service_principals, params)
        try:
            native_response = await self.client.service_principals.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_service_principal(
        self, sp_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific service principal."""

        request_config = request_configuration(
            self.client.service_principals.by_service_principal_id(sp_id), params
        )
        try:
            native_response = (
                await self.client.service_principals.by_service_principal_id(sp_id).get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    @destructive_operation
    async def create_service_principal(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create a service principal."""
        from msgraph.generated.models.service_principal import ServicePrincipal

        request_config = request_configuration(
            self.client.service_principals, params, "Post"
        )
        try:
            sp = graph_model_from_dict(data, ServicePrincipal)
            native_response = await self.client.service_principals.post(
                sp, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_service_principal(
        self, sp_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update a service principal."""
        from msgraph.generated.models.service_principal import ServicePrincipal

        request_config = request_configuration(
            self.client.service_principals.by_service_principal_id(sp_id),
            params,
            "Patch",
        )
        try:
            sp = graph_model_from_dict(data, ServicePrincipal)
            native_response = (
                await self.client.service_principals.by_service_principal_id(
                    sp_id
                ).patch(sp, request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_service_principal(
        self, sp_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete a service principal."""

        request_config = request_configuration(
            self.client.service_principals.by_service_principal_id(sp_id),
            params,
            "Delete",
        )
        try:
            native_response = (
                await self.client.service_principals.by_service_principal_id(
                    sp_id
                ).delete(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return {"status": "deleted"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_risk_detections(self, params: dict | None = None) -> dict[str, Any]:
        """List risk detections."""

        request_config = request_configuration(
            self.client.identity_protection.risk_detections, params
        )
        try:
            native_response = await self.client.identity_protection.risk_detections.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_risk_detection(
        self, risk_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific risk detection."""

        request_config = request_configuration(
            self.client.identity_protection.risk_detections.by_risk_detection_id(
                risk_id
            ),
            params,
        )
        try:
            native_response = await self.client.identity_protection.risk_detections.by_risk_detection_id(
                risk_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_directory_objects(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List directory objects."""

        request_config = request_configuration(self.client.directory_objects, params)
        try:
            native_response = await self.client.directory_objects.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_directory_object(
        self, object_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific directory object."""

        request_config = request_configuration(
            self.client.directory_objects.by_directory_object_id(object_id), params
        )
        try:
            native_response = (
                await self.client.directory_objects.by_directory_object_id(
                    object_id
                ).get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_deleted_items(self, params: dict | None = None) -> dict[str, Any]:
        """List deleted directory items."""

        request_config = request_configuration(
            self.client.directory.deleted_items, params
        )
        try:
            native_response = await self.client.directory.deleted_items.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def restore_deleted_item(
        self, object_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Restore a deleted directory item."""

        request_config = request_configuration(
            self.client.directory.deleted_items.by_directory_object_id(
                object_id
            ).restore,
            params,
            "Post",
        )
        try:
            native_response = (
                await self.client.directory.deleted_items.by_directory_object_id(
                    object_id
                ).restore.post(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_token_lifetime_policies(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List token lifetime policies."""

        request_config = request_configuration(
            self.client.policies.token_lifetime_policies, params
        )
        try:
            native_response = await self.client.policies.token_lifetime_policies.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_token_issuance_policies(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List token issuance policies."""

        request_config = request_configuration(
            self.client.policies.token_issuance_policies, params
        )
        try:
            native_response = await self.client.policies.token_issuance_policies.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_devices(self, params: dict | None = None) -> dict[str, Any]:
        """List devices registered in the directory."""

        request_config = request_configuration(self.client.devices, params)
        try:
            native_response = await self.client.devices.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_device(
        self, device_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific device."""

        request_config = request_configuration(
            self.client.devices.by_device_id(device_id), params
        )
        try:
            native_response = await self.client.devices.by_device_id(device_id).get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_device(
        self, device_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete a device."""

        request_config = request_configuration(
            self.client.devices.by_device_id(device_id), params, "Delete"
        )
        try:
            native_response = await self.client.devices.by_device_id(device_id).delete(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return {"status": "deleted"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_managed_devices(self, params: dict | None = None) -> dict[str, Any]:
        """List managed devices."""

        request_config = request_configuration(
            self.client.device_management.managed_devices, params
        )
        try:
            native_response = await self.client.device_management.managed_devices.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_managed_device(
        self, device_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific managed device."""

        request_config = request_configuration(
            self.client.device_management.managed_devices.by_managed_device_id(
                device_id
            ),
            params,
        )
        try:
            native_response = await self.client.device_management.managed_devices.by_managed_device_id(
                device_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_device_compliance_policies(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List device compliance policies."""

        request_config = request_configuration(
            self.client.device_management.device_compliance_policies, params
        )
        try:
            native_response = (
                await self.client.device_management.device_compliance_policies.get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    # Closed model: an allowlist pick, never a raw upstream body.
    async def list_device_configurations(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List device configurations."""

        request_config = request_configuration(
            self.client.device_management.device_configurations, params
        )
        try:
            native_response = (
                await self.client.device_management.device_configurations.get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return pick_page(native_response.json(), DeviceConfiguration)
        except Exception as e:
            raise GraphReadError("list_device_configurations", e) from None

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    @destructive_operation
    async def wipe_managed_device(
        self, device_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Wipe a managed device."""
        from msgraph.generated.device_management.managed_devices.item.wipe.wipe_post_request_body import (
            WipePostRequestBody,
        )

        request_config = request_configuration(
            self.client.device_management.managed_devices.by_managed_device_id(
                device_id
            ).wipe,
            params,
            "Post",
        )
        try:
            native_response = await self.client.device_management.managed_devices.by_managed_device_id(
                device_id
            ).wipe.post(WipePostRequestBody(), request_configuration=request_config)
            native_response.raise_for_status()
            return {"status": "wipe initiated"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    @destructive_operation
    async def retire_managed_device(
        self, device_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Retire a managed device."""

        request_config = request_configuration(
            self.client.device_management.managed_devices.by_managed_device_id(
                device_id
            ).retire,
            params,
            "Post",
        )
        try:
            native_response = await self.client.device_management.managed_devices.by_managed_device_id(
                device_id
            ).retire.post(request_configuration=request_config)
            native_response.raise_for_status()
            return {"status": "retire initiated"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_education_classes(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List education classes."""

        request_config = request_configuration(self.client.education.classes, params)
        try:
            native_response = await self.client.education.classes.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_education_class(
        self, class_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific education class."""

        request_config = request_configuration(
            self.client.education.classes.by_education_class_id(class_id), params
        )
        try:
            native_response = await self.client.education.classes.by_education_class_id(
                class_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_education_schools(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List education schools."""

        request_config = request_configuration(self.client.education.schools, params)
        try:
            native_response = await self.client.education.schools.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_education_school(
        self, school_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific education school."""

        request_config = request_configuration(
            self.client.education.schools.by_education_school_id(school_id), params
        )
        try:
            native_response = (
                await self.client.education.schools.by_education_school_id(
                    school_id
                ).get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_education_assignments(
        self, class_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List assignments for an education class."""

        request_config = request_configuration(
            self.client.education.classes.by_education_class_id(class_id).assignments,
            params,
        )
        try:
            native_response = await self.client.education.classes.by_education_class_id(
                class_id
            ).assignments.get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_agreements(self, params: dict | None = None) -> dict[str, Any]:
        """List agreements (terms of use)."""

        request_config = request_configuration(self.client.agreements, params)
        try:
            native_response = await self.client.agreements.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_agreement(
        self, agreement_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific agreement."""

        request_config = request_configuration(
            self.client.agreements.by_agreement_id(agreement_id), params
        )
        try:
            native_response = await self.client.agreements.by_agreement_id(
                agreement_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_agreement(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create an agreement."""
        from msgraph.generated.models.agreement import Agreement

        request_config = request_configuration(self.client.agreements, params, "Post")
        try:
            agreement = graph_model_from_dict(data, Agreement)
            files_data = data.get("files")
            if files_data is not None:
                if not isinstance(files_data, list):
                    raise ValueError("files must be a list")
                agreement_files = agreement.files or []
                if len(agreement_files) != len(files_data):
                    raise ValueError("Agreement files could not be parsed")
                for index, (agreement_file, source) in enumerate(
                    zip(agreement_files, files_data, strict=True)
                ):
                    if not isinstance(source, dict):
                        raise ValueError("Each agreement file must be an object")
                    file_data = source.get("fileData")
                    if isinstance(file_data, dict) and "data" in file_data:
                        if agreement_file.file_data is None:
                            raise ValueError("Agreement fileData could not be parsed")
                        agreement_file.file_data.data = decode_graph_base64(
                            file_data["data"], f"files[{index}].fileData.data"
                        )
            native_response = await self.client.agreements.post(
                agreement, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_agreement(
        self, agreement_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete an agreement."""

        request_config = request_configuration(
            self.client.agreements.by_agreement_id(agreement_id), params, "Delete"
        )
        try:
            native_response = await self.client.agreements.by_agreement_id(
                agreement_id
            ).delete(request_configuration=request_config)
            native_response.raise_for_status()
            return {"status": "deleted"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_rooms(self, params: dict | None = None) -> dict[str, Any]:
        """List rooms."""

        request_config = request_configuration(self.client.places.graph_room, params)
        try:
            native_response = await self.client.places.graph_room.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_room_lists(self, params: dict | None = None) -> dict[str, Any]:
        """List room lists."""

        request_config = request_configuration(
            self.client.places.graph_room_list, params
        )
        try:
            native_response = await self.client.places.graph_room_list.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_place(
        self, place_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific place."""
        from kiota_abstractions.method import Method
        from kiota_abstractions.request_information import RequestInformation
        from msgraph.generated.models.place import Place

        request_config = request_configuration(
            self.client.places.by_place_id(place_id), params
        )
        try:
            # Graph serves this read; the generated SDK has no method for it.
            place = self.client.places.by_place_id(place_id)
            request_info = RequestInformation(
                Method.GET, place.url_template, place.path_parameters
            )
            request_info.configure(request_config)
            request_info.headers.try_add("Accept", "application/json")
            native_response = await place.request_adapter.send_async(
                request_info, Place, {}
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_place(
        self, place_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update a place."""
        from msgraph.generated.models.room import Room

        request_config = request_configuration(
            self.client.places.by_place_id(place_id), params, "Patch"
        )
        try:
            room = graph_model_from_dict(data, Room)
            native_response = await self.client.places.by_place_id(place_id).patch(
                room, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_printers(self, params: dict | None = None) -> dict[str, Any]:
        """List printers."""

        request_config = request_configuration(self.client.print.printers, params)
        try:
            native_response = await self.client.print.printers.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_printer(
        self, printer_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific printer."""

        request_config = request_configuration(
            self.client.print.printers.by_printer_id(printer_id), params
        )
        try:
            native_response = await self.client.print.printers.by_printer_id(
                printer_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_print_jobs(
        self, printer_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List print jobs for a printer."""

        request_config = request_configuration(
            self.client.print.printers.by_printer_id(printer_id).jobs, params
        )
        try:
            native_response = await self.client.print.printers.by_printer_id(
                printer_id
            ).jobs.get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_print_job(
        self, printer_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create a print job."""
        from msgraph.generated.models.print_job import PrintJob

        request_config = request_configuration(
            self.client.print.printers.by_printer_id(printer_id).jobs, params, "Post"
        )
        try:
            job = graph_model_from_dict(data, PrintJob)
            native_response = await self.client.print.printers.by_printer_id(
                printer_id
            ).jobs.post(job, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_subject_rights_requests(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List subject rights requests."""

        request_config = request_configuration(
            self.client.privacy.subject_rights_requests, params
        )
        try:
            # timeout handled by client default
            native_response = await self.client.privacy.subject_rights_requests.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @destructive_operation
    async def get_subject_rights_request(
        self, request_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific subject rights request."""

        request_config = request_configuration(
            self.client.privacy.subject_rights_requests.by_subject_rights_request_id(
                request_id
            ),
            params,
        )
        try:
            native_response = await self.client.privacy.subject_rights_requests.by_subject_rights_request_id(
                request_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_subject_rights_request(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create a subject rights request."""
        from msgraph.generated.models.subject_rights_request import SubjectRightsRequest

        request_config = request_configuration(
            self.client.privacy.subject_rights_requests, params, "Post"
        )
        try:
            srr = graph_model_from_dict(data, SubjectRightsRequest)
            # timeout handled by client default
            native_response = await self.client.privacy.subject_rights_requests.post(
                srr, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_booking_businesses(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List booking businesses."""

        request_config = request_configuration(
            self.client.solutions.booking_businesses, params
        )
        try:
            native_response = await self.client.solutions.booking_businesses.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_booking_business(
        self, business_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific booking business."""

        request_config = request_configuration(
            self.client.solutions.booking_businesses.by_booking_business_id(
                business_id
            ),
            params,
        )
        try:
            native_response = (
                await self.client.solutions.booking_businesses.by_booking_business_id(
                    business_id
                ).get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_booking_appointments(
        self, business_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List booking appointments for a business."""

        request_config = request_configuration(
            self.client.solutions.booking_businesses.by_booking_business_id(
                business_id
            ).appointments,
            params,
        )
        try:
            native_response = (
                await self.client.solutions.booking_businesses.by_booking_business_id(
                    business_id
                ).appointments.get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_booking_appointment(
        self, business_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create a booking appointment."""
        from msgraph.generated.models.booking_appointment import BookingAppointment

        request_config = request_configuration(
            self.client.solutions.booking_businesses.by_booking_business_id(
                business_id
            ).appointments,
            params,
            "Post",
        )
        try:
            appointment = graph_model_from_dict(data, BookingAppointment)
            native_response = (
                await self.client.solutions.booking_businesses.by_booking_business_id(
                    business_id
                ).appointments.post(appointment, request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    # Closed model: an allowlist pick, never a raw upstream body.
    async def list_learning_providers(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List learning providers."""

        request_config = request_configuration(
            self.client.employee_experience.learning_providers, params
        )
        try:
            native_response = (
                await self.client.employee_experience.learning_providers.get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return pick_page(native_response.json(), LearningProvider)
        except Exception as e:
            raise GraphReadError("list_learning_providers", e) from None

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    # Closed model: an allowlist pick, never a raw upstream body.
    async def get_learning_provider(
        self, provider_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific learning provider."""

        request_config = request_configuration(
            self.client.employee_experience.learning_providers.by_learning_provider_id(
                provider_id
            ),
            params,
        )
        try:
            native_response = await self.client.employee_experience.learning_providers.by_learning_provider_id(
                provider_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return pick_record(native_response.json(), LearningProvider)
        except Exception as e:
            raise GraphReadError("get_learning_provider", e) from None

    async def list_learning_course_activities(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List learning course activities for the current user."""

        request_config = request_configuration(
            self.client.me.employee_experience.learning_course_activities, params
        )
        try:
            native_response = (
                await self.client.me.employee_experience.learning_course_activities.get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_external_connections(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List external connections."""

        request_config = request_configuration(self.client.external.connections, params)
        try:
            native_response = await self.client.external.connections.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_external_connection(
        self, connection_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific external connection."""

        request_config = request_configuration(
            self.client.external.connections.by_external_connection_id(connection_id),
            params,
        )
        try:
            native_response = (
                await self.client.external.connections.by_external_connection_id(
                    connection_id
                ).get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_external_connection(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create an external connection."""
        from msgraph.generated.models.external_connectors.external_connection import (
            ExternalConnection,
        )

        request_config = request_configuration(
            self.client.external.connections, params, "Post"
        )
        try:
            conn = graph_model_from_dict(data, ExternalConnection)
            native_response = await self.client.external.connections.post(
                conn, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_external_connection(
        self, connection_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete an external connection."""

        request_config = request_configuration(
            self.client.external.connections.by_external_connection_id(connection_id),
            params,
            "Delete",
        )
        try:
            native_response = (
                await self.client.external.connections.by_external_connection_id(
                    connection_id
                ).delete(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return {"status": "deleted"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_sensitivity_labels(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List sensitivity labels."""

        request_config = request_configuration(
            self.client.security.data_security_and_governance.sensitivity_labels, params
        )
        try:
            native_response = await self.client.security.data_security_and_governance.sensitivity_labels.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_sensitivity_label(
        self, label_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific sensitivity label."""

        request_config = request_configuration(
            self.client.security.data_security_and_governance.sensitivity_labels.by_sensitivity_label_id(
                label_id
            ),
            params,
        )
        try:
            native_response = await self.client.security.data_security_and_governance.sensitivity_labels.by_sensitivity_label_id(
                label_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_delegated_admin_relationships(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List delegated admin relationships."""

        request_config = request_configuration(
            self.client.tenant_relationships.delegated_admin_relationships, params
        )
        try:
            native_response = await self.client.tenant_relationships.delegated_admin_relationships.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_delegated_admin_relationship(
        self, rel_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific delegated admin relationship."""

        request_config = request_configuration(
            self.client.tenant_relationships.delegated_admin_relationships.by_delegated_admin_relationship_id(
                rel_id
            ),
            params,
        )
        try:
            native_response = await self.client.tenant_relationships.delegated_admin_relationships.by_delegated_admin_relationship_id(
                rel_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_print_document_upload_session(
        self,
        printer_id: str,
        print_job_id: str,
        print_document_id: str,
        document_name: str,
        content_type: str,
        size: int,
    ) -> dict[str, Any]:
        """Create the documented preauthenticated Universal Print upload session."""
        from msgraph.generated.models.print_document_upload_properties import (
            PrintDocumentUploadProperties,
        )
        from msgraph.generated.print.printers.item.jobs.item.documents.item.create_upload_session.create_upload_session_post_request_body import (
            CreateUploadSessionPostRequestBody,
        )

        try:
            properties = PrintDocumentUploadProperties(
                document_name=document_name,
                content_type=content_type,
                size=size,
            )
            body = CreateUploadSessionPostRequestBody(properties=properties)
            create_session = (
                self.client.print.printers.by_printer_id(printer_id)
                .jobs.by_print_job_id(print_job_id)
                .documents.by_print_document_id(print_document_id)
                .create_upload_session
            )
            request_config = request_configuration(create_session, verb="Post")
            native_response = await create_session.post(
                body, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def start_print_job(
        self, printer_id: str, print_job_id: str
    ) -> dict[str, Any]:
        """Start an uploaded Universal Print job."""

        try:
            start = (
                self.client.print.printers.by_printer_id(printer_id)
                .jobs.by_print_job_id(print_job_id)
                .start
            )
            request_config = request_configuration(start, verb="Post")
            native_response = await start.post(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    # An orchestrator: it sends the create_print_job and start_print_job POSTs
    # itself, so it declares the write verb it sends.
    @http_verb("POST")
    async def submit_print_document(
        self,
        printer_id: str,
        submission: Any,
        *,
        upload_transport: AsyncHttpTransport | None = None,
    ) -> dict[str, Any]:
        """Create, upload, and start one print job without exposing its upload URL."""
        from microsoft_agent.power_platform import (
            HttpxAsyncHttpTransport,
            upload_retry_policy,
        )
        from microsoft_agent.universal_print import (
            PRINT_UPLOAD_MAX_RETRIES,
            PrintDocumentSubmission,
            UniversalPrintUploader,
            validate_print_upload_url,
        )

        try:
            request = (
                submission
                if isinstance(submission, PrintDocumentSubmission)
                else PrintDocumentSubmission.model_validate(submission)
            )
            content = request.content_bytes()
        except (TypeError, ValueError) as exc:
            return {"error": str(exc), "stage": "validation"}

        job = await self.create_print_job(
            printer_id, {"configuration": request.configuration}
        )
        if "error" in job:
            return {"error": job["error"], "stage": "create_job"}
        job_id = job.get("id")
        documents = job.get("documents")
        if (
            not isinstance(job_id, str)
            or not isinstance(documents, list)
            or len(documents) != 1
            or not isinstance(documents[0], dict)
            or not isinstance(documents[0].get("id"), str)
        ):
            return {
                "error": "Microsoft Graph returned invalid print job metadata",
                "stage": "create_job",
            }
        document_id = documents[0]["id"]

        session = await self.create_print_document_upload_session(
            printer_id,
            job_id,
            document_id,
            request.document_name,
            request.content_type,
            len(content),
        )
        if "error" in session:
            return {"error": session["error"], "stage": "create_upload_session"}
        owned_transport: HttpxAsyncHttpTransport | None = None
        try:
            upload_url = validate_print_upload_url(session.get("uploadUrl"))
            transport = upload_transport
            if transport is None:
                owned_transport = HttpxAsyncHttpTransport(
                    service="microsoft_graph",
                    tls_profile=self.auth_manager.graph_tls_profile,
                    tls_profile_ref=self.auth_manager.graph_tls_profile_ref,
                    retry=upload_retry_policy(PRINT_UPLOAD_MAX_RETRIES),
                )
                transport = owned_transport
            uploader = UniversalPrintUploader(transport)
            uploaded = await uploader.upload(upload_url, content)
        except (TypeError, ValueError, RuntimeError) as exc:
            return {"error": str(exc), "stage": "upload_document"}
        finally:
            if owned_transport is not None:
                owned_transport.close()

        status = await self.start_print_job(printer_id, job_id)
        if "error" in status:
            return {"error": status["error"], "stage": "start_job"}
        return {
            "jobId": job_id,
            "documentId": document_id,
            "document": uploaded,
            "status": status,
        }
