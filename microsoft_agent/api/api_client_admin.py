from typing import Any

from scion_sdk.mcp.destructive import destructive_operation

from microsoft_agent.api._graph_models import (
    graph_model_from_dict,
)
from microsoft_agent.api._graph_requests import request_configuration
from microsoft_agent.api.api_client_base import MicrosoftGraphApiBase
from microsoft_agent.output_models import (
    DomainDnsRecord,
    GraphReadError,
    pick_page,
)
from microsoft_agent.tool_effects import http_verb


class MicrosoftGraphApiAdmin(MicrosoftGraphApiBase):
    async def list_service_health(self, params: dict | None = None) -> dict[str, Any]:
        """List service health overviews."""

        request_config = request_configuration(
            self.client.admin.service_announcement.health_overviews, params
        )
        try:
            native_response = (
                await self.client.admin.service_announcement.health_overviews.get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_service_health(
        self, service_name: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get service health for a specific service."""

        request_config = request_configuration(
            self.client.admin.service_announcement.health_overviews.by_service_health_id(
                service_name
            ),
            params,
        )
        try:
            native_response = await self.client.admin.service_announcement.health_overviews.by_service_health_id(
                service_name
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_service_health_issues(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List service health issues."""

        request_config = request_configuration(
            self.client.admin.service_announcement.issues, params
        )
        try:
            native_response = await self.client.admin.service_announcement.issues.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_service_health_issue(
        self, issue_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific service health issue."""

        request_config = request_configuration(
            self.client.admin.service_announcement.issues.by_service_health_issue_id(
                issue_id
            ),
            params,
        )
        try:
            native_response = await self.client.admin.service_announcement.issues.by_service_health_issue_id(
                issue_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_organization(self, params: dict | None = None) -> dict[str, Any]:
        """List organization properties."""

        request_config = request_configuration(self.client.organization, params)
        try:
            native_response = await self.client.organization.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_organization(
        self, org_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get organization by ID."""

        request_config = request_configuration(
            self.client.organization.by_organization_id(org_id), params
        )
        try:
            native_response = await self.client.organization.by_organization_id(
                org_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    @destructive_operation
    async def update_organization(
        self, org_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update organization properties."""
        from msgraph.generated.models.organization import Organization

        request_config = request_configuration(
            self.client.organization.by_organization_id(org_id), params, "Patch"
        )
        try:
            org = graph_model_from_dict(data, Organization)
            native_response = await self.client.organization.by_organization_id(
                org_id
            ).patch(org, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_domains(self, params: dict | None = None) -> dict[str, Any]:
        """List tenant domains."""

        request_config = request_configuration(self.client.domains, params)
        try:
            native_response = await self.client.domains.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_domain(
        self, domain_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get domain details."""

        request_config = request_configuration(
            self.client.domains.by_domain_id(domain_id), params
        )
        try:
            native_response = await self.client.domains.by_domain_id(domain_id).get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def create_domain(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Add a domain to the tenant."""
        from msgraph.generated.models.domain import Domain

        request_config = request_configuration(self.client.domains, params, "Post")
        try:
            domain = graph_model_from_dict(data, Domain)
            native_response = await self.client.domains.post(
                domain, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_domain(
        self, domain_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete a domain."""

        request_config = request_configuration(
            self.client.domains.by_domain_id(domain_id), params, "Delete"
        )
        try:
            native_response = await self.client.domains.by_domain_id(domain_id).delete(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return {"status": "deleted"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def verify_domain(
        self, domain_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Verify domain ownership."""

        request_config = request_configuration(
            self.client.domains.by_domain_id(domain_id).verify, params, "Post"
        )
        try:
            native_response = await self.client.domains.by_domain_id(
                domain_id
            ).verify.post(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    # Closed model: an allowlist pick, never a raw upstream body.
    async def list_domain_service_configuration_records(
        self, domain_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """List domain service configuration DNS records."""

        request_config = request_configuration(
            self.client.domains.by_domain_id(domain_id).service_configuration_records,
            params,
        )
        try:
            native_response = await self.client.domains.by_domain_id(
                domain_id
            ).service_configuration_records.get(request_configuration=request_config)
            native_response.raise_for_status()
            return pick_page(native_response.json(), DomainDnsRecord)
        except Exception as e:
            raise GraphReadError(
                "list_domain_service_configuration_records", e
            ) from None

    async def list_security_alerts(self, params: dict | None = None) -> dict[str, Any]:
        """List security alerts (v2)."""

        request_config = request_configuration(self.client.security.alerts_v2, params)
        try:
            native_response = await self.client.security.alerts_v2.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_security_alert(
        self, alert_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific security alert."""

        request_config = request_configuration(
            self.client.security.alerts_v2.by_alert_id(alert_id), params
        )
        try:
            native_response = await self.client.security.alerts_v2.by_alert_id(
                alert_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_security_alert(
        self, alert_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update a security alert (e.g. change status, assign)."""
        from msgraph.generated.models.security.alert import Alert

        request_config = request_configuration(
            self.client.security.alerts_v2.by_alert_id(alert_id), params, "Patch"
        )
        try:
            alert = graph_model_from_dict(data, Alert)
            native_response = await self.client.security.alerts_v2.by_alert_id(
                alert_id
            ).patch(alert, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_security_incidents(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List security incidents."""

        request_config = request_configuration(self.client.security.incidents, params)
        try:
            native_response = await self.client.security.incidents.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_security_incident(
        self, incident_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific security incident."""

        request_config = request_configuration(
            self.client.security.incidents.by_incident_id(incident_id), params
        )
        try:
            native_response = await self.client.security.incidents.by_incident_id(
                incident_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    async def update_security_incident(
        self, incident_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update a security incident."""
        from msgraph.generated.models.security.incident import Incident

        request_config = request_configuration(
            self.client.security.incidents.by_incident_id(incident_id), params, "Patch"
        )
        try:
            incident = graph_model_from_dict(data, Incident)
            native_response = await self.client.security.incidents.by_incident_id(
                incident_id
            ).patch(incident, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    async def run_hunting_query(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Run an advanced hunting query."""
        from msgraph.generated.security.microsoft_graph_security_run_hunting_query.run_hunting_query_post_request_body import (
            RunHuntingQueryPostRequestBody,
        )

        request_config = request_configuration(
            self.client.security.microsoft_graph_security_run_hunting_query,
            params,
            "Post",
        )
        try:
            body = graph_model_from_dict(data, RunHuntingQueryPostRequestBody)
            native_response = await self.client.security.microsoft_graph_security_run_hunting_query.post(
                body, request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_directory_audits(self, params: dict | None = None) -> dict[str, Any]:
        """List directory audit logs."""

        request_config = request_configuration(
            self.client.audit_logs.directory_audits, params
        )
        try:
            native_response = await self.client.audit_logs.directory_audits.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_directory_audit(
        self, audit_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific directory audit entry."""

        request_config = request_configuration(
            self.client.audit_logs.directory_audits.by_directory_audit_id(audit_id),
            params,
        )
        try:
            native_response = (
                await self.client.audit_logs.directory_audits.by_directory_audit_id(
                    audit_id
                ).get(request_configuration=request_config)
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_conditional_access_policies(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List conditional access policies."""

        request_config = request_configuration(
            self.client.identity.conditional_access.policies, params
        )
        try:
            native_response = (
                await self.client.identity.conditional_access.policies.get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_conditional_access_policy(
        self, policy_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific conditional access policy."""

        request_config = request_configuration(
            self.client.identity.conditional_access.policies.by_conditional_access_policy_id(
                policy_id
            ),
            params,
        )
        try:
            native_response = await self.client.identity.conditional_access.policies.by_conditional_access_policy_id(
                policy_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    @destructive_operation
    async def create_conditional_access_policy(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create a conditional access policy."""
        from msgraph.generated.models.conditional_access_policy import (
            ConditionalAccessPolicy,
        )

        request_config = request_configuration(
            self.client.identity.conditional_access.policies, params, "Post"
        )
        try:
            policy = graph_model_from_dict(data, ConditionalAccessPolicy)
            native_response = (
                await self.client.identity.conditional_access.policies.post(
                    policy, request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("PATCH")
    @destructive_operation
    async def update_conditional_access_policy(
        self, policy_id: str, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Update a conditional access policy."""
        from msgraph.generated.models.conditional_access_policy import (
            ConditionalAccessPolicy,
        )

        request_config = request_configuration(
            self.client.identity.conditional_access.policies.by_conditional_access_policy_id(
                policy_id
            ),
            params,
            "Patch",
        )
        try:
            policy = graph_model_from_dict(data, ConditionalAccessPolicy)
            native_response = await self.client.identity.conditional_access.policies.by_conditional_access_policy_id(
                policy_id
            ).patch(policy, request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("DELETE")
    async def delete_conditional_access_policy(
        self, policy_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Delete a conditional access policy."""

        request_config = request_configuration(
            self.client.identity.conditional_access.policies.by_conditional_access_policy_id(
                policy_id
            ),
            params,
            "Delete",
        )
        try:
            native_response = await self.client.identity.conditional_access.policies.by_conditional_access_policy_id(
                policy_id
            ).delete(request_configuration=request_config)
            native_response.raise_for_status()
            return {"status": "deleted"}
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_access_reviews(self, params: dict | None = None) -> dict[str, Any]:
        """List access review definitions."""

        request_config = request_configuration(
            self.client.identity_governance.access_reviews.definitions, params
        )
        try:
            native_response = (
                await self.client.identity_governance.access_reviews.definitions.get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_access_review(
        self, review_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific access review definition."""

        request_config = request_configuration(
            self.client.identity_governance.access_reviews.definitions.by_access_review_schedule_definition_id(
                review_id
            ),
            params,
        )
        try:
            native_response = await self.client.identity_governance.access_reviews.definitions.by_access_review_schedule_definition_id(
                review_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_entitlement_access_packages(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List entitlement management access packages."""

        request_config = request_configuration(
            self.client.identity_governance.entitlement_management.access_packages,
            params,
        )
        try:
            native_response = await self.client.identity_governance.entitlement_management.access_packages.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_lifecycle_workflows(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List lifecycle management workflows."""

        request_config = request_configuration(
            self.client.identity_governance.lifecycle_workflows.workflows, params
        )
        try:
            native_response = (
                await self.client.identity_governance.lifecycle_workflows.workflows.get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_directory_roles(self, params: dict | None = None) -> dict[str, Any]:
        """List directory roles."""

        request_config = request_configuration(self.client.directory_roles, params)
        try:
            native_response = await self.client.directory_roles.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_directory_role(
        self, role_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific directory role."""

        request_config = request_configuration(
            self.client.directory_roles.by_directory_role_id(role_id), params
        )
        try:
            native_response = await self.client.directory_roles.by_directory_role_id(
                role_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_directory_role_templates(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """List directory role templates."""

        request_config = request_configuration(
            self.client.directory_role_templates, params
        )
        try:
            native_response = await self.client.directory_role_templates.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_authorization_policy(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """Get the authorization policy."""

        request_config = request_configuration(
            self.client.policies.authorization_policy, params
        )
        try:
            native_response = await self.client.policies.authorization_policy.get(
                request_configuration=request_config
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_admin_consent_policy(
        self, params: dict | None = None
    ) -> dict[str, Any]:
        """Get the admin consent request policy."""

        request_config = request_configuration(
            self.client.policies.admin_consent_request_policy, params
        )
        try:
            native_response = (
                await self.client.policies.admin_consent_request_policy.get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_role_definitions(self, params: dict | None = None) -> dict[str, Any]:
        """List role definitions."""

        request_config = request_configuration(
            self.client.role_management.directory.role_definitions, params
        )
        try:
            native_response = (
                await self.client.role_management.directory.role_definitions.get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_role_definition(
        self, role_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific role definition."""

        request_config = request_configuration(
            self.client.role_management.directory.role_definitions.by_unified_role_definition_id(
                role_id
            ),
            params,
        )
        try:
            native_response = await self.client.role_management.directory.role_definitions.by_unified_role_definition_id(
                role_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def list_role_assignments(self, params: dict | None = None) -> dict[str, Any]:
        """List role assignments."""

        request_config = request_configuration(
            self.client.role_management.directory.role_assignments, params
        )
        try:
            native_response = (
                await self.client.role_management.directory.role_assignments.get(
                    request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    async def get_role_assignment(
        self, assignment_id: str, params: dict | None = None
    ) -> dict[str, Any]:
        """Get a specific role assignment."""

        request_config = request_configuration(
            self.client.role_management.directory.role_assignments.by_unified_role_assignment_id(
                assignment_id
            ),
            params,
        )
        try:
            native_response = await self.client.role_management.directory.role_assignments.by_unified_role_assignment_id(
                assignment_id
            ).get(request_configuration=request_config)
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}

    # Row: CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005
    @http_verb("POST")
    @destructive_operation
    async def create_role_assignment(
        self, data: dict[str, Any], params: dict | None = None
    ) -> dict[str, Any]:
        """Create a role assignment."""
        from msgraph.generated.models.unified_role_assignment import (
            UnifiedRoleAssignment,
        )

        request_config = request_configuration(
            self.client.role_management.directory.role_assignments, params, "Post"
        )
        try:
            assignment = graph_model_from_dict(
                {"directoryScopeId": "/", **data}, UnifiedRoleAssignment
            )
            native_response = (
                await self.client.role_management.directory.role_assignments.post(
                    assignment, request_configuration=request_config
                )
            )
            native_response.raise_for_status()
            return native_response.json()
        except Exception as e:
            print(f"Operation failed: {type(e).__name__}")
            return {"error": "Operation failed"}
