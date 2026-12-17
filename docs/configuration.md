# Configuration, trust, and privacy

This page is the operator contract for `microsoft-agent`. Package-specific identity
and policy values are loaded through validated Microsoft settings; shared model,
graph, MCP, trust, observability, and secret references use the Scion SDK
configuration boundary. Runtime values must be injected by the launcher or an
external AgentConfig profile. They do not belong in source, packaged skill content,
traces, or generated reports.

## Capability configuration

The current capability surface is defined by three versioned artifacts:

- the action-routed MCP tools described in the README and `docs/usage.md`;
- the single canonical `microsoft-agent-operations` skill;
- `connector_manifest.yml` and its ontology, mappings, shapes, fixtures,
  migrations, tool-schema fingerprints, and certification metadata.

Treat those artifacts as a unit during release and deployment. Do not enable a
skill whose certification or tool-schema fingerprint does not match the installed
package. Delegated agents use the current compact/intent-oriented surface; there is
no parallel per-operation compatibility surface.

## AgentConfig and doctor

The deployment profile owns shared configuration, including graph-engine mode and
endpoint, model providers, Langfuse, TLS trust, secret references, workspace policy,
and MCP caller authentication. Microsoft-specific identity and capability keys may
be provided as environment projections of that profile. Doctor output must report
only readiness, selected modes, enabled groups, and opaque configuration origins;
it must never print values, endpoints, credentials, personal paths, or token claims.

Run the Scion SDK doctor after any configuration change and before starting a
network listener. A missing identity coordinate, unreadable trust reference,
unavailable optional dependency, or invalid integration profile is a failed
readiness gate, not a reason to select a fallback mode.

## Microsoft settings reference

Every Microsoft-specific setting is read from the environment (or the AgentConfig
projection of it) by `microsoft_agent/settings.py` and
`microsoft_agent/integration_config.py`; `.env.example` is the template. Blank
means unset. Required identity values are enforced per mode; see
[Authentication](authentication.md).

| Setting | Default | Meaning |
|---|---|---|
| `MICROSOFT_TENANT_ID`, `MICROSOFT_CLIENT_ID` | none | Entra tenant and application (client) ID. No client ID is baked in. |
| `MICROSOFT_AUTHORITY_HOST` | `https://login.microsoftonline.com` | Entra authority host. |
| `MICROSOFT_GRAPH_BASE_URL` | `https://graph.microsoft.com/v1.0` | Graph endpoint. |
| `MICROSOFT_GRAPH_TLS_PROFILE`, `MICROSOFT_GRAPH_TLS_PROFILE_REF` | none | Graph trust profile (see TLS trust). |
| `MICROSOFT_AUTH_MODE` | `delegated` | `delegated`, `application`, `on_behalf_of`, `external_token`, `managed_identity` or `workload_identity`. |
| `MICROSOFT_LOGIN_METHOD` | `auto` | Delegated login method. |
| `MICROSOFT_ENABLE_BROKER` | `true` | Use the Windows broker for delegated login. |
| `MICROSOFT_ALLOW_DEVICE_CODE` | `false` | Opt in to device-code login. |
| `MICROSOFT_REQUIRE_SECURE_CACHE` | `true` | Fail delegated login when OS secret storage is unavailable; set `false` only for an explicit memory-only session. |
| `MICROSOFT_PERMISSION_PROFILES` | `productivity,collaboration` | Additive permission profiles. |
| `MICROSOFT_GRAPH_SCOPES` | none | Extra reviewed scopes not covered by a profile. |
| `MICROSOFT_ENABLED_TOOL_GROUPS` | `misc,auth,meta,mail,files,calendar,notes,tasks,contacts,user,chat,teams,sites,search,groups,communications,documents,power_platform,windows,intune` | Tool groups that are registered. Side effects stay off until `MICROSOFT_ALLOW_WRITES` is true. |
| `MICROSOFT_ALLOW_WRITES` | `false` | Enable tools that change data. |
| `MICROSOFT_CLIENT_CERTIFICATE_PATH`, `MICROSOFT_CLIENT_CERTIFICATE_THUMBPRINT`, `MICROSOFT_CLIENT_CERTIFICATE_PASSWORD_REF` | none | Certificate credential for `application` mode (preferred over a secret). |
| `MICROSOFT_CLIENT_SECRET_REF` | none | Reference to the client secret for `application` mode. |
| `MICROSOFT_MANAGED_IDENTITY_CLIENT_ID` | none | Optional user-assigned managed identity. |
| `MICROSOFT_WORKLOAD_IDENTITY_TOKEN_FILE`, `AZURE_FEDERATED_TOKEN_FILE` | none | Federated token file for `workload_identity`; either is accepted. |
| `MICROSOFT_INGESTION_PSEUDONYMIZATION_KEY_REF` | none | Required only for graph projection; see Privacy. |
| `MICROSOFT_INTEGRATIONS_CONFIG_PATH` | none | External profile for Power Platform, Intune and Windows companion allowlists. |
| `MICROSOFT_DOCUMENT_ARTIFACT_ROOT`, `MICROSOFT_DOCUMENT_TEMPLATE_ROOT` | none | Output and template roots for generated documents. |
| `MICROSOFT_DATAVERSE_ENVIRONMENT_URL`, `MICROSOFT_DATAVERSE_AUDIENCE` | none | Dataverse environment and token audience. |
| `MICROSOFT_POWER_AUTOMATE_NAMED_FLOWS_JSON` | `{}` | JSON object of named flows. |
| `MICROSOFT_POWER_PLATFORM_ALLOW_LIFECYCLE_CHANGES` | `false` | Allow activating and deactivating flows. |
| `MICROSOFT_OFFICE_ADDIN_ORIGINS` | none | Allowed Office add-in origins. |
| `MICROSOFT_COMPANION_TLS_PROFILE`, `MICROSOFT_COMPANION_TLS_PROFILE_REF` | none | Windows companion relay trust profile. |

The Dataverse and Power Platform environment settings above build the `power_platform`
integration object only when `MICROSOFT_DATAVERSE_ENVIRONMENT_URL` is set and
the integration file does not already define one.

Each tool domain also has a registration toggle named `<DOMAIN>TOOL` (for
example `MAILTOOL` and `CALENDARTOOL`, listed in `.env.example`); set it to
`false` to suppress that domain.

## Runtime values and secrets

- Provide service endpoints, tenant identifiers, credentials, and model keys
  through environment variables or a mounted secret provider.
- Use non-personal agent aliases and opaque tenant/correlation identifiers.
- Keep developer directories, workstation names, and deployment hostnames out
  of checked-in configuration.
- Bind network transports to an explicitly chosen interface and require the
  deployment's MCP authentication policy before accepting remote traffic.
- Enable optional agent, embedding, evolution, or observability features only
  when their dependencies and backends are configured and healthy.

The checked-in examples use `localhost` for loopback-only development and
`example.invalid` for replaceable network endpoints. Neither value is a
production default.

## TLS trust

Microsoft Graph transport resolves `MICROSOFT_GRAPH_TLS_PROFILE` or
`MICROSOFT_GRAPH_TLS_PROFILE_REF` through the shared Scion SDK TLS profile
boundary. Power Platform and Windows companion configuration objects accept the
same mutually exclusive `tls_profile` and `tls_profile_ref` fields. Profile names,
secret references, trust material, and service authorities remain deployment
configuration; the package does not contain an environment profile.

Verification and hostname checks remain mandatory for system trust, private
certificate authorities, and mTLS. Provider clients disable redirects and ambient
proxy inheritance and use the shared DNS-pinned egress transport. A private Power
Platform or companion authority is admitted only when it is the exact authority in
the validated external integration configuration. Microsoft Graph and its opaque
upload-session URLs do not receive a checked-in host allowlist; public address
validation, DNS pinning, preserved Host/SNI, and connected-peer verification are
enforced when the connection is opened.

Certificate verification is required. For a private certificate authority,
mount a PEM bundle containing the required intermediate and root certificates,
then configure the client environment with `SSL_CERT_FILE` and, for
Requests-compatible clients, `REQUESTS_CA_BUNDLE`. When `uvx` must use the
native platform trust store while resolving packages, set `UV_NATIVE_TLS=true`.

Do not disable verification to work around an incomplete server chain. Keep CA
bundle locations environment-configured and stable for the runtime; never embed
a workstation path or certificate material in MCP configuration.

## Privacy and data governance

The default observability posture is metadata-only. Do not persist prompts,
message bodies, tool inputs/results, document content, raw traces, credentials,
local paths, hostnames, or personal identity unless an approved data contract
explicitly requires it. Keep Langfuse or OTLP content capture disabled unless a
reviewed retention and access policy authorizes it.

When connector ingestion is enabled, each change must carry tenant, ACL,
classification, retention, provenance, and checkpoint/delta metadata. Reject or
quarantine records that cannot satisfy that contract; never silently widen a
tenant scope. Logs and reports should contain counts, status, and opaque
references only.

Microsoft projection also requires
`MICROSOFT_INGESTION_PSEUDONYMIZATION_KEY_REF`, resolved from AgentConfig or a secret
store. It must contain at least 32 bytes and must not be reused as an identity
credential. Only keyed opaque node identifiers and structural relationships may
cross the projection boundary; Microsoft content and identity fields remain
transient.

## Deployment verification

1. Validate the capability bundle and skill metadata against the installed tool
   schemas.
2. Confirm required secrets are present without printing their values.
3. Check the complete TLS chain with certificate verification enabled.
4. Exercise health/readiness and one least-privilege read operation.
5. Confirm traces arrive under the expected opaque tenant/run identifiers and
   contain no captured content.
6. Record only sanitized pass/fail evidence and version identifiers.
