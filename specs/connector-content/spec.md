# CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT — The connector serves its packaged content

Owner: microsoft-agent. Cross-repo IDs: `SCION-CONNECTOR-CONTROL-R071`, `SCION-CONNECTOR-CONTROL-R073`.

## Purpose and user stories

The `microsoft-mcp` server serves its packaged skills, prompts and ontology to any client, with no wiring of its own.

## Delivery mapping

Component: microsoft-agent connector
Part: conn.business.microsoft-agent — microsoft-agent

Code: ../../microsoft_agent/__init__.py

## Why a new spec

Searched `specs/` of `microsoft-agent` with `git grep` for the terms of this spec. No other spec of this repository owns the capability, so this spec owns it.

## User Scenarios & Testing

### User Story 1 - Default content (Priority: P1)

The fleet operator and the engine rely on this behaviour of `microsoft-agent`: `pyproject.toml` declares `microsoft-mcp` as the single `scion_sdk.connector` entry point. It is proven independently of the other stories.

**Acceptance Scenarios**:

1. **Given** the `microsoft-agent` connector built from the default branch, **When** `tests/test_default_content_surfaces.py::test_default_content_surfaces` runs, **Then** `resources/list` includes `skill://` and `ontology://`; `prompts/list` includes each packaged prompt.

### User Story 2 - The pack extends only the core ontology (Priority: P1)

The fleet operator and the engine rely on this behaviour of ``: its pack adds terms under the core ontology and declares no second copy of a core term. It is proven independently of the other stories.

**Acceptance Scenarios**:

1. **Given** the `` connector built from the default branch, **When** `tests/test_ontology_extends_core.py::test_pack_declares_no_core_term` runs, **Then** the served Turtle declares none of the listed core terms.

### Edge Cases

- The vendor service is unreachable or rejects the credential: the connector returns the SDK typed error and never a partial result.
- An argument outside the documented inputs is refused with the SDK typed refusal and causes no effect on the vendor service.

## Requirements

- **FR-001**: Default content. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R001`.
- **FR-002**: The pack extends only the core ontology. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R003`.
- **FR-003**: Microsoft Graph operator agent. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005`.
- **FR-004**: Collaboration manager agent. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006`.
- **FR-005**: Document author agent. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007`.
- **FR-006**: Endpoint and automation engineer agent: operate managed devices, automations and printers within the allowlists. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008`.
- **FR-007**: Identity administrator agent. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R009`.
- **FR-008**: Mailbox and calendar coordinator agent. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R010`.
- **FR-009**: Security and compliance analyst agent. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R011`.

## Success Criteria

- **SC-001**: `resources/list` includes `skill://` and `ontology://`; `prompts/list` includes each packaged prompt. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R001`.
- **SC-002**: The served Turtle declares none of the listed core terms. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R003`.
- **SC-003**: The prompt `microsoft-agent-operator` is named by exactly one row that states its outcome, tools, changes, approvals and refusals. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005`.
- **SC-004**: The prompt `microsoft-collaboration-manager` is named by exactly one row that states its outcome, tools, changes, approvals and refusals. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006`.
- **SC-005**: The prompt `microsoft-document-author` is named by exactly one row that states its outcome, tools, changes, approvals and refusals. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007`.
- **SC-006**: The prompt `microsoft-endpoint-engineer` is named by exactly one row that states its outcome, tools, changes, approvals and refusals. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008`.
- **SC-007**: The prompt `microsoft-identity-administrator` is named by exactly one row that states its outcome, tools, changes, approvals and refusals. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R009`.
- **SC-008**: The prompt `microsoft-mailbox-coordinator` is named by exactly one row that states its outcome, tools, changes, approvals and refusals. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R010`.
- **SC-009**: The prompt `microsoft-security-analyst` is named by exactly one row that states its outcome, tools, changes, approvals and refusals. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R011`.

## Assumptions

- The `microsoft-agent` package keeps the entry point and module layout named in the rows.
- The shared SDK supplies the transport, authentication, retry and certification helpers the rows reuse.

## Traceability

| Label | Rows | Design section | Test ID | Evidence |
|---|---|---|---|---|
| FR-001 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R001` | plan.md Production caller chain | T-001 | tests/test_default_content_surfaces.py::test_default_content_surfaces |
| FR-002 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R003` | plan.md Production caller chain | T-003 | tests/test_ontology_extends_core.py::test_pack_declares_no_core_term |
| FR-003 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005` | [plan.md](plan.md) | T-004 | [test-spec.md](test-spec.md) |
| FR-004 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006` | [plan.md](plan.md) | T-005 | [test-spec.md](test-spec.md) |
| FR-005 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007` | [plan.md](plan.md) | T-006 | [test-spec.md](test-spec.md) |
| FR-006 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008` | [plan.md](plan.md) | T-007 | [test-spec.md](test-spec.md) |
| FR-007 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R009` | [plan.md](plan.md) | T-008 | [test-spec.md](test-spec.md) |
| FR-008 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R010` | [plan.md](plan.md) | T-009 | [test-spec.md](test-spec.md) |
| FR-009 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R011` | [plan.md](plan.md) | T-010 | [test-spec.md](test-spec.md) |
