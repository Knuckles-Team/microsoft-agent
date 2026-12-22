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
- **FR-003**: Closed output models and explicit tool effects. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005`.
- **FR-004**: Every Graph operation sends its request and drops no parameter. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006`.
- **FR-005**: The account operations work before anyone is signed in. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007`.
- **FR-006**: A failed Graph operation gives its status and code, and only the logger writes. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008`.

## Success Criteria

- **SC-001**: `resources/list` includes `skill://` and `ontology://`; `prompts/list` includes each packaged prompt. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R001`.
- **SC-002**: The served Turtle declares none of the listed core terms. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R003`.
- **SC-003**: every read tool returning configuration or credential-capable data has a closed named output model; value-bearing tools are destructive; every write tool is explicitly declared destructive. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005`.
- **SC-004**: Every Graph operation sends one request through the real SDK client, and each parameter is in the request or refused. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006`.
- **SC-005**: The served login succeeds from a signed-out state. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007`.
- **SC-006**: Every operation answers a refusal with its status and code and writes nothing to standard output. Rows: `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008`.

## Assumptions

- The `microsoft-agent` package keeps the entry point and module layout named in the rows.
- The shared SDK supplies the transport, authentication, retry and certification helpers the rows reuse.

## Overlap check

- `nextcloud-agent` serves files, calendars and shares of a self-hosted server. It reaches neither Microsoft Graph, Intune nor Power Platform.
- `atlassian-agent` serves issues and pages. It shares only the core person and event classes with this connector.
- Neither can carry these operations: Microsoft Graph needs its own identity platform, permission scopes and throttling rules, so this connector stays separate.

## Cross-connector use cases

The Microsoft Graph classes join with the classes other fleet connectors serve through the keyed opaque identifiers the core ontology carries; each competency question joins the microsoft pack with the atlassian-agent and nextcloud-agent packs, which extend the same core classes. Instances use keyed opaque identifiers; provider names, addresses and content are not properties in this projection.

### CQ-1 Which people who sent or received a Microsoft mail message also report Jira issues or hold a nextcloud identity?

- Join keys: the keyed opaque person identifier the core Person node carries; the atlassian-agent issue reporter and the nextcloud-agent identity user resolve to the same keyed person node
- OWL: the microsoft sentBy and sentTo properties relate core:Message to core:Person; the atlassian reportedBy property relates an Issue to core:Person; the microsoft organizedBy and hasAttendee properties relate core:Event to core:Person
- SHACL: a message or event node declares only the structural properties of the connector pack, and each sentBy, sentTo, organizedBy and hasAttendee edge targets a keyed core:Person node; no property carries a name, address or display value
- UQL: SELECT ?m ?p WHERE { ?m a core:Message ; microsoft:sentBy ?p }

### CQ-2 Which Microsoft drive items are files the nextcloud-agent pack versions or shares, and which people own them?

- Join keys: the keyed opaque file identifier the core File node carries; the microsoft DriveItem and the nextcloud-agent FileVersion and TrashItem subclasses resolve to the same keyed file node
- OWL: the microsoft DriveItem is a subclass of core:File; the nextcloud FileVersion and TrashItem are subclasses of core:File; the microsoft ownedByPerson property relates core:File to core:Person
- SHACL: every drive item declares its ownership through the ownedByPerson edge to a keyed core:Person node; filenames, URLs and attachment bytes are not properties
- UQL: SELECT ?d ?p WHERE { ?d a microsoft:DriveItem ; microsoft:ownedByPerson ?p }

### CQ-3 Which Microsoft calendar events were organized or attended by the people whose work the atlassian-agent pack tracks?

- Join keys: the keyed opaque person identifier of the core Person node; the microsoft event organizer and attendee edges and the atlassian issue reporter resolve to the same keyed person node
- OWL: the microsoft organizedBy and hasAttendee properties relate core:Event to core:Person; the atlassian reportedBy property relates an Issue to core:Person; the shared core Event and Person nodes make the join reachable
- SHACL: an event node declares only the structural organizer and attendee edges, each targeting a keyed core:Person node; event titles, times and attendee addresses are not properties
- UQL: SELECT ?e ?p WHERE { ?e a core:Event ; microsoft:organizedBy ?p }

## Traceability

| Label | Rows | Design section | Test ID | Evidence |
|---|---|---|---|---|
| FR-001 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R001` | plan.md Production caller chain | T-001 | tests/test_default_content_surfaces.py::test_default_content_surfaces |
| FR-002 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R003` | plan.md Production caller chain | T-003 | tests/test_ontology_extends_core.py::test_pack_declares_no_core_term |
| FR-003 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005` | plan.md Production caller chain | T-005 | tests/test_served_effects.py::test_every_served_tool_declares_its_effect |
| FR-004 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006` | plan.md Production caller chain | T-006 | tests/test_graph_requests.py::test_every_operation_sends_one_graph_request |
| FR-005 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007` | plan.md Production caller chain | T-007 | tests/test_account_operations.py::test_the_served_login_signs_in_from_a_signed_out_state |
| FR-006 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008` | plan.md Production caller chain | T-008 | tests/test_graph_requests.py::test_a_failed_operation_says_why_and_nothing_private |
