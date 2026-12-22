# CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT — Implementation tasks

Governing spec: [spec.md](spec.md). Design: [plan.md](plan.md). Rows: [requirements.md](requirements.md).

Each task line reads `- [ ] T001 [P] [US1] <ID>-R012.4 description`. Tasks run producer first; a checked task has landed.

- [x] T001 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R001 Default content.
- [ ] T002 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R002 Destructive operations use the SDK's one declaration and guard
- [x] T003 [US2] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R003 The pack extends only the core ontology.
- [ ] T004 CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R004 Serve the surface through the package aggregator: keep the declaration module as the re-export, keep the served surface byte-identical and bind the differential test.
- [ ] T005 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005 Closed output models and explicit tool effects: one effect-declaration mechanism, closed named output models for configuration and credential-capable reads, and the enumeration table over every served tool.
- [x] T006 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006 Every Graph operation sends its request through one configuration helper, and no parameter is dropped.
- [x] T007 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007 The account operations run without a Graph client.
- [x] T008 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008 A failed Graph operation gives its status and code, and only the logger writes.
