# CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT — Implementation tasks

Governing spec: [spec.md](spec.md). Design: [plan.md](plan.md). Rows: [requirements.md](requirements.md).

Each task line reads `- [ ] T001 [P] [US1] <ID>-R012.4 description`. Tasks run producer first; a checked task has landed.

- [x] T001 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R001 Default content.
- [ ] T002 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R002 Destructive operations use the SDK's one declaration and guard
- [x] T003 [US2] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R003 The pack extends only the core ontology.
- [ ] T004 CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R004 Serve the surface through the package aggregator: keep the declaration module as the re-export, keep the served surface byte-identical and bind the differential test.
- [ ] T005 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005 Microsoft Graph operator agent.
- [ ] T006 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006 Collaboration manager agent.
- [ ] T007 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007 Document author agent.
- [ ] T008 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R008 Endpoint and automation engineer agent: operate managed devices, automations and printers within the allowlists.
- [ ] T009 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R009 Identity administrator agent.
- [ ] T010 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R010 Mailbox and calendar coordinator agent.
- [ ] T011 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R011 Security and compliance analyst agent.
- [ ] T012 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R012 The connector declares what it provides to the core.
- [x] T013 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R013 Every tool is served in the `microsoft_` scheme, once.
- [ ] T014 [US1] CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R021 Every hand-written tool states its effect: read, write or destructive.
