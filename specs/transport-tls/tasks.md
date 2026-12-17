# CONN-MICROSOFT-AGENT-TRANSPORT-TLS — Implementation tasks

Governing spec: [spec.md](spec.md). Design: [plan.md](plan.md). Rows: [requirements.md](requirements.md).

Each task line reads `- [ ] T001 [P] [US1] <ID>-R012.4 description`. Tasks run producer first; a checked task has landed.

- [x] T001 [US1] CONN-MICROSOFT-AGENT-TRANSPORT-TLS-R001 Profile-built context.
- [x] T002 [US2] CONN-MICROSOFT-AGENT-TRANSPORT-TLS-R002 No hand-built contexts.
- [ ] T003 [US1] CONN-MICROSOFT-AGENT-TRANSPORT-TLS-R003 Adopt scion-sdk 0.10.0 import paths. Size: S, 1 PR, 30 minutes.
- [x] T004 [US1] CONN-MICROSOFT-AGENT-TRANSPORT-TLS-R004 Run on the scion-sdk the connector declares: bind the installed-version test.
