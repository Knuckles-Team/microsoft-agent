# CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT — Test specification

Governing spec: [spec.md](spec.md).

| Test ID | Requirement | Proving test | Expected observation |
|---|---|---|---|
| T-001 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R001` | `tests/test_default_content_surfaces.py::test_default_content_surfaces` | `resources/list` includes `skill://` and `ontology://`; `prompts/list` includes each packaged prompt. |
| T-002 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R002` | `tests/test_destructive_declaration.py::test_destructive_tools_are_declared_and_take_confirm` | Each destructive tool is served with `destructiveHint` true and a `confirm` argument, none has an allow argument, and a hand-written destructive tool refuses without confirmation and sends no request. |
| T-003 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R003` | `tests/test_ontology_extends_core.py::test_pack_declares_no_core_term` | The served Turtle declares none of the listed core terms. |
| T-005 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005` | `tests/test_served_effects.py::test_every_served_tool_declares_its_effect` (planned) | Every served tool appears in the explicit tool-to-effect table and is served with the declared effect; write tools pass `is_declared_destructive`; configuration and credential-capable read tools serve closed named output models with the asserted fixed field names, and a fake upstream payload's extra secret-like field (minted at run time) is dropped. |

## Negative and boundary cases

Each proving test above includes the refusal or error case that its row names. A vendor outage or an unauthorised call must return the SDK typed error.

## Quality and release proof

Run `uv run pytest tests` and `pre-commit run --all-files` from the repository root. A planned test is added by the code change that lands the row.

## Row test entries

- `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R004`: `tests/test_surface_aggregator.py::test_the_served_surface_is_byte_identical` (planned): the served surface reads byte-identical through the declaration module alone and through the aggregator's reachable modules.

## Failure modes

| Row | Invalid input | Missing dependency | Concurrency or race | Partial failure | Retry and idempotency | Timeout or limit | Authz boundary | Upgrade, migration, rollback |
|---|---|---|---|---|---|---|---|---|
| `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R004` | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R004` (a malformed aggregator re-export refuses at the reader, naming the module and the line). | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R004` (the reader follows the aggregator's in-package imports; without the reachable modules it reads nothing rather than a partial surface). | n/a: the audit reads the package offline and holds no shared state. | n/a: the audit reads every reachable module in one run and reports all gaps at once. | n/a: the read is deterministic over the package content. | n/a: the read sets no limit and walks the package only. | n/a: the audit reads the package and holds no credentials. | n/a: the re-export is a module shape inside the package; a rollback restores the single-module declaration file. |
| `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005` | n/a: the row declares served effects and narrows returned bodies, it takes no tool input. | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R002` (the mechanism rides the SDK declaration and annotation API of the pinned scion-sdk line). | n/a: the import-time loop runs once before any registration and holds no shared state. | n/a: the allowlist pick is a pure function of an object body; a non-object upstream body passes through the model unchanged. | n/a: applying the declaration twice sets the same flag; the loop is idempotent. | n/a: the loop is in-process work over the client classes and the pick adds no I/O. | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R002` (the declaration arms the runtime confirmation gate for every write; a read is never armed). | n/a: the mechanism is additive; a rollback restores the SDK default annotations and the check reports the open schemas again. |
