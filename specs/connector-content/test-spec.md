# CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT — Test specification

Governing spec: [spec.md](spec.md).

| Test ID | Requirement | Proving test | Expected observation |
|---|---|---|---|
| T-001 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R001` | `tests/test_default_content_surfaces.py::test_default_content_surfaces` | `resources/list` includes `skill://` and `ontology://`; `prompts/list` includes each packaged prompt. |
| T-002 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R002` | `tests/test_destructive_declaration.py::test_destructive_tools_are_declared_and_take_confirm` | Each destructive tool is served with `destructiveHint` true and a `confirm` argument, none has an allow argument, and a hand-written destructive tool refuses without confirmation and sends no request. |
| T-003 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R003` | `tests/test_ontology_extends_core.py::test_pack_declares_no_core_term` | The served Turtle declares none of the listed core terms. |
| T-005 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005` | `tests/test_served_effects.py::test_every_served_tool_declares_its_effect` (planned) | Every served tool appears in the explicit tool-to-effect table and is served with the declared effect; write tools pass `is_declared_destructive`; configuration and credential-capable read tools serve closed named output models with the asserted fixed field names, and a fake upstream payload's extra secret-like field (minted at run time) is dropped. |
| T-006 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006` | `tests/test_graph_requests.py::test_every_operation_sends_one_graph_request` | Every Graph operation sends one request through the real SDK client on a recording transport; a parameter is in the request or refused unsent. |
| T-007 | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007` | `tests/test_account_operations.py::test_the_served_login_signs_in_from_a_signed_out_state` | The served login signs in without a token and without a Graph client; the prompt is not on standard output. |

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
| `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R005` | n/a: the row declares served effects and narrows returned bodies, it takes no tool input. | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R002` (the mechanism rides the SDK declaration and annotation API of the pinned scion-sdk line). | n/a: the import-time loop runs once before any registration and holds no shared state. | n/a: the allowlist pick is a pure function of an object body; a body that is not a Graph reply is an error. | n/a: applying the declaration twice sets the same flag; the loop is idempotent. | n/a: the loop is in-process work over the client classes and the pick adds no I/O. | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R002` (the declaration arms the runtime confirmation gate for every write; a read is never armed). | n/a: the mechanism is additive; a rollback restores the SDK default annotations and the check reports the open schemas again. |
| `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006` | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006` (an unknown parameter or a value of the wrong type is refused and no request is sent). | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006` (a failure status is an error reply). | n/a: each call builds its own configuration and shares no state. | n/a: the reply is the body Graph sent, unchanged. | n/a: the helper sends nothing itself, so it repeats nothing. | n/a: the helper is in-process work; the HTTP client keeps its own time limit. | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R006` (the adapter keeps the credential and the allowed host of the client). | n/a: a rollback restores the earlier calls; no stored state changes. |
| `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007` | n/a: the operations take a flag, a search text and a limit from the served schema. | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007` (a login the identity service refuses is the typed error of the authentication manager). | n/a: the authentication manager is the one shared state and keeps its own rules. | n/a: the reply is the state of the authentication manager. | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007` (a second login without `force` answers that the caller is signed in). | n/a: the identity library sets the time limit of an interactive login. | `CONN-MICROSOFT-AGENT-CONNECTOR-CONTENT-R007` (a Graph operation still refuses a caller without a token). | n/a: no stored state changes; a rollback brings back the sign-in demand. |
