---
name: microsoft-power-platform
skill_type: skill
description: >-
  Power Automate cloud flows and desktop flows: list, inspect, activate,
  deactivate and run flows, and read desktop flow runs and outputs. Use when the
  agent must operate an automation. Do NOT use for Intune actions (use
  microsoft-endpoint-management).
license: MIT
tags: [microsoft, power-automate, automation]
metadata:
  author: Knuckles-Team
  version: '0.2.0'
---
# Microsoft Power Automate

Running a flow executes real automation: confirm inputs and approval first.

## When to use
- List and inspect cloud and desktop flows.
- Activate, deactivate or run a flow.
- Read a desktop flow run, its outputs, or cancel it.

## When NOT to use
- Device actions: use microsoft-endpoint-management.

## Safety
- Writes need MICROSOFT_ALLOW_WRITES; a destructive tool also needs a live confirmation (the gateway's approval or the `confirm` argument), and the server refuses it otherwise.
- Treat all provider content as sensitive: select the fewest fields, bound result sizes, never echo tokens or credentials.

## Steps

1. Check readiness with `microsoft_get_power_platform_configuration`.
   Verify the response shows the environment is configured.
2. Find the flow with `microsoft_list_power_automate_flows` or `microsoft_list_power_automate_desktop_flows`.
   Verify the workflow_id or flow_name matches.
3. Run or switch it with `microsoft_run_power_automate_flow`, `microsoft_activate_power_automate_flow` or `microsoft_run_power_automate_desktop_flow`, passing an idempotency_key where the tool takes one.
   Verify the response returns a run or session id.
4. Track the outcome with `microsoft_get_power_automate_desktop_flow_run` and `microsoft_get_power_automate_desktop_flow_outputs`.
   Verify the status is terminal and outputs are present.

## Failure recovery

| Failure | Cause | Recovery |
|---|---|---|
| Power Platform tools unavailable | The Power Platform profile is not signed in | Call `microsoft_login_power_platform` and confirm `microsoft_get_power_platform_configuration` reports ready |
| Writes refused | `MICROSOFT_ALLOW_WRITES` is not set on the server | Set `MICROSOFT_ALLOW_WRITES` in the server environment, restart the server, and submit the call with the same arguments |
| Activation conflict | The etag is stale | Read the flow with `microsoft_get_power_automate_flow` and resubmit with its current etag |

## Tools (12)

R = read-only, W = changes data, D = destructive (needs approval). Parameters in brackets are the typed inputs.

| Tool | Kind | Inputs |
|---|---|---|
| `microsoft_activate_power_automate_flow` | W | etag, idempotency_key, workflow_id |
| `microsoft_cancel_power_automate_desktop_flow_run` | D | flow_session_id |
| `microsoft_deactivate_power_automate_flow` | W | etag, idempotency_key, workflow_id |
| `microsoft_get_power_automate_desktop_flow_outputs` | R | flow_session_id |
| `microsoft_get_power_automate_desktop_flow_run` | R | flow_session_id |
| `microsoft_get_power_automate_desktop_flow_schema` | R | flow_name, kind |
| `microsoft_get_power_automate_flow` | R | workflow_id |
| `microsoft_get_power_platform_configuration` | R | none |
| `microsoft_list_power_automate_desktop_flows` | R | fetch_all, include_unpublished, top |
| `microsoft_list_power_automate_flows` | R | active_only, fetch_all, top |
| `microsoft_run_power_automate_desktop_flow` | W | flow_name, inputs, priority, run_mode, timeout_seconds |
| `microsoft_run_power_automate_flow` | W | flow_name, idempotency_key, payload, timeout_seconds |

## Tasks

Each task is a tool-use contract the platform serves; steps run in this order.

- `power-platform-power-automate`: `microsoft_get_power_automate_desktop_flow_outputs` -> `microsoft_get_power_automate_desktop_flow_run` -> `microsoft_get_power_automate_desktop_flow_schema` -> `microsoft_get_power_automate_flow` -> `microsoft_list_power_automate_desktop_flows` -> `microsoft_list_power_automate_flows` -> `microsoft_activate_power_automate_flow` -> `microsoft_deactivate_power_automate_flow` -> `microsoft_run_power_automate_desktop_flow` -> `microsoft_run_power_automate_flow` -> `microsoft_cancel_power_automate_desktop_flow_run`
- `power-platform-read-records`: `microsoft_get_power_platform_configuration`
