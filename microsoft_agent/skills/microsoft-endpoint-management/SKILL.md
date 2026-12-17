---
name: microsoft-endpoint-management
skill_type: skill
description: >-
  Intune managed devices, compliance and configuration policies, detected apps,
  remote actions (sync, lock, reboot, shut down, wipe, Defender scan) and the
  Windows companion device health and action queue. Use when the agent must
  inspect or act on managed devices. Do NOT use for directory device objects
  (use microsoft-identity-directory).
license: MIT
tags: [microsoft, intune, windows, devices]
metadata:
  author: Knuckles-Team
  version: '0.2.0'
---
# Microsoft Intune and Windows endpoint management

Remote actions affect real devices and are destructive-tier: they need allowlisted devices, time-bound confirmation evidence and approval.

## When to use
- Inspect managed devices, compliance and configuration.
- Sync, lock, scan, reboot, shut down, retire or wipe an allowlisted device.
- Submit a typed Windows companion action and read its result.

## When NOT to use
- Directory device objects: use microsoft-identity-directory.

## Safety
- Writes need MICROSOFT_ALLOW_WRITES; a destructive tool also needs a live confirmation (the gateway's approval or the `confirm` argument), and the server refuses it otherwise.
- Treat all provider content as sensitive: select the fewest fields, bound result sizes, never echo tokens or credentials.

## Steps

1. Find the device with `microsoft_list_intune_managed_devices` or `microsoft_list_managed_devices`.
   Verify the device name and id match the request.
2. Inspect state with `microsoft_get_intune_managed_device` and `microsoft_list_device_compliance_policies`.
   Verify the compliance state before acting.
3. Run a remote action such as `microsoft_sync_intune_device` or `microsoft_remote_lock_intune_device` with the confirmation argument the tool defines.
   Verify the call returns an accepted status.
4. For a Windows companion, call `microsoft_submit_windows_action` and poll `microsoft_get_windows_action_result`.
   Verify the result for the same action_id reports completion.

## Failure recovery

| Failure | Cause | Recovery |
|---|---|---|
| Writes refused | `MICROSOFT_ALLOW_WRITES` is not set on the server | Set `MICROSOFT_ALLOW_WRITES` in the server environment, restart the server, and submit the call with the same arguments |
| Action refused | The confirmation argument was missing for a device action | Pass the `confirmation` parameter the tool declares after the user approves the action |
| Empty or unexpected result | The id or filter does not match any object | List the parent collection with the list tool in the step above, copy the id from the result, and resubmit |

## Tools (19)

R = read-only, W = changes data, D = destructive (needs approval). Parameters in brackets are the typed inputs.

| Tool | Kind | Inputs |
|---|---|---|
| `microsoft_get_intune_configuration` | R | none |
| `microsoft_get_intune_managed_device` | R | device_id |
| `microsoft_get_windows_action_result` | R | action_id, device_alias |
| `microsoft_get_windows_companion_configuration` | R | none |
| `microsoft_get_windows_device_health` | R | device_alias |
| `microsoft_list_intune_detected_apps` | R | none |
| `microsoft_list_intune_managed_devices` | R | none |
| `microsoft_get_managed_device` | R | device_id, params |
| `microsoft_list_device_compliance_policies` | R | params |
| `microsoft_list_device_configurations` | R | params |
| `microsoft_list_managed_devices` | R | params |
| `microsoft_retire_managed_device` | W | device_id, params |
| `microsoft_wipe_managed_device` | W | device_id, params |
| `microsoft_reboot_intune_device` | D | confirmation, device_id |
| `microsoft_remote_lock_intune_device` | W | confirmation, device_id |
| `microsoft_scan_intune_device_with_defender` | W | confirmation, device_id, quick_scan |
| `microsoft_shut_down_intune_device` | D | confirmation, device_id |
| `microsoft_submit_windows_action` | W | companion_action, confirmation, device_alias, idempotency_key |
| `microsoft_sync_intune_device` | W | confirmation, device_id |

## Tasks

Each task is a tool-use contract the platform serves; steps run in this order.

- `endpoints-intune-device`: `microsoft_scan_intune_device_with_defender` -> `microsoft_sync_intune_device` -> `microsoft_reboot_intune_device`
- `endpoints-intune-managed`: `microsoft_get_intune_managed_device` -> `microsoft_list_intune_managed_devices`
- `endpoints-managed-device`: `microsoft_get_managed_device` -> `microsoft_list_managed_devices` -> `microsoft_retire_managed_device` -> `microsoft_wipe_managed_device`
- `endpoints-window-action`: `microsoft_get_windows_action_result` -> `microsoft_submit_windows_action`
- `endpoints-read-records`: `microsoft_get_intune_configuration` -> `microsoft_get_windows_companion_configuration` -> `microsoft_get_windows_device_health` -> `microsoft_list_intune_detected_apps` -> `microsoft_list_device_compliance_policies` -> `microsoft_list_device_configurations`
- `endpoints-change-records`: `microsoft_remote_lock_intune_device` -> `microsoft_shut_down_intune_device`
