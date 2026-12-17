# Microsoft 365

[Pages](https://knuckles-team.github.io/microsoft-agent/) | [Canopy](https://knuckles-team.github.io/architecture/#repo=microsoft-agent) | [Organization](https://knuckles-team.github.io/)

[![PyPI](https://img.shields.io/pypi/v/microsoft-agent)](https://pypi.org/project/microsoft-agent/) [![License](https://img.shields.io/pypi/l/microsoft-agent)](LICENSE) [![CI](https://github.com/Knuckles-Team/microsoft-agent/actions/workflows/connector.yml/badge.svg)](https://github.com/Knuckles-Team/microsoft-agent/actions/workflows/connector.yml)

Read and manage Microsoft 365 mail, calendar, files, Teams, identity, security, Intune and Power Platform through Microsoft Graph, with changes and destructive calls held back until you allow them.

## What you can ask

- What meetings do I have tomorrow, and which of them clash with each other?
- Find the unread messages from my manager this week and draft a short reply to the newest one.
- Generate a one-page Word summary of this quarter's plan and save it to the team OneDrive folder.

## Use it through Arbora

```bash
arbora plugin install --harness <harness>
```

`<harness>` is one of `claude-code`, `opencode`, `codex`, `grok`. Then ask your harness to find the tools: `find(intent="Microsoft 365 tools")`. Arbora serves this connector as the fleet server `microsoft-agent`.

If `find` does not list the tools, the connector is not enabled in your Arbora yet. Ask the operator of your Arbora to enable `microsoft-agent`, or start it yourself as below.

Without Arbora, install the package and start the server yourself:

```bash
pip install microsoft-agent
MICROSOFT_TENANT_ID=00000000-0000-0000-0000-000000000000 MICROSOFT_CLIENT_ID=00000000-0000-0000-0000-000000000000 microsoft-agent --transport stdio
```

## Example

Reports whether local Word and PowerPoint generation is available; it needs no sign-in and changes nothing.

```python
act(
    op="fleet.call",
    params={
        "server": "microsoft-agent",
        "tool": "microsoft_get_document_capabilities",
        "arguments": {},
    },
)
```

## Tools by purpose

311 tools; 203 only read and change nothing. The last column names every tool that changes or removes data.

| Purpose | What you can do | Tools that change or remove data |
|---|---|---|
| Mail | Read, search, send, draft, move and delete messages and attachments, including shared mailboxes. | `microsoft_add_mail_attachment`, `microsoft_create_draft_email`, `microsoft_delete_mail_attachment`, `microsoft_delete_mail_message`, `microsoft_move_mail_message`, `microsoft_send_mail`, `microsoft_send_shared_mailbox_mail`, `microsoft_update_mail_message` |
| Contacts | List, read, create, update and delete Outlook contacts. | `microsoft_create_outlook_contact`, `microsoft_delete_outlook_contact`, `microsoft_update_outlook_contact` |
| Calendar and meetings | Read and change calendar events, find meeting times, manage online meetings and look up rooms and places. | `microsoft_create_calendar_event`, `microsoft_create_online_meeting`, `microsoft_create_specific_calendar_event`, `microsoft_delete_calendar_event`, `microsoft_delete_online_meeting`, `microsoft_delete_specific_calendar_event`, `microsoft_update_calendar_event`, `microsoft_update_online_meeting`, `microsoft_update_place`, `microsoft_update_specific_calendar_event` |
| Bookings | List booking businesses and appointments and create an appointment. | `microsoft_create_booking_appointment` |
| Teams and chat | Read teams, channels and chats, and send or reply to channel and chat messages. | `microsoft_reply_to_channel_message`, `microsoft_reply_to_chat_message`, `microsoft_send_channel_message`, `microsoft_send_chat_message` |
| OneDrive and SharePoint | Browse drives, sites and lists, and download, upload or delete files. | `microsoft_create_file_storage_container`, `microsoft_delete_onedrive_file`, `microsoft_upload_file_content` |
| Excel | Read workbooks, worksheets, tables and ranges, and format, sort or chart a range. | `microsoft_create_excel_chart`, `microsoft_format_excel_range`, `microsoft_sort_excel_range` |
| OneNote | List notebooks, sections and pages, read a page and create a new one. | `microsoft_create_onenote_page` |
| Planner and To Do | Read and change Planner plans and tasks and Microsoft To Do lists and tasks. | `microsoft_create_planner_task`, `microsoft_create_todo_task`, `microsoft_delete_todo_task`, `microsoft_update_planner_task`, `microsoft_update_planner_task_details`, `microsoft_update_todo_task` |
| Groups, users and devices | Look up users, presence and Entra devices, and manage groups and their members. | `microsoft_add_group_member`, `microsoft_create_group`, `microsoft_delete_device`, `microsoft_delete_group`, `microsoft_remove_group_member`, `microsoft_update_group` |
| Applications and service principals | Read, create, update and delete app registrations and service principals, and add or remove app passwords. | `microsoft_add_application_password`, `microsoft_create_application`, `microsoft_create_service_principal`, `microsoft_delete_application`, `microsoft_delete_service_principal`, `microsoft_remove_application_password`, `microsoft_update_application`, `microsoft_update_service_principal` |
| Roles and access policies | Read and change conditional access, role assignments, access reviews, agreements and other tenant access policies. | `microsoft_create_agreement`, `microsoft_create_conditional_access_policy`, `microsoft_create_invitation`, `microsoft_create_role_assignment`, `microsoft_delete_agreement`, `microsoft_delete_conditional_access_policy`, `microsoft_update_conditional_access_policy` |
| Organization, domains and audit logs | Read and update the organisation, branding and domains, and read sign-in, provisioning and directory audit logs. | `microsoft_create_domain`, `microsoft_delete_domain`, `microsoft_get_sign_in_log`, `microsoft_list_sign_in_logs`, `microsoft_restore_deleted_item`, `microsoft_update_admin_sharepoint`, `microsoft_update_org_branding`, `microsoft_update_organization`, `microsoft_verify_domain` |
| Security | Work with security alerts and incidents, risky users, hunting queries, threat intelligence, sensitivity labels and subject rights requests. | `microsoft_create_subject_rights_request`, `microsoft_dismiss_risky_user`, `microsoft_update_security_alert`, `microsoft_update_security_incident` |
| Reports and service health | Read usage reports, call records, service health and service update messages. | none |
| Intune devices | List managed devices and compliance policies, and sync, lock, reboot, scan, retire or wipe devices, with confirmation for remote actions. | `microsoft_reboot_intune_device`, `microsoft_remote_lock_intune_device`, `microsoft_retire_managed_device`, `microsoft_scan_intune_device_with_defender`, `microsoft_shut_down_intune_device`, `microsoft_sync_intune_device`, `microsoft_wipe_managed_device` |
| Printing | List printers and shares, and create, submit and start print jobs. | `microsoft_create_print_document_upload_session`, `microsoft_create_print_job`, `microsoft_start_print_job` |
| Word and PowerPoint files | Generate Word and PowerPoint files from structured content, optionally uploading them to OneDrive or SharePoint. | `microsoft_generate_and_upload_powerpoint_presentation`, `microsoft_generate_and_upload_word_document`, `microsoft_generate_powerpoint_presentation`, `microsoft_generate_word_document` |
| Office add-in | Pair with an open Word or PowerPoint task pane and read or edit its selection, placeholders and slides. | `microsoft_add_powerpoint_slide_in_office`, `microsoft_create_office_pairing`, `microsoft_delete_powerpoint_slide_in_office`, `microsoft_insert_powerpoint_text_box_in_office`, `microsoft_replace_word_placeholders_in_office`, `microsoft_write_word_selection_in_office` |
| Power Automate | List, read, activate, run and cancel cloud and desktop flows in your Power Platform environment. | `microsoft_activate_power_automate_flow`, `microsoft_cancel_power_automate_desktop_flow_run`, `microsoft_deactivate_power_automate_flow`, `microsoft_login_power_platform`, `microsoft_run_power_automate_desktop_flow`, `microsoft_run_power_automate_flow` |
| Windows companion | Check the health of an allowlisted laptop and submit typed actions to it. | `microsoft_login_windows_companion`, `microsoft_submit_windows_action` |
| Sign-in, search and subscriptions | Sign in and out, search Graph and the tool list, and manage change subscriptions and external connections. | `microsoft_create_external_connection`, `microsoft_create_subscription`, `microsoft_delete_external_connection`, `microsoft_delete_subscription`, `microsoft_login`, `microsoft_logout`, `microsoft_update_subscription` |
| Education and learning | Read education classes, schools, assignments and learning providers. | none |
| Knowledge graph | Project mail, events, files or users as opaque keyed nodes for the knowledge graph. | none |

## Settings

| Setting | Required | What it does |
|---|---|---|
| `MICROSOFT_TENANT_ID` | yes | Your Microsoft Entra tenant ID. |
| `MICROSOFT_CLIENT_ID` | yes | The application (client) ID of your Entra app registration. |
| `MICROSOFT_AUTH_MODE` | no | How the agent signs in: delegated (default), application, managed_identity or another supported mode. |
| `MICROSOFT_ALLOW_WRITES` | no | Set to true to enable tools that change data; reads work without it. |
| `MICROSOFT_ENABLED_TOOL_GROUPS` | no | Comma-separated tool groups to serve, such as mail,calendar,files. |
| `MICROSOFT_PERMISSION_PROFILES` | no | Comma-separated permission profiles that set the Graph scopes requested. |
| `MICROSOFT_CLIENT_SECRET_REF` | no | Secret-store reference to the client secret, for application mode. |
| `MICROSOFT_GRAPH_BASE_URL` | no | Graph endpoint to call; the default is the public v1.0 endpoint. |

Transport, port, TLS profile and telemetry settings that every connector shares come from the SDK (`SCION_*` and `MCP_*`; see the scion-sdk documentation). Secrets are never written to logs.

## Development

```bash
scripts/bootstrap.sh
uv run pytest
```

Architecture and the full environment-variable reference are in [`docs/`](docs/).

## License

MIT. See [LICENSE](LICENSE).
