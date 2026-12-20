# Microsoft 365

Connects Microsoft 365 so you can create calendar events, draft Outlook emails, build PowerPoint slides, and run Power Automate flows.

**Ask your agent**

- What is on my calendar for the rest of today?
- Draft an email to the project team about the deadline.
- Which managed devices are missing the latest security policy?

**Use it through Arbora.** Connect your assistant once with `arbora plugin install --harness <your harness>`,
then ask in plain words, or look for its tools with `find(intent="Microsoft 365 tools")`. [How to use Arbora](/use/).

**Install it on its own**

```
pip install microsoft-agent
```

**What needs your approval.** Anything that changes data asks first, for example `microsoft_create_calendar_event`, `microsoft_create_specific_calendar_event`, `microsoft_create_draft_email`, `microsoft_add_mail_attachment`.

## Start here

- [Architecture](overview.md) explains runtime authorities and data flow.
- [Installation](installation.md) lists package extras and verification.
- [Configuration](configuration.md) defines AgentConfig, trust, and privacy rules.
- [Authentication](authentication.md) covers identity modes and permission profiles.
- [Deployment](deployment.md) gives environment-neutral process and container
  patterns.
- [Integrations](integrations.md) describes optional native connection points.

## Minimal stdio start

```bash
python -m pip install "microsoft-agent[mcp]"
MICROSOFT_TENANT_ID=<tenant-id> \
MICROSOFT_CLIENT_ID=<client-id> \
microsoft-mcp --transport stdio
```

All runtime identity, trust, model, graph, observability, and optional integration
values are deployment-owned. See [Configuration](configuration.md) before enabling
writes or a network listener.
