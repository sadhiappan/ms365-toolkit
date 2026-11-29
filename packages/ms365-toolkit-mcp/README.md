# ms365-toolkit-mcp

Installable MCP entrypoint for [`ms365-toolkit`](https://github.com/sadhiappan/ms365-toolkit).

This wrapper package depends on the matching `ms365-toolkit[mcp]` release and exposes:

```bash
ms365-toolkit-mcp
```

Agent registrations should launch the wrapper through:

```bash
uvx --refresh-package ms365-toolkit-mcp ms365-toolkit-mcp@latest
```

Use the root project README for the full Codex/Claude registration commands,
Microsoft Graph auth requirements, stale-version checks, and safety guidance.
