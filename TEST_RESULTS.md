# Validation status

Checked on December 2, 2026.

- 28 offline tests passed: configuration and scopes, token/account error handling, Graph request bounds and destinations, draft-only behavior and uncertain outcomes, real stdio MCP initialization and tool discovery.
- Default tool discovery: three read tools. Draft mode: five total tools.
- Graph tests use synthetic messages and httpx.MockTransport. Protocol tests use a deliberately fake client ID and never call Microsoft Graph.
- A separate code review found no material blocker for the advertised local, single-user starter.
- Tested runtime: Python 3.12.16; mcp 1.29.0; httpx 0.28.1; msal 1.39.0; msal-extensions 1.3.1.
- The SDK emitted a nonblocking pydantic-settings lifespan forward-reference warning to stderr during MCP discovery. Discovery and validation completed successfully.

## Pending live checks

Microsoft application registration, interactive sign-in, OS-backed token encryption on the target machine, mailbox reads and draft creation still require a real Microsoft account and have not been exercised. This package does not include a hosted MCP service or a published ChatGPT plugin.

## Reproduce

Run with the installed virtual-environment Python:

```bash
python -m unittest discover -s tests -v
```
