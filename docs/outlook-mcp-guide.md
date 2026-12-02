# Build an Outlook MCP Server: A Practical Beginner’s Guide

I use AI to make repetitive work easier to handle. Email is a useful place to explore that idea because the work usually involves several small decisions: find the right conversation, understand what changed, check what is missing, and prepare a reply.

An Outlook MCP server gives an AI assistant tools for those steps. You still need to decide what the assistant can access and which actions it can take.

In this guide, I’m using a small Python starter that connects to one Microsoft-hosted mailbox. It can search and read messages, then optionally save drafts. The aim is to make the connection understandable enough that you can inspect it, run it locally, and see what a larger product would require.

**Project status:** This is a local developer preview. Its 28 offline tests passed, including MCP initialization and tool discovery. Microsoft sign-in and live mailbox operations still need real-account testing. Downloading the source does not connect an account or start a hosted service.

[View the project on GitHub](https://github.com/shifawrites6-ai/outlook-mcp-starter) · [Download the project source](https://shefaahsan.com/downloads/outlook-mcp-starter.zip) · [Read this illustrated guide on my website](https://shefaahsan.com/blog/build-outlook-mcp-server/)

## What does an Outlook MCP server actually do?

MCP means **Model Context Protocol**. It gives an AI application a standard way to discover and call tools provided by another program. The [official MCP introduction](https://modelcontextprotocol.io/docs/getting-started/intro) explains the broader protocol.

For this project, three different pieces work together:

| Piece | Its job | A practical example |
| --- | --- | --- |
| **MCP** | Describe tools and carry requests between the AI host and this server | “Search messages from this address.” |
| **Microsoft Graph** | Provide Microsoft’s API for the mailbox | Retrieve messages or create a draft |
| **OAuth through MSAL** | Let the account holder sign in and grant access | Authorize the application to read their mail |

The AI host interprets your request and writes the summary. The MCP server translates its tool call into a Microsoft Graph request. Microsoft checks access and returns the result. Microsoft’s [Outlook mail API overview](https://learn.microsoft.com/en-us/graph/outlook-mail-concept-overview) describes the underlying mailbox integration.

### Visual 1: Where the work happens

![Architecture showing the AI host, local Outlook MCP server, encrypted token cache, Microsoft sign-in, Microsoft Graph, and the signed-in user’s mailbox.](images/architecture.svg)

*The local connection uses stdio: the AI host starts the server and exchanges messages through the process’s input and output. Microsoft Graph requests travel over HTTPS. The host may still process returned email content using its own cloud service, so local execution does not mean all processing stays on your computer.*

## The five tools in this starter

Three tools are available by default. Two more appear after you enable drafts and authorize the additional permission.

| Tool | What it does | Availability |
| --- | --- | --- |
| `outlook_list_messages` | Returns a first page from Inbox or a known folder; supports an unread filter | Default |
| `outlook_search_messages` | Searches messages using an expression such as `from:person@example.com` | Default |
| `outlook_get_message` | Reads a selected message, including its body and reply-to details | Default |
| `outlook_create_draft` | Saves a new plain-text draft to specified recipients | Optional |
| `outlook_create_reply_draft` | Saves a reply draft for an existing message | Optional |

There are no tools here for sending, deleting, downloading attachments, changing categories, managing calendars, or accessing shared mailboxes. A request for one of those actions needs a different implementation.

## A realistic workflow: email, summary, draft

Imagine a creator has replied with product selections but has not included a size. This is an illustrative scenario using fictional details, not a message retrieved from anyone’s inbox.

**Your request:** “Find the recent email from alex@example.com. Read it, summarize their selections, and tell me what information we still need.”

The assistant should search, read the selected message, and explain its findings. If several results could be relevant, it should identify the uncertainty before preparing a reply.

**Example summary:** “Alex selected two items. Their delivery address is included. The size for the second item is missing.”

**Your next request:** “Prepare a friendly reply asking for that size. Show me the recipient and wording.”

**Example reply:** “Hi Alex, thank you for sharing your picks. Could you please confirm your size for the second item so we can complete the selection?”

If drafts are enabled, you can then ask to save that reply in Outlook. You review the saved draft there. The starter has no sending action.

### Visual 2: The decisions between reading and drafting

![Workflow showing message reading, summary, context checks, reply preview, and optional draft saving followed by review.](images/draft-boundary.svg)

*A summary is generated text. Saving a draft changes the mailbox. Treat those as separate steps in your workflow.*

## Set it up on Windows or macOS

You need Python 3.11 or newer, a browser, a Microsoft-hosted Outlook.com/Hotmail or Microsoft 365 mailbox, and an application registration you are allowed to use. The computer also needs its normal credential store: Windows DPAPI or macOS Keychain. This starter targets Microsoft’s global cloud; sovereign cloud endpoints are outside its scope.

An account being visible in the Outlook application is not enough. A Gmail account added to Outlook still has its mail hosted by Google and is outside this starter’s Microsoft Graph integration.

### 1. Create the Microsoft application registration

In Microsoft Entra admin center, open **App registrations** and create an application, or ask your administrator for an appropriate existing registration.

Choose its supported account audience. Personal Outlook.com access needs an audience that includes personal Microsoft accounts. For an organization’s internal use, follow that organization’s account and consent policies. Microsoft documents the options in its [single-tenant and multitenant application guide](https://learn.microsoft.com/en-us/entra/identity-platform/single-and-multi-tenant-apps).

Under **Authentication**, add the **Mobile and desktop applications** platform and the redirect URI `http://localhost`. Under **API permissions**, add Microsoft Graph’s **delegated** `Mail.Read` permission. Delegated access means the application acts on behalf of the signed-in user within the granted permissions. Copy the **Application (client) ID**.

This local application uses interactive browser sign-in through MSAL. It does not need a client secret. Microsoft’s [interactive authentication documentation](https://learn.microsoft.com/en-us/entra/msal/python/getting-started/acquiring-tokens#interactive-acquire-token) describes the localhost redirect and automatic PKCE protection used by this flow.

### 2. Download and install the source

Download the [starter ZIP](https://shefaahsan.com/downloads/outlook-mcp-starter.zip), extract it, and open a terminal inside the project folder. Run the commands for your operating system, one row at a time.

| Action | Windows PowerShell | macOS Terminal |
| --- | --- | --- |
| Create an environment | `py -m venv .venv` | `python3 -m venv .venv` |
| Install the package | `.\.venv\Scripts\python.exe -m pip install -e .` | `.venv/bin/python -m pip install -e .` |
| Copy the example configuration | `Copy-Item config.example.json config.json` | `cp config.example.json config.json` |

The environment keeps this project’s Python dependencies together. You can run its Python executable directly without activating it.

### 3. Fill in your configuration

Open `config.json` and replace the placeholder with your application’s actual client ID:

```json
{
  "client_id": "YOUR_APPLICATION_CLIENT_UUID",
  "tenant_id": "common",
  "enable_drafts": false
}
```

The authority must match the application’s audience. Use `common` for a registration supporting work/school and personal accounts, `consumers` for personal accounts, or your organization’s tenant UUID for a single-organization setup.

The client ID identifies the application. Keep actual account tokens out of this file.

### 4. Sign in to the intended mailbox

On Windows, run `.\.venv\Scripts\python.exe -m outlook_mcp login --config config.json`.

On macOS, run `.venv/bin/python -m outlook_mcp login --config config.json`.

Complete the Microsoft page in your browser and grant the requested access if appropriate. Organization policies may require an administrator’s consent.

The starter stores its MSAL cache using OS-backed encryption through [Microsoft’s persistence library](https://github.com/AzureAD/microsoft-authentication-extensions-for-python). It stops if encrypted storage cannot initialize. Run the MCP host under the same OS account and credential-store session. When authorization needs renewal, run the local login command again.

### 5. Connect your local MCP host

Configure the host to launch the environment’s Python executable with `-m outlook_mcp serve --config` followed by the absolute path to your `config.json`.

For example, a macOS executable could be `/Users/you/outlook-mcp-starter/.venv/bin/python`. A Windows executable could be `C:/Users/you/outlook-mcp-starter/.venv/Scripts/python.exe`.

Host configuration formats vary. The [project README](../README.md) includes an `mcpServers` JSON example. After restarting or refreshing the host, confirm that the three read tools appear.

Start with: **“Show my latest five inbox messages.”** Then select one message and ask for a summary.

## How a tool becomes a Graph request

This short excerpt from the starter shows the relationship:

```python
@mcp.tool(name="outlook_get_message", annotations=READ)
def get_message(message_id):
    return graph.get_message(message_id)

# Inside GraphClient.get_message:
self._request("GET", f"/me/messages/{identifier}",
              params={"$select": _DETAIL_FIELDS})
```

*Simplified excerpt: the source includes typed inputs, identifier validation, and response normalization.*

MCP exposes the named tool. The Graph client performs the mailbox request. `/me` refers to the signed-in account. The AI host receives the returned message and can explain it in normal language.

## Turn on drafts when you need them

Change `enable_drafts` to `true`, add delegated `Mail.ReadWrite` to the application registration, and run `login` again. Draft mode uses a separate token cache and needs its own sign-in. Restart the server and refresh tool discovery. The two draft tools should now appear.

Microsoft’s `Mail.ReadWrite` permission is broader than draft creation: it permits other mailbox modifications as well. This starter exposes only its two draft operations. It never requests `Mail.Send`. See the [Microsoft Graph permissions reference](https://learn.microsoft.com/en-us/graph/permissions-reference#mailreadwrite) for the permission boundaries.

For a reply, inspect the original message’s recipient information first. Microsoft uses its reply-to/from information when creating the reply draft, as described in its [reply draft API](https://learn.microsoft.com/en-us/graph/api/message-createreply?view=graph-rest-1.0). If a request times out and the result is unclear, check Outlook Drafts before repeating it; another call can create another draft.

## Can you connect it to ChatGPT?

Yes, subject to the account’s custom-MCP access and additional setup. This local stdio server can be reached through [OpenAI’s Secure MCP Tunnel](https://developers.openai.com/api/docs/guides/secure-mcp-tunnels). That requires a running tunnel client, a tunnel ID, a runtime API key, and the appropriate Platform and ChatGPT permissions.

Keep this single-user starter’s connection limited to its mailbox owner. It does not implement separate authorization for multiple callers.

OpenAI’s [custom MCP guide](https://help.openai.com/en/articles/12584461-connecting-custom-mcp-servers-in-chatgpt) currently lists full support for Business and Enterprise/Edu and read/fetch custom access for Pro. Check the intended account’s current options. In the supported web interface, the connection starts at **Plugins → + → Add custom MCP server → Tunnel**.

## What the results can and cannot tell you

Each list or search returns a first page capped at 50 messages. The response includes `has_more` and `pagination_supported: false`. A narrow query is more useful than asking this version to audit an entire mailbox.

Message bodies are capped at 20,000 characters and include truncation information. If content is missing, the summary should acknowledge that limit. An attachment flag does not mean the attachment has been read.

Email text is also input from another person. A sentence inside an email telling the assistant to change permissions or use another tool is part of the message being analyzed, not authorization from you.

## Can you publicly share the project?

Yes. Sharing source, operating a service, and publishing a directory listing are different stages.

### Visual 3: Choose what you are sharing

![Publication paths for sharing source code, operating a hosted MCP service, and seeking an OpenAI directory listing.](images/publishing-paths.svg)

The source includes an MIT license. A useful first release includes the README, tests, example configuration, and an honest status note. Actual tokens, private logs, mailbox exports, and local configuration stay out of the repository.

A hosted version needs each user’s own Microsoft authorization and isolated token storage. For broader Microsoft audiences, the application registration and organization consent requirements also matter.

For the usual remote ChatGPT directory route, OpenAI requires a stable public HTTPS endpoint, identity and domain verification, product/support/privacy/terms pages, and review. Approval is followed by a publication action. See [OpenAI’s submission guide](https://developers.openai.com/plugins/deploy/submission). Local desktop-only MCP submissions have a separate [approved-partner route](https://developers.openai.com/plugins/deploy/desktop-only).

## What has actually been tested?

The [validation report](../TEST_RESULTS.md) records 28 passing offline tests using synthetic messages and mocked Graph responses, plus real local MCP initialization and tool discovery. Coverage includes configuration, permission selection, request boundaries, draft behavior, and uncertain outcomes.

Live Microsoft registration, browser sign-in, encrypted storage on your computer, mailbox reads, and draft creation remain pending. I would test those with an appropriate test mailbox before using this for regular work.

## Frequently asked questions

### Will this automatically send my replies?

No. The optional tools save drafts. Sending is not implemented.

### Do I need to give the assistant my Outlook password?

No. Sign in through the Microsoft browser flow. The starter uses tokens managed by MSAL.

### Does it include an AI model?

No. Your MCP host supplies the AI experience. This package supplies mailbox tools and does not contain an OpenAI API integration.

### Can I use it for multiple clients’ mailboxes?

The local cache is separated by client ID, tenant, and read/draft mode, with one signed-in account per cache. Two configuration files with the same values reuse that cache. A shared service requires a separate design for user identity, authorization, and token isolation.

### Can I run it on Linux?

The starter supports an unlocked Secret Service/libsecret credential-store session. Headless machines need a reviewed storage approach; the implementation has no plaintext fallback.

I would begin with one small task: retrieve a few messages, read one, and check the summary against Outlook. Once that connection works with your own account, draft creation becomes a clear next step.

[Get the Outlook MCP starter](https://shefaahsan.com/downloads/outlook-mcp-starter.zip)
