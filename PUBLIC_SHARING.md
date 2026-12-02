# Sharing the Outlook MCP starter

You can publish this source on GitHub or distribute the source archive. A useful first public release is a clearly labeled **local developer preview** with its actual test status and setup instructions.

## What is ready to share

The source package includes the MCP implementation, an example configuration, installation instructions, an MIT license, and offline tests using synthetic messages. It contains no working account credentials, Microsoft mailbox contents, or real token cache.

Each user registers or obtains an appropriate Microsoft application, fills in their own local configuration, and signs in to their own Microsoft account. The local cache stays with that user. The account identifier in `config.example.json` is a placeholder.

The supplied archive is the intended release input. If you later publish a Git repository, include the source, tests, README, this guide, license, and example configuration. Keep actual `config.json`, the virtual environment, environment files, local caches, private logs, and exported mailbox data out of commits. The supplied `.gitignore` handles common local paths; it does not scan Git history for previously committed secrets.

## Describe the release accurately

Suggested repository description:

> A local Outlook MCP starter for searching and reading Microsoft-hosted email, with optional draft creation through Microsoft Graph. Delegated sign-in, encrypted local token storage, and offline tests included. Live account validation is still required.

Source publication does not mean the server is running, connected to another person's mailbox, or installed in ChatGPT. This release is a starting point for real-account testing, not a hosted service.

## If you want other people to connect to your hosted service

That is another implementation stage. The current server runs as one locally signed-in mailbox owner. A shared service needs separate user sign-in, token storage and authorization for every user; a caller must only be able to act on the mailbox they are entitled to access. Add an authenticated remote MCP endpoint and an appropriate Microsoft application audience. A shared public endpoint backed by one owner's local token cache would not provide that isolation.

Microsoft supports multitenant application audiences, including an option that also accepts personal Microsoft accounts. Microsoft publisher verification is separate from verification for an OpenAI listing. Organization consent policies may require verification or administrator approval before permitting mailbox access.

Sources: [Microsoft application audiences](https://learn.microsoft.com/en-us/entra/identity-platform/single-and-multi-tenant-apps), [Microsoft publisher verification](https://learn.microsoft.com/en-us/entra/identity-platform/publisher-verification-overview).

## If you want a public ChatGPT plugin listing

For the normal remote-server route, OpenAI requires a stable public HTTPS MCP endpoint, publisher/domain verification, public product and policy pages, and a submission that passes review. Prepare working demo/test access with sample data. A Secure MCP Tunnel is useful for private testing but does not replace the stable public endpoint required for this route. Publication follows approval and an explicit publish action.

OpenAI also documents desktop-only local MCP listings, currently restricted to approved partners and allowlisted submitting organizations. This starter should not be presented as automatically eligible for that route.

Sources: [Plugin submission](https://developers.openai.com/plugins/deploy/submission), [Plugin review](https://developers.openai.com/plugins/deploy/app-review), [Desktop-only distribution](https://developers.openai.com/plugins/deploy/desktop-only).

## Practical release sequence

1. Share the source as a developer preview, with its current limits.
2. Test sign-in, search, reading and optional drafts with an appropriate Microsoft test mailbox.
3. Record the supported OS and account types that actually pass.
4. If building a hosted product, implement and verify user isolation and remote authentication.
5. Pursue public plugin review when the deployed product and required pages are ready.

The source is published in the [public Outlook MCP starter repository](https://github.com/shifawrites6-ai/outlook-mcp-starter). No hosted endpoint or public ChatGPT directory listing is included in this release.
