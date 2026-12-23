# CLAUDE.md — outlook-writeback

Server-specific guidance for working in this folder. Cross-server rules live in the root `CLAUDE.md` and `../REPO-CONVENTIONS.md` — read those first.

## Status

All phases are complete and deployed. Design rationale lives in `docs/archive/`, provisioning and operations in `DEPLOYMENT.md`.

Recurring events are not yet verified against real Graph end to end (the E2E tier has no recurrence check).

## Build/test commands

Run from the repo root unless noted:

- `dotnet test --filter "Category!=E2E"` — Unit + Integration, offline, no credentials needed. This is the tier for the normal dev loop.
- `dotnet test --settings OutlookWriteback.Graph.Tests/E2E.runsettings --filter "Category=E2E"` (from this folder) — real Microsoft Graph, real mailbox; cannot run in CI. Copy `OutlookWriteback.Graph.Tests/E2E.runsettings.example` to `E2E.runsettings` (gitignored) and fill it in first; the tests self-skip without those values. Requires the "Outlook Writeback MCP" Entra app registered as a **public client**, with `http://localhost` under **Mobile and desktop** redirect URIs.
- `func start` (from this folder) — local smoke test against real Azure dependencies via `local.settings.json` and your own `az login` session. Prints the discovered MCP tool list, a much faster loop than deploy-and-poll.

## Releases and versioning

- release-please owns `version.txt`, `host.json`'s `serverVersion`, `.release-please-manifest.json` and `CHANGELOG.md`. **Never edit these by hand.**
- Merging this server's release-please PR also deploys it to Azure (`deploy-outlook-writeback` in `.github/workflows/release-please.yml`). Keep the deploy as a job in that workflow: release-please tags with the default `GITHUB_TOKEN`, which doesn't trigger other workflows, so a tag-triggered deploy would silently never fire.

## Key points for a future implementer

- Scopes: `Mail.ReadWrite` and `Calendars.ReadWrite` only. No `Mail.Send` — the server can create/update drafts but structurally cannot send.
- `delete_event` is the only destructive tool and is two-step and confirmation-gated: the first call must never delete anything. On the confirming call, a subset of the previewed IDs is valid (that's how a caller excludes an event), an ID outside the preview is rejected individually, and one event's failure must not block the rest.
- `delete_event` logs event IDs as structured state only, never in the rendered log text.
- **Return tool input problems as result text, not exceptions** — an exception reaches the agent only as a generic failure. `create_event`/`update_event` do this via `Functions/ToolInput.cs`; `create_draft`/`update_draft` still throw for blank/duplicate recipients.
- Graph silently ignores a recurrence PATCHed onto an occurrence, and the M365 connector only returns occurrence IDs, so `UpdateEventAsync` redirects to the series master. Removing recurrence is unsupported because Graph's behavior for `recurrence: null` is undocumented.
- Drafts with attachments are rejected outright.
- **The OAuth token proxy (`OAuth/`, `Functions/OAuth*.cs`) is anonymous.** Easy Auth's `excludedPaths` lists exactly its four paths; never add `/runtime/webhooks/mcp`. `/oauth/token` must refuse everything except the Connector app's own code exchanges and refreshes, whatever the kill switch says, and must never log form values. See `DEPLOYMENT.md`'s "OAuth token proxy and discovery documents" section.
- **Claude Code CLI is a public client of the same Connector app.** The proxy must keep accepting requests with no client secret, must never add one, and must keep advertising `none` as an auth method.
- The proxy's request rules and metadata builder live in `../shared/` and are used by `drive-writeback` too. The code that forwards live credentials (`EntraTokenForwarder`) is deliberately per-server.
- Event/draft IDs come from the M365 connector's read/search tools (shared Graph ID space). Never implement read/search here.
