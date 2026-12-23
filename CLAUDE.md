# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository. `REPO-CONVENTIONS.md` holds the full cross-server rules and their rationale; read the section referenced below before changing anything it covers.

## Servers

- **outlook-writeback** — see `outlook-writeback/CLAUDE.md`.
- **drive-writeback** — see `drive-writeback/CLAUDE.md`.

## What this repo is

`sapidus-writeback-mcp` is a monorepo of narrow, single-purpose **write-only** MCP servers, each covering a slice of Microsoft Graph that Anthropic's official M365 connector doesn't expose on a Pro plan. Each server:

- Handles **writes only** — read/search stays with the M365 connector and is never duplicated here.
- Requests the **minimum Graph scopes** needed for its own job, nothing else.
- Is independently deployable and independently revocable, in its own folder with its own docs. Before adding a server, follow the checklist in `REPO-CONVENTIONS.md` §8.

## The invariant: per-server isolation

Each server has its own Entra App Registration, resource group (`<server>-rg`), Function App (`<server>-func`) and Key Vault secrets. None of these is ever shared across servers. A new capability always means a new folder and a new set of all four — **never grant an existing app more scopes**. This is a hard invariant, not a convenience to relax later (`REPO-CONVENTIONS.md` §3).

Entra display names follow `"<Server Name> MCP"` and **never include "Claude"** (§5).

## MCP servers must stay agent-agnostic

Tool schemas, auth flows, transport and protocol behavior must never assume Claude specifically — design and test against the MCP spec. A tool that only works when called by Claude is a bug. Docs may mention Claude where it describes current usage (`REPO-CONVENTIONS.md` §9).

## What belongs in `shared/`

Only capability-agnostic code that touches neither Graph nor credentials, such as `ConfirmationTokenService` and the OAuth token proxy's request rules and metadata builder (`OAuth/`). **Never** put Graph secrets or tokens, one server's business logic, or anything needing another server's Key Vault access there.

Boundary-7a auth code (below) looks shareable because it's fully parameterized, but is deliberately duplicated per server: sharing it would couple every server's Graph-auth failures together. Don't extract it (`REPO-CONVENTIONS.md` §4).

## One server per releasable PR

release-please assigns a squash-merged PR to **every** server folder it touches, whatever the title's scope says. One line in another server's `CLAUDE.md` is enough to give that server a wrong changelog entry and version bump.

- A `feat`, `fix`, `perf` or breaking-change PR must touch only **one** server's folder (plus `shared/` or root files if needed).
- Before opening or retitling a PR, run `git fetch origin main && git diff --name-only origin/main...HEAD | cut -d/ -f1 | sort -u`. If it lists more than one server and the title is a releasable type, stop and move the other server's changes to their own PR.
- PRs that touch several servers are fine when nothing in them is releasable (`docs`, `chore`, `ci`, `test`, `refactor`).
- Before merging a release PR, check that every changelog entry belongs to that server. If one doesn't, don't merge; follow `REPO-CONVENTIONS.md` §10.

## Two independent auth boundaries — don't conflate them

- **7a — MCP server → Microsoft Graph.** Each server's own single-tenant Entra app and OAuth 2.0 Authorization Code + PKCE flow, with only the delegated scopes that server needs.
- **7b — MCP client → MCP server.** Who may call the server's tools at all. Both servers use OAuth through Azure Easy Auth and a separate Entra Connector app; this is platform configuration, not application code (see each server's `DEPLOYMENT.md`). The exception is `drive-writeback`'s OAuth token proxy, whose discovery and token paths are deliberately excluded from Easy Auth.

## Secrets handling

- Production secrets live in Azure Key Vault, one set per server, reached via that Function App's Managed Identity. App settings hold Key Vault references, never raw values.
- `local.settings.json` is local-dev-only and gitignored, with a `local.settings.json.example` alongside it.
- Never log secret values or mailbox/event/file content — tool invocation metadata only.

## Cost tracking

Tag every Azure resource `project: sapidus-writeback-mcp`.

## PRD lifecycle

A PRD moves from `docs/active/` to `docs/archive/`, with `Status: Completed`, only once its work is merged **and** deployed to production. Until then it stays in `docs/active/` with a status that says so (e.g., `Implemented — pending deployment`).
