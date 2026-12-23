# CLAUDE.md — drive-writeback

Server-specific guidance for working in this folder. Cross-server rules live in the root `CLAUDE.md` and `../REPO-CONVENTIONS.md` — read those first.

## Status

Phases 1 and 2 (safe creates plus the mutation surface) are deployed; Phase 3 (SharePoint hardening) is not started. Design rationale lives in `docs/archive/`, provisioning and operations in `DEPLOYMENT.md` (the sole source of truth — there is deliberately no provisioning script).

- Production performs real writes (`DRIVE_WRITEBACK_DRY_RUN=false`), serving Claude Desktop and claude.ai through Easy Auth on a custom domain. There is no CLI registration against the deployed endpoint; iterate locally with `func start` + Azurite (`DEPLOYMENT.md`'s "Local smoke test" section).
- `drive-writeback-rg` has no Cost Management budget alert yet. See `outlook-writeback/DEPLOYMENT.md`'s "Hardening: budget alert and custom domain" section.

## Build/test commands

Run from the repo root:

- `dotnet test --filter "Category!=E2E"` — Unit + Integration, offline, no credentials needed. This is the tier for the normal dev loop.
- `dotnet test --filter Category=E2E` — real Microsoft Graph, real OneDrive; cannot run in CI. Self-skips unless `DRIVE_WRITEBACK_TENANT_ID` and `DRIVE_WRITEBACK_CLIENT_ID` are set. Requires the "Drive Writeback MCP" Entra app registered as a **public client**, with `http://localhost` (E2E tests) and `http://localhost:8500/` (`DriveWriteback.Bootstrap`) under **Mobile and desktop** redirect URIs — see `DEPLOYMENT.md`.

## Releases and versioning

- release-please owns `version.txt`, `host.json`'s `serverVersion`, `.release-please-manifest.json` and `CHANGELOG.md`. **Never edit these by hand.**
- Merging this server's release-please PR also deploys it to Azure (`deploy-drive-writeback` in `.github/workflows/release-please.yml`).
- If a package ever needs a `release-as` pin, remove the pin as soon as that release ships — a leftover pin forces the next release PR back to the old version.

## Key points for a future implementer

- Scopes: `Files.ReadWrite.All` and `Sites.Read.All` only — no `Sites.ReadWrite.All`.
- **OneDrive only, by product decision.** `DriveGraphClient.ResolveDriveIdAsync` is the single enforcement point: every method must resolve its drive id through it, and it must keep failing closed on any `driveType` other than `"business"`/`"personal"`.
- **Address by item id, not path, for anything created in the same call chain.** Graph's path lookup can lag behind a create, and a `/children` POST against an unresolved path silently lands at the drive root instead of failing.
- `GetItemByIdAsync`/`GetItemByPathAsync` throw on a 404. Use the `TryGet...` variants for existence checks.
- **`get_item` requires `not_modified_since`; internal callers don't pass it.** Don't reintroduce "call `get_item` right before writing" wording in `host.json` or the tool descriptions — it teaches models to compare the file against itself. See `docs/archive/PRD-etag-enforcement.md`.
- **Return actionable tool errors as result text, not exceptions.** The MCP extension masks any unhandled tool exception as a generic error, and the worker extension (1.4.0) has no error-result type. `get_item`'s rejection does this.
- **`delete_item` is two-step and confirmation-gated**, and takes a `confirmation_token` that PRD §4.4's signature doesn't list. `expected_name` and the `recursive` guard must be re-checked against a fresh read at confirm time, never trusted from the preview.
- **Dry-run belongs in `DriveWriteService`**, defaults to `true`, and every write must route through it. `DriveGraphClient` stays unaware of it.
- `create_file` enforces `conflict_behavior` client-side because the Graph SDK has no typed support for it on content PUT.
- `UploadTextContentAsync` is a leftover used only by the original E2E tests. Move them to `CreateFileAsync` and delete it only when the E2E tier can be run live to confirm the swap.
- **The OAuth token proxy (`OAuth/`, `Functions/OAuth*.cs`) is anonymous.** Easy Auth's `excludedPaths` lists exactly its four paths; never add `/runtime/webhooks/mcp`. `/oauth/token` must refuse everything except the Connector app's own code exchanges and refreshes, whatever the kill switch says, and must never log form values. See `DEPLOYMENT.md`'s "OAuth token proxy and discovery documents" section.
- `TokenRequestRules` and `OAuthMetadataBuilder` live in `shared/` because `outlook-writeback` uses them too. Keep setting names and HTTP types out of them. This server's auth methods are passed in from `Functions/OAuthMetadataFunctions.cs`.
- No Native AOT (PRD §10).
