# PRD: OAuth Token Proxy for the Claude-Side Refresh Gap (#228)

**Owner:** Keith Mendoza
**Status:** Implemented — pending deployment; Q4, Q6 and Q7 (§6) remain open until the production cutover
**Target platform:** Azure
**Language:** C#
**Target clients:** claude.ai, Claude Desktop, Claude Cowork, Claude Code CLI
**Repo location:** `sapidus-writeback-mcp/outlook-writeback/`
**Upstream issue:** [anthropics/claude-ai-mcp#228](https://github.com/anthropics/claude-ai-mcp/issues/228)
**Based on:** `drive-writeback/docs/archive/PRD-oauth-token-proxy.md`, shipped in `drive-writeback` 0.3.0. The main differences are the Claude Code CLI (R12), the move of the reusable core into `shared/` (§5), and the cutover waiting on that server's result (§8).

---

## 1. Problem Statement

Boundary 7b (Claude → this server) runs on Easy Auth with Entra ID as the authorization server, using the "Outlook Writeback MCP Connector" app (`DEPLOYMENT.md`, "Multi-client OAuth via Easy Auth + Entra ID"). Access tokens live roughly an hour, after which the connector is supposed to refresh silently. It doesn't: the connector keeps showing "Connected", the stored access token is dead, and the next tool call fails until the user manually reconnects. This server is used roughly weekly (`docs/archive/prd-create-update.md` §13a), so almost every use after an idle gap hits it.

The connector app's Entra sign-in logs show the mechanism (§11). From 2026-12-12 to 2026-12-18, all ten of its non-interactive refresh attempts failed with `AADSTS90009` — "Application is requesting a token for itself. This scenario is supported only if resource is specified using the GUID based App Identifier." All of them came from the same user agent, `python-httpx/0.28.1`.

That matches the diagnosis in #228: claude.ai's backend sends `grant_type=refresh_token` to Entra without a `scope`, and because the connector app is both the OAuth client and the protected API, Entra reads the request as an app asking for a token for itself and rejects it. A spike reproduced it by hand against this connector app (§11): a refresh with no `scope` returns exactly this error, whether or not a `resource` parameter is sent, while every request carrying a scope succeeds.

`docs/archive/prd-create-update.md` §13a mitigates this by prompting the user to reconnect. This PRD fixes the refresh itself. Whether Claude Desktop's "needs authentication" dialog has the same cause is unproven, so it is something to measure afterward, not a promised outcome.

## 2. Goals

- Make the backend's refresh succeed against Entra by interposing a token endpoint we control, so that a refresh request lacking a usable scope gets one added before it is forwarded to Entra.
- Keep Claude Code CLI working. It signs in through the same connector app as a public client, and moving discovery affects it too (R12).
- Keep the change reversible. Pointing discovery back at Entra must restore today's behavior exactly, and rollback must not require a code change.
- Keep this server's auth layering intact: Entra still authenticates the user and issues the tokens, Easy Auth still validates every MCP request, and no token or secret is stored, cached or logged by the proxy.
- Stay client-agnostic per `REPO-CONVENTIONS.md` §9. The proxy only adds a scope when one is missing; any MCP client using the connector app's client ID that already sends a valid scope sees no change.
- Expose no general-purpose relay to Entra. The token endpoint is anonymous, so it serves only this server's connector app and only the two grants that app uses.
- Share the code that holds no server identity with `drive-writeback` instead of keeping two copies (§5).

## 3. Non-Goals

- **Fixing #228 upstream, or claiming the bug is closed.** This is a server-side workaround for a client-side bug. It is removed when Anthropic ships a fix.
- **Changing `drive-writeback`'s behavior.** Its source changes only to use the shared classes (§5). Its settings, Easy Auth configuration and rollout stay its own.
- **Sharing a proxy deployment.** Each server runs its own endpoint in its own Function App, with its own settings and connector app (`REPO-CONVENTIONS.md` §3). Only source code is shared.
- **Dynamic client registration.** Entra has none. claude.ai uses the client ID and secret entered in the connector's Advanced Settings, and the CLI is given `--client-id`. The new metadata document advertises no `registration_endpoint`.
- **Changing the connector app registration.** Its redirect URIs, `identifierUris`, scope and public-client setting all stay as they are.
- **Longer token lifetimes.** A Conditional Access or token-lifetime policy is independent and still worth doing; it only reduces how often a refresh is needed.
- **Fixing the Desktop dialog directly.** See §1; it is measured, not promised.

## 4. Functional Requirements

**R1 — Authorization-server metadata.** Serve `GET /.well-known/oauth-authorization-server` unauthenticated. It advertises the configured public base URL (R4) as the issuer, Entra's v2.0 `authorization_endpoint` for this tenant, `/oauth/token` under that base URL as `token_endpoint`, `code_challenge_methods_supported: ["S256"]`, `grant_types_supported: ["authorization_code", "refresh_token"]`, `response_types_supported: ["code"]`, `token_endpoint_auth_methods_supported: ["client_secret_post", "client_secret_basic", "none"]`, and `scopes_supported` copied from what the protected-resource document lists today plus `offline_access`. `none` is not in `drive-writeback`'s document; it is here because the CLI is a public client with no secret (R12).

**R2 — Resource metadata points at us.** The protected-resource metadata's `authorization_servers` must name the public base URL, not `login.microsoftonline.com`. Easy Auth has no setting for this (§11, Q1), so serve the document ourselves at both `/.well-known/oauth-protected-resource` and `/.well-known/oauth-protected-resource/runtime/webhooks/mcp`, and exclude both paths from Easy Auth (R7). `resource` is the public base URL plus the path suffix (it differs between the two paths). This deliberately departs from Easy Auth, which derives it from the request's `Host` header: only one hostname works for OAuth at a time (`DEPLOYMENT.md`, "Custom domain"), so advertising the other one only leads to a failed sign-in. `scopes_supported` still comes from `WEBSITE_AUTH_PRM_DEFAULT_WITH_SCOPES`. Easy Auth keeps generating the `WWW-Authenticate` `resource_metadata` pointer, and the spike showed that it does not change.

**R3 — Token proxy.** `POST /oauth/token` accepts `application/x-www-form-urlencoded`, forwards to `https://login.microsoftonline.com/<tenant-id>/oauth2/v2.0/token`, and returns Entra's status code and JSON body unchanged, along with its `Content-Type`, `Cache-Control`, `Pragma`, `Retry-After` and `WWW-Authenticate` headers. It rewrites the request in exactly one case: `grant_type=refresh_token` with a `scope` that is absent or blank, where it sets `scope` to the configured value (R4). A present scope of any form is left alone; the spike showed Entra accepts URI-form and GUID-form scopes alike. Every other request that passes R10 keeps all its parameters and values, including any `resource` parameter, since Entra accepted a matching `resource` alongside the injected scope (§11, Q5 case d). The body sent to Entra is always rebuilt from the parsed fields that passed R10, never copied from the raw bytes, so its encoding may differ from what the client sent. This way Entra can't read a request differently from the way R10 checked it.

**R4 — Configuration.** All values are app settings, read at startup:

| Setting | Purpose | If missing |
|---|---|---|
| `OUTLOOK_WRITEBACK_TOKEN_PROXY_ENABLED` | Kill switch. Controls scope injection only: when it is not `true`, allowed requests are forwarded without a rewrite. It never relaxes R10. | Treated as `false` |
| `OUTLOOK_WRITEBACK_REFRESH_SCOPE` | The scope to inject, `<public-base-url>/runtime/webhooks/mcp/access_as_user offline_access`: the same URI form the code exchange and `WWW-Authenticate` already use (the GUID form `<connector-client-id>/access_as_user` also works; see §11). | Log an error and forward without a rewrite |
| `OUTLOOK_WRITEBACK_PUBLIC_BASE_URL` | Scheme and host clients connect to, e.g. `https://<subdomain>.example.com`. The single source for the issuer, `token_endpoint`, `authorization_servers` and `resource`. | Metadata endpoints log an error and return `503` |
| `OUTLOOK_WRITEBACK_CONNECTOR_CLIENT_ID` | The "Outlook Writeback MCP Connector" app's client ID, for R10. Not `OUTLOOK_WRITEBACK_CLIENT_ID`, which is the boundary-7a Graph app. | Token endpoint logs an error and returns `503` |

The tenant ID comes from the existing `OUTLOOK_WRITEBACK_TENANT_ID`. None of the new settings may fail startup: a proxy misconfiguration must not take the write tools down with it.

**R5 — Diagnostics.** For each proxied request, log only: grant type, whether `scope` was present, whether `resource` was present, whether the request was rewritten, Entra's status code, and Entra's `error` code on failure. For a request refused under R10, log the reason instead, with a separate reason for a wrong content type, an oversized body and a form that won't parse. When Entra can't be reached, log at Warning whether it was a timeout or which kind of connection failure (DNS, TLS, connect). The grant type is caller-controlled, so log it only when it is one of the two allowed values and as `other` otherwise. Never log the request body, client secret, refresh token, access token, or `error_description` free text beyond the code. The other entries are Information-level, so `Program.cs` must first remove the Application Insights SDK's default Warning-and-above logger filter (§12).

**R6 — Credentials pass through, never stored.** The proxy forwards `client_id`/`client_secret` from the form body as received. If the client authenticates with `client_secret_basic`, the `Authorization: Basic` header is forwarded to Entra; any other `Authorization` scheme (notably the `Bearer` header claude.ai attaches to MCP calls) is dropped. The proxy never adds a credential: a public-client request reaches Entra without a secret, because Entra rejects one there (`AADSTS700025`).

**R7 — Anonymous paths, narrowly.** `authsettingsV2.globalValidation.excludedPaths` lists exactly the paths that must be reachable before a bearer token exists: `/.well-known/oauth-authorization-server`, `/oauth/token`, `/.well-known/oauth-protected-resource`, and `/.well-known/oauth-protected-resource/runtime/webhooks/mcp`. `/runtime/webhooks/mcp` stays behind Easy Auth. The spike showed that an excluded path is not checked at all: a request carrying a malformed `Authorization: Bearer` header still reaches the function, so the token function must never treat the presence of that header as proof of anything.

**R8 — No regression.** After deployment, an unauthenticated request to `/runtime/webhooks/mcp` still returns `401` with the same `WWW-Authenticate` value, and a valid bearer token still reaches the MCP extension.

**R9 — Reversibility.** Rollback is configuration only, never a redeploy, and has two independent levers: turning the kill switch off stops scope injection, and removing the three metadata paths from `excludedPaths` hands discovery back to Easy Auth, which names Entra again. `/oauth/token` stays in `excludedPaths` after a rollback, because clients that connected during the cutover may still have it stored and would otherwise get a `401` from Easy Auth on every token request. With the switch off it behaves as Entra does today. Clients return to Entra's own token endpoint once they reconnect; only then can the `/oauth/token` exclusion go.

**R10 — No open relay.** Before forwarding, and regardless of the kill switch, refuse any request that is not one this server's connector app would make. Refusals use OAuth error JSON and never reach Entra:
- `grant_type` must be `authorization_code` or `refresh_token`; otherwise `400 unsupported_grant_type`. This keeps password, client-credentials and device-code grants out.
- The client ID, from the form body or the Basic header, must equal `OUTLOOK_WRITEBACK_CONNECTOR_CLIENT_ID`; otherwise `401 invalid_client`. If both are present they must agree.
- A repeated parameter, a body that is not form-encoded, or a body over 64 KB is `400 invalid_request`.

A missing client secret is not a reason to refuse, because the CLI never sends one. Entra decides whether the credentials are sufficient.

**R11 — Upstream failure.** The call to Entra has a 15-second timeout and is never retried, since a retried exchange could redeem a code or rotate a refresh token twice. A timeout or connection failure returns `503` with `{"error":"temporarily_unavailable"}`.

**R12 — Claude Code CLI keeps working.** After the cutover, a CLI registered with `--client-id` and no secret (`DEPLOYMENT.md`, "Migrate Claude Code CLI to OAuth") must still complete a fresh browser sign-in through its loopback redirect, call a tool, and refresh. Its code exchange and refresh go through `/oauth/token` under the same rules as every other client; nothing in the proxy detects or special-cases the CLI. If the CLI can't sign in after the cutover, roll back (§8).

## 5. Design Notes

- **What moves to `shared/`.** `drive-writeback`'s `TokenRequestRules` (the R10 grant, client ID and repeated-parameter checks, and the R3 rewrite) and `OAuthMetadataBuilder` (the R1 and R2 documents) hold no server identity and were written to move once a second server adopted the proxy. They move to `Sapidus.Writeback.Shared` with their tests. This is boundary-7b code, which `REPO-CONVENTIONS.md` §4 category 1 allows; it never touches Graph or either server's own credentials.
- **One change to the shared builder.** It hardcodes the two client-secret auth methods today. It takes the list as an input instead, so this server can add `none` (R1) while `drive-writeback`'s document stays exactly as it is.
- **What stays per-server.** The Functions classes, `EntraTokenForwarder`, `OAuthProxyOptions` with its setting names, and the `host.json` and Easy Auth changes are copied and adapted from `drive-writeback`. That repeats some code, but it keeps the forwarding of live credentials and each server's configuration independent.
- **Where it lives.** HTTP-trigger functions in `outlook-writeback/Functions/`, with the supporting classes in `outlook-writeback/OAuth/`. Serving `/.well-known/*` and `/oauth/*` at the host root needs `extensions.http.routePrefix` set to an empty string in `host.json`; the spike confirmed the MCP extension's `/runtime/webhooks/mcp` route is unaffected (§11, Q3).
- **Why a proxy and not a metadata-only change.** The failure is inside the request Claude's backend sends, so only something in the request path can correct it.
- **Issuer consistency.** RFC 8414 clients compare the metadata `issuer` to the authorization-server identifier they derived it from. Ours is this host, so R1 and R2 must name the same host everywhere, which is why both read `OUTLOOK_WRITEBACK_PUBLIC_BASE_URL`. That setting joins the custom domain cutover rules in `DEPLOYMENT.md`.
- **Entra constraints.** Entra's `authorization_endpoint` is used unchanged, so the user still signs in on Microsoft's pages and the connector app's redirect URIs, including the CLI's loopback ones, stay valid. The proxy never sees the sign-in itself, only the later token requests. Those requests now reach Entra from the Function App's outbound IP instead of Anthropic's (or, for the CLI, the user's machine), which is what the sign-in logs and any location-based Conditional Access policy will see.
- **Flooding is an accepted risk.** Nothing rate-limits `/oauth/token`, and the Function App is capped at one instance, so a flood of junk requests could slow or block the MCP tools. R10 refuses most junk before it reaches Entra, but the connector's client ID is not a secret, so a request that uses it is forwarded and can stay open for up to R11's 15 seconds. We accept this for a single-user server: a flood costs availability, not access to data. If it happens, remove `/oauth/token` from `excludedPaths`, so Easy Auth rejects unauthenticated requests before they reach the app. Token requests through the proxy, including new sign-ins, then fail until the path is excluded again or discovery is rolled back.
- **Observability limits.** Requests Easy Auth rejects with a 401 never reach the Functions host, so App Insights will not show them. The sign-in logs in Entra are the authoritative record for success or failure of refreshes.
- **Existing connections.** Users must disconnect and reconnect once so Claude re-reads discovery and stores the new `token_endpoint`. The CLI needs a fresh sign-in for the same reason.

## 6. Open Questions

The spike (§11) answered Q1, Q3 and Q5 and gave a strong inference for Q2.

1. **Can Easy Auth's generated protected-resource document list a different `authorization_servers`?** Answered: no (§11). R2 is custom code.
2. **What does claude.ai actually send on refresh?** Inferred: no `scope` (§11). R5's log line confirms it on first contact, on `drive-writeback` first.
3. **Do root-level `/.well-known/*` and `/oauth/*` routes coexist with the MCP extension's route once `routePrefix` is emptied, and does `excludedPaths` bypass Easy Auth for them cleanly?** Answered: yes (§11).
4. **Does claude.ai accept our metadata and the reissued token response?** Specifically, does it honor a `token_endpoint` on a host different from Entra's, with the connector's pre-entered client ID and secret. Open. `drive-writeback`'s production cutover answers it first, and this server's cutover waits for that answer (§8).
5. **Does the injected scope make Entra succeed?** Answered: yes, by hand against this connector app (§11). That test used the public-client registration; the cutover confirms it for claude.ai's confidential one.
6. **Does Claude Code CLI accept our metadata?** Open. `drive-writeback` has no CLI registration, so its cutover can't answer this. The points to check are whether the CLI accepts an issuer on this host with an `authorization_endpoint` on Entra's, and whether it sends no secret to `/oauth/token`. Only this server's cutover answers it against production.
7. **Do the CLI's refreshes fail today?** Unknown. The sign-in logs in §11 show only `python-httpx` refreshes. If the CLI also omits `scope`, the proxy fixes it too; if it sends one, the proxy leaves it alone. Neither answer changes the design.

## 7. Verification

- **Unit, shared.** `drive-writeback`'s tests for the two classes move with them and keep passing. Add: the builder advertises exactly the auth methods it is given; the rules accept a request with the right `client_id` in the body and no secret.
- **Unit, this server.** The settings fall back per R4 when missing. The token function forwards Basic auth and drops Bearer, forwards a public-client code exchange and refresh without adding a credential, refuses each R10 case with the switch on and off without calling Entra, returns `503` on an upstream timeout, and never emits a log entry containing form values. The metadata functions serve the R1 document with `none` included, and the R2 `resource` for each path.
- **Local.** With `func start`, confirm all five MCP tools are still listed and the three documents are served.
- **Manual.** `curl` the metadata and PRM documents; send `/oauth/token` a disallowed grant and a wrong client ID and confirm both are refused; confirm R5's log line actually appears in Application Insights; reconnect the claude.ai connector and let the first refresh happen; sign in again from the CLI, call a tool, and call one again after the token has expired.
- **Production signal.** After the cutover, the Entra non-interactive sign-in log for the "Outlook Writeback MCP Connector" app (`az rest` against `beta/auditLogs/signIns` filtered on `nonInteractiveUser`, which needs the beta endpoint) should show refreshes with code 0 and no new 90009 rows over several days. This server is used roughly weekly, so deliberately use it after idle gaps of more than an hour during that time, or there may be too few refreshes to judge by. Separately, record whether Claude Desktop's "needs authentication" dialog still appears.

## 8. Rollout and Rollback

**Prerequisite:** `drive-writeback`'s cutover is done and its logs show claude.ai refreshing successfully through the proxy (Q4). The code can merge and release before that, because it changes nothing for clients until `excludedPaths` changes. If Q4's answer is no, stop here; this design would not help this server either.

**Cutover:**
1. Capture the current `authsettingsV2` (expected: `requireAuthentication: true`, `Return401`, no `excludedPaths`) and the live PRM response, as a record of the original state. Keep both outside the repo, which is public: they contain real subscription, tenant and client IDs. Rollback edits the live configuration instead of restoring this copy, so it keeps any Easy Auth change made since.
2. Set the R4 settings with the kill switch off, then release. Discovery still points at Entra, so nothing changes for clients.
3. Add `/oauth/token` to `excludedPaths` and check R10's refusals and R5's log line against production.
4. Turn the kill switch on.
5. Add the three metadata paths to `excludedPaths`. This is the step that flips discovery. Check R1, R2 and R8.
6. Sign in again from Claude Code CLI and call a tool (R12, Q6). This comes first because it gives an answer immediately, while claude.ai's refresh takes about an hour.
7. Disconnect and reconnect the connector, then wait for the first refresh.

**Rollback:** remove the three metadata paths from `excludedPaths`, turn the kill switch off, then reconnect the connector and sign in again from the CLI. Leave `/oauth/token` excluded until every client has done so (R9).

**Removal:** take the whole mechanism out once anthropics/claude-ai-mcp#228 is fixed and a clean week of refreshes confirms it, in the same order as a rollback. The shared classes go only when `drive-writeback` has removed its proxy too.

## 9. Documentation to Update on Landing

- `outlook-writeback/DEPLOYMENT.md`:
  - The "PRM endpoint — no custom code needed" subsection no longer holds; replace it with a proxy section covering the settings, cutover and rollback from §8, modeled on `drive-writeback/DEPLOYMENT.md`'s "OAuth token proxy and discovery documents".
  - The `authsettingsV2` payload gains `excludedPaths`, and the validation checks gain the new documents and refusals.
  - The custom-domain section must change `OUTLOOK_WRITEBACK_PUBLIC_BASE_URL` and `OUTLOOK_WRITEBACK_REFRESH_SCOPE` alongside `WEBSITE_AUTH_PRM_DEFAULT_WITH_SCOPES`.
  - The CLI section must say that the CLI's token requests now go through the proxy.
  - "Known issue: Claude-side OAuth refresh gap" must point to the proxy instead of describing the bug as unmitigated.
- `outlook-writeback/local.settings.json.example`: the four new settings.
- `outlook-writeback/CLAUDE.md`: the new functions, the `excludedPaths` carve-outs, and the rule that `/runtime/webhooks/mcp` is never excluded.
- Root `CLAUDE.md`: its boundary-7b note names `drive-writeback`'s proxy as the only exception, and its `shared/` section should mention the proxy classes.
- `REPO-CONVENTIONS.md` §4: name the two classes as the first use of category 1.
- `README.md`: the line about the Claude-side refresh bug, which says `outlook-writeback`'s `DEPLOYMENT.md` covers the manual mitigation.
- `drive-writeback/CLAUDE.md`: its note that the two classes can move to `shared/` later. This goes in the `shared/` PR (§10), not this server's release PR.

## 10. Milestones

A releasable PR may touch only one server's folder (root `CLAUDE.md`, "One server per releasable PR"), so the work is split into separate PRs:

1. **Evidence.** Complete; no further spike is planned (§11, §12).
2. **Logger-filter fix.** A `fix(outlook-writeback)` PR porting `drive-writeback`'s fix (#33) to `Program.cs`. It can ship ahead of everything else.
3. **Move the core to `shared/`.** A `refactor` PR touching `shared/` and `drive-writeback/`: move the two classes and their tests, make the builder's auth methods an input, and switch `drive-writeback` to the shared types with no change in behavior. It releases nothing by itself; `drive-writeback` deploys it with its next release. Avoid releasing `drive-writeback` during its own observation week, so that week measures one version.
4. **Implementation.** A `feat(outlook-writeback)` PR touching only `outlook-writeback/` and root files: the settings, the forwarder, the functions, then the `host.json` and documentation changes, each committed separately with tests added incrementally.
5. **Production cutover.** Follow §8, including its prerequisite. Answers Q6.
6. **Observation.** A week of sign-in logs, including the deliberate use after idle gaps from §7. Then record the outcomes of Q4, Q6 and Q7 here and move this PRD to `docs/archive/`.

## 11. Prior Evidence: Spike on This Server (completed 2026-12-18)

The spike ran against this server's connector app and a throwaway Function App. This connector app has a public-client loopback redirect, so it could be tested by hand without changing its registration.

**Go.** The injected scope fixes the refresh against Entra, and Easy Auth allows the anonymous carve-outs and a self-served PRM document this design needs. What it could not test is whether real clients follow our metadata (Q4 and Q6).

Method: the Entra sign-in logs (read-only), a by-hand authorization-code + PKCE sign-in through the connector app's loopback redirect followed by refresh requests sent straight to Entra, and a throwaway `outlook-writeback-spike-rg` / `-func` running a scratch app (never committed) with this server's package pins and Easy Auth payload, plus `routePrefix: ""`. The resource group was deleted afterwards. No production resource or app registration was changed.

**Sign-in logs.** From 2026-12-12 to 2026-12-18 there were ten non-interactive refreshes from `python-httpx/0.28.1`, all failing with `90009` and all authenticating with the client secret (`clientCredentialType: clientSecret`). Each follows a successful code exchange by 1–9 hours. Both the successes and the failures record the connector app itself as the resource, so these logs cannot show whether claude.ai sends a `resource` parameter.

**Q5: the injected scope works.** Refresh requests sent straight to Entra:

| Case | Request | Result |
|---|---|---|
| a | no `scope`, no `resource` | `400 invalid_request`, `AADSTS90009` (same as the logs) |
| b | no `scope`, `resource=<host>/runtime/webhooks/mcp` | `400`, `AADSTS90009` |
| c | `scope=<host>/runtime/webhooks/mcp/access_as_user offline_access` | `200`, refresh token rotated |
| d | case c plus a matching `resource` | `200`, refresh token rotated |
| e | `scope=<client-id>/access_as_user offline_access` | `200`, refresh token rotated |
| f | case c without `offline_access` | `200`, refresh token still returned |

Every successful case returned an access token with the same claims as the original code exchange (`aud` = the connector app's GUID, `scp=access_as_user`, `ver=2.0`). Production accepted the case-c token for an MCP `initialize` (`200`).

One caveat: these requests used the public-client registration, the one the CLI uses, while claude.ai is a confidential client. Case a reproduces the production error exactly, so 90009 depends on how the requested resource is resolved, not on how the client authenticates.

**Q2: what claude.ai sends.** It omits `scope`, inferred from cases a and b: both fail with the exact production error, while every request with a scope succeeds. It cannot be a URI-form scope, because case c succeeds with one. Whether claude.ai also sends `resource` is unknown, and it doesn't matter: the request fails without a scope either way (cases a and b) and succeeds with one either way (cases c and d).

**Q1: Easy Auth's PRM.** There is no documented setting for overriding `authorization_servers`. Microsoft Learn names only `WEBSITE_AUTH_PRM_DEFAULT_WITH_SCOPES` and labels the PRM feature preview. Without `excludedPaths`, Easy Auth answers both PRM paths itself, ahead of the app, even when the app has functions on those routes. Once both paths are in `excludedPaths`, the app's own document is served at both, and `WWW-Authenticate`'s `resource_metadata` keeps pointing at `/.well-known/oauth-protected-resource/runtime/webhooks/mcp` unchanged.

**Q3: routes and `excludedPaths`.** Yes on both counts. With `routePrefix: ""`, HTTP functions at `/.well-known/oauth-authorization-server`, `/.well-known/oauth-protected-resource/{*rest}` and `/oauth/token` work alongside the MCP extension's `/runtime/webhooks/mcp`, which still serves `initialize`. Excluded paths reach the function anonymously, with Basic auth, and with a malformed Bearer token alike. Without an exclusion, Easy Auth rejects the malformed Bearer token with an `IDX12729` 401. `/runtime/webhooks/mcp` keeps returning `401` with an unchanged `WWW-Authenticate` under every exclusion set tested, and a valid token still gets `200` through it.

**Incidental findings, for implementation and `DEPLOYMENT.md`:**
- Easy Auth checks only the GUID audience. On the spike host, it accepted a token whose `scp` came from the production host's URI-form scope. Per-host scope strings therefore matter for Entra's resource/scope consistency check (`AADSTS9010010`), not for Easy Auth itself.
- On Flex Consumption, `az functionapp deploy --type zip` failed with `415`. `az functionapp deployment source config-zip` succeeded.
- Easy Auth's `WWW-Authenticate` on any protected path names a per-path `resource_metadata` (e.g. `/.well-known/oauth-protected-resource/oauth/token` for an unauthenticated `/oauth/token`). The `excludedPaths` carve-out makes that irrelevant for our routes.

## 12. Evidence from `drive-writeback` (2026-12-22)

These findings come from the sibling server's production resources and code. This server's production telemetry has not been checked for the second one.

**Same failure, larger sample.** `drive-writeback`'s connector app had 18 refreshes from 2026-12-16 to 2026-12-22, all failing with `90009`. Its only successes were 11 code exchanges, each within 20 seconds of an interactive sign-in. See that PRD's §12.

**Application Insights drops Information logs.** `drive-writeback`'s production delivered no Information-level entries from the worker's own logger, because the Application Insights SDK registers a default Warning-and-above filter. #33 fixed it there. This server's `Program.cs` sets up Application Insights the same way and has no such fix, so `delete_event`'s `outcome=preview` and `outcome=confirmed` entries, which are Information-level, are very likely being dropped today. R5 depends on the fix.

**What its release has and hasn't shown.** The proxy code passed its offline tests and a local Functions host check, where a refresh with a dummy token reached Entra and returned Entra's own error. A successful refresh through the proxy had not been observed when that code merged; its cutover provides that (Q4).
