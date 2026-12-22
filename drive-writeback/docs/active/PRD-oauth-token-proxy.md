# PRD: OAuth Token Proxy for the Claude-Side Refresh Gap (#228)

**Owner:** Keith Mendoza
**Status:** Implemented — pending deployment; only Q4 (§6) remains open, and only the production cutover can answer it
**Target platform:** Azure
**Language:** C#
**Target clients:** claude.ai, Claude Desktop, Claude Cowork
**Repo location:** `sapidus-writeback-mcp/drive-writeback/`
**Upstream issue:** [anthropics/claude-ai-mcp#228](https://github.com/anthropics/claude-ai-mcp/issues/228)

---

## 1. Problem Statement

Boundary 7b (Claude → this server) runs on Easy Auth with Entra ID as the authorization server, using the "Drive Writeback MCP Connector" app (`DEPLOYMENT.md`, "Multi-client OAuth via Easy Auth + Entra ID"). Access tokens live roughly an hour, after which the connector is supposed to refresh silently. It doesn't: the connector keeps showing "Connected", the stored access token is dead, and the next tool call fails until the user manually reconnects. Claude Desktop surfaces this as a "needs authentication" dialog before it calls the server at all.

The connector app's Entra sign-in logs show the mechanism (§12). From 2026-12-16 to 2026-12-22, every one of its 18 refresh attempts failed with `AADSTS90009` — "Application is requesting a token for itself. This scenario is supported only if resource is specified using the GUID based App Identifier." The only successful token requests were the code exchanges that immediately followed an interactive sign-in. All of them came from the same user agent, `python-httpx/0.28.1`.

That matches the diagnosis in #228: claude.ai's backend sends `grant_type=refresh_token` to Entra without a `scope`, and because the connector app is both the OAuth client and the protected API, Entra reads the request as an app asking for a token for itself and rejects it. A spike reproduced it by hand against `outlook-writeback`'s connector app, which has the identical self-referencing shape (§11): a refresh with no `scope` returns exactly this error, whether or not a `resource` parameter is sent, while every request carrying a scope succeeds.

Whether Claude Desktop's reconnect dialog is a downstream effect of the failed backend refresh (a dead stored credential) or a separate problem is unproven. This PRD fixes the part with evidence behind it and treats the Desktop dialog as something to measure afterward, not a promised outcome.

## 2. Goals

- Make the backend's refresh succeed against Entra by interposing a token endpoint we control, so that a refresh request lacking a usable scope gets one added before it is forwarded to Entra.
- Keep the change reversible. Pointing discovery back at Entra must restore today's behavior exactly, and rollback must not require a code change.
- Keep this server's auth layering intact: Entra still authenticates the user and issues the tokens, Easy Auth still validates every MCP request, and no token or secret is stored, cached or logged by the proxy.
- Stay client-agnostic per `REPO-CONVENTIONS.md` §9. The proxy only adds a scope when one is missing; any MCP client using the connector app's client ID that already sends a valid scope sees no change.
- Expose no general-purpose relay to Entra. The token endpoint is anonymous, so it serves only this server's connector app and only the two grants that app uses.
- Leave the core reusable, so another server in this repo with the same Easy Auth shape does not repeat the work (§5).

## 3. Non-Goals

- **Fixing #228 upstream, or claiming the bug is closed.** This is a server-side workaround for a client-side bug. It is removed when Anthropic ships a fix.
- **Claude Code CLI.** This server has no CLI registration against the deployed Function App, and the connector app's `publicClient.redirectUris` are unset (`DEPLOYMENT.md`, "Multi-client OAuth"). Nothing here adds one.
- **outlook-writeback.** It shares the Easy Auth shape and is affected too, but per-server isolation (`REPO-CONVENTIONS.md` §3) means it gets its own rollout, planned separately once this one proves out. That rollout must also keep its Claude Code CLI sign-in working, which this server doesn't have. Moving the reusable core (§5) into `shared/` is deferred until that second server adopts it, the same way `ConfirmationTokenService` was extracted only when a second server needed it. This is boundary-7b code, which `REPO-CONVENTIONS.md` §4 category 1 allows in `shared/`; it never touches Graph or this server's own credentials.
- **Dynamic client registration.** Entra has none, and claude.ai already uses the client ID and secret entered in the connector's Advanced Settings. The new metadata document advertises no `registration_endpoint`.
- **Longer token lifetimes.** A Conditional Access or token-lifetime policy is independent and still worth doing; it only reduces how often a refresh is needed.
- **Fixing the Desktop dialog directly.** See §1; it is measured, not promised.

## 4. Functional Requirements

**R1 — Authorization-server metadata.** Serve `GET /.well-known/oauth-authorization-server` unauthenticated. It advertises the configured public base URL (R4) as the issuer, Entra's v2.0 `authorization_endpoint` for this tenant, `/oauth/token` under that base URL as `token_endpoint`, `code_challenge_methods_supported: ["S256"]`, `grant_types_supported: ["authorization_code", "refresh_token"]`, `response_types_supported: ["code"]`, `token_endpoint_auth_methods_supported: ["client_secret_post", "client_secret_basic"]`, and `scopes_supported` copied from what the protected-resource document lists today plus `offline_access`.

**R2 — Resource metadata points at us.** The protected-resource metadata's `authorization_servers` must name the public base URL, not `login.microsoftonline.com`. Easy Auth has no setting for this (§11, Q1), so serve the document ourselves at both `/.well-known/oauth-protected-resource` and `/.well-known/oauth-protected-resource/runtime/webhooks/mcp`, and exclude both paths from Easy Auth (R7). `resource` is the public base URL plus the path suffix (it differs between the two paths). This deliberately departs from Easy Auth, which derives it from the request's `Host` header: only one hostname works for OAuth at a time (`DEPLOYMENT.md`, "Custom domain"), so advertising the other one only leads to a failed sign-in. `scopes_supported` still comes from `WEBSITE_AUTH_PRM_DEFAULT_WITH_SCOPES`. Easy Auth keeps generating the `WWW-Authenticate` `resource_metadata` pointer, and the spike showed that it does not change.

**R3 — Token proxy.** `POST /oauth/token` accepts `application/x-www-form-urlencoded`, forwards to `https://login.microsoftonline.com/<tenant-id>/oauth2/v2.0/token`, and returns Entra's status code and JSON body unchanged, along with its `Content-Type`, `Cache-Control`, `Pragma`, `Retry-After` and `WWW-Authenticate` headers. It rewrites the request in exactly one case: `grant_type=refresh_token` with a `scope` that is absent or blank, where it sets `scope` to the configured value (R4). A present scope of any form is left alone; the spike showed Entra accepts URI-form and GUID-form scopes alike. Every other request that passes R10 keeps all its parameters and values, including any `resource` parameter, since Entra accepted a matching `resource` alongside the injected scope (§11, Q5 case d). The body sent to Entra is always rebuilt from the parsed fields that passed R10, never copied from the raw bytes, so its encoding may differ from what the client sent. This way Entra can't read a request differently from the way R10 checked it.

**R4 — Configuration.** All values are app settings, read at startup:

| Setting | Purpose | If missing |
|---|---|---|
| `DRIVE_WRITEBACK_TOKEN_PROXY_ENABLED` | Kill switch. Controls scope injection only: when it is not `true`, allowed requests are forwarded without a rewrite. It never relaxes R10. | Treated as `false` |
| `DRIVE_WRITEBACK_REFRESH_SCOPE` | The scope to inject, `<public-base-url>/runtime/webhooks/mcp/access_as_user offline_access`: the same URI form the code exchange and `WWW-Authenticate` already use (the GUID form `<connector-client-id>/access_as_user` also works; see §11). | Log an error and forward without a rewrite |
| `DRIVE_WRITEBACK_PUBLIC_BASE_URL` | Scheme and host clients connect to, e.g. `https://<subdomain>.example.com`. The single source for the issuer, `token_endpoint`, `authorization_servers` and `resource`. | Metadata endpoints log an error and return `503` |
| `DRIVE_WRITEBACK_CONNECTOR_CLIENT_ID` | The "Drive Writeback MCP Connector" app's client ID, for R10. Not `DRIVE_WRITEBACK_CLIENT_ID`, which is the boundary-7a Graph app. | Token endpoint logs an error and returns `503` |

The tenant ID comes from the existing `DRIVE_WRITEBACK_TENANT_ID`. None of the new settings may fail startup: a proxy misconfiguration must not take the write tools down with it.

**R5 — Diagnostics.** For each proxied request, log only: grant type, whether `scope` was present, whether `resource` was present, whether the request was rewritten, Entra's status code, and Entra's `error` code on failure. For a request refused under R10, log the reason instead, with a separate reason for a wrong content type, an oversized body and a form that won't parse. When Entra can't be reached, log at Warning whether it was a timeout or which kind of connection failure (DNS, TLS, connect). The grant type is caller-controlled, so log it only when it is one of the two allowed values and as `other` otherwise. Never log the request body, client secret, refresh token, access token, or `error_description` free text beyond the code. This confirms §6 Q2 against real claude.ai traffic from the first refresh after deployment. The other entries are Information-level, which production drops today (§12), so `Program.cs` must first remove the Application Insights SDK's default Warning-and-above logger filter.

**R6 — Credentials pass through, never stored.** The proxy forwards `client_id`/`client_secret` from the form body as received. If the client authenticates with `client_secret_basic`, the `Authorization: Basic` header is forwarded to Entra; any other `Authorization` scheme (notably the `Bearer` header claude.ai attaches to MCP calls) is dropped.

**R7 — Anonymous paths, narrowly.** `authsettingsV2.globalValidation.excludedPaths` lists exactly the paths that must be reachable before a bearer token exists: `/.well-known/oauth-authorization-server`, `/oauth/token`, `/.well-known/oauth-protected-resource`, and `/.well-known/oauth-protected-resource/runtime/webhooks/mcp`. `/runtime/webhooks/mcp` stays behind Easy Auth. The spike showed that an excluded path is not checked at all: a request carrying a malformed `Authorization: Bearer` header still reaches the function, so the token function must never treat the presence of that header as proof of anything.

**R8 — No regression.** After deployment, an unauthenticated request to `/runtime/webhooks/mcp` still returns `401` with the same `WWW-Authenticate` value, and a valid bearer token still reaches the MCP extension.

**R9 — Reversibility.** Rollback is configuration only, never a redeploy, and has two independent levers: turning the kill switch off stops scope injection, and removing the three metadata paths from `excludedPaths` hands discovery back to Easy Auth, which names Entra again. `/oauth/token` stays in `excludedPaths` after a rollback, because clients that connected during the cutover may still have it stored and would otherwise get a `401` from Easy Auth on every token request. With the switch off it behaves as Entra does today. Clients return to Entra's own token endpoint once they reconnect; only then can the `/oauth/token` exclusion go.

**R10 — No open relay.** Before forwarding, and regardless of the kill switch, refuse any request that is not one this server's connector would make. Refusals use OAuth error JSON and never reach Entra:
- `grant_type` must be `authorization_code` or `refresh_token`; otherwise `400 unsupported_grant_type`. This keeps password, client-credentials and device-code grants out.
- The client ID, from the form body or the Basic header, must equal `DRIVE_WRITEBACK_CONNECTOR_CLIENT_ID`; otherwise `401 invalid_client`. If both are present they must agree.
- A repeated parameter, a body that is not form-encoded, or a body over 64 KB is `400 invalid_request`.

**R11 — Upstream failure.** The call to Entra has a 15-second timeout and is never retried, since a retried exchange could redeem a code or rotate a refresh token twice. A timeout or connection failure returns `503` with `{"error":"temporarily_unavailable"}`.

## 5. Design Notes

- **Where it lives.** A small HTTP-trigger function pair in `drive-writeback/Functions/` (metadata and token proxy). Serving `/.well-known/*` and `/oauth/*` at the host root needs `extensions.http.routePrefix` set to an empty string in `host.json`; the spike confirmed the MCP extension's `/runtime/webhooks/mcp` route is unaffected (§11, Q3).
- **Reusable core.** Two pieces carry no server identity and are written so they can move to `shared/` unchanged when a second server adopts the proxy: the rewrite decision (form fields plus the scope to inject in, rewrite-or-forward out), and the builder for the authorization-server and protected-resource documents (issuer, tenant and scopes in). Both are pure classes, unit-testable without HTTP. The Functions classes, the forwarding call, the setting names and the `host.json`/Easy Auth changes stay per-server.
- **Why a proxy and not a metadata-only change.** The failure is inside the request Claude's backend sends, so only something in the request path can correct it.
- **Issuer consistency.** RFC 8414 clients compare the metadata `issuer` to the authorization-server identifier they derived it from. Ours is this host, so R1 and R2 must name the same host everywhere, which is why both read `DRIVE_WRITEBACK_PUBLIC_BASE_URL`. That setting joins the custom domain cutover rules in `DEPLOYMENT.md`.
- **Entra constraints.** Entra's `authorization_endpoint` is used unchanged, so the user still signs in on Microsoft's pages and the connector app's redirect URIs stay valid. The proxy never sees the sign-in itself, only the later token requests. Those requests now reach Entra from the Function App's outbound IP instead of Anthropic's, which is what the sign-in logs and any location-based Conditional Access policy will see.
- **Flooding is an accepted risk.** Nothing rate-limits `/oauth/token`, and the Function App is capped at one instance, so a flood of junk requests could slow or block the MCP tools. R10 refuses most junk before it reaches Entra, but the connector's client ID is not a secret, so a request that uses it is forwarded and can stay open for up to R11's 15 seconds. We accept this for a single-user server: a flood costs availability, not access to data. If it happens, remove `/oauth/token` from `excludedPaths`, so Easy Auth rejects unauthenticated requests before they reach the app. Refreshes through the proxy then fail until the path is excluded again.
- **Observability limits.** Requests Easy Auth rejects with a 401 never reach the Functions host, so App Insights will not show them. The sign-in logs in Entra are the authoritative record for success or failure of refreshes.
- **Existing connections.** Users must disconnect and reconnect once so Claude re-reads discovery and stores the new `token_endpoint`.

## 6. Open Questions

The spike (§11) answered Q1, Q3 and Q5 and gave a strong inference for Q2. Q4 is the only one still open.

1. **Can Easy Auth's generated protected-resource document list a different `authorization_servers`?** Answered: no (§11). R2 is custom code.
2. **What does claude.ai actually send on refresh?** Inferred: no `scope` (§11). R5's log line confirms it on first contact.
3. **Do root-level `/.well-known/*` and `/oauth/*` routes coexist with the MCP extension's route once `routePrefix` is emptied, and does `excludedPaths` bypass Easy Auth for them cleanly?** Answered: yes (§11).
4. **Does claude.ai accept our metadata and the reissued token response?** Specifically, does it honor a `token_endpoint` on a host different from Entra's, with the connector's pre-entered client ID and secret. Open; only the production cutover answers it.
5. **Does the injected scope make Entra succeed?** Answered: yes, against `outlook-writeback`'s connector app (§11). Expected to transfer: this server's connector app has the same self-referencing registration and fails the same way (§12). Not reproduced by hand against this app; the cutover confirms it.

## 7. Verification

- **Unit.** The rewrite class: injects when `refresh_token` and scope is absent or blank; leaves `authorization_code` untouched; leaves a present, valid scope untouched; forwards Basic auth and drops Bearer; refuses each R10 case with the switch on and off, without calling Entra; falls back per R4 when a setting is missing; returns `503` on an upstream timeout; never emits a log entry containing form values. The metadata builder: issuer, endpoints and scopes per R1/R2, `resource` per path suffix.
- **Manual.** `curl` the metadata and PRM documents; send `/oauth/token` a disallowed grant and a wrong client ID and confirm both are refused; confirm R5's log line actually appears in Application Insights; reconnect the claude.ai connector and let the first refresh happen.
- **Production signal.** After the cutover, the Entra non-interactive sign-in log for the "Drive Writeback MCP Connector" app (`az rest` against `beta/auditLogs/signIns` filtered on `nonInteractiveUser`, which needs the beta endpoint) should show refreshes with code 0 and no new 90009 rows over several days. Separately, record whether Claude Desktop's "needs authentication" dialog still appears.

## 8. Rollout and Rollback

**Cutover:**
1. Capture the current `authsettingsV2` (expected: `requireAuthentication: true`, `Return401`, no `excludedPaths`) and the live PRM response, as a record of the original state. Rollback edits the live configuration instead of restoring this copy, so it keeps any Easy Auth change made since.
2. Set the R4 settings with the kill switch off, then release. Discovery still points at Entra, so nothing changes for clients.
3. Add `/oauth/token` to `excludedPaths` and check R10's refusals and R5's log line against production.
4. Turn the kill switch on.
5. Add the three metadata paths to `excludedPaths`. This is the step that flips discovery. Check R1, R2 and R8.
6. Disconnect and reconnect the connector, then wait for the first refresh.

**Rollback:** remove the three metadata paths from `excludedPaths`, turn the kill switch off, and reconnect the connector. Leave `/oauth/token` excluded until every client has reconnected (R9).

**Removal:** take the whole mechanism out once anthropics/claude-ai-mcp#228 is fixed and a clean week of refreshes confirms it, in the same order as a rollback.

## 9. Documentation to Update on Landing

- `drive-writeback/DEPLOYMENT.md`: the "PRM endpoint — no custom code needed" subsection no longer holds; the `authsettingsV2` payload gains `excludedPaths`; the custom-domain section must cover `DRIVE_WRITEBACK_PUBLIC_BASE_URL` and `DRIVE_WRITEBACK_REFRESH_SCOPE` alongside `WEBSITE_AUTH_PRM_DEFAULT_WITH_SCOPES`; its claim that no source change is needed because the code holds no hostname stays true, but the new settings must change with the domain; document the cutover and rollback steps from §8; add the `config-zip` deploy note from §11 if the deploy section needs it.
- `drive-writeback/local.settings.json.example`: the four new settings.
- `drive-writeback/CLAUDE.md` and the root `CLAUDE.md`: note the new functions and the `excludedPaths` carve-outs.
- `README.md`: the existing line about the Claude-side refresh bug, which says `DEPLOYMENT.md` covers the mitigation.

## 10. Milestones

1. **Evidence.** Complete; no further spike is planned. See §11 for the spike (2026-12-18) and §12 for the sign-in log check on this server's connector app (2026-12-22).
2. **Implementation.** On its own branch, touching only `drive-writeback/` and root files, since the PR is releasable (root `CLAUDE.md`, "One server per releasable PR"). First the Application Insights logger-filter fix, which also restores the existing audit log and can ship ahead of the rest. Then the request rules (R3 rewrite, R10 refusals) with tests, the metadata builder with tests, the two functions, and the `host.json` and `DEPLOYMENT.md` changes, each committed separately with tests added incrementally.
3. **Production cutover.** Follow §8. Answers Q4.
4. **Observation.** A week of sign-in logs. Then record the outcome of Q4 here and move this PRD to `docs/archive/`.

## 11. Prior Evidence: Spike on `outlook-writeback` (completed 2026-12-18)

The spike ran against `outlook-writeback`'s connector app and a throwaway Function App, not this server's. That connector app has a public-client loopback redirect, so it could be tested by hand without changing its registration. It is not repeated for this server: both use the same package versions, host settings and self-referencing app registration. The cutover (§8) confirms the result here, and §12 covers this server's own logs.

**Go.** The injected scope fixes the refresh against Entra, and Easy Auth allows the anonymous carve-outs and a self-served PRM document this design needs. The one remaining unknown, Q4 (whether claude.ai follows our metadata), can only be answered by a production cutover, which R9 keeps reversible.

Method: the Entra sign-in logs (read-only), a by-hand authorization-code + PKCE sign-in through that connector app's loopback redirect followed by refresh requests sent straight to Entra, and a throwaway `outlook-writeback-spike-rg` / `-func` running a scratch app (never committed) with `outlook-writeback`'s package pins and Easy Auth payload, plus `routePrefix: ""`. The resource group was deleted afterwards. No production resource or app registration was changed.

**Sign-in logs (`outlook-writeback`).** From 2026-12-12 to 2026-12-18 there were ten non-interactive refreshes from `python-httpx/0.28.1`, all failing with `90009` and all authenticating with the client secret (`clientCredentialType: clientSecret`). Each follows a successful code exchange by 1–9 hours. Both the successes and the failures record the connector app itself as the resource, so these logs cannot show whether claude.ai sends a `resource` parameter.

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

One caveat: these requests used the public-client registration, while claude.ai is a confidential client. Case a reproduces the production error exactly, so 90009 depends on how the requested resource is resolved, not on how the client authenticates.

**Q2: what claude.ai sends.** It omits `scope`, inferred from cases a and b: both fail with the exact production error, while every request with a scope succeeds. It cannot be a URI-form scope, because case c succeeds with one. Whether claude.ai also sends `resource` is unknown, and it doesn't matter: the request fails without a scope either way (cases a and b) and succeeds with one either way (cases c and d).

**Q1: Easy Auth's PRM.** There is no documented setting for overriding `authorization_servers`. Microsoft Learn names only `WEBSITE_AUTH_PRM_DEFAULT_WITH_SCOPES` and labels the PRM feature preview. Without `excludedPaths`, Easy Auth answers both PRM paths itself, ahead of the app, even when the app has functions on those routes. Once both paths are in `excludedPaths`, the app's own document is served at both, and `WWW-Authenticate`'s `resource_metadata` keeps pointing at `/.well-known/oauth-protected-resource/runtime/webhooks/mcp` unchanged.

**Q3: routes and `excludedPaths`.** Yes on both counts. With `routePrefix: ""`, HTTP functions at `/.well-known/oauth-authorization-server`, `/.well-known/oauth-protected-resource/{*rest}` and `/oauth/token` work alongside the MCP extension's `/runtime/webhooks/mcp`, which still serves `initialize`. Excluded paths reach the function anonymously, with Basic auth, and with a malformed Bearer token alike. Without an exclusion, Easy Auth rejects the malformed Bearer token with an `IDX12729` 401. `/runtime/webhooks/mcp` keeps returning `401` with an unchanged `WWW-Authenticate` under every exclusion set tested, and a valid token still gets `200` through it.

**Q4: does claude.ai accept our metadata?** Still open. It needs the real proxy and a connector pointed at it. If claude.ai ignores the advertised `token_endpoint`, the fallback is to flip discovery back (R9), which is a configuration change only.

**Incidental findings, for implementation and `DEPLOYMENT.md`:**
- Easy Auth checks only the GUID audience. On the spike host, it accepted a token whose `scp` came from the production host's URI-form scope. Per-host scope strings therefore matter for Entra's resource/scope consistency check (`AADSTS9010010`), not for Easy Auth itself.
- On Flex Consumption, `az functionapp deploy --type zip` failed with `415`. `az functionapp deployment source config-zip` succeeded.
- Easy Auth's `WWW-Authenticate` on any protected path names a per-path `resource_metadata` (e.g. `/.well-known/oauth-protected-resource/oauth/token` for an unauthenticated `/oauth/token`). The `excludedPaths` carve-out makes that irrelevant for our routes.

## 12. Production Check on This Server (2026-12-22)

Read-only queries against this server's own production resources. Nothing was changed.

**Sign-in logs.** The "Drive Writeback MCP Connector" app has 29 non-interactive sign-ins from 2026-12-16 to 2026-12-22, all from `python-httpx/0.28.1` and all authenticating with the client secret:

| Result | Count | When |
|---|---|---|
| Success | 11 | Each within 20 seconds of an interactive sign-in, i.e. a code exchange |
| `90009` | 18 | All other requests, i.e. refreshes |

No refresh succeeded in the period, and there were no other error codes. `outlook-writeback`'s logs show the same pattern at a lower rate (§11).

**Application Insights drops this server's Information logs.** Over the 30 days to 2026-12-22, production recorded 20 successful tool invocations (10 `get_item`, 10 `update_file_content`) and no `outcome=` audit entries, although both tools log one at Information level on every successful call. Everything the worker's own logger did deliver (1,270 entries) was at Warning level. That matches the Application Insights SDK's default logger filter, which `Program.cs` does not remove. R5 depends on fixing this, and the audit log described in `docs/archive/PRD-drive-write.md` §9 item 7 is affected today.
