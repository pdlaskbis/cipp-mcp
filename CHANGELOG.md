# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Fixed
- `cipp_exec_gdap_invite` now returns the invite link on `admin.cloud.microsoft`.
  CIPP hands back `admin.microsoft.com`, which redirects and drops the `#`
  fragment, so the link opened "The GDAP invitation was not found" (proven
  2026-07-28). The success message also says how approval really works
  (customer admin center > Settings > Partner relationships) and that the CIPP
  onboarding must run afterwards to assign our groups.

### Added
- `cipp_message_trace_detail` tool (read-only) — the delivery events behind a
  Pending / Failed / Quarantined trace row (Get-MessageTraceDetailV2 via
  `ListMessageTrace` with `ID`, `recipient`, `traceDetail: true`), so the defer
  or failure reason can be read without the CIPP web UI. Payload proven live on
  Shilston T20261212.0010 (2026-12-12), where it showed `432 4.3.2 STOREDRV.Deliver
  mailbox busy` and `MdbOffline`: a Microsoft-side hold, not the user.
- `cipp_list_mailbox_usage` tool (read-only) — mailbox size, item count and
  quotas from the M365 usage report (`ListGraphRequest`,
  `reports/getMailboxUsageDetail(period='D7')`, CSV parsed in the connector),
  with percent of the send/receive quota, `upn` and `nearLimitPercent` filters.
  Replaces the hand check in the Exchange admin center when ruling out a full
  mailbox (`ListMailboxStatistics` does not exist on our CIPP: 404).
- `cipp_list_signin_logs` gains `summarize: true` — counts instead of raw rows
  (totals, failures, top apps, resources, IPs, devices, error codes, users and
  UTC hours). One user's non-interactive sign-ins over 37 hours came back as
  1.6 MB of raw rows; the summary answers "is something hammering this account?"
  in a few hundred bytes.
- `cipp_raw_request` tool (READ-ONLY escape hatch) — calls any CIPP read
  Azure Function (`GET`/`POST {CIPP}/api/<functionName>`) that has no dedicated
  tool yet, returning the response verbatim. Safe by construction: only
  Functions whose name starts with `List`, `Get` or `Read` are allowed, and the
  name is constrained to a bare segment, so it can neither mutate a tenant nor
  escape `/api/`. Mirrors the raw-request escape hatch the Autotask and
  SonicWall connectors already expose. Added to confirm the live DKIM endpoint
  shape before the typed DKIM tools are written.
- `cipp_set_per_user_mfa` tool (HIGH-IMPACT) — sets a user's legacy per-user
  MFA state (`disabled` / `enabled` / `enforced`) via CIPP `ExecPerUserMFA`
  (Set-CIPPPerUserMFA). Sends both the object id and the UPN, then reads back
  `perUserMfaState` via `ListPerUserMFA` and returns the standard verification
  envelope (`verified:false` + recheck when the state isn't observed).
- `cipp_list_group_members` tool — lists one group's members via `ListGroups`
  with `groupID` + `members=true`, shaped to id / displayName /
  userPrincipalName / mail / object type. Accepts `groupId` or an exact
  `groupName` (ambiguous names are an error). Supports checking product
  coverage groups (e.g. Avanan) from chat.
- `cipp_exec_gdap_invite` tool (HIGH-IMPACT) — creates a GDAP relationship
  invite via `ExecGDAPInvite` (`Action=Create`). Bare `{ roleDefinitionId }`
  mappings are enriched with the security group from CIPP's GDAP role mappings
  (`ListGDAPRoles`); unmapped roles are rejected before anything is created.
  Returns `inviteUrl`, `onboardingUrl` and `relationshipId` at the top level,
  and is `verified` only when CIPP returned an invite URL (CIPP answers HTTP 200
  even when creation fails). No role-assignment wrapper is added; CIPP has no
  add-role endpoint.
- NOTE: the request/response shapes for `ExecPerUserMFA`, `ListPerUserMFA`,
  `ListGroups?members=true` and `ExecGDAPInvite` are UNVERIFIED against
  upstream CIPP-API in this repo; confirm them against a live CIPP before deploy.
- `cipp_list_enterprise_apps` tool — list enterprise applications
  (service principals) in a tenant via the CIPP `ListGraphRequest`
  passthrough against the `/servicePrincipals` Graph endpoint. Returns
  `appId`, `displayName`, `publisherName`, `appOwnerOrganizationId`,
  `signInAudience`, `tags`, and `createdDateTime`. Default filter
  excludes Microsoft-built-in apps (owner-org `f8cdef31-…`); pass
  `includeBuiltIn=true` to include them. Supports `tenantFilter='allTenants'`
  for cross-tenant fan-out — CIPP returns per-tenant errors (e.g. 403 from
  a tenant without GDAP delegated admin) as inline error rows rather than
  failing the whole call. This is the data foundation for the per-tenant
  SaaS-catalog audit (rank customer apps by tenant-frequency).
- OAuth 2.0 client-credentials auth against Entra ID. CIPP's "API Clients"
  integration page issues a client ID + secret — the server now exchanges
  those for a short-lived access token per request and caches it until expiry.
  Configure via `CIPP_TENANT_ID`, `CIPP_CLIENT_ID`, `CIPP_CLIENT_SECRET`
  (optional: `CIPP_TOKEN_SCOPE`, `CIPP_TOKEN_URL`).
- Gateway-mode headers for OAuth: `x-tenant-id`, `x-client-id`,
  `x-client-secret`, `x-token-scope`, `x-token-url`.
- Standards Template tooling: `cipp_list_standard_templates`,
  `cipp_create_standard_template`, and `cipp_delete_standard_template`
  manage CIPP Standards Templates; `cipp_get_tenant_drift` and
  `cipp_get_tenant_alignment` report per-tenant standards drift and
  alignment. This lets a standards baseline be managed as code.

### Fixed
- Documentation pointed `CIPP_BASE_URL` at the Static Web App / custom-domain
  UI URL (`https://cipp.yourdomain.com`). The SWA's built-in auth redirects
  bearer-token requests to its interactive login page, so every API call
  fails. All examples (README, `.env.example`, `smithery.yaml`,
  `manifest.json`, `docker-compose.yml`) now use the CIPP-API Azure Function
  App URL (`https://<function-app-name>.azurewebsites.net`) and the README
  explains the distinction.
- `cipp_list_domain_health` returned no data — it called CIPP's
  `ListDomainHealth` function with only `tenantFilter`. That function is a
  per-domain DNS helper requiring `Action` + `Domain` query parameters and
  ignores `tenantFilter`; called without them it returns HTTP 200 with an
  empty body, which crashed the client with "Unexpected end of JSON input".
  The tool now enumerates the tenant's domains via `ListDomains`, then runs
  the SPF / DMARC / DKIM checks per domain.
- The HTTP client no longer throws a JSON-parse error on an empty `2xx`
  response body; such responses are treated as "no content".
- `cipp_list_domain_health` could time out at the MCP gateway on tenants
  with several domains: each SPF / DMARC / DKIM check resolves DNS
  server-side at CIPP and the fan-out of slow lookups exceeded the
  gateway's tool-call deadline. Each per-domain DNS check now carries a
  15s abort timeout; a stuck lookup is reported as an `{ error }`
  placeholder for that record instead of hanging the whole tenant.

### Changed
- `cipp_list_domain_health` now skips the tenant's `.onmicrosoft.com`
  routing domain. That domain carries no real customer mail DNS, so its
  SPF / DMARC / DKIM checks only ever hung or failed with no actionable
  result.
- `CIPP_API_KEY` remains supported as a static Bearer token for backwards
  compatibility. When both static and OAuth credentials are provided, the
  static `apiKey` wins.
- Gateway-mode `/mcp` now accepts either `x-api-key` OR the OAuth header
  triple `(x-tenant-id + x-client-id + x-client-secret)`.

## [0.2.0] - 2026-04-21

### Added
- Dockerfile (multi-stage node:22-alpine) for GHCR container image publishing
- docker-compose.yml with production and dev (profile-gated) services
- .dockerignore to keep image lean
- .releaserc.json for semantic-release automated versioning and GitHub releases
- GitHub Actions release workflow: test matrix (Node 18/20/22), semantic-release,
  Docker build+push to GHCR, Trivy security scan, Azure Container Apps deployment
- GitHub Actions add-to-project workflow for project board automation
- smithery.yaml for Smithery marketplace stdio configuration

## [0.1.0] - 2026-04-12

### Added
- Initial MCP server scaffold for CIPP (CyberDrain Improved Partner Portal)
- 37 tools across 11 categories: tenants, users, groups, mailboxes, security, standards, licenses, alerts, GDAP, scheduler, and core
- Bearer token authentication via CIPP_BASE_URL and CIPP_API_KEY environment variables
- Stdio and HTTP (Streamable HTTP) transport support
- MCP Gateway compatible (per-request credential injection via headers)
- Tenant management: list tenants, get tenant details
- User management: list, create, edit, disable, reset password, reset MFA, revoke sessions, offboard, BEC check
- Group management: list groups, create group
- Mailbox tools: list mailboxes, permissions, set out-of-office, set forwarding
- Security tools: list conditional access policies, named locations
- Standards tools: list standards, run compliance check, BPA results, domain health
- License tools: per-tenant and CSP-wide license reporting
- Alert tools: audit logs, alert queue
- GDAP tools: list roles and invites
- Scheduler tools: list and create scheduled tasks
- Core tools: ping, version, logs
