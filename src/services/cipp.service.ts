// CIPP API Service
// Wraps all HTTP calls to the CIPP Azure Function App.
// All endpoints live at {baseUrl}/api/{FunctionName} and are authenticated
// with a Bearer token supplied in the Authorization header.

import { McpError, ErrorCode } from '@modelcontextprotocol/sdk/types.js';
import { Logger } from '../utils/logger.js';
import { TokenProvider } from './token.service.js';

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------

/** Supported HTTP methods for the internal request helper. */
type HttpMethod = 'GET' | 'POST' | 'PATCH' | 'PUT' | 'DELETE';

/** Shape of the config slice consumed by {@link CippService}. */
interface CippServiceConfig {
  cipp: {
    baseUrl?: string;
    apiKey?: string;
    tenantId?: string;
    clientId?: string;
    clientSecret?: string;
    tokenScope?: string;
    tokenUrl?: string;
  };
}

/** Aggregated DNS health for a single domain (SPF / DMARC / DKIM). */
export interface DomainHealthCheck {
  domain: string;
  spf: unknown;
  dmarc: unknown;
  dkim: unknown;
}

export type CippGroupType =
  | 'Generic'
  | 'Security'
  | 'M365'
  | 'Distribution'
  | 'DynamicDistribution'
  | 'AzureRole'
  | 'Dynamic';

/**
 * Per-check timeout (ms) for `ListDomainHealth` DNS lookups. Each check
 * resolves DNS server-side at CIPP and can be slow; bounding each one keeps
 * a single stuck lookup from hanging the whole tenant response past the
 * MCP gateway's tool-call deadline.
 */
const DOMAIN_HEALTH_CHECK_TIMEOUT_MS = 15_000;

/**
 * Prefixes CIPP uses for its READ Azure Functions. `cipp_raw_request` only
 * calls Functions whose name starts with one of these, so the escape hatch
 * cannot reach anything that mutates a tenant (Exec*, Add*, Set*, New*,
 * Remove*, Delete*, Edit*, Enable*, Disable*, Push*, Start*, Remediate*).
 */
const CIPP_READ_FUNCTION_PREFIXES = ['list', 'get', 'read'] as const;

/** A bare CIPP Function segment: letters and digits only, no path or query. */
const CIPP_FUNCTION_NAME_RE = /^[A-Za-z][A-Za-z0-9]*$/;

// ---------------------------------------------------------------------------
// Service
// ---------------------------------------------------------------------------

/**
 * The verification envelope every mutating CIPP tool returns once wrapped by
 * {@link CippService.verifyWrite}. It answers the question a tech actually has —
 * "did this land in Microsoft?" — rather than "did CIPP accept the job?".
 *
 * `verified` is true ONLY when a Microsoft-side readback confirmed the change.
 * A write that CIPP accepted but that could not be confirmed returns
 * `verified: false` with a `recheck` instruction, never a success message.
 */
export interface VerifiedWriteEnvelope {
  /** 'verified' once the readback confirmed the change; 'unverified' otherwise. */
  status: 'verified' | 'unverified';
  /** True ONLY when a Microsoft-side readback confirmed the change landed. */
  verified: boolean;
  /** The concrete field/read that proves the change (e.g. 'accountEnabled'). */
  verifiedBy: string;
  /** How to confirm manually when unverified; null once verified. */
  recheck: { instruction: string } | null;
  /** Human-facing summary. Never claims success while `verified` is false. */
  message: string;
  /** The raw CIPP acceptance/ack response, for auditing. */
  submission: unknown;
}

/**
 * Envelope for {@link CippService.deleteUser}. Same shape as
 * {@link VerifiedWriteEnvelope} plus a `failed` status for the case where CIPP
 * itself reported the delete failed (HTTP 500) — nothing was deleted.
 */
export interface DeleteUserEnvelope extends Omit<VerifiedWriteEnvelope, 'status'> {
  status: 'verified' | 'unverified' | 'failed';
  /** The resolved object id CIPP was asked to delete (restore by this id). */
  userId: string;
  /** The resolved UPN at the time of deletion. */
  userPrincipalName: string;
}

/**
 * Env var holding the comma-separated UPNs `cipp_delete_user` must never delete
 * (e.g. the account that seeds CIPP's SAM app). Deployment-specific, so it is
 * not hard-coded here. Unset or empty → every delete is refused (fail closed).
 */
export const DELETE_USER_DENYLIST_ENV = 'CIPP_DELETE_USER_DENYLIST';

/** Envelope for {@link CippService.deleteGroup}; see {@link DeleteUserEnvelope}. */
export interface DeleteGroupEnvelope extends Omit<VerifiedWriteEnvelope, 'status'> {
  status: 'verified' | 'unverified' | 'failed';
  groupId: string;
  displayName: string;
  groupType: string;
}

/**
 * The only GroupType values CIPP's Remove-CIPPGroup acts on. Anything else
 * returns HTTP 200 having deleted nothing.
 */
const CIPP_DELETABLE_GROUP_TYPES = ['Microsoft 365', 'Security', 'Distribution List', 'Mail-Enabled Security'];

export type PerUserMfaState = 'disabled' | 'enabled' | 'enforced';
const PER_USER_MFA_STATES: PerUserMfaState[] = ['disabled', 'enabled', 'enforced'];

/** One member row returned by {@link CippService.listGroupMembers}. */
export interface GroupMember {
  id: string | null;
  displayName: string | null;
  userPrincipalName: string | null;
  mail: string | null;
  /** Graph object type without the namespace (user, group, device, ...). */
  type: string | null;
}

export interface GroupMembersResult {
  tenantFilter: string;
  groupId: string;
  groupName: string | null;
  memberCount: number;
  members: GroupMember[];
}

/** A GDAP role mapping as listed by `ListGDAPRoles` (UNVERIFIED field casing). */
export interface GdapRoleMapping {
  roleDefinitionId: string;
  GroupId?: string;
  GroupName?: string;
  RoleName?: string;
}

/** Envelope for {@link CippService.execGDAPInvite}: the write envelope plus the invite links. */
export interface GdapInviteResult extends VerifiedWriteEnvelope {
  inviteUrl: string | null;
  onboardingUrl: string | null;
  relationshipId: string | null;
  roleMappings: GdapRoleMapping[];
}

/**
 * HTTP client for the CIPP Azure Function App API.
 *
 * All public methods map one-to-one to CIPP Azure Function endpoints.
 * Authentication is handled transparently using the Bearer token supplied
 * at construction time.
 *
 * @example
 * ```ts
 * const svc = new CippService(config, logger);
 * const tenants = await svc.listTenants();
 * ```
 */
export class CippService {
  private readonly baseUrl: string | undefined;
  private readonly apiKey: string | undefined;
  private readonly tokenProvider: TokenProvider | undefined;
  private readonly logger: Logger;

  constructor(config: CippServiceConfig, logger: Logger) {
    const { baseUrl, apiKey, tenantId, clientId, clientSecret, tokenScope, tokenUrl } = config.cipp;
    this.baseUrl = baseUrl ? baseUrl.replace(/\/$/, '') : undefined;
    this.apiKey = apiKey;
    this.logger = logger;

    // If a static apiKey was supplied, prefer it (backwards-compatible behaviour).
    // Otherwise, if OAuth client-credentials fields are present, build a token
    // provider that will mint CIPP access tokens on demand.
    if (!apiKey && tenantId && clientId && clientSecret) {
      this.tokenProvider = new TokenProvider(
        {
          tenantId,
          clientId,
          clientSecret,
          ...(tokenScope !== undefined ? { scope: tokenScope } : {}),
          ...(tokenUrl !== undefined ? { tokenUrl } : {}),
        },
        logger
      );
    }
  }

  // -------------------------------------------------------------------------
  // Private helpers
  // -------------------------------------------------------------------------

  /**
   * Send an HTTP request to the CIPP API.
   *
   * For GET requests, `params` are serialised as query-string parameters.
   * For all other methods, `body` is serialised as JSON.
   *
   * @param method  - HTTP verb.
   * @param path    - CIPP Function name / path segment appended to `/api/`.
   * @param params  - Optional query parameters (GET) or ignored for non-GET.
   * @param body    - Optional request body (non-GET requests).
   * @returns Parsed JSON response typed as `T`.
   * @throws {McpError} On HTTP errors or network failures.
   */
  private async request<T>(
    method: HttpMethod,
    path: string,
    params?: Record<string, unknown>,
    body?: Record<string, unknown>,
    timeoutMs?: number
  ): Promise<T> {
    if (!this.baseUrl) {
      throw new McpError(ErrorCode.InvalidParams, 'CIPP_BASE_URL is not configured. Set it in your environment or MCP client config.');
    }
    if (!this.apiKey && !this.tokenProvider) {
      throw new McpError(
        ErrorCode.InvalidParams,
        'CIPP authentication is not configured. Set CIPP_API_KEY, or set CIPP_TENANT_ID + CIPP_CLIENT_ID + CIPP_CLIENT_SECRET for OAuth client-credentials auth.'
      );
    }

    const bearer = this.apiKey ?? (await this.tokenProvider!.getAccessToken());

    const url = new URL(`${this.baseUrl}/api/${path}`);

    if (method === 'GET' && params) {
      for (const [key, value] of Object.entries(params)) {
        if (value !== undefined && value !== null) {
          url.searchParams.set(key, String(value));
        }
      }
    }

    const headers: Record<string, string> = {
      Authorization: `Bearer ${bearer}`,
      'Content-Type': 'application/json',
    };

    const requestInit: RequestInit = {
      method,
      headers,
    };

    if (method !== 'GET' && body !== undefined) {
      requestInit.body = JSON.stringify(body);
    }

    if (timeoutMs !== undefined) {
      // Aborts the fetch if the response is not received in time. The abort
      // surfaces as a network error below, which callers can catch per request.
      requestInit.signal = AbortSignal.timeout(timeoutMs);
    }

    this.logger.debug('CIPP API request', { method, url: url.toString() });

    let response: Response;
    try {
      response = await fetch(url.toString(), requestInit);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      this.logger.error('CIPP API network error', { method, url: url.toString(), error: message });
      throw new McpError(
        ErrorCode.InternalError,
        `Network error communicating with CIPP API (${method} ${url.toString()}): ${message}`
      );
    }

    if (!response.ok) {
      let responseBody = '';
      try {
        responseBody = await response.text();
      } catch {
        // ignore read errors; we already have the status code
      }
      this.logger.error('CIPP API HTTP error', {
        method,
        url: url.toString(),
        status: response.status,
        body: responseBody,
      });
      throw new McpError(
        ErrorCode.InternalError,
        `CIPP API returned HTTP ${response.status} for ${method} ${url.toString()}: ${responseBody}`
      );
    }

    const text = await response.text();
    if (text.trim() === '') {
      // Some CIPP endpoints legitimately return HTTP 200 with an empty body.
      // Treat that as "no content" rather than crashing on a JSON parse error.
      return undefined as T;
    }

    try {
      return JSON.parse(text) as T;
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      throw new McpError(
        ErrorCode.InternalError,
        `Failed to parse CIPP API response as JSON (${method} ${url.toString()}): ${message}`
      );
    }
  }

  /**
   * Poll a CIPP list endpoint that builds its per-tenant cache asynchronously.
   * A cold tenant first returns { Metadata: { QueueMessage, QueueId }, Results: [] }.
   * Re-issue the same idempotent GET (re-reading the now-warming cache) a couple
   * of times, then return whatever we have. If still queued at the deadline the
   * Metadata fields are preserved so the caller surfaces an honest "still
   * building, retry" instead of a misleading empty result. Wait is kept short so
   * it never outlives the MCP gateway tool-call deadline - long builds are the
   * caller's retry, not a block here.
   */
  private async getWithQueueResolution<T>(
    path: string,
    params: Record<string, unknown>,
    { maxWaitMs = 30_000, intervalMs = 12_000 }: { maxWaitMs?: number; intervalMs?: number } = {}
  ): Promise<T> {
    type QueueEnvelope = {
      Metadata?: { QueueMessage?: string; QueueId?: string };
      Results?: unknown[];
    };
    const isQueued = (r: QueueEnvelope | undefined): boolean =>
      Boolean(r?.Metadata?.QueueMessage || r?.Metadata?.QueueId) &&
      (!Array.isArray(r?.Results) || r.Results.length === 0);

    const deadline = Date.now() + maxWaitMs;
    let res = await this.request<QueueEnvelope>('GET', path, params);
    while (isQueued(res) && Date.now() + intervalMs < deadline) {
      await new Promise((resolve) => setTimeout(resolve, intervalMs));
      res = await this.request<QueueEnvelope>('GET', path, params);
    }
    return res as T;
  }

  // -------------------------------------------------------------------------
  // Core
  // -------------------------------------------------------------------------

  /**
   * Ping the CIPP API to verify connectivity and authentication.
   * Calls the `PublicPing` Azure Function.
   */
  async ping<T = unknown>(): Promise<T> {
    return this.request<T>('GET', 'PublicPing');
  }

  /**
   * Retrieve the current CIPP server version.
   * Calls the `GetVersion` Azure Function.
   */
  async getVersion<T = unknown>(): Promise<T> {
    return this.request<T>('GET', 'GetVersion');
  }

  /**
   * List CIPP server logs, optionally filtered by date.
   * Calls the `ListLogs` Azure Function.
   *
   * @param params - Optional filter parameters.
   * @param params.DateFilter - ISO 8601 date string to filter log entries.
   */
  async listLogs<T = unknown>(params?: { DateFilter?: string }): Promise<T> {
    return this.request<T>('GET', 'ListLogs', params as Record<string, unknown>);
  }

  // -------------------------------------------------------------------------
  // Tenants
  // -------------------------------------------------------------------------

  /**
   * List all managed tenants known to CIPP.
   * Calls the `ListTenants` Azure Function.
   *
   * @param params - Optional listing options.
   * @param params.allTenants - When `true`, returns all tenants including inactive ones.
   */
  async listTenants<T = unknown>(params?: { allTenants?: boolean }): Promise<T> {
    return this.request<T>('POST', 'ListTenants', undefined, {
      allTenantSelector: params?.allTenants,
    });
  }

  /**
   * Retrieve detailed information for a single tenant.
   * Calls the `ListTenantDetails` Azure Function.
   *
   * @param tenantFilter - The tenant's default domain name or identifier.
   */
  async getTenantDetails<T = unknown>(tenantFilter: string): Promise<T> {
    return this.request<T>('GET', 'ListTenantDetails', { tenantFilter });
  }

  // -------------------------------------------------------------------------
  // Users
  // -------------------------------------------------------------------------

  /**
   * List users within a tenant, with optional search filtering.
   * Calls the `ListUsers` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param params       - Optional search parameters.
   * @param params.searchField - Azure AD attribute to search on (e.g. `displayName`).
   * @param params.searchValue - Value to match against the search field.
   */
  async listUsers<T = unknown>(
    tenantFilter: string,
    params?: { searchField?: string; searchValue?: string }
  ): Promise<T> {
    // Invoke-ListUsers reads only UserID and graphFilter — searchField/searchValue
    // are silently ignored, so an unfixed search returns the ENTIRE tenant and a
    // caller can believe it filtered. Translate to graphFilter instead.
    const query: Record<string, unknown> = { tenantFilter };
    const field = params?.searchField;
    const value = params?.searchValue;

    if (field && value) {
      const escaped = value.replace(/'/g, "''");
      query.graphFilter =
        field === 'userPrincipalName' || field === 'mail'
          ? `${field} eq '${escaped}'`
          : `startsWith(${field}, '${escaped}')`;
    }

    return this.request<T>('GET', 'ListUsers', query);
  }

  /**
   * Create a new user in a tenant.
   * Calls the `AddUser` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param userData     - User properties to set (displayName, UPN, password, etc.).
   */
  async createUser<T = unknown>(
    tenantFilter: string,
    userData: Record<string, unknown>
  ): Promise<T> {
    // CIPP's New-CippUser builds the UPN itself:
    //   $UserPrincipalName = "$($UserObj.username)@$($UserObj.Domain ? $UserObj.Domain : $UserObj.PrimDomain.value)"
    // It never reads a userPrincipalName field. Sending only userPrincipalName
    // makes CIPP build "@" and return HTTP 500 "The domain portion of the
    // userPrincipalName property is invalid." Split the UPN into the halves CIPP
    // actually consumes (username + Domain). Domain is a plain string; CIPP checks
    // it before PrimDomain.value, so it needs no { value } wrapper.
    const rawUpn =
      typeof userData.userPrincipalName === 'string' ? userData.userPrincipalName : undefined;
    if (!rawUpn || !rawUpn.includes('@')) {
      throw new McpError(
        ErrorCode.InvalidParams,
        'userPrincipalName must be a full UPN (e.g. alice@contoso.com). CIPP builds the UPN as "<username>@<Domain>" and returns HTTP 500 "The domain portion of the userPrincipalName property is invalid" if either half is missing.'
      );
    }
    const atIndex = rawUpn.lastIndexOf('@');
    const username = rawUpn.slice(0, atIndex);
    const domain = rawUpn.slice(atIndex + 1);

    // Drop userPrincipalName from the wire body; keep every other field CIPP reads.
    const { userPrincipalName: _upn, ...passthrough } = userData;
    const submission = await this.request<Record<string, unknown>>(
      'POST',
      'AddUser',
      undefined,
      { tenantFilter, username, Domain: domain, ...passthrough }
    );

    // CIPP's AddUser returns an accepted ack before the object necessarily
    // exists - a bare 200 does NOT prove creation. Verify by reading the user
    // back so a tech never tells a caller "you're set" for an account that
    // never landed.
    const upn =
      typeof userData.userPrincipalName === 'string' ? userData.userPrincipalName : undefined;

    let verified = false;
    if (upn) {
      const deadline = Date.now() + 30_000;
      while (Date.now() < deadline) {
        const users = await this.listUsers<Array<{ userPrincipalName?: string }>>(
          tenantFilter,
          { searchField: 'userPrincipalName', searchValue: upn }
        );
        verified = (Array.isArray(users) ? users : []).some(
          (u) => u?.userPrincipalName?.toLowerCase() === upn.toLowerCase()
        );
        if (verified) break;
        await new Promise((resolve) => setTimeout(resolve, 10_000));
      }
    }

    return {
      status: verified ? 'created' : 'pending',
      verified,
      userPrincipalName: upn,
      message: verified
        ? `User ${upn} confirmed present in ${tenantFilter}.`
        : `CIPP accepted AddUser for ${upn ?? '(unknown UPN)'} but the account was not visible in ${tenantFilter} within the verification window. Do NOT report success - re-check with cipp_list_users before confirming.`,
      submission,
    } as T;
  }

  /**
   * Update properties of an existing user, and optionally its licenses.
   * Calls the `EditUser` Azure Function.
   *
   * @param tenantFilter   - Tenant domain or identifier.
   * @param userId         - Object id or UPN of the user to update.
   * @param userData       - Profile properties to update.
   * @param licenseOptions - Optional license add/replace/remove.
   */
  async editUser<T = unknown>(
    tenantFilter: string,
    userId: string,
    userData: Record<string, unknown>,
    licenseOptions?: { licenses?: string[]; removeLicenses?: boolean }
  ): Promise<T> {
    const identity = await this.resolveUserIdentity(tenantFilter, userId);

    const body: Record<string, unknown> = {
      tenantFilter,
      id: identity.id,
      username: identity.username,
      Domain: identity.domain,
      ...userData,
    };

    // CIPP's Set-CIPPUser also rewrites mailNickname to username, always writes
    // passwordProfile.forceChangePasswordNextSignIn (defaulting false on null),
    // and applies the profile write before any license changes. Mirror the
    // required identity fields; do not try to suppress that server-side behavior.
    if (licenseOptions?.licenses && licenseOptions.licenses.length > 0) {
      if (licenseOptions.removeLicenses === true) {
        throw new McpError(
          ErrorCode.InvalidParams,
          'licenses and removeLicenses=true are mutually exclusive. removeLicenses strips every assigned SKU and ignores the licenses list.'
        );
      }
      body.licenses = licenseOptions.licenses.map((skuId) => ({ value: skuId }));
      body.removeLicenses = false;
    } else if (licenseOptions?.removeLicenses !== undefined) {
      body.removeLicenses = licenseOptions.removeLicenses;
    }

    const response = await this.request<{ Results?: unknown }>('PATCH', 'EditUser', undefined, body);

    // Set-CIPPUser swallows its own exceptions and reports them as strings in
    // Results, so EditUser returns HTTP 200 on failure. Parse, never assume.
    const results = (Array.isArray(response?.Results) ? response.Results : []).map((r) =>
      typeof r === 'string' ? r : JSON.stringify(r) ?? String(r)
    );
    const failures = results.filter((r) => /fail|error|could not|unable/i.test(r));

    return {
      status: failures.length > 0 ? 'failed' : 'edited',
      userPrincipalName: identity.userPrincipalName,
      results,
      failures,
      message:
        failures.length > 0
          ? `CIPP returned HTTP 200 but reported failures editing ${identity.userPrincipalName}. Do NOT report success to the caller: ${failures.join(' | ')}`
          : `User ${identity.userPrincipalName} edited in ${tenantFilter}.`,
    } as T;
  }

  /**
   * Disable a user account, preventing sign-in.
   * Calls the `ExecDisableUser` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param userId       - Azure AD object ID of the user to disable.
   */
  async disableUser<T = unknown>(tenantFilter: string, userId: string): Promise<T> {
    // Resolve to an object id for the readback: accountEnabled is only returned
    // by the ListUsers UserID (by-id) select, not a UPN/graphFilter query.
    const id = await this.resolveUserObjectId(tenantFilter, userId);
    return (await this.verifyWrite({
      run: () =>
        this.request('POST', 'ExecDisableUser', undefined, { tenantFilter, ID: id }),
      verifiedBy: 'accountEnabled',
      readback: async () => {
        const user = await this.readUserById<{ accountEnabled?: boolean }>(tenantFilter, id);
        return user?.accountEnabled === false;
      },
      successMessage: `Sign-in disabled for ${userId} in ${tenantFilter} (accountEnabled=false confirmed).`,
      recheckMessage: `CIPP accepted ExecDisableUser for ${userId}, but accountEnabled was not observed false within the verification window. Re-check the account (by object id) before confirming it is disabled.`,
    })) as T;
  }

  /**
   * Delete a user (soft delete — restorable from Entra "Deleted users" for 30
   * days). Deletes any attached mailbox with it, including shared mailboxes.
   * Calls the `RemoveUser` Azure Function.
   *
   * CONTRACT (KelvinTegelaar/CIPP-API, Invoke-RemoveUser.ps1 + Remove-CIPPUser.ps1):
   * reads `tenantFilter`, `ID`, `userPrincipalName` from Query or Body and runs
   * Graph `DELETE /beta/users/{ID}` synchronously — 200 + "Successfully deleted
   * user …" or 500 + "Failed to delete user … Error: …". A missing ID hits
   * `if (!$UserID) { exit }` and returns NOTHING, so the ID is always resolved
   * and validated here before the call.
   *
   * Guards, all client-side and all before the CIPP call:
   *   1. single tenant only (`allTenants` refused); userId must resolve to a
   *      live user via the by-id read, else no call is made.
   *   2. the account must already be disabled (accountEnabled=false) unless
   *      `force` — enforces disable-then-delete and makes deleting a live user
   *      a two-step mistake. An unreadable accountEnabled counts as enabled.
   *   3. hard denylist with no override: any UPN in
   *      {@link DELETE_USER_DENYLIST_ENV}, and any UPN starting `breakglass`.
   *      An unconfigured denylist refuses every delete.
   *   4. refuses any user holding a directory role, directly or through a
   *      role-assignable group (`ListRoles` assignments). Admin removal stays
   *      manual. A roles read that fails refuses the delete.
   * Guests (#EXT#) are allowed.
   *
   * Verification (hard-verify): after the 200, poll until the user is GONE —
   * the by-id read no longer returns it AND a `graphFilter=id eq '…'` list
   * read returns no row. The by-id read alone can't prove absence: Graph's 404
   * escapes Invoke-ListUsers as an unhandled 500, indistinguishable from a
   * transient read failure, while the filtered list returns a clean `[]`.
   * Budget ≤20s to stay under the MCP gateway deadline.
   */
  async deleteUser(
    tenantFilter: string,
    userId: string,
    force = false,
    poll: { timeoutMs?: number; intervalMs?: number } = {}
  ): Promise<DeleteUserEnvelope> {
    const tenant = typeof tenantFilter === 'string' ? tenantFilter.trim() : '';
    const input = typeof userId === 'string' ? userId.trim() : '';
    if (!tenant) {
      throw new McpError(ErrorCode.InvalidParams, 'tenantFilter is required for cipp_delete_user.');
    }
    if (tenant.toLowerCase() === 'alltenants') {
      throw new McpError(
        ErrorCode.InvalidParams,
        'cipp_delete_user is single-tenant only; tenantFilter "allTenants" is refused.'
      );
    }
    if (!input) {
      throw new McpError(
        ErrorCode.InvalidParams,
        'userId is required for cipp_delete_user (CIPP RemoveUser silently returns nothing without an ID). No delete was sent.'
      );
    }

    // Denylist is checked on the raw input too, so a denylisted UPN never even
    // costs a lookup; it is re-checked on the resolved UPN below.
    const denylisted = this.deleteDenylistReason(input);
    if (denylisted) throw new McpError(ErrorCode.InvalidParams, denylisted);

    // ---- Guard 1: resolve to a live user -----------------------------------
    const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
    let id: string | undefined = GUID_RE.test(input) ? input : undefined;
    if (!id) {
      const rows = await this.request<Array<Record<string, unknown>>>('GET', 'ListUsers', {
        tenantFilter: tenant,
        graphFilter: `userPrincipalName eq '${input.replace(/'/g, "''")}'`,
      });
      const match = (Array.isArray(rows) ? rows : []).find(
        (u) =>
          typeof u.userPrincipalName === 'string' &&
          u.userPrincipalName.toLowerCase() === input.toLowerCase()
      );
      id = typeof match?.id === 'string' ? match.id : undefined;
    }
    let user: { id?: unknown; userPrincipalName?: unknown; accountEnabled?: unknown } | undefined;
    if (id) {
      try {
        user = await this.readUserById(tenant, id);
      } catch {
        user = undefined;
      }
    }
    const resolvedId = typeof user?.id === 'string' ? user.id : undefined;
    const upn = typeof user?.userPrincipalName === 'string' ? user.userPrincipalName : undefined;
    if (!id || !resolvedId || resolvedId.toLowerCase() !== id.toLowerCase() || !upn) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `User "${input}" was not found (or could not be read) in tenant ${tenant}. No delete was sent.`
      );
    }
    id = resolvedId;

    // ---- Guard 3 (resolved UPN) -------------------------------------------
    const denylistedUpn = this.deleteDenylistReason(upn);
    if (denylistedUpn) throw new McpError(ErrorCode.InvalidParams, denylistedUpn);

    // ---- Guard 2: disable-then-delete -------------------------------------
    if (user?.accountEnabled !== false && !force) {
      const state = user?.accountEnabled === true ? 'enabled' : 'of unknown enabled state';
      throw new McpError(
        ErrorCode.InvalidParams,
        `Refusing to delete ${upn} (${id}): the account is ${state}. Disable it first (cipp_disable_user), or pass force: true to delete a live account. No delete was sent.`
      );
    }

    // ---- Guard 4: no directory roles --------------------------------------
    const roles = await this.directoryRolesHeldBy(tenant, id, upn, true);
    if (roles.length > 0) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `Refusing to delete ${upn} (${id}): it holds directory role(s) ${roles.join(', ')}. Admin removal stays manual. No delete was sent.`
      );
    }

    // ---- The delete ---------------------------------------------------------
    const who = `${upn} (object id ${id})`;
    const restore = `Restorable from Entra "Deleted users" for 30 days by object id ${id}.`;
    let submission: unknown;
    try {
      submission = await this.request('POST', 'RemoveUser', undefined, {
        tenantFilter: tenant,
        ID: id,
        userPrincipalName: upn,
      });
    } catch (err) {
      const failure = this.cippHttpFailure(err);
      if (failure) {
        // CIPP answered and refused: Remove-CIPPUser threw, nothing was deleted.
        return {
          status: 'failed',
          verified: false,
          verifiedBy: 'userNotFound',
          recheck: {
            instruction: `CIPP reported the delete of ${who} failed, so the user should still exist. Confirm with cipp_list_users before retrying.`,
          },
          message: `Delete FAILED for ${who} in ${tenant} (HTTP ${failure.httpStatus}). CIPP said: ${failure.text}`,
          submission: { httpStatus: failure.httpStatus, Results: failure.results },
          userId: id,
          userPrincipalName: upn,
        };
      }
      // No HTTP answer (network error / timeout): the delete may or may not have
      // landed. Fall through to the readback, which is the only honest judge.
      submission = { error: err instanceof Error ? err.message : String(err) };
    }

    // ---- Hard verify: confirm the user is GONE ------------------------------
    const isGone = async (): Promise<boolean> => {
      let byId: Record<string, unknown> | undefined;
      try {
        byId = await this.readUserById(tenant, id!);
      } catch {
        byId = undefined;
      }
      if (typeof byId?.id === 'string' && byId.id.toLowerCase() === id!.toLowerCase()) return false;
      const rows = await this.request<unknown>('GET', 'ListUsers', {
        tenantFilter: tenant,
        graphFilter: `id eq '${id}'`,
      });
      // Anything but a clean array is inconclusive, never proof of absence.
      if (!Array.isArray(rows)) return false;
      return rows.length === 0;
    };

    const verified = await this.pollUntilGone(isGone, poll);

    const recheck = `CIPP was asked to delete ${who} in ${tenant}, but the user was not confirmed gone within the verification window. Re-read the user (cipp_list_users by object id) before confirming the delete.`;
    return {
      status: verified ? 'verified' : 'unverified',
      verified,
      verifiedBy: 'userNotFound',
      recheck: verified ? null : { instruction: recheck },
      message: verified
        ? `Deleted ${who} in ${tenant} (user confirmed not found). ${restore}`
        : `${recheck} Do NOT report success until confirmed.`,
      submission,
      userId: id,
      userPrincipalName: upn,
    };
  }

  /**
   * Denylist check for {@link deleteUser}. Returns the refusal message, or null
   * when the UPN may be deleted. No override exists by design.
   */
  private deleteDenylistReason(upnOrId: string): string | null {
    const value = upnOrId.trim().toLowerCase();
    if (value.startsWith('breakglass')) {
      return `Refusing to delete "${upnOrId}": break-glass accounts are on the hard denylist (no override).`;
    }
    const configured = (process.env[DELETE_USER_DENYLIST_ENV] ?? '')
      .split(',')
      .map((s) => s.trim().toLowerCase())
      .filter(Boolean);
    if (configured.length === 0) {
      return `Refusing to delete: ${DELETE_USER_DENYLIST_ENV} is not configured, so protected accounts cannot be excluded. Set it on the server before using cipp_delete_user.`;
    }
    if (configured.includes(value)) {
      return `Refusing to delete "${upnOrId}": the account is on the hard denylist (no override).`;
    }
    return null;
  }

  /**
   * Names of the directory roles a principal holds, from `ListRoles` (Graph
   * roleManagement roleAssignments — live, not the cached MFA report). For a
   * user (`viaUserGroups`), roles held through a role-assignable group count
   * too. Throws when any read fails: the caller must be able to PROVE the
   * principal holds no role before deleting it.
   */
  private async directoryRolesHeldBy(
    tenantFilter: string,
    id: string,
    label: string,
    viaUserGroups: boolean
  ): Promise<string[]> {
    let roles: unknown;
    let groups: unknown = [];
    try {
      roles = await this.request<unknown>('GET', 'ListRoles', { tenantFilter });
      if (viaUserGroups) {
        groups = await this.request<unknown>('GET', 'ListUserGroups', { tenantFilter, userId: id });
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      throw new McpError(
        ErrorCode.InvalidParams,
        `Refusing to delete ${label} (${id}): could not confirm it holds no directory role (${message}). No delete was sent.`
      );
    }
    if (!Array.isArray(roles) || !Array.isArray(groups)) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `Refusing to delete ${label} (${id}): the directory-role read returned an unexpected shape. No delete was sent.`
      );
    }
    const principals = new Set<string>([id.toLowerCase()]);
    for (const g of groups as Array<Record<string, unknown>>) {
      if (typeof g?.id === 'string') principals.add(g.id.toLowerCase());
    }
    const held: string[] = [];
    for (const role of roles as Array<Record<string, unknown>>) {
      const members = Array.isArray(role?.Members) ? (role.Members as Array<Record<string, unknown>>) : [];
      if (members.some((m) => typeof m?.id === 'string' && principals.has(m.id.toLowerCase()))) {
        held.push(String(role.DisplayName ?? role.Id ?? 'unknown role'));
      }
    }
    return held;
  }

  /**
   * Poll `isGone` until it returns true or the budget runs out. Capped at 20s so
   * it never outlives the MCP gateway tool-call deadline. A check that throws
   * is "not yet confirmed" — a failed READ is not proof either way.
   */
  private async pollUntilGone(
    isGone: () => Promise<boolean>,
    poll: { timeoutMs?: number; intervalMs?: number }
  ): Promise<boolean> {
    const timeoutMs = Math.min(poll.timeoutMs ?? 20_000, 20_000);
    const intervalMs = poll.intervalMs ?? 4_000;
    const deadline = Date.now() + timeoutMs;
    for (;;) {
      let gone = false;
      try {
        gone = await isGone();
      } catch {
        gone = false;
      }
      if (gone) return true;
      if (Date.now() >= deadline) return false;
      await new Promise((resolve) => setTimeout(resolve, intervalMs));
    }
  }

  /**
   * When `err` is an HTTP error from {@link request} (CIPP answered with a
   * non-2xx), return its status and the `Results` from the body; otherwise null
   * (network error / timeout — the call may or may not have landed).
   */
  private cippHttpFailure(
    err: unknown
  ): { httpStatus: number; results: unknown; text: string } | null {
    const message = err instanceof Error ? err.message : String(err);
    const http = /CIPP API returned HTTP (\d+) for \S+ \S+: ([\s\S]*)$/.exec(message);
    if (!http) return null;
    let results: unknown = http[2];
    try {
      results = (JSON.parse(http[2]) as { Results?: unknown }).Results ?? http[2];
    } catch {
      // non-JSON body; surface it as-is
    }
    const text = typeof results === 'string' ? results : JSON.stringify(results);
    return { httpStatus: Number(http[1]), results, text };
  }

  /**
   * Delete a group. Calls the `ExecGroupsDelete` Azure Function.
   *
   * Restorability depends on the type: a Microsoft 365 group is soft-deleted
   * (restorable from Entra "Deleted groups" for 30 days, with its mailbox, site
   * and Team). Security groups, mail-enabled security groups and distribution
   * lists are NOT restorable — treat those deletes as permanent.
   *
   * CONTRACT (KelvinTegelaar/CIPP-API, Invoke-ExecGroupsDelete.ps1 +
   * Remove-CIPPGroup.ps1): reads `tenantFilter`, `id`, `GroupType`, `displayName`
   * from Query or Body. `GroupType` must be exactly one of 'Microsoft 365',
   * 'Security', 'Distribution List', 'Mail-Enabled Security' — any other value
   * falls through both branches and returns HTTP 200 with null Results having
   * deleted NOTHING. So the type is read from the group itself (ListGroups'
   * computed `groupType`) and never taken from the caller. M365/Security go
   * through Graph DELETE (a licensed Security group has its licenses stripped
   * first); DL/Mail-Enabled Security go through EXO Remove-DistributionGroup.
   * Synchronous: 200 "Successfully Deleted …" or 500 "Could not delete …".
   *
   * Guards, all client-side and all before the CIPP call:
   *   1. single tenant only (`allTenants` refused); the group must resolve
   *      (object id, or a display name matching exactly one group).
   *   2. its groupType must be one CIPP acts on (else CIPP silently no-ops).
   *   3. on-prem synced groups are refused (delete them in AD; no override).
   *   4. groups holding a directory role are refused (no override).
   *   5. unless `force`: groups with members, with assigned licenses, or
   *      backed by a Team are refused — the delete-an-empty-group order, and
   *      deleting a populated group becomes a two-step mistake.
   *
   * Verification (hard-verify): after the 200, poll until the group is GONE —
   * the by-id ListGroups read no longer returns it AND a ListGraphRequest
   * `groups?$filter=id eq '…'` read returns no row. (By-id alone can't prove
   * absence: ListGroups' batched read returns 200 with the Graph error body
   * as `groupInfo`.) DL / Mail-Enabled Security deletes go through Exchange and
   * can take longer than the 20s budget to leave the directory, so those often
   * come back `recheck` rather than verified.
   */
  async deleteGroup(
    tenantFilter: string,
    groupId: string,
    force = false,
    poll: { timeoutMs?: number; intervalMs?: number } = {}
  ): Promise<DeleteGroupEnvelope> {
    const tenant = typeof tenantFilter === 'string' ? tenantFilter.trim() : '';
    const input = typeof groupId === 'string' ? groupId.trim() : '';
    if (!tenant) {
      throw new McpError(ErrorCode.InvalidParams, 'tenantFilter is required for cipp_delete_group.');
    }
    if (tenant.toLowerCase() === 'alltenants') {
      throw new McpError(
        ErrorCode.InvalidParams,
        'cipp_delete_group is single-tenant only; tenantFilter "allTenants" is refused.'
      );
    }
    if (!input) {
      throw new McpError(
        ErrorCode.InvalidParams,
        'groupId is required for cipp_delete_group. No delete was sent.'
      );
    }

    // ---- Guard 1: resolve to a live group ----------------------------------
    const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
    let id: string | undefined = GUID_RE.test(input) ? input : undefined;
    if (!id) {
      const groups = await this.listGroups<Array<{ id?: unknown; displayName?: unknown }>>(tenant);
      const matches = (Array.isArray(groups) ? groups : []).filter(
        (g) => typeof g?.displayName === 'string' && g.displayName.toLowerCase() === input.toLowerCase()
      );
      if (matches.length > 1) {
        throw new McpError(
          ErrorCode.InvalidParams,
          `${matches.length} groups are named "${input}" in tenant ${tenant}; pass the object id instead (ids: ${matches
            .map((m) => String(m.id))
            .join(', ')}). No delete was sent.`
        );
      }
      id = typeof matches[0]?.id === 'string' ? matches[0].id : undefined;
    }

    type GroupInfo = {
      id?: unknown;
      displayName?: unknown;
      groupType?: unknown;
      onPremisesSyncEnabled?: unknown;
      assignedLicenses?: unknown;
      teamsEnabled?: unknown;
    };
    const readGroup = async (gid: string): Promise<{ info?: GroupInfo; members: unknown[] }> => {
      const payload = await this.request<unknown>('GET', 'ListGroups', {
        tenantFilter: tenant,
        groupID: gid,
        members: true,
      });
      const env = (payload && !Array.isArray(payload) ? payload : {}) as {
        groupInfo?: GroupInfo | GroupInfo[];
        members?: unknown;
      };
      const info = Array.isArray(env.groupInfo) ? env.groupInfo[0] : env.groupInfo;
      return { info, members: Array.isArray(env.members) ? env.members : [] };
    };
    const sameId = (v: unknown, gid: string) => typeof v === 'string' && v.toLowerCase() === gid.toLowerCase();

    let group: { info?: GroupInfo; members: unknown[] } | undefined;
    if (id) {
      try {
        group = await readGroup(id);
      } catch {
        group = undefined;
      }
    }
    const name = typeof group?.info?.displayName === 'string' ? group.info.displayName : undefined;
    if (!id || !group || !sameId(group.info?.id, id) || !name) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `Group "${input}" was not found (or could not be read) in tenant ${tenant}. No delete was sent.`
      );
    }
    id = String(group.info!.id);
    const who = `group "${name}" (object id ${id})`;

    // ---- Guard 2: a type CIPP actually acts on -----------------------------
    const groupType = group.info?.groupType;
    if (typeof groupType !== 'string' || !CIPP_DELETABLE_GROUP_TYPES.includes(groupType)) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `Refusing to delete ${who}: its group type (${JSON.stringify(groupType ?? null)}) is not one CIPP's ExecGroupsDelete handles, so CIPP would return success without deleting anything. Delete it in the portal. No delete was sent.`
      );
    }

    // ---- Guard 3: on-prem synced -------------------------------------------
    if (group.info?.onPremisesSyncEnabled === true) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `Refusing to delete ${who}: it is synced from on-premises AD — delete it there, or the sync recreates it. No delete was sent.`
      );
    }

    // ---- Guard 4: no directory roles ---------------------------------------
    const roles = await this.directoryRolesHeldBy(tenant, id, `group "${name}"`, false);
    if (roles.length > 0) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `Refusing to delete ${who}: it holds directory role(s) ${roles.join(', ')}. Role-assignable group removal stays manual. No delete was sent.`
      );
    }

    // ---- Guard 5: force-gated contents -------------------------------------
    const licenses = Array.isArray(group.info?.assignedLicenses) ? group.info!.assignedLicenses : [];
    const reasons: string[] = [];
    if (group.members.length > 0) reasons.push(`it has ${group.members.length} member(s)`);
    if (licenses.length > 0) {
      reasons.push(`it assigns ${licenses.length} license(s) (CIPP strips them from every member first)`);
    }
    if (group.info?.teamsEnabled === true) reasons.push('it backs a Microsoft Team (the Team, site and mailbox go with it)');
    if (reasons.length > 0 && !force) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `Refusing to delete ${who}: ${reasons.join('; ')}. Empty it first, or pass force: true. No delete was sent.`
      );
    }

    // ---- The delete ---------------------------------------------------------
    const restorable = groupType === 'Microsoft 365';
    const restore = restorable
      ? `Restorable from Entra "Deleted groups" for 30 days by object id ${id}.`
      : `A ${groupType} group is NOT restorable — this delete is permanent.`;
    let submission: unknown;
    try {
      submission = await this.request('POST', 'ExecGroupsDelete', undefined, {
        tenantFilter: tenant,
        id,
        GroupType: groupType,
        displayName: name,
      });
    } catch (err) {
      const failure = this.cippHttpFailure(err);
      if (failure) {
        return {
          status: 'failed',
          verified: false,
          verifiedBy: 'groupNotFound',
          recheck: {
            instruction: `CIPP reported the delete of ${who} failed, so the group should still exist. Confirm with cipp_list_groups before retrying.`,
          },
          message: `Delete FAILED for ${who} in ${tenant} (HTTP ${failure.httpStatus}). CIPP said: ${failure.text}`,
          submission: { httpStatus: failure.httpStatus, Results: failure.results },
          groupId: id,
          displayName: name,
          groupType,
        };
      }
      submission = { error: err instanceof Error ? err.message : String(err) };
    }

    // ---- Hard verify: confirm the group is GONE -----------------------------
    const gid = id;
    const isGone = async (): Promise<boolean> => {
      let still: { info?: GroupInfo } | undefined;
      try {
        still = await readGroup(gid);
      } catch {
        still = undefined;
      }
      if (sameId(still?.info?.id, gid)) return false;
      const res = await this.request<{ Results?: unknown }>('GET', 'ListGraphRequest', {
        tenantFilter: tenant,
        Endpoint: 'groups',
        $filter: `id eq '${gid}'`,
        $select: 'id',
        SkipCache: true,
        NoPagination: true,
      });
      // Anything but a clean empty array is inconclusive, never proof of absence.
      const rows = res?.Results;
      return Array.isArray(rows) && rows.length === 0;
    };
    const verified = await this.pollUntilGone(isGone, poll);

    const lag =
      groupType === 'Distribution List' || groupType === 'Mail-Enabled Security'
        ? ' Exchange-side deletes can take a few minutes to leave the directory.'
        : '';
    const recheck = `CIPP was asked to delete ${who} in ${tenant}, but the group was not confirmed gone within the verification window.${lag} Re-read the group (cipp_list_groups) before confirming the delete.`;
    return {
      status: verified ? 'verified' : 'unverified',
      verified,
      verifiedBy: 'groupNotFound',
      recheck: verified ? null : { instruction: recheck },
      message: verified
        ? `Deleted ${who} in ${tenant} (group confirmed not found). ${restore}`
        : `${recheck} Do NOT report success until confirmed.`,
      submission,
      groupId: id,
      displayName: name,
      groupType,
    };
  }

  /**
   * Reset a user's password.
   * Calls the `ExecResetPass` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param userId       - Azure AD object ID of the user.
   * @param newPassword  - Optional explicit password; omit to let CIPP generate one.
   */
  async resetPassword<T = unknown>(
    tenantFilter: string,
    userId: string,
    newPassword?: string
  ): Promise<T> {
    const id = await this.resolveUserObjectId(tenantFilter, userId);

    // Capture the pre-write lastPasswordChangeDateTime so we verify against an
    // ADVANCE, not just presence — a reset always moves this field forward.
    // Server clock skew makes "compare to now" unreliable, so we compare to the
    // account's own prior value instead.
    const before = await this.readUserById<{ lastPasswordChangeDateTime?: string }>(
      tenantFilter,
      id
    );
    const baseline = before?.lastPasswordChangeDateTime
      ? new Date(before.lastPasswordChangeDateTime).getTime()
      : null;

    return (await this.verifyWrite({
      run: () =>
        this.request('POST', 'ExecResetPass', undefined, {
          tenantFilter,
          ID: userId,
          ...(newPassword && { newPassword }),
        }),
      verifiedBy: 'lastPasswordChangeDateTime',
      readback: async () => {
        const user = await this.readUserById<{ lastPasswordChangeDateTime?: string }>(
          tenantFilter,
          id
        );
        if (!user?.lastPasswordChangeDateTime) return false;
        const now = new Date(user.lastPasswordChangeDateTime).getTime();
        if (Number.isNaN(now)) return false;
        // Without a readable baseline we cannot prove the value advanced, so we
        // stay unverified and let the recheck instruction cover it.
        return baseline !== null && now > baseline;
      },
      successMessage: `Password reset for ${userId} in ${tenantFilter} confirmed (lastPasswordChangeDateTime advanced).`,
      recheckMessage: `CIPP accepted ExecResetPass for ${userId}, but an advance in lastPasswordChangeDateTime was not observed within the verification window. Re-check the account (by object id) before confirming the reset.`,
    })) as T;
  }

  /**
   * Reset all registered MFA methods for a user.
   * Calls the `ExecResetMFA` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param userId       - Azure AD object ID of the user.
   */
  async resetMFA<T = unknown>(tenantFilter: string, userId: string): Promise<T> {
    // CONTRACT (KelvinTegelaar/CIPP-API tag 10.7.0, Invoke-ExecResetMFA.ps1):
    // synchronous — it calls Remove-CIPPUserMFA inline and returns HTTP 500 on
    // failure, so a 2xx here means the auth methods were removed in Microsoft.
    // No independent readback (ListMFAUsers is a whole-tenant, cache-backed
    // report), so we verify from the synchronous result.
    const submission = await this.request<{ Results?: unknown }>('POST', 'ExecResetMFA', undefined, {
      tenantFilter,
      ID: userId,
    });
    return this.resultEnvelope(submission, {
      verifiedBy: 'ExecResetMFA result (Remove-CIPPUserMFA, synchronous)',
      successMessage: `MFA methods reset for ${userId} in ${tenantFilter} (CIPP completed the removal synchronously). The user must re-register MFA at next sign-in.`,
      recheckMessage: `CIPP returned without a clear success for ExecResetMFA on ${userId}. Re-check the user's authentication methods in the CIPP MFA report before confirming.`,
    }) as T;
  }

  /**
   * Revoke all active sign-in sessions for a user.
   * Calls the `ExecRevokeSessions` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param userId       - Azure AD object ID of the user.
   * @param username     - Optional UPN for CIPP's confirmation/audit string.
   */
  async revokeSessions<T = unknown>(
    tenantFilter: string,
    userId: string,
    username?: string
  ): Promise<T> {
    // CIPP builds its confirmation string from Body.Username; without it a
    // successful revoke returns "Successfully revoked sessions for " (blank),
    // which reads as failure. Fall back to userId when it's already a UPN.
    const resolvedUsername = username ?? (userId.includes('@') ? userId : undefined);
    const body: Record<string, unknown> = { tenantFilter, ID: userId };
    if (resolvedUsername) body.Username = resolvedUsername;

    // CONTRACT (KelvinTegelaar/CIPP-API tag 10.7.0, Invoke-ExecRevokeSessions.ps1):
    // synchronous — calls Revoke-CIPPSessions inline and returns HTTP 500 on
    // failure, so a 2xx means Graph's revokeSignInSessions completed. There is no
    // independent readback: signInSessionsValidFromDateTime is NOT returned by any
    // CIPP read (not in the ListUsers select), so we verify from the synchronous
    // result rather than fake a readback.
    const who = resolvedUsername ?? userId;
    const submission = await this.request<{ Results?: unknown }>(
      'POST',
      'ExecRevokeSessions',
      undefined,
      body
    );
    return this.resultEnvelope(submission, {
      verifiedBy: 'ExecRevokeSessions result (revokeSignInSessions, synchronous)',
      successMessage: `Sign-in sessions revoked for ${who} in ${tenantFilter} (Graph revokeSignInSessions completed synchronously).`,
      recheckMessage: `CIPP returned without a clear success for ExecRevokeSessions on ${who}.`,
    }) as T;
  }

  /**
   * Set a user's legacy per-user MFA state (disabled / enabled / enforced).
   * Calls the `ExecPerUserMFA` Azure Function (CIPP's Set-CIPPPerUserMFA).
   *
   * UNVERIFIED against upstream — confirm before deploy. Body shape assumed:
   * `{ tenantFilter, userId, userPrincipalName, State }`. CIPP's UI posts the
   * user's UPN, and the endpoint is believed to key off `userPrincipalName`
   * (falling back to `userId` for #EXT# guests), so both are sent: a body
   * carrying only `userId` risks CIPP patching a blank user id while still
   * returning a success string.
   *
   * Readback (also UNVERIFIED): `ListPerUserMFA?tenantFilter&userId` is assumed
   * to return `[{ PerUserMFAState, UserPrincipalName }]` (Graph's
   * `perUserMfaState`). A missing or failing readback endpoint leaves the
   * envelope `verified:false` with a recheck instruction — never a false success.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param userId       - Azure AD object ID or UPN of the user.
   * @param state        - Target per-user MFA state.
   */
  async setPerUserMFA<T = unknown>(
    tenantFilter: string,
    userId: string,
    state: PerUserMfaState
  ): Promise<T> {
    if (!PER_USER_MFA_STATES.includes(state)) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `state must be one of ${PER_USER_MFA_STATES.join(', ')} (got "${String(state)}").`
      );
    }

    // Resolve both identifiers up front: CIPP needs the UPN in the body, and the
    // object id keeps the readback independent of later UPN renames.
    let upn = userId.includes('@') ? userId : undefined;
    const id = await this.resolveUserObjectId(tenantFilter, userId);
    if (!upn) {
      const user = await this.readUserById<{ userPrincipalName?: string }>(tenantFilter, id);
      upn = typeof user?.userPrincipalName === 'string' ? user.userPrincipalName : undefined;
    }
    if (!upn) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `Could not resolve user "${userId}" to a UPN in tenant ${tenantFilter}. Refusing to call ExecPerUserMFA without one.`
      );
    }

    const readState = async (): Promise<string | undefined> => {
      const res = await this.request<unknown>('GET', 'ListPerUserMFA', {
        tenantFilter,
        userId: id,
      });
      const row = (Array.isArray(res) ? res[0] : res) as Record<string, unknown> | undefined;
      const value = row?.PerUserMFAState ?? row?.perUserMfaState;
      return typeof value === 'string' ? value.toLowerCase() : undefined;
    };

    return (await this.verifyWrite({
      run: () =>
        this.request('POST', 'ExecPerUserMFA', undefined, {
          tenantFilter,
          userId: id,
          userPrincipalName: upn,
          State: state,
        }),
      verifiedBy: 'perUserMfaState',
      readback: async () => (await readState()) === state,
      successMessage: `Per-user MFA for ${upn} in ${tenantFilter} set to "${state}" (perUserMfaState=${state} confirmed).`,
      recheckMessage: `CIPP accepted ExecPerUserMFA for ${upn}, but perUserMfaState was not observed as "${state}" within the verification window. Re-check the user's per-user MFA state in CIPP before confirming.`,
    })) as T;
  }

  /**
   * Offboard a user, optionally applying additional cleanup actions.
   * Calls the `ExecOffboardUser` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param userId       - Azure AD object ID of the user to offboard.
   * @param options      - Optional offboarding actions (e.g. revokeSession, deleteUser).
   */
  async offboardUser<T = unknown>(
    tenantFilter: string,
    userId: string,
    options?: Record<string, unknown>
  ): Promise<T> {
    // Test-CIPPOffboardingRequest requires Body.user as a non-empty array of UPN
    // strings (or { value } objects) plus at least one recognised action, and
    // rejects anything else with a 400. The previous payload sent `ID` and four
    // option names that match nothing in CIPP's action list, so no offboarding
    // action ever ran. Worse: on CIPP builds predating that validator the endpoint
    // returns 200 on task CREATION having queued nothing — a silent no-op on a
    // departing employee. Map onto CIPP's real names and fail loudly if empty.
    if (!userId.includes('@')) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `offboardUser requires a UPN (got "${userId}"). CIPP validates Body.user entries for '@'.`
      );
    }

    const body: Record<string, unknown> = {
      tenantFilter,
      user: [userId],
    };

    if (options?.revokePermissions === true) body.removePermissions = true;
    if (options?.disableUser === true) body.DisableSignIn = true;
    if (options?.resetPassword === true) body.ResetPass = true;
    if (typeof options?.transferMailbox === 'string' && options.transferMailbox.trim() !== '') {
      body.AccessAutomap = [{ value: options.transferMailbox.trim() }];
    }

    const ACTIONS = ['removePermissions', 'DisableSignIn', 'ResetPass', 'AccessAutomap'];
    if (!ACTIONS.some((k) => body[k] !== undefined)) {
      throw new McpError(
        ErrorCode.InvalidParams,
        'No offboarding actions selected. CIPP rejects an empty action set with a 400, and on older builds silently queues a no-op. Set at least one of revokePermissions, disableUser, resetPassword, transferMailbox.'
      );
    }

    const response = await this.request<{ Results?: unknown }>(
      'POST',
      'ExecOffboardUser',
      undefined,
      body
    );

    // ExecOffboardUser returns 200 on task CREATION, never on completion.
    // Surface that honestly rather than letting a caller read it as "done".
    const results = (Array.isArray(response?.Results) ? response.Results : [response?.Results])
      .filter((r) => r !== undefined && r !== null)
      .map((r) => (typeof r === 'string' ? r : JSON.stringify(r)));

    return {
      status: 'queued',
      userPrincipalName: userId,
      results,
      message: `CIPP queued an offboarding task for ${userId}. This confirms the task was CREATED, not that any action completed — check the Offboarding view before reporting success.`,
    } as T;
  }

  /**
   * List devices registered to a specific user.
   * Calls the `ListUserDevices` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param userId       - Azure AD object ID of the user.
   */
  async listUserDevices<T = unknown>(tenantFilter: string, userId: string): Promise<T> {
    return this.request<T>('GET', 'ListUserDevices', { tenantFilter, userId });
  }

  /**
   * List group memberships for a specific user.
   * Calls the `ListUserGroups` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param userId       - Azure AD object ID of the user.
   */
  async listUserGroups<T = unknown>(tenantFilter: string, userId: string): Promise<T> {
    return this.request<T>('GET', 'ListUserGroups', { tenantFilter, userId });
  }

  /**
   * Run a Business Email Compromise (BEC) investigation for a user and return
   * the actual findings, not a job handle.
   *
   * CONTRACT (verified against KelvinTegelaar/CIPP-API master,
   * Invoke-ExecBECCheck.ps1 — the case-based investigation):
   *
   *   Every run is a CASE with its own id (`BEC-yyyyMMddHHmmss-xxxxxx`), kept in
   *   the BecReports table. One endpoint, three modes:
   *     - POST { tenantFilter, userid, userName }  -> queue a new run, returns
   *       { GUID: caseId, CaseId, Status: 'Waiting' }
   *     - GET  ?tenantFilter&userid (no GUID)      -> the user's latest non-failed
   *       run as { GUID, Status }, or { GUID: null, NoRuns: true }. Starts nothing.
   *     - GET  ?tenantFilter&GUID=<caseId>         -> while queued/running
   *       { Waiting: true, Progress }; on failure { Waiting: false, Error,
   *       Progress }; an unknown case { Waiting: false, Error: 'BEC run <id> was
   *       not found …' }; otherwise the Results with server-side Score,
   *       per-collector Completeness and a Run block.
   *
   *   The previous implementation polled with GUID = the user's object id (the
   *   old cachebec contract). On case-based CIPP that is always "not found", and
   *   the not-found body was then rendered as status "complete". Polling now uses
   *   the case id the start call returns, and an Error body is never a result.
   *
   * SIZE: a finished case is several MB (thousands of non-interactive sign-ins
   * and mail-access rows). Returned whole, it overflows the caller's context, so
   * every list is cut to `sampleSize` rows with its full length in `truncated`.
   * `section` returns one list in full, paged with offset/limit.
   *
   * ALERTING: every return path carries an `alert` field that is either null or
   * a ready-to-render payload. This method NEVER sends anything itself. Emitting
   * the alert as data keeps `readOnlyHint: true` honest, adds no webhook secret
   * to a container with GDAP reach, and leaves one card renderer instead of two.
   * `facts` is already in Adaptive Card FactSet shape so a caller can drop it
   * straight into a card.
   *
   * KNOWN GAP: a thrown McpError bypasses this envelope entirely, so the caller
   * must alert on exceptions too — the alert field covers "ran but wrong", not
   * "did not run".
   */
  async becCheck<T = unknown>(
    tenantFilter: string,
    userIdOrUpn: string,
    options?: {
      useCached?: boolean;
      caseId?: string;
      maxAttempts?: number;
      intervalMs?: number;
      baseline?: { knownAppIds?: string[]; knownIPs?: string[] };
      sampleSize?: number;
      section?: string;
      offset?: number;
      limit?: number;
    }
  ): Promise<T> {
    type BecEnvelope = {
      GUID?: string | null;
      CaseId?: string | null;
      Status?: string | null;
      NoRuns?: boolean;
      Waiting?: boolean;
      Error?: string;
      Progress?: unknown;
    } & Record<string, unknown>;

    const maxAttempts = options?.maxAttempts ?? 9;
    const intervalMs = options?.intervalMs ?? 10_000;

    // CIPP stores the UPN on the run and every mailbox-scoped collector uses it,
    // so resolve both halves up front rather than passing a UPN as the object id.
    const identity = await this.resolveUserIdentity(tenantFilter, userIdOrUpn);
    const upn = identity.userPrincipalName;

    // ---- Phase 1: find or start the case -----------------------------------
    let caseId = options?.caseId?.trim() || undefined;
    let started = false;
    let source: 'caseId' | 'latest' | 'started' = 'caseId';

    if (!caseId && options?.useCached === true) {
      // Read-only lookup of the latest run; starts nothing.
      const latest = await this.request<BecEnvelope>('GET', 'ExecBECCheck', {
        tenantFilter,
        userid: identity.id,
      });
      caseId = latest?.GUID ?? latest?.CaseId ?? undefined;
      source = 'latest';
    }

    if (!caseId) {
      const kickoff = await this.request<BecEnvelope>('POST', 'ExecBECCheck', undefined, {
        tenantFilter,
        userid: identity.id,
        userName: upn,
      });
      caseId = kickoff?.GUID ?? kickoff?.CaseId ?? undefined;
      started = true;
      source = 'started';
      if (!caseId) {
        return {
          status: 'indeterminate',
          verified: false,
          userPrincipalName: upn,
          caseId: null,
          findings: null,
          recheck: null,
          alert: {
            severity: 'warning',
            kind: 'malfunction',
            title: 'BEC investigation did not start',
            facts: [
              { name: 'Tenant', value: tenantFilter },
              { name: 'User', value: upn },
              { name: 'Symptom', value: 'ExecBECCheck POST returned no case id' },
              { name: 'Where', value: 'CIPP ExecBECCheck' },
            ],
            nextStep: `Start the investigation from the CIPP BEC view for ${upn} in ${tenantFilter}.`,
          },
          message:
            `CIPP accepted the BEC request for ${upn} but returned no case id, so there is nothing to poll. ` +
            'No result has been established. Start it from the CIPP BEC view.',
          kickoff,
        } as T;
      }
    }

    const recheckArgs = { tenantFilter, userId: upn, caseId };

    // ---- Phase 2: poll the case --------------------------------------------
    let attempts = 0;
    let last: BecEnvelope | undefined;

    while (attempts < maxAttempts) {
      // A fresh run cannot be done yet; an existing case may already be.
      if (started || attempts > 0) {
        await new Promise((resolve) => setTimeout(resolve, intervalMs));
      }
      attempts += 1;

      last = await this.request<BecEnvelope>('GET', 'ExecBECCheck', {
        tenantFilter,
        GUID: caseId,
      });

      if (typeof last === 'string') {
        try {
          last = JSON.parse(last) as BecEnvelope;
        } catch {
          // fall through: a non-JSON string is treated as a result below
        }
      }

      if (last?.Waiting === true) continue;

      // An Error body is a failed or unknown run. Never a result, never clean.
      if (last && typeof last.Error === 'string' && last.Error.length > 0) {
        const notFound = /not found/i.test(last.Error);
        return {
          status: notFound ? 'indeterminate' : 'failed',
          verified: false,
          userPrincipalName: upn,
          caseId,
          findings: null,
          error: last.Error,
          progress: this.summariseBecProgress(last.Progress),
          recheck: notFound ? null : { tool: 'cipp_bec_check', args: { tenantFilter, userId: upn } },
          alert: {
            severity: 'warning',
            kind: 'malfunction',
            title: notFound ? 'BEC case not found' : 'BEC investigation failed',
            facts: [
              { name: 'Tenant', value: tenantFilter },
              { name: 'User', value: upn },
              { name: 'Case', value: caseId },
              { name: 'Error', value: last.Error },
              { name: 'Risk', value: 'This is NOT an all-clear — the account status is unknown' },
            ],
            nextStep: notFound
              ? 'Check the case id against cipp_bec_check without caseId (useCached=true finds the latest run).'
              : `Re-run cipp_bec_check for ${upn}, or open the case in the CIPP BEC view to see which step failed.`,
          },
          message:
            `BEC case ${caseId} for ${upn}: ${last.Error}. ` +
            'Do NOT report this account as clean; no findings were produced.',
        } as T;
      }

      return this.becCompleteEnvelope(tenantFilter, upn, caseId, last, {
        started,
        source,
        baseline: options?.baseline,
        sampleSize: options?.sampleSize,
        section: options?.section,
        offset: options?.offset,
        limit: options?.limit,
      }) as T;
    }

    // ---- Timed out, but NOT a dead end -------------------------------------
    // The case keeps running server-side. Re-calling with caseId polls that
    // same case without starting another.
    const elapsed = Math.round((attempts * intervalMs) / 1000);
    return {
      status: 'pending',
      verified: false,
      userPrincipalName: upn,
      caseId,
      findings: null,
      progress: this.summariseBecProgress(last?.Progress),
      recheck: {
        tool: 'cipp_bec_check',
        args: recheckArgs,
        notBefore: '60s from now',
      },
      alert: {
        severity: 'info',
        kind: 'malfunction',
        title: 'BEC investigation did not finish inside the poll budget',
        facts: [
          { name: 'Tenant', value: tenantFilter },
          { name: 'User', value: upn },
          { name: 'Case', value: caseId },
          { name: 'Elapsed', value: `${elapsed}s across ${attempts} polls` },
          { name: 'Where', value: 'CIPP BECRun orchestrator — still executing, not cancelled' },
        ],
        nextStep:
          `Call cipp_bec_check again with caseId=${caseId} to collect the findings without starting ` +
          'another run. A full investigation typically takes several minutes.',
      },
      message:
        `BEC case ${caseId} for ${upn} is still running after ${attempts} polls (~${elapsed}s). ` +
        `It was NOT cancelled. Do NOT report a result. Call cipp_bec_check again with caseId=${caseId} ` +
        'to collect the findings without starting another run.',
    } as T;
  }

  /** Large BEC lists whose rows are returned only on request via `section`. */
  private static readonly BEC_BULK_SECTIONS = new Set([
    'NonInteractiveSignIns',
    'AttackerMailActivity',
  ]);

  /**
   * Build the `complete` envelope for a finished BEC case: assessment, CIPP's
   * own score, collectors that could not run, and size-bounded findings.
   */
  private becCompleteEnvelope(
    tenantFilter: string,
    upn: string,
    caseId: string,
    payload: unknown,
    opts: {
      started: boolean;
      source: string;
      baseline?: { knownAppIds?: string[]; knownIPs?: string[] };
      sampleSize?: number;
      section?: string;
      offset?: number;
      limit?: number;
    }
  ): Record<string, unknown> {
    const resultObj = { ...((payload ?? {}) as Record<string, unknown>) };

    // The evidence export embeds the whole zip as base64. Never hand that back.
    const evidence = resultObj.Evidence as Record<string, unknown> | undefined;
    if (evidence && typeof evidence === 'object' && 'ZipBase64' in evidence) {
      const { ZipBase64: _zip, ...rest } = evidence;
      resultObj.Evidence = { ...rest, ZipBase64: '<omitted>' };
    }

    const run = (resultObj.Run ?? {}) as Record<string, unknown>;
    const extractResult = String(resultObj.ExtractResult ?? '');
    const extractedAt = String(resultObj.ExtractedAt ?? run.ExtractedAt ?? '');
    const runCompleted = String(run.Status ?? '') === 'Completed';
    const extractOk = runCompleted || /\bsuccess/i.test(extractResult);

    const assessment = this.assessBecFindings(resultObj, opts.baseline);

    // Collectors CIPP could not run (licence, permission, service). Not an
    // all-clear for whatever they cover.
    const gaps: string[] = [];
    const completeness = resultObj.Completeness;
    if (completeness && typeof completeness === 'object') {
      for (const [check, raw] of Object.entries(completeness as Record<string, unknown>)) {
        const c = (raw ?? {}) as Record<string, unknown>;
        if (c.Skipped === true || c.Complete === false || (c.Error !== null && c.Error !== undefined)) {
          const why = c.Requirement ?? c.Error ?? (c.Cap !== null && c.Cap !== undefined ? `capped at ${c.Cap}` : 'incomplete');
          gaps.push(`${check}: ${typeof why === 'string' ? why : JSON.stringify(why)}`);
        }
      }
    }

    // ---- size-bounded findings ----------------------------------------------
    let findings: unknown;
    let truncated: Record<string, number> | undefined;
    let page: Record<string, unknown> | undefined;
    if (opts.section) {
      const v = resultObj[opts.section];
      if (v === undefined) {
        page = {
          section: opts.section,
          error: `No section "${opts.section}" in this case.`,
          available: Object.keys(resultObj),
        };
      } else if (Array.isArray(v)) {
        const offset = Math.max(0, opts.offset ?? 0);
        const limit = Math.max(1, Math.min(opts.limit ?? 100, 500));
        page = {
          section: opts.section,
          total: v.length,
          offset,
          limit,
          nextOffset: offset + limit < v.length ? offset + limit : null,
          rows: v.slice(offset, offset + limit),
        };
      } else {
        page = { section: opts.section, value: v };
      }
      findings = null;
    } else {
      const n = Math.max(0, opts.sampleSize ?? 3);
      truncated = {};
      const compact: Record<string, unknown> = {};
      for (const [k, v] of Object.entries(resultObj)) {
        if (Array.isArray(v)) {
          const keep = CippService.BEC_BULK_SECTIONS.has(k) ? 0 : n;
          if (v.length > keep) truncated[k] = v.length;
          compact[k] = v.slice(0, keep);
        } else {
          compact[k] = v;
        }
      }
      findings = compact;
    }

    const score = resultObj.Score as { Value?: unknown; Level?: unknown } | undefined;
    const scoreText =
      score && score.Level !== undefined ? `CIPP score ${String(score.Value)} (${String(score.Level)})` : null;

    return {
      status: 'complete',
      verified: extractOk,
      verifiedBy: extractOk
        ? runCompleted
          ? `CIPP case ${caseId} Status=Completed (extracted ${extractedAt})`
          : `CIPP ExtractResult: ${extractResult} (extracted ${extractedAt})`
        : `ExecBECCheck returned results for case ${caseId} without a completed status`,
      userPrincipalName: upn,
      caseId,
      startedNewRun: opts.started,
      caseSource: opts.source,
      assessment,
      incompleteChecks: gaps,
      findings,
      ...(truncated && Object.keys(truncated).length > 0
        ? {
            truncated,
            truncatedNote:
              'Lists are cut to sampleSize rows (bulk lists to 0). Call again with caseId and section=<key> ' +
              '(offset/limit) to page through one list.',
          }
        : {}),
      ...(page ? { page } : {}),
      recheck: null,
      alert:
        assessment.severity === 'info'
          ? null
          : {
              severity: assessment.severity,
              kind: 'finding',
              title:
                assessment.severity === 'critical'
                  ? 'BEC check found compromise indicators'
                  : 'BEC check found activity needing review',
              facts: [
                { name: 'Tenant', value: tenantFilter },
                { name: 'User', value: upn },
                { name: 'Case', value: caseId },
                ...assessment.reasons
                  .slice(0, 8)
                  .map((r, i) => ({ name: `Indicator ${i + 1}`, value: r })),
                { name: 'Where', value: 'CIPP BEC view — Identity > Administration > Users' },
              ],
              nextStep:
                assessment.severity === 'critical'
                  ? 'Review the indicators before acting. Containment is cipp_bec_remediate, which locks the ' +
                    'user out immediately — raise the Autotask Security Incident ticket and preserve evidence ' +
                    'first where time allows.'
                  : 'Triage against what is expected for this tenant. Pass knownAppIds / knownIPs on the next ' +
                    'call to suppress anything confirmed legitimate.',
            },
      message: extractOk
        ? `BEC case ${caseId} complete for ${upn} in ${tenantFilter} (severity: ${assessment.severity}` +
          `${scoreText ? `; ${scoreText}` : ''}).` +
          (gaps.length > 0 ? ` ${gaps.length} check(s) could not run; see incompleteChecks.` : '') +
          " Findings are CIPP's, unmodified apart from list truncation."
        : `BEC case ${caseId} returned data for ${upn} but CIPP did not report a completed run ` +
          `(ExtractResult: "${extractResult}"). Treat the findings as INCOMPLETE — do not report an all-clear.`,
    };
  }

  /** Reduce CIPP's per-step progress block to "done/total, current step". */
  private summariseBecProgress(progress: unknown): Record<string, unknown> | null {
    if (!progress || typeof progress !== 'object') return null;
    const p = progress as Record<string, unknown>;
    const steps = Array.isArray(p.Steps) ? (p.Steps as Array<Record<string, unknown>>) : [];
    if (steps.length === 0) return { status: p.Status ?? null };
    const done = steps.filter((s) => /succeeded|completed|skipped/i.test(String(s.Status ?? s.State ?? ''))).length;
    const current = steps.find((s) => /running/i.test(String(s.Status ?? s.State ?? '')));
    const failed = steps.filter((s) => /fail|error/i.test(String(s.Status ?? s.State ?? '')));
    return {
      status: p.Status ?? null,
      stepsDone: done,
      stepsTotal: steps.length,
      currentStep: current ? (current.Title ?? current.Name ?? null) : null,
      failedSteps: failed.map((s) => s.Title ?? s.Name ?? null),
    };
  }

  /**
   * List MFA registration status for all users in a tenant.
   * Calls the `ListMFAUsers` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   */
  async listMfaUsers<T = unknown>(tenantFilter: string): Promise<T> {
    return this.request<T>('GET', 'ListMFAUsers', { tenantFilter });
  }

  // -------------------------------------------------------------------------
  // Groups
  // -------------------------------------------------------------------------

  /**
   * List Azure AD groups in a tenant, with optional search filtering.
   * Calls the `ListGroups` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param params       - Optional search parameters.
   * @param params.search - Free-text search string to filter groups.
   * @param params.useReportDB - Optional CIPP cache toggle for faster reads.
   */
  async listGroups<T = unknown>(
    tenantFilter: string,
    params?: { search?: string; useReportDB?: boolean }
  ): Promise<T> {
    const payload = await this.request<unknown>('GET', 'ListGroups', {
      tenantFilter,
      ...(params?.useReportDB !== undefined ? { UseReportDB: params.useReportDB } : {}),
    });

    const search = params?.search?.trim();
    if (!search) {
      return payload as T;
    }
    if (!Array.isArray(payload)) {
      return payload as T;
    }

    const needle = search.toLowerCase();
    const filtered = payload.filter((row) => {
      const displayName = (row as { displayName?: unknown })?.displayName;
      return typeof displayName === 'string' && displayName.toLowerCase().includes(needle);
    });
    return filtered as T;
  }

  /**
   * List the members of a single group.
   * Calls the `ListGroups` Azure Function with `groupID` + `members=true`.
   *
   * UNVERIFIED against upstream — confirm before deploy. With `members=true`
   * CIPP is believed to return a single object
   * `{ groupInfo, members: [...], owners: [...] }` rather than the group list;
   * an older/bare `members` array is accepted too. There is no separate
   * `ListGroupMembers` endpoint assumed here.
   *
   * Accepts either `groupId` (object id) or an exact `groupName`
   * (case-insensitive display-name match, resolved via `ListGroups`). A name
   * that matches zero or several groups is an error rather than a guess.
   */
  async listGroupMembers(
    tenantFilter: string,
    params: { groupId?: string; groupName?: string }
  ): Promise<GroupMembersResult> {
    let groupId = params.groupId?.trim();
    let resolvedName: string | undefined;

    if (!groupId) {
      const name = params.groupName?.trim();
      if (!name) {
        throw new McpError(ErrorCode.InvalidParams, 'Either groupId or groupName is required.');
      }
      const groups = await this.listGroups<Array<{ id?: unknown; displayName?: unknown }>>(
        tenantFilter
      );
      const matches = (Array.isArray(groups) ? groups : []).filter(
        (g) => typeof g?.displayName === 'string' && g.displayName.toLowerCase() === name.toLowerCase()
      );
      if (matches.length === 0) {
        throw new McpError(
          ErrorCode.InvalidParams,
          `No group named "${name}" in tenant ${tenantFilter}. Use cipp_list_groups with search to find it.`
        );
      }
      if (matches.length > 1) {
        throw new McpError(
          ErrorCode.InvalidParams,
          `${matches.length} groups are named "${name}" in tenant ${tenantFilter}; pass groupId instead (ids: ${matches
            .map((m) => String(m.id))
            .join(', ')}).`
        );
      }
      groupId = String(matches[0].id);
      resolvedName = String(matches[0].displayName);
    }

    const payload = await this.request<unknown>('GET', 'ListGroups', {
      tenantFilter,
      groupID: groupId,
      members: true,
    });

    const envelope = (payload && !Array.isArray(payload) ? payload : {}) as {
      groupInfo?: { displayName?: unknown } | Array<{ displayName?: unknown }>;
      members?: unknown;
    };
    const rawMembers = Array.isArray(payload)
      ? payload
      : Array.isArray(envelope.members)
        ? envelope.members
        : [];
    const info = Array.isArray(envelope.groupInfo) ? envelope.groupInfo[0] : envelope.groupInfo;
    const groupName =
      typeof info?.displayName === 'string' ? info.displayName : (resolvedName ?? null);

    const members = (rawMembers as Array<Record<string, unknown>>).map((m) => ({
      id: (m?.id as string | undefined) ?? null,
      displayName: (m?.displayName as string | undefined) ?? null,
      userPrincipalName: (m?.userPrincipalName as string | undefined) ?? null,
      mail: (m?.mail as string | undefined) ?? null,
      type:
        typeof m?.['@odata.type'] === 'string'
          ? (m['@odata.type'] as string).replace('#microsoft.graph.', '')
          : null,
    }));

    return { tenantFilter, groupId, groupName, memberCount: members.length, members };
  }

  /**
   * Create a new group in a tenant. Calls the `AddGroup` Azure Function.
   *
   * Payload shape matters here. CIPP's New-CIPPGroup does
   * `$GroupObject.groupType.ToLower()`, so a missing groupType throws
   * "You cannot call a method on a null-valued expression" as an HTTP 500.
   * CIPP derives securityEnabled / mailEnabled / mailNickname itself from
   * groupType, so sending Graph-style booleans is ignored.
   *
   * Note CIPP's naming: a plain Entra security group is `Generic`. `Security`
   * means a mail-enabled security group created via Exchange.
   */
  async createGroup<T = unknown>(
    tenantFilter: string,
    groupData: {
      displayName: string;
      groupType: CippGroupType;
      username?: string;
      description?: string;
      primDomain?: string;
    }
  ): Promise<T> {
    if (!groupData.groupType) {
      throw new McpError(
        ErrorCode.InvalidParams,
        'groupType is required. CIPP\'s New-CIPPGroup calls groupType.ToLower() and returns HTTP 500 "You cannot call a method on a null-valued expression" without it.'
      );
    }

    const NEEDS_EMAIL: CippGroupType[] = ['M365', 'Distribution', 'DynamicDistribution', 'Security'];
    if (NEEDS_EMAIL.includes(groupData.groupType) && !groupData.username) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `groupType "${groupData.groupType}" is mail-enabled and requires "username" (the mail alias / local part of the group address).`
      );
    }

    const body: Record<string, unknown> = {
      tenantFilter,
      displayName: groupData.displayName,
      groupType: groupData.groupType,
    };
    if (groupData.description !== undefined) body.description = groupData.description;
    if (groupData.username !== undefined) body.username = groupData.username;
    // CIPP reads this as $GroupObject.primDomain.value.
    if (groupData.primDomain !== undefined) body.primDomain = { value: groupData.primDomain };

    return this.request<T>('POST', 'AddGroup', undefined, body);
  }

  // -------------------------------------------------------------------------
  // Mailboxes
  // -------------------------------------------------------------------------

  /**
   * List Exchange Online mailboxes in a tenant.
   * Calls the `ListMailboxes` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param params       - Optional filtering options.
   * @param params.type  - Mailbox type filter (e.g. `"SharedMailbox"`, `"UserMailbox"`).
   */
  async listMailboxes<T = unknown>(
    tenantFilter: string,
    params?: { type?: string }
  ): Promise<T> {
    return this.request<T>('GET', 'ListMailboxes', { tenantFilter, ...params });
  }

  /**
   * List permissions granted on a specific mailbox.
   * Calls the `ListmailboxPermissions` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param upn          - User principal name / primary SMTP address of the mailbox.
   */
  async listMailboxPermissions<T = unknown>(tenantFilter: string, upn: string): Promise<T> {
    // CONTRACT (KelvinTegelaar/CIPP-API tag 10.7.0, Invoke-ListmailboxPermissions.ps1):
    // the endpoint reads `$Request.Query.userId` and passes it to Get-Mailbox /
    // Get-MailboxPermission / Get-RecipientPermission as -Identity. The previous
    // payload sent `UserPrincipalName`, which CIPP never reads — so userId stayed
    // null and the live-query path ran with a null Identity. Send `userId`.
    // Returns an array of { User, Permissions } (FullAccess / SendAs / SendOnBehalf).
    return this.request<T>('GET', 'ListmailboxPermissions', {
      tenantFilter,
      userId: upn,
    });
  }

  /**
   * Trace Exchange Online message delivery for a tenant — metadata only,
   * never message bodies. Calls the `ListMessageTrace` Azure Function.
   *
   * CONTRACT (verified against KelvinTegelaar/CIPP-API tag 10.7.0,
   * Invoke-ListMessageTrace.ps1 — role Exchange.Mailbox.Read):
   *
   *   It is a POST; CIPP reads EVERYTHING from `$Request.Body.*`, nothing from
   *   the query string. The body is mapped onto Get-MessageTraceV2 CmdParams and
   *   the function returns, per message: MessageTraceId, Status, Subject,
   *   RecipientAddress, SenderAddress, Received (UTC 'u' string), FromIP, ToIP.
   *   The payload is a JSON array (CIPP wraps it as `@($Trace)`).
   *
   *   Body fields CIPP actually reads:
   *     tenantFilter                required.
   *     messageId                   if set, an ID-only search — CIPP ignores the
   *                                 date / status / IP filters in this mode.
   *     days                        integer; last N days. Takes precedence over
   *                                 startDate/endDate.
   *     startDate / endDate         unix-epoch-seconds string OR
   *                                 'yyyy-MM-ddTHH:mm:ssZ'.
   *     status                      read as `status.value`, so it MUST be wrapped
   *                                 as { value }; a bare string silently no-ops.
   *     fromIP / toIP               source / destination IP.
   *     recipient / sender          read as `x.value ?? x`, so a plain string is
   *                                 accepted; only these two apply in messageId mode.
   *
   *   `subjectContains` is NOT a CIPP parameter — the endpoint has no server-side
   *   subject filter. It is therefore NEVER sent; when supplied it is applied
   *   client-side against the returned Subject. (Sending fields CIPP does not read
   *   is the exact contract failure this connector keeps fixing.)
   *
   *   `traceDetail` + `ID` (per-message event detail via Get-MessageTraceDetailV2)
   *   is a deliberately-unexposed second mode; add a separate tool if it's needed.
   *
   * Metadata only by design: trace never returns message bodies. Body retrieval
   * (Defender quarantine / Graph Mail.Read / Purview Content Search) is a heavier
   * permission conversation and out of scope here.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param params       - Optional trace filters (see contract above).
   */
  async listMessageTrace<T = unknown>(
    tenantFilter: string,
    params?: {
      sender?: string;
      recipient?: string;
      startDate?: string;
      endDate?: string;
      days?: number;
      status?: string;
      fromIP?: string;
      toIP?: string;
      messageId?: string;
      subjectContains?: string;
    }
  ): Promise<T> {
    const p = params ?? {};
    const body: Record<string, unknown> = { tenantFilter };

    if (p.messageId !== undefined) {
      // ID-only search: CIPP ignores every date / status / IP filter here.
      body.messageId = p.messageId;
    } else {
      if (p.days !== undefined) {
        body.days = p.days;
      } else {
        if (p.startDate !== undefined) body.startDate = p.startDate;
        if (p.endDate !== undefined) body.endDate = p.endDate;
      }
      // CIPP reads `status.value`; wrap so the filter is not silently dropped.
      if (p.status !== undefined) body.status = { value: p.status };
      if (p.fromIP !== undefined) body.fromIP = p.fromIP;
      if (p.toIP !== undefined) body.toIP = p.toIP;
    }
    // recipient/sender apply in both modes; CIPP does `x.value ?? x`.
    if (p.recipient !== undefined) body.recipient = p.recipient;
    if (p.sender !== undefined) body.sender = p.sender;

    const trace = await this.request<T>('POST', 'ListMessageTrace', undefined, body);

    // subjectContains has no server-side equivalent — filter the returned rows.
    if (p.subjectContains && Array.isArray(trace)) {
      const needle = p.subjectContains.toLowerCase();
      return (trace as unknown[]).filter((row) => {
        const subject = (row as { Subject?: unknown }).Subject;
        return typeof subject === 'string' && subject.toLowerCase().includes(needle);
      }) as unknown as T;
    }

    return trace;
  }

  /**
   * Delivery events for one traced message to one recipient — the reason behind
   * a Pending / Failed / Quarantined status. Calls `ListMessageTrace` in its
   * detail mode (Get-MessageTraceDetailV2).
   *
   * CONTRACT (proven live 2026-12-12/13 against our CIPP via cipp_raw_request,
   * Shilston T20261212.0010): POST body `{ tenantFilter, ID, recipient,
   * traceDetail: true }`. Returns an array of `{ Date, Event, Action, Detail }`
   * (Receive, Submit, Journal, Defer, Deliver, Fail ...); Defer rows carry the
   * full reason, e.g. `432 4.3.2 STOREDRV.Deliver; the recipient's mailbox is busy`.
   */
  async messageTraceDetail<T = unknown>(
    tenantFilter: string,
    messageTraceId: string,
    recipient: string
  ): Promise<T> {
    return this.request<T>('POST', 'ListMessageTrace', undefined, {
      tenantFilter,
      ID: messageTraceId,
      recipient,
      traceDetail: true,
    });
  }

  /**
   * Mailbox size and quotas from the Microsoft 365 usage report, via CIPP's
   * `ListGraphRequest` (Endpoint `reports/getMailboxUsageDetail(period='D7')`).
   *
   * CONTRACT (proven live 2026-12-13, Shilston): CIPP returns
   * `{ Results: [{ value: "<CSV text>" }] }` — the Graph report is CSV, not JSON.
   * Header columns used here: User Principal Name, Display Name, Is Deleted,
   * Last Activity Date, Item Count, Storage Used (Byte), Issue Warning Quota (Byte),
   * Prohibit Send Quota (Byte), Prohibit Send/Receive Quota (Byte), Has Archive,
   * Recipient Type, Report Refresh Date. Parsed into objects with GB figures and
   * percent of the send/receive quota.
   */
  async listMailboxUsage(
    tenantFilter: string,
    params?: { upn?: string; nearLimitPercent?: number }
  ): Promise<Record<string, unknown>[]> {
    const res = await this.request<{ Results?: unknown }>('GET', 'ListGraphRequest', {
      tenantFilter,
      Endpoint: "reports/getMailboxUsageDetail(period='D7')",
    });
    // One entry per tenant: { value: "<CSV>", Tenant } (allTenants returns many).
    const reports = (Array.isArray(res?.Results) ? (res.Results as unknown[]) : []).filter(
      (r): r is { value: string; Tenant?: unknown } =>
        typeof (r as { value?: unknown })?.value === 'string' && (r as { value: string }).value !== ''
    );
    if (reports.length === 0) {
      throw new McpError(
        ErrorCode.InternalError,
        'Mailbox usage report came back empty or in an unexpected shape (expected CSV text in Results[].value).'
      );
    }
    const num = (v: string | undefined) => (v === undefined || v === '' ? null : Number(v));
    const gb = (b: number | null) => (b === null || Number.isNaN(b) ? null : Math.round((b / 1073741824) * 100) / 100);

    let out = reports.flatMap((report) => {
      const parsed = parseCsv(report.value);
      const header = parsed[0] ?? [];
      const col = (name: string) => header.indexOf(name);
      const tenant = typeof report.Tenant === 'string' ? report.Tenant : tenantFilter;
      return parsed.slice(1).filter((r) => r.length > 1).map((r) => {
        const used = num(r[col('Storage Used (Byte)')]);
        const sr = num(r[col('Prohibit Send/Receive Quota (Byte)')]);
        return {
          tenant,
          userPrincipalName: r[col('User Principal Name')],
          displayName: r[col('Display Name')],
          recipientType: r[col('Recipient Type')],
          isDeleted: r[col('Is Deleted')] === 'True',
          lastActivityDate: r[col('Last Activity Date')] || null,
          itemCount: num(r[col('Item Count')]),
          storageUsedGB: gb(used),
          issueWarningQuotaGB: gb(num(r[col('Issue Warning Quota (Byte)')])),
          prohibitSendQuotaGB: gb(num(r[col('Prohibit Send Quota (Byte)')])),
          prohibitSendReceiveQuotaGB: gb(sr),
          percentOfReceiveQuota:
            used !== null && sr ? Math.round((used / sr) * 1000) / 10 : null,
          hasArchive: r[col('Has Archive')] === 'True',
          reportRefreshDate: r[col('Report Refresh Date')] || null,
        };
      });
    });

    const p = params ?? {};
    if (p.upn) {
      const want = p.upn.toLowerCase();
      out = out.filter((m) => String(m.userPrincipalName ?? '').toLowerCase() === want);
    }
    if (p.nearLimitPercent !== undefined) {
      const min = p.nearLimitPercent;
      out = out.filter((m) => m.percentOfReceiveQuota !== null && m.percentOfReceiveQuota >= min);
    }
    return out.sort((a, b) => (b.percentOfReceiveQuota ?? 0) - (a.percentOfReceiveQuota ?? 0));
  }

  /**
   * Configure an out-of-office auto-reply for a mailbox.
   * Calls the `ExecSetOoO` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param upn          - User principal name of the mailbox owner.
   * @param oooData      - OoO settings (enabled, internalMessage, externalMessage, etc.).
   */
  async setOutOfOffice<T = unknown>(
    tenantFilter: string,
    upn: string,
    oooData: Record<string, unknown>
  ): Promise<T> {
    // CIPP's Invoke-ExecSetOoO reads Body.userId and Body.AutoReplyState
    // ('Enabled' | 'Disabled' | 'Scheduled'), not UserPrincipalName / enabled.
    // It try/catches, so a wrong payload returns a clean HTTP 500 reading
    // "Could not set Out of Office for user: ." — note the blank name, the tell.
    const body: Record<string, unknown> = {
      tenantFilter,
      userId: upn,
      AutoReplyState: oooData.enabled === true ? 'Enabled' : 'Disabled',
    };

    // CIPP deliberately only applies a message when non-empty, so state can be
    // flipped without wiping existing text. Omitting is correct, not a gap.
    if (typeof oooData.internalMessage === 'string' && oooData.internalMessage.trim() !== '') {
      body.InternalMessage = oooData.internalMessage;
    }
    if (typeof oooData.externalMessage === 'string' && oooData.externalMessage.trim() !== '') {
      body.ExternalMessage = oooData.externalMessage;
    }

    // ExecSetOoO is synchronous (Set-MailboxAutoReplyConfiguration inline) and
    // returns HTTP 500 on failure — a 2xx means the state was applied. Verify from
    // the synchronous result rather than a slow per-mailbox OoO read.
    const wantState = body.AutoReplyState as string;
    const submission = await this.request<{ Results?: unknown }>(
      'POST',
      'ExecSetOoO',
      undefined,
      body
    );
    return this.resultEnvelope(submission, {
      verifiedBy: 'ExecSetOoO result (Set-MailboxAutoReplyConfiguration, synchronous)',
      successMessage: `Out-of-office set to ${wantState} for ${upn} in ${tenantFilter} (CIPP applied it synchronously).`,
      recheckMessage: `CIPP returned without a clear success for ExecSetOoO on ${upn} (a failed payload shows a blank name in the error). Re-check the mailbox auto-reply state before confirming.`,
    }) as T;
  }

  /**
   * Configure email forwarding for a mailbox.
   * Calls the `ExecEmailForward` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param upn          - User principal name of the mailbox owner.
   * @param forwardData  - Forwarding settings (forwardTo, keepCopy, etc.).
   */
  async setEmailForwarding<T = unknown>(
    tenantFilter: string,
    upn: string,
    forwardData: Record<string, unknown>
  ): Promise<T> {
    // CIPP's Invoke-ExecEmailForward switches on Body.forwardOption and assigns
    // $StatusCode ONLY inside a matching branch. No forwardOption => no branch =>
    // $StatusCode stays null => [HttpResponseContext] throws "Cannot convert null
    // to type System.Net.HttpStatusCode" as an opaque HTTP 500. It reads the
    // mailbox as Body.userID (not UserPrincipalName) and passes it to Set-Mailbox
    // as Identity *and* as the EXO -Anchor, so a UPN is required here.
    // Casing trap: the key is lowercase forwardOption, the value is ExternalAddress.
    const forwardTo =
      typeof forwardData.forwardTo === 'string' ? forwardData.forwardTo.trim() : '';
    const keepCopy = forwardData.keepCopy === true;

    const body: Record<string, unknown> = {
      tenantFilter,
      userID: upn,
      KeepCopy: keepCopy ? 'true' : 'false',
    };

    if (!forwardTo) {
      body.forwardOption = 'disabled';
    } else {
      const at = forwardTo.lastIndexOf('@');
      if (at < 1) {
        throw new McpError(
          ErrorCode.InvalidParams,
          `forwardTo must be a full email address (got "${forwardTo}"). Omit it entirely to disable forwarding.`
        );
      }
      const domain = forwardTo.slice(at + 1).toLowerCase();
      const domains = await this.listDomains<Array<{ id?: string }>>(tenantFilter);
      const isInternal = (Array.isArray(domains) ? domains : []).some(
        (d) => typeof d?.id === 'string' && d.id.toLowerCase() === domain
      );

      if (isInternal) {
        // ForwardingAddress: must resolve to a recipient in the org.
        body.forwardOption = 'internalAddress';
        body.ForwardInternal = { value: forwardTo };
      } else {
        body.forwardOption = 'ExternalAddress';
        body.ForwardExternal = forwardTo;
      }
    }

    // Readback via the scoped mailbox read. Verified against
    // KelvinTegelaar/CIPP-API tag 10.7.0, Invoke-ListMailboxes.ps1: it returns
    // `ForwardingSmtpAddress` (smtp: prefix already stripped) for an external
    // forward and `InternalForwardingAddress` for an internal one, and accepts
    // an `Identity` filter so the read is scoped to this mailbox.
    const mode = body.forwardOption as string;
    const wantExternal = forwardTo.toLowerCase();

    return (await this.verifyWrite({
      run: () => this.request('POST', 'ExecEmailForward', undefined, body),
      verifiedBy: mode === 'internalAddress' ? 'ForwardingAddress' : 'ForwardingSmtpAddress',
      readback: async () => {
        const rows = await this.request<
          Array<{ ForwardingSmtpAddress?: unknown; InternalForwardingAddress?: unknown }>
        >('GET', 'ListMailboxes', { tenantFilter, Identity: upn });
        const row = (Array.isArray(rows) ? rows : [])[0] ?? {};
        const smtp =
          typeof row.ForwardingSmtpAddress === 'string'
            ? row.ForwardingSmtpAddress.toLowerCase()
            : '';
        const internal =
          typeof row.InternalForwardingAddress === 'string'
            ? row.InternalForwardingAddress.trim()
            : '';
        if (mode === 'disabled') return smtp === '' && internal === '';
        if (mode === 'ExternalAddress') return smtp === wantExternal;
        // internalAddress: CIPP resolves the recipient, and the read exposes it
        // as a display value rather than the SMTP we sent — so confirm an
        // internal forward is now set (non-empty) rather than string-matching.
        return internal !== '';
      },
      timeoutMs: 45_000,
      successMessage:
        mode === 'disabled'
          ? `Forwarding disabled on ${upn} in ${tenantFilter} (no forwarding address confirmed).`
          : `Forwarding on ${upn} in ${tenantFilter} confirmed (${
              mode === 'internalAddress'
                ? 'internal recipient set'
                : `ForwardingSmtpAddress=${forwardTo}`
            }).`,
      recheckMessage: `CIPP accepted ExecEmailForward for ${upn}, but the forwarding state was not confirmed within the verification window. Re-check with cipp_list_mailboxes before confirming.`,
    })) as T;
  }

  // -------------------------------------------------------------------------
  // Security & Conditional Access
  // -------------------------------------------------------------------------

  /**
   * List all Conditional Access policies in a tenant.
   * Calls the `ListConditionalAccessPolicies` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   */
  async listConditionalAccessPolicies<T = unknown>(tenantFilter: string): Promise<T> {
    return this.request<T>('GET', 'ListConditionalAccessPolicies', { tenantFilter });
  }

  /**
   * List all named locations defined in a tenant's Conditional Access configuration.
   * Calls the `ListNamedLocations` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   */
  async listNamedLocations<T = unknown>(tenantFilter: string): Promise<T> {
    return this.request<T>('GET', 'ListNamedLocations', { tenantFilter });
  }

  // -------------------------------------------------------------------------
  // Standards
  // -------------------------------------------------------------------------

  /**
   * List CIPP standards (best-practice policies) configured for a tenant.
   * Calls the `ListStandards` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   */
  async listStandards<T = unknown>(tenantFilter: string): Promise<T> {
    return this.request<T>('GET', 'ListStandards', { tenantFilter });
  }

  /**
   * Trigger a standards compliance check run for a tenant.
   * Calls the `ExecStandardsRun` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   */
  async runStandardsCheck<T = unknown>(tenantFilter: string): Promise<T> {
    return this.request<T>('GET', 'ExecStandardsRun', { tenantFilter });
  }

  /**
   * List the CIPP Standards Templates configured across the partner tenant.
   * Calls the `listStandardTemplates` Azure Function.
   */
  async listStandardTemplates<T = unknown>(): Promise<T> {
    // CIPP names this function with a lowercase 'l' — do not capitalise.
    return this.request<T>('GET', 'listStandardTemplates');
  }

  /**
   * Report standards drift for a tenant, or for every tenant when no
   * `tenantFilter` is given. Calls the `ListTenantDrift` Azure Function.
   *
   * @param tenantFilter - Optional tenant domain or identifier.
   */
  async getTenantDrift<T = unknown>(tenantFilter?: string): Promise<T> {
    return this.request<T>(
      'GET',
      'ListTenantDrift',
      tenantFilter ? { tenantFilter } : undefined
    );
  }

  /**
   * Report each tenant's alignment percentage against its assigned
   * Standards Templates, or for every tenant when no `tenantFilter` is
   * given. Calls the `ListTenantAlignment` Azure Function.
   *
   * @param tenantFilter - Optional tenant domain or identifier.
   */
  async getTenantAlignment<T = unknown>(tenantFilter?: string): Promise<T> {
    return this.request<T>(
      'GET',
      'ListTenantAlignment',
      tenantFilter ? { tenantFilter } : undefined
    );
  }

  /**
   * Create or update a CIPP Standards Template (CIPP upserts by GUID).
   * Calls the `AddStandardsTemplate` Azure Function.
   *
   * The template object is passed through to CIPP unchanged — cipp-mcp
   * does not model CIPP's template schema, which keeps this tool stable
   * across CIPP versions. Validation is intentionally light: the object
   * must exist and carry a `tenantFilter` assigning it to at least one
   * tenant (CIPP itself rejects templates without one).
   *
   * @param template - The full Standards Template JSON object.
   */
  async createStandardTemplate<T = unknown>(
    template: Record<string, unknown>
  ): Promise<T> {
    if (template === null || typeof template !== 'object' || Array.isArray(template)) {
      throw new McpError(
        ErrorCode.InvalidParams,
        'Standards template must be a JSON object.'
      );
    }
    if (template.tenantFilter === undefined || template.tenantFilter === null) {
      throw new McpError(
        ErrorCode.InvalidParams,
        'Standards template must include a "tenantFilter" assigning it to at least one tenant.'
      );
    }
    return this.request<T>('POST', 'AddStandardsTemplate', undefined, template);
  }

  /**
   * Delete a CIPP Standards Template by ID.
   * Calls the `RemoveStandardTemplate` Azure Function.
   *
   * @param templateId - The GUID of the Standards Template to delete.
   */
  async deleteStandardTemplate<T = unknown>(templateId: string): Promise<T> {
    return this.request<T>('POST', 'RemoveStandardTemplate', undefined, {
      ID: templateId,
    });
  }

  /**
   * Retrieve Best Practice Analyser (BPA) results for a tenant.
   * Calls the `ListBPA` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   */
  async listBPA<T = unknown>(tenantFilter: string): Promise<T> {
    return this.request<T>('GET', 'ListBPA', { tenantFilter });
  }

  /**
   * List the DNS domains registered in a tenant.
   * Calls the `ListDomains` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   */
  async listDomains<T = unknown>(tenantFilter: string): Promise<T> {
    return this.request<T>('GET', 'ListDomains', { tenantFilter });
  }

  /**
   * Check DNS health (SPF, DMARC, DKIM) for every domain in a tenant.
   *
   * The CIPP `ListDomainHealth` Azure Function is a per-domain DNS helper: it
   * requires `Action` + `Domain` query parameters and ignores `tenantFilter`.
   * Called with only `tenantFilter` it returns HTTP 200 with an empty body.
   * This method therefore enumerates the tenant's domains via `ListDomains`
   * first, then runs the SPF / DMARC / DKIM checks per domain.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @returns One {@link DomainHealthCheck} per domain in the tenant.
   */
  async listDomainHealth(tenantFilter: string): Promise<DomainHealthCheck[]> {
    const domains = await this.listDomains<Array<{ id?: string }>>(tenantFilter);
    const domainNames = (Array.isArray(domains) ? domains : [])
      .map((d) => d?.id)
      .filter((id): id is string => typeof id === 'string' && id.length > 0)
      // Skip the tenant's `.onmicrosoft.com` routing domain: it carries no
      // real customer mail DNS, so SPF/DMARC/DKIM checks against it only
      // ever hang or fail with no actionable result.
      .filter((id) => !id.toLowerCase().endsWith('.onmicrosoft.com'));

    return Promise.all(
      domainNames.map(async (domain) => {
        const [spf, dmarc, dkim] = await Promise.all([
          this.checkDomainRecord(domain, 'ReadSpfRecord'),
          this.checkDomainRecord(domain, 'ReadDmarcPolicy'),
          this.checkDomainRecord(domain, 'ReadDkimRecord'),
        ]);
        return { domain, spf, dmarc, dkim };
      })
    );
  }

  /**
   * Run a single `ListDomainHealth` DNS check for one domain. Per-check
   * failures are captured so one bad lookup does not sink the whole tenant.
   */
  private async checkDomainRecord(domain: string, action: string): Promise<unknown> {
    try {
      return await this.request(
        'GET',
        'ListDomainHealth',
        { Action: action, Domain: domain },
        undefined,
        DOMAIN_HEALTH_CHECK_TIMEOUT_MS
      );
    } catch (err) {
      return { error: err instanceof Error ? err.message : String(err) };
    }
  }

  // -------------------------------------------------------------------------
  // Raw / diagnostics
  // -------------------------------------------------------------------------

  /**
   * READ-ONLY escape hatch: call a CIPP read Azure Function directly.
   *
   * CIPP has hundreds of Functions and adds more each release; this connector
   * only wraps the common ones in typed tools. `rawRequest` reaches a read
   * endpoint that has no typed tool yet — to answer a one-off question, or to
   * confirm an endpoint's exact response shape before a typed tool is written
   * for it (the reason this was added: verifying the live DKIM endpoint).
   *
   * READ-ONLY BY CONSTRUCTION. The Function name must begin with List, Get or
   * Read (see {@link CIPP_READ_FUNCTION_PREFIXES}); anything that could change
   * a tenant is refused here and must go through a purpose-built, verified
   * write tool. The name is constrained to a bare Function segment, so it can
   * never reach another path or escape `/api/`. GET sends `query` as the
   * query string; POST sends `body` as JSON (a few read endpoints, e.g.
   * ListTenants, are POST by CIPP's own convention).
   *
   * @returns The CIPP response verbatim (parsed JSON, or undefined on 200 + empty body).
   */
  async rawRequest(args: {
    functionName: string;
    method?: 'GET' | 'POST';
    query?: Record<string, unknown>;
    body?: Record<string, unknown>;
  }): Promise<unknown> {
    const functionName = (args.functionName ?? '').trim();

    if (!CIPP_FUNCTION_NAME_RE.test(functionName)) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `functionName must be a bare CIPP Function name — letters and digits only, no slash, dot or query string (e.g. "ListDomains"). Got: ${JSON.stringify(args.functionName)}`
      );
    }

    const isRead = CIPP_READ_FUNCTION_PREFIXES.some((p) => functionName.toLowerCase().startsWith(p));
    if (!isRead) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `cipp_raw_request is READ-ONLY: it only calls CIPP read Functions, whose names start with List, Get or Read. "${functionName}" is refused. A mutating endpoint must go through a purpose-built write tool that verifies the change afterwards.`
      );
    }

    const method: 'GET' | 'POST' = args.method === 'POST' ? 'POST' : 'GET';
    return this.request<unknown>(method, functionName, args.query, args.body);
  }

  // -------------------------------------------------------------------------
  // Licenses
  // -------------------------------------------------------------------------

  /**
   * List Microsoft 365 license assignments within a tenant.
   * Calls the `ListLicenses` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   */
  async listLicenses<T = unknown>(tenantFilter: string): Promise<T> {
    return this.request<T>('GET', 'ListLicenses', { tenantFilter });
  }

  /**
   * List all CSP-level license subscriptions across the partner account.
   * Calls the `ListCSPLicenses` Azure Function.
   */
  async listCSPLicenses<T = unknown>(): Promise<T> {
    return this.request<T>('GET', 'ListCSPLicenses');
  }

  // -------------------------------------------------------------------------
  // Alerts
  // -------------------------------------------------------------------------

  /**
   * List audit log entries for a tenant, optionally filtered by date and type.
   * Calls the `ListAuditLogs` Azure Function.
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param params       - Optional filter parameters.
   * @param params.Days  - Number of past days to include in the results.
   * @param params.Type  - Audit log category to filter by (e.g. `"AzureActiveDirectory"`).
   */
  async listAuditLogs<T = unknown>(
    tenantFilter: string,
    params?: { Days?: number; Type?: string }
  ): Promise<T> {
    return this.request<T>('GET', 'ListAuditLogs', { tenantFilter, ...params });
  }

  /**
   * List Entra ID (Azure AD) sign-in log entries for a tenant. Read-only.
   * Calls the `ListSignIns` Azure Function.
   *
   * CONTRACT (verified against KelvinTegelaar/CIPP-API tag 10.7.0,
   * Invoke-ListSignIns.ps1 — role Identity.AuditLog.Read):
   *
   *   GET; CIPP reads everything from `$Request.Query.*`. It queries Graph beta
   *   /auditLogs/signIns and returns each row augmented with `errorCode`
   *   (status.errorCode), `additionalDetails` (status.additionalDetails) and
   *   `locationcipp` ("city - countryOrRegion"). The payload is a JSON array.
   *
   *   Query fields CIPP reads (exact casing — sent verbatim, so the casing here
   *   matters even though Azure Functions query access is case-insensitive):
   *     tenantFilter       required; 'allTenants' is supported.
   *     Days               integer; server default 7. Builds
   *                        `createdDateTime ge <UTC date>`.
   *     failedLogonsOnly   'true' appends `and (status/errorCode eq 50126)`.
   *                        50126 is bad-password ONLY — this does NOT capture
   *                        other failure codes (CA-blocked, MFA-denied, failed
   *                        Azure Resource Manager auth, etc.). For those, pass a
   *                        raw `filter` instead.
   *     FailureThreshold   with failedLogonsOnly, groups by userPrincipalName and
   *                        keeps only users with >= N failures (password-spray
   *                        shape). Ignored without failedLogonsOnly.
   *     Filter             raw OData $filter. When set it REPLACES the default
   *                        date / failed-logon predicate entirely — the power
   *                        tool for "failed ARM auth from an unfamiliar IP" hunts
   *                        (e.g. `status/errorCode ne 0`, `appDisplayName eq
   *                        'Azure Resource Manager'`, `ipAddress eq '...'`).
   *
   * @param tenantFilter - Tenant domain or identifier.
   * @param params       - Optional sign-in filters (see contract above).
   */
  async listSignIns<T = unknown>(
    tenantFilter: string,
    params?: {
      days?: number;
      failedLogonsOnly?: boolean;
      failureThreshold?: number;
      filter?: string;
      summarize?: boolean;
    }
  ): Promise<T> {
    const p = params ?? {};
    const query: Record<string, unknown> = { tenantFilter };
    if (p.days !== undefined) query.Days = p.days;
    if (p.failedLogonsOnly !== undefined) query.failedLogonsOnly = p.failedLogonsOnly;
    if (p.failureThreshold !== undefined) query.FailureThreshold = p.failureThreshold;
    if (p.filter !== undefined) query.Filter = p.filter;
    const rows = await this.request<T>('GET', 'ListSignIns', query);
    return (p.summarize ? (summarizeSignIns(rows) as unknown as T) : rows);
  }

  /**
   * Retrieve the current CIPP alert queue.
   * Calls the `ListAlertsQueue` Azure Function.
   */
  async listAlertQueue<T = unknown>(): Promise<T> {
    return this.request<T>('GET', 'ListAlertsQueue');
  }

  // -------------------------------------------------------------------------
  // GDAP
  // -------------------------------------------------------------------------

  /**
   * List available Granular Delegated Admin Privileges (GDAP) roles.
   * Calls the `ListGDAPRoles` Azure Function.
   */
  async listGDAPRoles<T = unknown>(): Promise<T> {
    return this.request<T>('GET', 'ListGDAPRoles');
  }

  /**
   * List pending and accepted GDAP relationship invitations.
   * Calls the `ListGDAPInvite` Azure Function.
   */
  async listGDAPInvites<T = unknown>(): Promise<T> {
    return this.request<T>('GET', 'ListGDAPInvite');
  }

  /**
   * Create a GDAP relationship invite. Calls the `ExecGDAPInvite` Azure
   * Function with `Action: 'Create'`.
   *
   * UNVERIFIED against upstream — confirm before deploy. Assumed contract:
   *   - body `{ Action: 'Create', roleMappings: [...], Reference? }`, where each
   *     roleMappings item matches a `ListGDAPRoles` row
   *     `{ roleDefinitionId, GroupId, GroupName, RoleName }`. CIPP builds the
   *     relationship's unifiedRoles from `roleDefinitionId` and later maps the
   *     stored GroupId/role pairs once the customer approves, so a mapping with
   *     no GroupId would grant the role to nobody.
   *   - HTTP 200 on success AND failure; success is signalled by a populated
   *     `Invite` (`{ RowKey: <relationshipId>, InviteUrl, OnboardingUrl, ... }`)
   *     next to `Message`. No Invite / no InviteUrl ⇒ not created.
   *
   * Callers may pass bare `{ roleDefinitionId }` items; each is enriched with
   * the GroupId/GroupName/RoleName configured in CIPP's GDAP role mappings
   * (`ListGDAPRoles`). A roleDefinitionId with no configured mapping is
   * rejected before anything is created.
   *
   * Verified from the synchronous result (the invite URL CIPP returns once the
   * relationship is locked for approval); there is no Microsoft-side readback
   * until the customer accepts.
   */
  async execGDAPInvite(
    roleMappings: GdapRoleMapping[],
    reference?: string
  ): Promise<GdapInviteResult> {
    if (!Array.isArray(roleMappings) || roleMappings.length === 0) {
      throw new McpError(ErrorCode.InvalidParams, 'roleMappings must contain at least one { roleDefinitionId }.');
    }
    const missingId = roleMappings.filter(
      (m) => typeof m?.roleDefinitionId !== 'string' || m.roleDefinitionId.trim() === ''
    );
    if (missingId.length > 0) {
      throw new McpError(ErrorCode.InvalidParams, 'Every roleMappings item needs a roleDefinitionId.');
    }

    // Fill in GroupId/GroupName/RoleName from CIPP's configured mappings.
    let configured: GdapRoleMapping[] | undefined;
    const enriched: GdapRoleMapping[] = [];
    const unmapped: string[] = [];
    for (const m of roleMappings) {
      if (m.GroupId) {
        enriched.push(m);
        continue;
      }
      if (!configured) {
        const rows = await this.listGDAPRoles<GdapRoleMapping[]>();
        configured = Array.isArray(rows) ? rows : [];
      }
      const want = m.roleDefinitionId.toLowerCase();
      const hit = configured.find((r) => r?.roleDefinitionId?.toLowerCase() === want);
      if (hit?.GroupId) {
        enriched.push({
          roleDefinitionId: m.roleDefinitionId,
          GroupId: hit.GroupId,
          ...(hit.GroupName !== undefined ? { GroupName: hit.GroupName } : {}),
          ...(hit.RoleName !== undefined ? { RoleName: hit.RoleName } : {}),
        });
      } else {
        unmapped.push(m.roleDefinitionId);
      }
    }
    if (unmapped.length > 0) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `No CIPP GDAP role mapping (security group) is configured for roleDefinitionId(s): ${unmapped.join(', ')}. Map them in CIPP's GDAP role mappings first (see cipp_list_gdap_roles), or pass GroupId explicitly. Refusing to create an invite whose roles would be assigned to no group.`
      );
    }

    const body: Record<string, unknown> = { Action: 'Create', roleMappings: enriched };
    if (reference !== undefined && reference !== '') body.Reference = reference;

    const submission = await this.request<{
      Message?: unknown;
      Invite?: { RowKey?: unknown; InviteUrl?: unknown; OnboardingUrl?: unknown } | null;
    }>('POST', 'ExecGDAPInvite', undefined, body);

    const invite = submission?.Invite ?? undefined;
    const str = (v: unknown): string | null => (typeof v === 'string' && v !== '' ? v : null);
    // CIPP returns admin.microsoft.com links. That host redirects and drops the
    // #fragment, so the page says "The GDAP invitation was not found" (proven
    // 2026-07-28). admin.cloud.microsoft with the same path works.
    const rawInviteUrl = str(invite?.InviteUrl);
    const inviteUrl = rawInviteUrl === null
      ? null
      : rawInviteUrl.replace(/^https:\/\/admin\.microsoft\.com\//i, 'https://admin.cloud.microsoft/');
    const onboardingUrl = str(invite?.OnboardingUrl);
    const relationshipId = str(invite?.RowKey);
    const cippMessage = str(submission?.Message);
    const verified = inviteUrl !== null && relationshipId !== null;

    const recheck = `CIPP did not return an invite URL for ExecGDAPInvite${cippMessage ? ` (CIPP said: "${cippMessage}")` : ''}. Check cipp_list_gdap_invites and the CIPP logs before telling anyone an invite exists.`;
    this.logger.info('ExecGDAPInvite completed', { verified, relationshipId });

    return {
      status: verified ? 'verified' : 'unverified',
      verified,
      verifiedBy: 'ExecGDAPInvite result (relationship locked for approval, InviteUrl returned)',
      recheck: verified ? null : { instruction: recheck },
      message: verified
        ? `GDAP invite created (relationship ${relationshipId}). Approve it from inside the customer tenant: ` +
          'private window, https://admin.cloud.microsoft, sign in as a Global Admin of THAT tenant, ' +
          'Settings > Partner relationships, approve the pending request (the inviteUrl is the fallback). ' +
          'Then run the CIPP onboarding (onboardingUrl) so our security groups are assigned; until then ' +
          'the relationship grants nobody access.'
        : `${recheck} Do NOT report success until confirmed.`,
      inviteUrl,
      onboardingUrl,
      relationshipId,
      roleMappings: enriched,
      submission,
    };
  }

  // -------------------------------------------------------------------------
  // Scheduler
  // -------------------------------------------------------------------------

  /**
   * List scheduled items (recurring jobs) managed by CIPP.
   * Calls the `ListScheduledItems` Azure Function.
   *
   * @param params - Optional filter / paging parameters passed as the POST body.
   */
  async listScheduledItems<T = unknown>(params?: Record<string, unknown>): Promise<T> {
    return this.request<T>('POST', 'ListScheduledItems', undefined, params ?? {});
  }

  /**
   * Add a new scheduled item (recurring job) to CIPP.
   * Calls the `AddScheduledItem` Azure Function.
   *
   * @param itemData - Scheduled item properties (name, recurrence, taskInfo, etc.).
   */
  async addScheduledItem<T = unknown>(itemData: Record<string, unknown>): Promise<T> {
    // Add-CIPPScheduledTask reads $task.Name (not taskName) and casts
    // $task.ScheduledTime with [int64], so an ISO 8601 string throws and
    // Invoke-AddScheduledItem has no try/catch -> unhandled 500. It also RETURNS
    // error strings rather than throwing (unknown command, unauthorised module,
    // blocked command, duplicate name, table-write failure) while the entrypoint
    // hardcodes StatusCode = OK — same swallow-and-report-200 pattern as EditUser.
    const { taskName, scheduledTime, ...rest } = itemData;

    let epoch: number | undefined;
    if (scheduledTime !== undefined && scheduledTime !== null && scheduledTime !== '') {
      const raw = String(scheduledTime).trim();
      if (/^\d+$/.test(raw)) {
        epoch = Number(raw);
      } else {
        const parsed = Date.parse(raw);
        if (Number.isNaN(parsed)) {
          throw new McpError(
            ErrorCode.InvalidParams,
            `scheduledTime must be an ISO 8601 datetime or a Unix epoch in seconds (got "${raw}").`
          );
        }
        epoch = Math.floor(parsed / 1000);
      }
    }

    const body: Record<string, unknown> = { ...rest };
    if (taskName !== undefined) body.Name = taskName;
    if (epoch !== undefined) body.ScheduledTime = epoch;

    const response = await this.request<{ Results?: unknown }>(
      'POST',
      'AddScheduledItem',
      undefined,
      body
    );

    const results = (Array.isArray(response?.Results) ? response.Results : [response?.Results])
      .filter((r) => r !== undefined && r !== null)
      .map((r) => (typeof r === 'string' ? r : JSON.stringify(r)));
    const failures = results.filter((r) =>
      /^Error -|fail|error|could not|not permitted|already exists/i.test(r)
    );

    return {
      status: failures.length > 0 ? 'failed' : 'scheduled',
      name: taskName,
      results,
      failures,
      message:
        failures.length > 0
          ? `CIPP returned HTTP 200 but reported failures scheduling this task. Do NOT report success to the caller: ${failures.join(' | ')}`
          : `Scheduled task ${String(taskName ?? '(unnamed)')} created.`,
    } as T;
  }

  // -------------------------------------------------------------------------
  // Applications
  // -------------------------------------------------------------------------

  /**
   * List enterprise applications (service principals) in a tenant.
   * Calls the `ListGraphRequest` Azure Function with the `/servicePrincipals` Graph endpoint.
   *
   * Used to discover third-party SaaS apps customers have integrated via OAuth
   * (Slack, Salesforce, Zoom, etc.) — the foundation of the data-driven catalog
   * audit that ranks customer SaaS apps by tenant-frequency.
   *
   * @param tenantFilter - Tenant domain or identifier, or 'allTenants' for cross-tenant fan-out.
   * @param params - Optional filter parameters.
   * @param params.includeBuiltIn - When true, includes Microsoft-built-in service principals
   *   (owner org f8cdef31-a31e-4b4a-93e4-5f571e91255a). Defaults to false (third-party only).
   *
   * @remarks
   * For `tenantFilter='allTenants'`, CIPP's `ListGraphRequest` backend handles the fan-out
   * across all managed tenants server-side and represents per-tenant errors (e.g. 403 from a
   * tenant that hasn't granted GDAP delegated admin) as inline error rows in the response —
   * one opt-out does NOT fail the whole call.
   */
  async listEnterpriseApps<T = unknown>(
    tenantFilter: string,
    params?: { includeBuiltIn?: boolean }
  ): Promise<T> {
    const MICROSOFT_OWNER_ORG_ID = 'f8cdef31-a31e-4b4a-93e4-5f571e91255a';
    const query: Record<string, unknown> = {
      tenantFilter,
      Endpoint: '/servicePrincipals',
      $select:
        'appId,displayName,publisherName,appOwnerOrganizationId,signInAudience,tags,createdDateTime',
    };
    // Graph's /servicePrincipals rejects the `ne` operator unless the request is
    // an advanced query ($count=true + ConsistencyLevel: eventual), which CIPP's
    // ListGraphRequest passthrough doesn't set -> HTTP 400 ("Filter operator
    // 'NotEqualsMatch' is not supported"). Fetch unfiltered, exclude Microsoft
    // built-ins client-side.
    const response = await this.request<{
      Results?: Array<{ appOwnerOrganizationId?: string }>;
    }>('GET', 'ListGraphRequest', query);

    if (!params?.includeBuiltIn && response && Array.isArray(response.Results)) {
      response.Results = response.Results.filter(
        (sp) => sp?.appOwnerOrganizationId !== MICROSOFT_OWNER_ORG_ID
      );
    }
    return response as T;
  }
  // -------------------------------------------------------------------------
  // Exchange write depth + BEC containment (CIPP-API 10.6.0)
  // Added to close CIPP Daily Ops Manual coverage gaps — see
  // pdlaskbis/cyberdrain_cipp issue #1. Endpoint names verified against the
  // KelvinTegelaar/CIPP-API v10.6.0 tag.
  // -------------------------------------------------------------------------

  /**
   * List inbox rules configured on a mailbox.
   * Calls the \`ListMailboxRules\` Azure Function. CIPP populates a per-tenant
   * cache asynchronously: the first call for a cold tenant returns a Metadata
   * queue message ("check back in a minute") rather than rows — call again
   * shortly after. Manual Task 5/6.
   */
  async listMailboxRules<T = unknown>(tenantFilter: string): Promise<T> {
    return this.getWithQueueResolution<T>('ListMailboxRules', { tenantFilter });
  }

  /**
   * Remove a single inbox rule from a mailbox.
   * Calls the \`ExecRemoveMailboxRule\` Azure Function. \`ruleId\` is the
   * mailbox-qualified rule identifier from listMailboxRules; CIPP derives the
   * mailbox object id from it. Manual Task 5/6 (BEC persistence removal).
   */
  async removeMailboxRule<T = unknown>(
    tenantFilter: string,
    userPrincipalName: string,
    ruleId: string,
    ruleName?: string
  ): Promise<T> {
    const body: Record<string, unknown> = {
      TenantFilter: tenantFilter,
      userPrincipalName,
      ruleId,
    };
    if (ruleName !== undefined) body.ruleName = ruleName;
    return this.request<T>('POST', 'ExecRemoveMailboxRule', undefined, body);
  }

  /**
   * Run CIPP's bundled BEC remediation sequence against a compromised account.
   * Calls the \`ExecBECRemediate\` Azure Function, which performs, in order:
   * reset password, disable account, revoke sessions, remove MFA methods,
   * disable inbox rules, and disable OneDrive sharing — returning a per-step
   * result list. \`userId\` is the Azure AD object id; \`username\` is the UPN.
   * Manual Task 6 (full containment in one auditable call).
   */
  async becRemediate<T = unknown>(
    tenantFilter: string,
    userId: string,
    username: string
  ): Promise<T> {
    return this.request<T>('POST', 'ExecBECRemediate', undefined, {
      tenantFilter,
      userid: userId,
      username,
    });
  }

  /**
   * Add or remove mailbox delegation (FullAccess, SendAs, SendOnBehalf).
   * Calls the \`ExecEditMailboxPermissions\` Azure Function. Each permission
   * change is expressed as a bucket whose \`value\` is an array of delegate
   * UPNs. \`userId\` is the target mailbox UPN. Manual Task 9.
   */
  async editMailboxPermissions<T = unknown>(
    tenantFilter: string,
    userId: string,
    buckets: Record<string, string[]>
  ): Promise<T> {
    const body: Record<string, unknown> = {
      tenantFilter,
      userID: userId,
    };
    for (const [bucket, users] of Object.entries(buckets)) {
      if (users && users.length > 0) {
        body[bucket] = { value: users };
      }
    }

    // Each bucket maps to the permission keyword + direction we must confirm.
    // Readback shape verified LIVE 2026-07-26 against askbis.com: CIPP's
    // ListmailboxPermissions returns { User, Permissions } where User is the
    // delegate UPN (exact) and Permissions is a STRING ('FullAccess,
    // ReadPermission') from Get-MailboxPermission or an ARRAY (['SendAs']) from
    // Get-RecipientPermission. NT AUTHORITY\SELF rows are the mailbox's own
    // defaults and are ignored. Grants propagate with a lag, so the readback polls.
    const BUCKET_META: Record<string, { op: 'add' | 'remove'; kw: string }> = {
      AddFullAccess: { op: 'add', kw: 'fullaccess' },
      RemoveFullAccess: { op: 'remove', kw: 'fullaccess' },
      AddSendAs: { op: 'add', kw: 'sendas' },
      RemoveSendAs: { op: 'remove', kw: 'sendas' },
      AddSendOnBehalf: { op: 'add', kw: 'sendonbehalf' },
      RemoveSendOnBehalf: { op: 'remove', kw: 'sendonbehalf' },
    };
    const checks: Array<{ user: string; op: 'add' | 'remove'; kw: string }> = [];
    for (const [bucket, users] of Object.entries(buckets)) {
      const meta = BUCKET_META[bucket];
      if (!meta || !users) continue;
      for (const u of users) checks.push({ user: u.toLowerCase(), op: meta.op, kw: meta.kw });
    }

    const permText = (p: unknown): string =>
      (Array.isArray(p) ? p.join(', ') : String(p ?? '')).toLowerCase();

    return (await this.verifyWrite({
      run: () => this.request('POST', 'ExecEditMailboxPermissions', undefined, body),
      verifiedBy: 'mailboxPermissions',
      readback: async () => {
        if (checks.length === 0) return false; // no recognised buckets — cannot assert
        const rows = await this.listMailboxPermissions<
          Array<{ User?: unknown; Permissions?: unknown }>
        >(tenantFilter, userId);
        const grants = (Array.isArray(rows) ? rows : [])
          .filter((r) => typeof r.User === 'string' && !/^NT AUTHORITY\\/i.test(r.User))
          .map((r) => ({
            user: (r.User as string).toLowerCase(),
            perms: permText(r.Permissions),
          }));
        return checks.every((c) => {
          const present = grants.some((g) => g.user === c.user && g.perms.includes(c.kw));
          return c.op === 'add' ? present : !present;
        });
      },
      // The readback (ListmailboxPermissions = Get-Mailbox + Get-MailboxPermission
      // + Get-RecipientPermission) is a slow chained-EXO call, and a *grant*
      // propagates with a lag. A 60s inline poll outlived the MCP gateway
      // tool-call deadline and timed out instead of returning an envelope
      // (observed live 2026-07-27: a remove verifies fast; an add can outlast the
      // window). Keep the poll budget short so the tool always RETURNS — an add
      // whose grant hasn't landed yet comes back verified:false + recheck (the
      // write is already submitted), which is honest, not a hang. Tune down
      // further if a gateway timeout ever recurs here.
      timeoutMs: 20_000,
      intervalMs: 6_000,
      successMessage: `Mailbox permission change on ${userId} in ${tenantFilter} confirmed via readback.`,
      recheckMessage: `CIPP accepted ExecEditMailboxPermissions for ${userId}, but the change was not confirmed on the mailbox within the verification window (Exchange permission changes can lag). Re-check with cipp_list_mailbox_permissions before confirming.`,
    })) as T;
  }

  /**
   * Convert a mailbox between Regular, Shared, and Room types.
   * Calls the \`ExecConvertMailbox\` Azure Function. \`id\` is the mailbox UPN
   * or object id. Manual Task 9 (shared-mailbox conversion).
   */
  async convertMailbox<T = unknown>(
    tenantFilter: string,
    id: string,
    mailboxType: string
  ): Promise<T> {
    // Target recipientTypeDetails per requested type. Verified against
    // KelvinTegelaar/CIPP-API tag 10.7.0, Invoke-ListMailboxes.ps1: the read
    // returns `recipientTypeDetails` (Get-Mailbox RecipientTypeDetails) and
    // accepts an `Identity` filter, so the readback is scoped to one mailbox
    // rather than pulling the whole tenant.
    const TARGET: Record<string, string> = {
      shared: 'sharedmailbox',
      room: 'roommailbox',
      regular: 'usermailbox',
    };
    const want = TARGET[String(mailboxType).toLowerCase()];

    return (await this.verifyWrite({
      run: () =>
        this.request('POST', 'ExecConvertMailbox', undefined, {
          tenantFilter,
          ID: id,
          MailboxType: mailboxType,
        }),
      verifiedBy: 'recipientTypeDetails',
      readback: async () => {
        if (!want) return false; // unknown target type — cannot assert, stay honest
        const rows = await this.request<Array<{ recipientTypeDetails?: unknown }>>(
          'GET',
          'ListMailboxes',
          { tenantFilter, Identity: id }
        );
        const row = (Array.isArray(rows) ? rows : [])[0];
        const rtd =
          typeof row?.recipientTypeDetails === 'string'
            ? row.recipientTypeDetails.toLowerCase()
            : '';
        return rtd === want;
      },
      // CIPP's mailbox cache lags ~1 refresh after a convert (observed live
      // 2026-07-25), so give the readback a longer budget than a directory write.
      timeoutMs: 60_000,
      successMessage: `Mailbox ${id} confirmed as ${mailboxType} in ${tenantFilter} (recipientTypeDetails=${want}).`,
      recheckMessage: `CIPP accepted ExecConvertMailbox for ${id} -> ${mailboxType}, but recipientTypeDetails was not observed as ${want ?? mailboxType} within the verification window (its mailbox cache can lag a refresh). Re-check with cipp_list_mailboxes before confirming.`,
    })) as T;
  }

  /**
   * Add or remove members of a group.
   * Calls the \`EditGroup\` Azure Function. Members are passed as UPNs.
   *
   * Payload shape matters here. CIPP's EditGroup reads each member as
   * \`{ value, addedFields: { userPrincipalName } }\` (the shape its own
   * frontend sends). For a UPN we therefore leave \`value\` empty and put the
   * UPN in \`addedFields.userPrincipalName\`:
   *   - Add path: when \`value\` is empty CIPP does a Graph lookup of the UPN to
   *     get the directory object id before binding it — so a UPN resolves
   *     correctly server-side (no client-side id lookup needed).
   *   - Remove path (security / M365 groups): CIPP builds
   *     \`groups/{id}/members/{value}/$ref\`, which requires the object id. A
   *     bare UPN in \`value\` would 404, so this method resolves each removal
   *     UPN to its object id via ListUsers first. (Distribution / mail-enabled
   *     security groups accept the UPN directly, but resolving is harmless.)
   *
   * Works for security, M365, distribution, and mail-enabled security groups.
   * Manual Task 10.
   */
  async editGroupMembers<T = unknown>(
    tenantFilter: string,
    groupId: string,
    groupType: string,
    addMembers?: string[],
    removeMembers?: string[]
  ): Promise<T> {
    const body: Record<string, unknown> = {
      tenantFilter,
      groupId,
      groupType,
    };
    if (addMembers && addMembers.length > 0) {
      // value empty → CIPP resolves the UPN to an object id server-side.
      body.AddMember = addMembers.map((u) => ({
        value: '',
        addedFields: { userPrincipalName: u },
      }));
    }
    if (removeMembers && removeMembers.length > 0) {
      body.RemoveMember = await Promise.all(
        removeMembers.map(async (u) => ({
          value: await this.resolveUserObjectId(tenantFilter, u),
          addedFields: { userPrincipalName: u },
        }))
      );
    }

    const adds = (addMembers ?? []).filter((u) => u && u.trim() !== '');
    const removes = (removeMembers ?? []).filter((u) => u && u.trim() !== '');
    const wantId = groupId.toLowerCase();

    // Confirm membership from the MEMBER's side. Verified against
    // KelvinTegelaar/CIPP-API tag 10.7.0, Invoke-ListUserGroups.ps1: it lists a
    // user's group memberships and returns each group's object `id`, so we check
    // whether the member now is (add) / is not (remove) in this group.
    const memberInGroup = async (member: string): Promise<boolean> => {
      const groups = await this.listUserGroups<Array<{ id?: unknown }>>(tenantFilter, member);
      return (Array.isArray(groups) ? groups : []).some(
        (g) => typeof g?.id === 'string' && g.id.toLowerCase() === wantId
      );
    };

    return (await this.verifyWrite({
      run: () => this.request('POST', 'EditGroup', undefined, body),
      verifiedBy: 'groupMembership',
      readback: async () => {
        if (adds.length === 0 && removes.length === 0) return false; // nothing to confirm
        const results = await Promise.all([
          ...adds.map((m) => memberInGroup(m).then((has) => has === true)),
          ...removes.map((m) => memberInGroup(m).then((has) => has === false)),
        ]);
        return results.every(Boolean);
      },
      // Directory membership changes propagate with a short lag.
      timeoutMs: 45_000,
      successMessage: `Group membership change on ${groupId} in ${tenantFilter} confirmed (${adds.length} add, ${removes.length} remove).`,
      recheckMessage: `CIPP accepted EditGroup for ${groupId}, but the membership change was not confirmed within the verification window (directory changes can lag). Re-check with cipp_list_user_groups before confirming.`,
    })) as T;
  }

  // -------------------------------------------------------------------------
  // Mail flow (read-only audit) — CIPP-API Email-Exchange/Transport
  // Endpoint names + response shapes verified against KelvinTegelaar/CIPP-API
  // (Invoke-ListTransportRules.ps1 / Invoke-ListExchangeConnectors.ps1).
  // -------------------------------------------------------------------------

  /**
   * List Exchange Online mail flow (transport) rules for a tenant, or fetch a
   * single rule when `id` is supplied. Calls the `ListTransportRules` Azure
   * Function. Read-only.
   *
   * Response shape mirrors mailbox rules: `{ Results, Metadata }`. Single-tenant
   * calls and single-`id` lookups resolve synchronously (no queue metadata). The
   * `tenantFilter='AllTenants'` path builds a per-tenant cache asynchronously — a
   * cold call returns `Metadata.QueueMessage`/`QueueId` with empty `Results`, so
   * it goes through the same {@link getWithQueueResolution} poll as
   * listMailboxRules instead of reporting a false "no rules".
   */
  async listTransportRules<T = unknown>(tenantFilter: string, id?: string): Promise<T> {
    return this.getWithQueueResolution<T>('ListTransportRules', {
      tenantFilter,
      ...(id !== undefined ? { id } : {}),
    });
  }

  /**
   * List Exchange Online mail flow connectors (inbound + outbound) for a tenant.
   * Calls the `ListExchangeConnectors` Azure Function. Read-only.
   *
   * NOTE: unlike almost every other CIPP list endpoint, Invoke-ListExchangeConnectors
   * returns a BARE ARRAY as its body (`Body = @($Results)`), NOT a `{ Results }`
   * envelope — each element carries a `cippconnectortype` of 'inbound'/'outbound'.
   * So this is a plain GET and the array is returned as-is; do NOT route it through
   * getWithQueueResolution (this endpoint has no Metadata/queue path).
   */
  async listExchangeConnectors<T = unknown>(tenantFilter: string): Promise<T> {
    return this.request<T>('GET', 'ListExchangeConnectors', { tenantFilter });
  }

  /**
   * Classify a CIPP BEC result into an alert severity.
   *
   * Written against the real Results shape observed on a live run. Every bucket
   * is populated on every run — failed logons against Azure Resource Manager
   * from scattered IPs are password-spray background radiation present in any
   * tenant. Alerting on PRESENCE therefore fires critical forever, which is
   * alert fatigue and fails the same way as no alerting at all.
   *
   * So this keys on the shapes that actually indicate compromise:
   *   - inbox rules that forward, redirect, or silently delete
   *   - mailbox delegation grants, excluding Exchange's own NT SERVICE entries
   *   - newly consented OAuth applications (token-based persistence)
   *   - SUCCESSFUL logons from unrecognised IPs — never the failed ones
   *
   * No baseline is assumed. Without `baseline` the app and IP checks report as
   * warnings for human triage rather than pretending to know what is normal for
   * this tenant. Supply knownAppIds / knownIPs to suppress the known-good.
   */
  private assessBecFindings(
    findings: Record<string, unknown>,
    baseline?: { knownAppIds?: string[]; knownIPs?: string[] }
  ): {
    severity: 'critical' | 'warning' | 'info';
    reasons: string[];
    counts: Record<string, number>;
  } {
    const arr = (key: string): Array<Record<string, unknown>> => {
      const v = findings?.[key];
      return Array.isArray(v) ? (v as Array<Record<string, unknown>>) : [];
    };

    const knownApps = new Set((baseline?.knownAppIds ?? []).map((s) => s.toLowerCase()));
    const knownIPs = new Set(baseline?.knownIPs ?? []);

    const reasons: string[] = [];
    let critical = false;
    let warning = false;

    const nonEmpty = (v: unknown): boolean => {
      if (v === null || v === undefined) return false;
      if (typeof v === 'string') return v.trim().length > 0;
      if (Array.isArray(v)) return v.length > 0;
      if (typeof v === 'object') return Object.keys(v as object).length > 0;
      return true;
    };

    // Inbox rules that forward, redirect, or silently delete.
    const rules = arr('NewRules');
    for (const r of rules) {
      const acts: string[] = [];
      if (nonEmpty(r.ForwardTo)) acts.push('forwards');
      if (nonEmpty(r.RedirectTo)) acts.push('redirects');
      if (nonEmpty(r.ForwardAsAttachmentTo)) acts.push('forwards as attachment');
      if (r.DeleteMessage === true) acts.push('deletes');
      if (r.PermanentDelete === true) acts.push('permanently deletes');
      if (acts.length > 0) {
        critical = true;
        reasons.push(
          `Inbox rule "${String(r.Name ?? '(unnamed)')}" ${acts.join(' + ')} mail` +
            (r.Enabled === false ? ' (currently disabled)' : '')
        );
      }
    }

    // Mailbox delegation grants. Exchange grants DiscoverySearchMailbox to its
    // own service principal on every tenant; that is not a finding.
    for (const p of arr('MailboxPermissionChanges')) {
      const perms = String(p.Permissions ?? '');
      const who = String(p.UserKey ?? '');
      const obj = String(p.ObjectId ?? '');
      const isService = /^NT SERVICE\\/i.test(who);
      const isHousekeeping = isService && /DiscoverySearchMailbox/i.test(obj);
      if (!isHousekeeping && /\b(FullAccess|SendAs|SendOnBehalf)\b/i.test(perms)) {
        // Restored: Copilot Autofix dropped this line in #11, which left a
        // delegation grant pushing a reason without ever raising severity —
        // and severity `info` emits no alert at all. Silent pass on the most
        // direct BEC persistence move. Guarded by the bec-threshold suite.
        critical = true;
        reasons.push(
          `${String(p.Operation ?? 'permission change')}: ${who} granted ${perms} on ${String(p.ObjectId ?? '?')}`
        );
      }
    }

    // Newly registered OAuth applications.
    for (const a of arr('AddedApps')) {
      const appId = String(a.appId ?? '').toLowerCase();
      if (appId && knownApps.has(appId)) continue;
      // Case-based CIPP matches new apps against a known-malicious feed.
      if (a.MaliciousMatch !== null && a.MaliciousMatch !== undefined && a.MaliciousMatch !== false) {
        critical = true;
        reasons.push(`New application "${String(a.displayName ?? a.appDisplayName ?? appId)}" matches CIPP's malicious-app feed`);
        continue;
      }
      warning = true;
      reasons.push(
        `New application "${String(a.displayName ?? a.appDisplayName ?? appId)}" registered ${String(a.createdDateTime ?? '')}`.trim()
      );
    }

    // SUCCESSFUL logons from unrecognised IPs. Failed logons are spray noise
    // and are deliberately ignored. Case-based CIPP returns SuspectUserSignIns
    // with its own per-IP verdict (Safe, LikelyUser, Service, Unknown,
    // Suspicious, LikelyAttacker, Compromised); the old cachebec shape was
    // SuspectUserMailboxLogons with no verdict.
    const signIns = [...arr('SuspectUserSignIns'), ...arr('SuspectUserMailboxLogons')];
    const successIPs = new Set<string>();
    const attackerIPs = new Set<string>();
    const suspiciousIPs = new Set<string>();
    for (const l of signIns) {
      if (String(l.Status ?? '') !== 'Success') continue;
      const ip = String(l.IPAddress ?? '');
      if (!ip || knownIPs.has(ip)) continue;
      const verdict = l.IPVerdict === undefined || l.IPVerdict === null ? null : String(l.IPVerdict);
      if (verdict === null) {
        successIPs.add(ip);
      } else if (/^(Compromised|LikelyAttacker)$/i.test(verdict)) {
        attackerIPs.add(ip);
      } else if (/^Suspicious$/i.test(verdict) || l.ForeignLocation === true) {
        suspiciousIPs.add(ip);
      }
    }
    if (attackerIPs.size > 0) {
      critical = true;
      reasons.push(
        `Successful sign-ins from ${attackerIPs.size} IP(s) CIPP rates as attacker: ${[...attackerIPs].join(', ')}`
      );
    }
    if (suspiciousIPs.size > 0) {
      warning = true;
      reasons.push(
        `Successful sign-ins from ${suspiciousIPs.size} suspicious or foreign IP(s): ${[...suspiciousIPs].join(', ')}`
      );
    }
    if (successIPs.size > 0) {
      warning = true;
      reasons.push(
        `Successful sign-ins from ${successIPs.size} unrecognised IP(s): ${[...successIPs].join(', ')}`
      );
    }

    // CIPP's own server-side score. High is CIPP saying compromise; Medium is
    // CIPP saying review. Low never lowers what the checks above found.
    const score = findings?.Score as
      | { Value?: unknown; Level?: unknown; Breakdown?: Array<Record<string, unknown>> }
      | undefined;
    if (score && typeof score === 'object' && score.Level !== undefined) {
      const level = String(score.Level);
      const applied = (Array.isArray(score.Breakdown) ? score.Breakdown : [])
        .filter((b) => b.Applied === true)
        .map((b) => `${String(b.Signal ?? '?')} (${String(b.Count ?? '')})`);
      if (/^high$/i.test(level)) critical = true;
      else if (/^medium$/i.test(level)) warning = true;
      if (!/^low$/i.test(level)) {
        reasons.push(
          `CIPP threat level ${level} (score ${String(score.Value)})` +
            (applied.length > 0 ? `: ${applied.join(', ')}` : '')
        );
      }
    }

    const counts: Record<string, number> = {
      newRules: rules.length,
      addedApps: arr('AddedApps').length,
      permissionChanges: arr('MailboxPermissionChanges').length,
      newUsers: arr('NewUsers').length,
      changedPasswords: arr('ChangedPasswords').length,
      logonRecords: signIns.length,
    };

    return {
      severity: critical ? 'critical' : warning ? 'warning' : 'info',
      reasons,
      counts,
    };
  }

  /**
   * Resolve a user to the identity fields CIPP's Set-CIPPUser actually consumes.
   * Accepts an object id (GUID) or a UPN.
   *
   * This is mandatory, not a convenience. Set-CIPPUser rebuilds the UPN as
   * "<username>@<Domain>" and PATCHes it back to Graph on every edit. Sending a
   * wrong or partial identity does not fail safe - it renames the account.
   *
   * Uses ListUsers' UserID / graphFilter params (the only two Invoke-ListUsers
   * actually reads) so this costs one narrow lookup, not a tenant dump.
   */
  /**
   * Verify a SYNCHRONOUS CIPP operation from its own result, for the cases where
   * an independent readback isn't available or isn't worth a slow poll.
   *
   * This is honest ONLY for synchronous operations — ones where CIPP runs the
   * Graph/EXO call inline and returns after it completes, and returns HTTP 500
   * (which {@link request} throws on) if it fails. For those, reaching this code
   * already means a 2xx, i.e. the operation completed in Microsoft. We still scan
   * `Results` for failure language, because some CIPP inner functions swallow
   * errors and report them as a success-status string (the Set-CIPPUser trap).
   *
   * Do NOT use this for ASYNC endpoints that return 200 on job ACCEPTANCE
   * (AddUser, ExecOffboardUser, …) — those need a readback via {@link verifyWrite}.
   */
  private resultEnvelope(
    submission: unknown,
    opts: { verifiedBy: string; successMessage: string; recheckMessage: string }
  ): VerifiedWriteEnvelope {
    const raw = (submission as { Results?: unknown } | undefined)?.Results;
    const results = (Array.isArray(raw) ? raw : [raw])
      .filter((r) => r !== undefined && r !== null)
      .map((r) => (typeof r === 'string' ? r : JSON.stringify(r)));
    const failed = results.some((r) =>
      /\b(fail(ed)?|error|could ?not|couldn'?t|unable|not found|denied|forbidden|exception|invalid)\b/i.test(
        r
      )
    );
    // 2xx already reached here (request throws on non-2xx); treat a non-failing
    // result as the completed operation. Empty Results is inconclusive → recheck.
    const verified = !failed && results.length > 0;
    return {
      status: verified ? 'verified' : 'unverified',
      verified,
      verifiedBy: opts.verifiedBy,
      recheck: verified ? null : { instruction: opts.recheckMessage },
      message: verified
        ? opts.successMessage
        : `${opts.recheckMessage} Do NOT report success until confirmed.`,
      submission,
    };
  }

  /**
   * Run a mutating CIPP call, then poll a Microsoft-side readback until it
   * confirms the change landed — returning the {@link VerifiedWriteEnvelope}.
   *
   * The point of this helper is honesty under a specific CIPP behaviour: many
   * Exec* endpoints return HTTP 200 the moment the job is ACCEPTED, not when it
   * completes (some take 2-3 minutes). A bare ack is therefore not proof. This
   * wrapper never reports success on the ack alone:
   *   - `readback` returns true once the change is observable in Microsoft.
   *   - a readback that throws is treated as "not yet confirmed" (a failed READ
   *     is not a failed WRITE), so we keep polling and, at the deadline, return
   *     verified:false with a recheck instruction rather than a false success.
   *
   * @param run             executes the write; its result is returned as `submission`.
   * @param verifiedBy      the field/read that proves the change (goes in the envelope).
   * @param readback        returns true once Microsoft reflects the change.
   * @param successMessage  message when verified.
   * @param recheckMessage  how to confirm manually when unverified.
   * @param timeoutMs        total polling budget (default 30s). Kept short so it
   *                         never outlives an MCP gateway tool-call deadline.
   * @param intervalMs       delay between polls (default 5s).
   */
  private async verifyWrite(opts: {
    run: () => Promise<unknown>;
    verifiedBy: string;
    readback: () => Promise<boolean>;
    successMessage: string;
    recheckMessage: string;
    timeoutMs?: number;
    intervalMs?: number;
  }): Promise<VerifiedWriteEnvelope> {
    const submission = await opts.run();
    const timeoutMs = opts.timeoutMs ?? 30_000;
    const intervalMs = opts.intervalMs ?? 5_000;

    const deadline = Date.now() + timeoutMs;
    let verified = false;
    // Always attempt at least one readback, then poll until the deadline.
    for (;;) {
      try {
        verified = await opts.readback();
      } catch {
        // A failed READ is not a failed WRITE. Stay unverified and keep polling.
        verified = false;
      }
      if (verified || Date.now() >= deadline) break;
      await new Promise((resolve) => setTimeout(resolve, intervalMs));
    }

    return {
      status: verified ? 'verified' : 'unverified',
      verified,
      verifiedBy: opts.verifiedBy,
      recheck: verified ? null : { instruction: opts.recheckMessage },
      message: verified
        ? opts.successMessage
        : `${opts.recheckMessage} Do NOT report success until confirmed.`,
      submission,
    };
  }

  /**
   * Read a single user back by object id via `ListUsers` with `UserID`. This
   * path — and ONLY this path — makes CIPP apply its explicit `$select`, which
   * returns `accountEnabled` and `lastPasswordChangeDateTime` (a UPN/graphFilter
   * query returns Graph's default property set, which omits both). Verified
   * against KelvinTegelaar/CIPP-API tag 10.7.0, Invoke-ListUsers.ps1.
   */
  private async readUserById<T = Record<string, unknown>>(
    tenantFilter: string,
    id: string
  ): Promise<T | undefined> {
    const rows = await this.request<Array<Record<string, unknown>>>('GET', 'ListUsers', {
      tenantFilter,
      UserID: id,
    });
    const list = Array.isArray(rows) ? rows : [];
    return (list[0] as T) ?? undefined;
  }

  private async resolveUserIdentity(
    tenantFilter: string,
    upnOrId: string
  ): Promise<{ id: string; userPrincipalName: string; username: string; domain: string }> {
    const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
    const byId = GUID_RE.test(upnOrId);

    const rows = await this.request<Array<Record<string, unknown>>>('GET', 'ListUsers', {
      tenantFilter,
      ...(byId
        ? { UserID: upnOrId }
        : { graphFilter: `userPrincipalName eq '${upnOrId.replace(/'/g, "''")}'` }),
    });

    const list = Array.isArray(rows) ? rows : [];
    const match = byId
      ? list[0]
      : list.find(
          (u) =>
            typeof u.userPrincipalName === 'string' &&
            u.userPrincipalName.toLowerCase() === upnOrId.toLowerCase()
        );

    const upn = typeof match?.userPrincipalName === 'string' ? match.userPrincipalName : undefined;
    const id = typeof match?.id === 'string' ? match.id : undefined;

    if (!upn || !id || !upn.includes('@')) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `Could not resolve user "${upnOrId}" to a current UPN in tenant ${tenantFilter}. Refusing to edit: CIPP rebuilds and re-writes userPrincipalName on every EditUser call, so editing without the account's current UPN would rename it.`
      );
    }

    const at = upn.lastIndexOf('@');
    return { id, userPrincipalName: upn, username: upn.slice(0, at), domain: upn.slice(at + 1) };
  }

  /**
   * Resolve a user's Azure AD object id from a UPN via \`ListUsers\`. If the
   * input already looks like a GUID it is returned unchanged, so callers may
   * pass either a UPN or an object id. Throws {@link McpError} when the UPN
   * cannot be found, rather than silently returning an unusable value.
   */
  private async resolveUserObjectId(tenantFilter: string, upnOrId: string): Promise<string> {
    const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
    if (GUID_RE.test(upnOrId)) {
      return upnOrId;
    }
    const users = await this.listUsers<Array<{ id?: string; userPrincipalName?: string }>>(
      tenantFilter,
      { searchField: 'userPrincipalName', searchValue: upnOrId }
    );
    const match = (Array.isArray(users) ? users : []).find(
      (u) => u?.userPrincipalName?.toLowerCase() === upnOrId.toLowerCase()
    );
    if (!match?.id) {
      throw new McpError(
        ErrorCode.InvalidParams,
        `Could not resolve user "${upnOrId}" to an object id in tenant ${tenantFilter}.`
      );
    }
    return match.id;
  }
}


/**
 * Minimal RFC-4180 CSV parser (quoted fields, doubled quotes, CRLF). The Graph
 * usage reports are plain CSV; no dependency needed for that.
 */
export function parseCsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (quoted) {
      if (c === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else quoted = false;
      } else field += c;
    } else if (c === '"') quoted = true;
    else if (c === ',') {
      row.push(field);
      field = '';
    } else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else field += c;
  }
  if (field !== '' || row.length) {
    row.push(field);
    rows.push(row);
  }
  // Strip a UTF-8 BOM from the first header cell.
  if (rows[0]?.[0]) rows[0][0] = rows[0][0].replace(/^\uFEFF/, '');
  return rows;
}

/**
 * Counts instead of rows for a sign-in pull: totals, failures and the top 10
 * values per dimension. Accepts either a bare array or a `{ Results: [] }`
 * envelope. Rows missing a field count under "(none)".
 */
export function summarizeSignIns(payload: unknown): Record<string, unknown> {
  const rows: Record<string, unknown>[] = Array.isArray(payload)
    ? (payload as Record<string, unknown>[])
    : Array.isArray((payload as { Results?: unknown })?.Results)
      ? ((payload as { Results: Record<string, unknown>[] }).Results)
      : [];
  const top = (pick: (r: Record<string, unknown>) => unknown) => {
    const counts = new Map<string, number>();
    for (const r of rows) {
      const v = pick(r);
      const k = v === undefined || v === null || v === '' ? '(none)' : String(v);
      counts.set(k, (counts.get(k) ?? 0) + 1);
    }
    return [...counts.entries()]
      .sort((a, b) => b[1] - a[1])
      .slice(0, 10)
      .map(([value, count]) => ({ value, count }));
  };
  const errorOf = (r: Record<string, unknown>) =>
    (r.status as { errorCode?: unknown } | undefined)?.errorCode ?? r.errorCode;
  // Sort by parsed time, not by string: ISO strings with different fractional
  // precision (…:00Z vs …:00.500Z) do not sort chronologically as text.
  const times = rows
    .map((r) => String(r.createdDateTime ?? ''))
    .filter((t) => t !== '' && !Number.isNaN(Date.parse(t)))
    .sort((a, b) => Date.parse(a) - Date.parse(b));
  return {
    total: rows.length,
    failures: rows.filter((r) => {
      const e = errorOf(r);
      return e !== undefined && e !== null && Number(e) !== 0;
    }).length,
    firstSeen: times[0] ?? null,
    lastSeen: times[times.length - 1] ?? null,
    byApp: top((r) => r.appDisplayName),
    byResource: top((r) => r.resourceDisplayName),
    byIp: top((r) => r.ipAddress),
    byDevice: top((r) => (r.deviceDetail as { displayName?: unknown } | undefined)?.displayName),
    byErrorCode: top(errorOf),
    byUser: top((r) => r.userPrincipalName),
    byHourUtc: top((r) => String(r.createdDateTime ?? '').slice(0, 13)),
  };
}
