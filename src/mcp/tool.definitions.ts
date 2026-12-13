// CIPP MCP Tool Definitions
// Defines every MCP tool the CIPP MCP server exposes, including name,
// description, and JSON Schema for input validation.

// ---------------------------------------------------------------------------
// Interface
// ---------------------------------------------------------------------------

/**
 * A single MCP tool definition as required by the MCP protocol.
 */
export interface McpToolDefinition {
  /** Unique, snake_case identifier for the tool. */
  name: string;
  /** Human-readable description surfaced to MCP clients and LLM tool-selectors. */
  description: string;
  /** JSON Schema (object type) describing the tool's accepted input parameters. */
  inputSchema: {
    type: 'object';
    properties: Record<string, any>;
    required?: string[];
  };
  /** Optional annotations providing hints about the tool's behavior. */
  annotations?: {
    title?: string;
    readOnlyHint?: boolean;
    destructiveHint?: boolean;
    idempotentHint?: boolean;
    openWorldHint?: boolean;
  };
}

// ---------------------------------------------------------------------------
// Shared property snippets (reused across tools)
// ---------------------------------------------------------------------------

const TENANT_FILTER_PROP = {
  type: 'string',
  description:
    "Tenant domain name or ID to scope the operation. Use 'allTenants' to target every managed tenant.",
};

const USER_ID_PROP = {
  type: 'string',
  description:
    "The target user's Azure AD object ID or User Principal Name (UPN, e.g. alice@contoso.com).",
};

// ---------------------------------------------------------------------------
// Tool Definitions
// ---------------------------------------------------------------------------

export const TOOL_DEFINITIONS: McpToolDefinition[] = [
  // -------------------------------------------------------------------------
  // Tenant tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_tenants',
    description: 'List all tenants managed in CIPP',
    inputSchema: {
      type: 'object',
      properties: {
        allTenants: {
          type: 'boolean',
          description:
            'When true, forces retrieval of every managed tenant regardless of any default filter.',
        },
      },
    },
  },
  {
    name: 'cipp_get_tenant_details',
    description: 'Get detailed information about a specific tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: {
          type: 'string',
          description: "Tenant domain name or ID, use 'allTenants' for all",
        },
      },
      required: ['tenantFilter'],
    },
  },

  // -------------------------------------------------------------------------
  // User tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_users',
    description: 'List users in a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        searchField: {
          type: 'string',
          enum: ['displayName', 'userPrincipalName', 'mail'],
          description:
            'The user attribute to search on. Must be provided together with searchValue.',
        },
        searchValue: {
          type: 'string',
          description:
            'Value to match against the chosen searchField. Supports partial string matching.',
        },
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_create_user',
    description:
      '⚠ HIGH-IMPACT. Creates a new user account in the tenant, which grants ' +
      'directory presence and may include initial credentials and license/role ' +
      'eligibility. Reversible by deleting or disabling the user. ' +
      'Confirm with the user before invoking.',
    annotations: {
      title: 'Create user (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        displayName: {
          type: 'string',
          description:
            "The user's full display name as it will appear in the directory (e.g. 'Alice Smith').",
        },
        userPrincipalName: {
          type: 'string',
          description:
            "The user's sign-in address / UPN (e.g. alice@contoso.com). CIPP splits this into username + Domain, so the domain must be a verified tenant domain and the value must be unique within the tenant.",
        },
        password: {
          type: 'string',
          description:
            'Initial password for the account. Should meet the tenant password complexity policy.',
        },
        givenName: {
          type: 'string',
          description: "The user's first (given) name.",
        },
        surname: {
          type: 'string',
          description: "The user's last name (surname).",
        },
        jobTitle: {
          type: 'string',
          description: "The user's job title as it appears in the directory.",
        },
        department: {
          type: 'string',
          description: 'The department the user belongs to.',
        },
        country: {
          type: 'string',
          description:
            "Two-letter ISO 3166-1 alpha-2 country code representing the user's location (e.g. 'US', 'GB').",
        },
      },
      required: ['tenantFilter', 'displayName', 'userPrincipalName', 'password'],
    },
  },
  {
    name: 'cipp_edit_user',
    description:
      "⚠ HIGH-IMPACT. Edits an existing user's properties, which can include " +
      'directory attributes, usage location, and may grant or revoke roles or ' +
      "license eligibility. Each edit resolves and re-writes the account's current UPN, " +
      'so a wrong userId cannot silently rename someone - it throws instead. Reversible by editing again. ' +
      'Confirm with the user before invoking.',
    annotations: {
      title: 'Edit user (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userId: {
          type: 'string',
          description: "The user's Azure AD object ID or UPN to identify the account to modify.",
        },
        displayName: {
          type: 'string',
          description: 'Updated full display name for the user.',
        },
        jobTitle: {
          type: 'string',
          description: 'Updated job title for the user.',
        },
        department: {
          type: 'string',
          description: 'Updated department for the user.',
        },
        usageLocation: {
          type: 'string',
          description:
            "Two-letter ISO 3166-1 alpha-2 country code for license assignment eligibility (e.g. 'US'). Required before assigning most Microsoft 365 licences.",
        },
        licenses: {
          type: 'array',
          items: { type: 'string' },
          description:
            "Microsoft 365 SKU IDs (GUIDs) the user should end up with. Source them from cipp_list_licenses. This REPLACES the current license set: any currently-assigned SKU not in this list is removed. usageLocation must already be set, or be sent in this same call (CIPP writes the profile before touching licenses). Omit to leave licenses untouched.",
        },
        removeLicenses: {
          type: 'boolean',
          description:
            'When true, removes EVERY license currently assigned to the user. Mutually exclusive with `licenses`.',
        },
      },
      required: ['tenantFilter', 'userId'],
    },
  },
  {
    name: 'cipp_disable_user',
    description:
      '⚠ HIGH-IMPACT. Disables a user account, blocking sign-in. Reversible by ' +
      're-enabling the account. Confirm with the user before invoking.',
    annotations: {
      title: 'Disable user (reversible)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userId: USER_ID_PROP,
      },
      required: ['tenantFilter', 'userId'],
    },
  },
  {
    name: 'cipp_delete_user',
    description:
      '⚠ DESTRUCTIVE. Deletes a user (and any mailbox attached, including shared ' +
      'mailboxes). Soft-delete: restorable from Entra Deleted users for 30 days. ' +
      'Confirm with the user before invoking. The account must already be disabled ' +
      '(disable-then-delete) unless force is true. Refuses directory-role holders and ' +
      'protected accounts. Returns the verification envelope: verified is true ONLY ' +
      'once the user reads back as not found.',
    annotations: {
      title: 'Delete user (soft delete, 30-day restore)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: false,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: {
          type: 'string',
          description:
            "Tenant domain name or ID. Single tenant only — 'allTenants' is refused.",
        },
        userId: USER_ID_PROP,
        force: {
          type: 'boolean',
          description:
            'Delete even if the account is still enabled. Default false: an enabled ' +
            'account is refused so the normal order (disable, then delete) is enforced.',
          default: false,
        },
      },
      required: ['tenantFilter', 'userId'],
    },
  },
  {
    name: 'cipp_reset_password',
    description:
      '⚠ HIGH-IMPACT. Resets a user\'s password, invalidating their current ' +
      'password. Reversible by setting a new password. Confirm with the user before invoking.',
    annotations: {
      title: 'Reset password (reversible)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userId: USER_ID_PROP,
        newPassword: {
          type: 'string',
          description:
            'The replacement password to set. If omitted, a random password is generated and returned in the response.',
        },
      },
      required: ['tenantFilter', 'userId'],
    },
  },
  {
    name: 'cipp_reset_mfa',
    description:
      '⚠ HIGH-IMPACT. Resets all MFA methods for a user, requiring them to ' +
      're-register their authentication methods. Reversible by re-enabling MFA. Confirm with the user before invoking.',
    annotations: {
      title: 'Reset MFA (reversible)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userId: USER_ID_PROP,
      },
      required: ['tenantFilter', 'userId'],
    },
  },
  {
    name: 'cipp_revoke_sessions',
    description:
      '⚠ HIGH-IMPACT. Revokes all active sessions for a user, forcing them to ' +
      're-authenticate. Reversible by the user signing in again. Confirm with the user before invoking.',
    annotations: {
      title: 'Revoke sessions (reversible)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userId: USER_ID_PROP,
        username: {
          type: 'string',
          description:
            "Optional UPN used for CIPP's audit/confirmation string. If omitted, cipp-mcp infers it when userId is already a UPN.",
        },
      },
      required: ['tenantFilter', 'userId'],
    },
  },
  {
    name: 'cipp_set_per_user_mfa',
    description:
      '⚠ HIGH-IMPACT. Sets a user\'s legacy per-user MFA state (disabled / enabled / ' +
      'enforced) via CIPP Set-CIPPPerUserMFA. "disabled" removes the per-user MFA ' +
      'requirement; "enforced" requires MFA on every sign-in and can block legacy-auth ' +
      'clients. Reversible by setting the previous state. Returns a verification ' +
      'envelope: report success only when verified is true. Confirm with the user before invoking.',
    annotations: {
      title: 'Set per-user MFA state (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userId: USER_ID_PROP,
        state: {
          type: 'string',
          enum: ['disabled', 'enabled', 'enforced'],
          description: 'Target per-user MFA state.',
        },
      },
      required: ['tenantFilter', 'userId', 'state'],
    },
  },
  {
    name: 'cipp_offboard_user',
    description:
      '⚠ DESTRUCTIVE — IRREVERSIBLE. Completely offboards a user by disabling ' +
      'their account, revoking sessions, removing group memberships, and optionally ' +
      'transferring data. This comprehensive action cannot be easily undone. Confirm with the user before invoking.',
    annotations: {
      title: 'Offboard user (irreversible)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: false,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userId: USER_ID_PROP,
        revokePermissions: {
          type: 'boolean',
          description:
            'When true, removes the user from all groups and strips delegated mailbox and SharePoint permissions.',
        },
        disableUser: {
          type: 'boolean',
          description:
            'When true, disables the Azure AD account so the user can no longer sign in.',
        },
        resetPassword: {
          type: 'boolean',
          description:
            'When true, resets the account password as part of the offboarding flow.',
        },
        transferMailbox: {
          type: 'string',
          description:
            'UPN of the recipient who should receive the offboarded mailbox contents via a mailbox export / auto-forward. Omit to skip mailbox transfer.',
        },
      },
      required: ['tenantFilter', 'userId'],
    },
  },
  {
    name: 'cipp_bec_check',
    description:
      'Runs a Business Email Compromise investigation on a user and returns the ' +
      'findings, not a job handle. Read-only. CIPP runs each investigation as a ' +
      'case (id BEC-yyyyMMddHHmmss-xxxxxx) of about 15 steps that typically takes ' +
      'several minutes; this tool starts a case and polls it. If the case is still ' +
      'running when the poll budget is spent, the tool returns status="pending" ' +
      'with the caseId — call again with that caseId to collect the findings ' +
      'WITHOUT starting another run. By default every call starts a fresh case: an ' +
      'earlier investigation must never be mistaken for a live one. Report a user ' +
      'as clean ONLY when status="complete" and assessment.severity="info", and ' +
      'mention incompleteChecks (collectors CIPP could not run). ' +
      'status="indeterminate" or "failed" is never an all-clear. Lists in findings ' +
      'are cut to sampleSize rows (counts in truncated); use section to page one list.',
    annotations: {
      title: 'BEC check — run and return findings',
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: false,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userId: USER_ID_PROP,
        caseId: {
          type: 'string',
          description:
            'An existing case id (BEC-…) to read instead of starting a new run. This is how ' +
            'you collect a case that came back status="pending".',
        },
        useCached: {
          type: 'boolean',
          description:
            'When true and no caseId is given, read the user\u2019s latest case instead of ' +
            'starting a new one (a new one is started only if the user has none). Defaults to false.',
        },
        maxAttempts: {
          type: 'number',
          description:
            'Number of polls. Defaults to 9. ' +
            'Raise only if the MCP client tool-call deadline allows it.',
        },
        intervalMs: {
          type: 'number',
          description: 'Milliseconds between polls. Defaults to 10000.',
        },
        sampleSize: {
          type: 'number',
          description:
            'Rows kept per findings list (default 3). NonInteractiveSignIns and ' +
            'AttackerMailActivity always return 0 rows here; use section for those.',
        },
        section: {
          type: 'string',
          description:
            'Return one findings key in full instead of the compact view, e.g. ' +
            '"SuspectUserSignIns", "MailActivity", "NonInteractiveSignIns". Use with caseId.',
        },
        offset: {
          type: 'number',
          description: 'Row offset when paging a section. Defaults to 0.',
        },
        limit: {
          type: 'number',
          description: 'Rows per page when paging a section. Defaults to 100, max 500.',
        },
        knownAppIds: {
          type: 'array',
          items: { type: 'string' },
          description:
            'Application IDs already known-good in this tenant. Suppresses the "new application ' +
            'registered" warning for apps deployed intentionally.',
        },
        knownIPs: {
          type: 'array',
          items: { type: 'string' },
          description:
            'Source IPs already known-good for this tenant (office egress, automation, VPN). ' +
            'Successful sign-ins from these are not flagged. Failed sign-ins are never flagged ' +
            'regardless, since they are password-spray noise.',
        },
      },
      required: ['tenantFilter', 'userId'],
    },
  },
  {
    name: 'cipp_list_mfa_users',
    description: 'List users and their MFA status in a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_list_user_devices',
    description: 'List devices enrolled by a user',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userId: USER_ID_PROP,
      },
      required: ['tenantFilter', 'userId'],
    },
  },
  {
    name: 'cipp_list_user_groups',
    description: 'List groups a user is a member of',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userId: USER_ID_PROP,
      },
      required: ['tenantFilter', 'userId'],
    },
  },

  // -------------------------------------------------------------------------
  // Group tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_groups',
    description: 'List groups in a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        search: {
          type: 'string',
          description:
            'Optional text to filter results by group display name. Partial matches are supported.',
        },
        useReportDB: {
          type: 'boolean',
          description:
            'Optional CIPP flag to read from the reporting database cache for faster group listings.',
        },
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_list_group_members',
    description:
      'List the members of one group (id, displayName, userPrincipalName, mail, object type). ' +
      'Pass groupId, or an exact groupName (case-insensitive) which is resolved via ListGroups; ' +
      'an ambiguous name returns an error listing the candidate ids. Read-only. Useful for ' +
      'checking coverage of security-product groups (e.g. which users are in the Avanan group).',
    annotations: {
      title: 'List group members',
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: {
          type: 'string',
          description: 'Tenant domain name or ID. A single tenant is required (not allTenants).',
        },
        groupId: {
          type: 'string',
          description: 'Object id of the group. Takes precedence over groupName.',
        },
        groupName: {
          type: 'string',
          description: 'Exact display name of the group, used when groupId is not known.',
        },
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_delete_group',
    description:
      '⚠ DESTRUCTIVE. Deletes a group. A Microsoft 365 group (with its mailbox, site and ' +
      'any Team) is restorable from Entra Deleted groups for 30 days; Security, ' +
      'Mail-Enabled Security and Distribution List deletes are PERMANENT. Confirm with ' +
      'the user before invoking. Refuses a group with members, assigned licenses or a ' +
      'Team unless force is true; always refuses on-prem synced and role-holding groups. ' +
      'Returns the verification envelope: verified is true ONLY once the group reads back ' +
      'as not found.',
    annotations: {
      title: 'Delete group',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: false,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: {
          type: 'string',
          description:
            "Tenant domain name or ID. Single tenant only — 'allTenants' is refused.",
        },
        groupId: {
          type: 'string',
          description:
            'The group\'s object ID, or its display name if exactly one group has that name.',
        },
        force: {
          type: 'boolean',
          description:
            'Delete even if the group has members, assigned licenses, or backs a Team. ' +
            'Default false: such groups are refused.',
          default: false,
        },
      },
      required: ['tenantFilter', 'groupId'],
    },
  },
  {
    name: 'cipp_create_group',
    description:
      '⚠ HIGH-IMPACT. Creates a new group in the tenant, which can be used for ' +
      'security policy assignments (RBAC, Conditional Access) or mail distribution. ' +
      'Reversible by deleting the group. Confirm with the user before invoking.',
    annotations: {
      title: 'Create group (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        displayName: {
          type: 'string',
          description: 'Human-readable name for the new group.',
        },
        groupType: {
          type: 'string',
          enum: ['Generic', 'Security', 'M365', 'Distribution', 'DynamicDistribution', 'AzureRole', 'Dynamic'],
          description:
            'Generic = plain Entra security group. Security = MAIL-ENABLED security group (Exchange). M365 = unified group. Distribution = distribution list. AzureRole = role-assignable. For an ordinary security group use Generic, not Security.',
        },
        username: {
          type: 'string',
          description:
            'Mail alias / local part for group address (e.g. finance-team). Required for M365, Distribution, DynamicDistribution, and Security group types.',
        },
        primDomain: {
          type: 'string',
          description:
            'Optional domain for the group email address. Defaults to the tenant domain when omitted.',
        },
        description: {
          type: 'string',
          description: 'Optional free-text description of the group purpose.',
        },
      },
      required: ['tenantFilter', 'displayName', 'groupType'],
    },
  },

  // -------------------------------------------------------------------------
  // Mailbox tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_mailboxes',
    description: 'List mailboxes in a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        type: {
          type: 'string',
          enum: ['UserMailbox', 'SharedMailbox', 'RoomMailbox', 'EquipmentMailbox'],
          description:
            'Filter mailboxes by recipient type. Omit to return all mailbox types.',
        },
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_list_mailbox_permissions',
    description: 'List permissions on a specific mailbox',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        upn: {
          type: 'string',
          description: 'User Principal Name of the mailbox whose permissions should be listed.',
        },
      },
      required: ['tenantFilter', 'upn'],
    },
  },
  {
    name: 'cipp_message_trace',
    description:
      'Trace Exchange Online message delivery for a tenant — metadata only, ' +
      'never message bodies. Answers "how many of these did the client receive, ' +
      'from whom, over what window, and what happened to them" without opening a ' +
      'portal per tenant. Returns, per message: MessageTraceId, Status, Subject, ' +
      'SenderAddress, RecipientAddress, Received, FromIP, ToIP. Filter by sender, ' +
      'recipient, a date window (days, or startDate/endDate), delivery status, or ' +
      'source/destination IP. To retrieve a single known message, pass messageId ' +
      '(date/status/IP filters are then ignored). Message BODIES are out of scope ' +
      '— trace exposes headers/metadata only.',
    annotations: {
      title: 'Message trace (metadata only)',
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        sender: {
          type: 'string',
          description: 'Filter by sender (From) address. Partial addresses are supported by Exchange.',
        },
        recipient: {
          type: 'string',
          description: 'Filter by recipient (To) address.',
        },
        days: {
          type: 'integer',
          description:
            'Trace the last N days. Convenience for a rolling window; takes precedence ' +
            'over startDate/endDate when both are given. Exchange retains ~10 days of trace.',
        },
        startDate: {
          type: 'string',
          description:
            "Window start, as an ISO-8601 UTC timestamp 'yyyy-MM-ddTHH:mm:ssZ' or a Unix " +
            'epoch-seconds string. Ignored when days is set.',
        },
        endDate: {
          type: 'string',
          description:
            "Window end, same formats as startDate. Ignored when days is set.",
        },
        status: {
          type: 'string',
          description:
            'Filter by delivery status (e.g. Delivered, Failed, Pending, Quarantined, ' +
            'FilteredAsSpam). Case-insensitive.',
        },
        fromIP: {
          type: 'string',
          description: 'Filter by originating source IP address.',
        },
        toIP: {
          type: 'string',
          description: 'Filter by destination IP address.',
        },
        messageId: {
          type: 'string',
          description:
            'Retrieve a single message by its Internet message ID. When set, the date, ' +
            'status and IP filters are ignored (sender/recipient still narrow the result).',
        },
        subjectContains: {
          type: 'string',
          description:
            'Return only messages whose Subject contains this text (case-insensitive). ' +
            'Applied client-side after retrieval — Exchange has no server-side subject filter.',
        },
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_message_trace_detail',
    description:
      'Exchange Online delivery EVENTS for one traced message to one recipient ' +
      '(Get-MessageTraceDetailV2): every Receive, Defer, Deliver and Fail with its ' +
      'reason, e.g. "432 4.3.2 STOREDRV.Deliver; the recipient\'s mailbox is busy". ' +
      'Use it whenever cipp_message_trace shows Pending, Failed or Quarantined: the ' +
      'status alone is not a finding until the reason is read. Take messageTraceId ' +
      'and recipient from a cipp_message_trace row. Metadata only, never bodies.',
    annotations: {
      title: 'Message trace detail (delivery events)',
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        messageTraceId: {
          type: 'string',
          description: 'The MessageTraceId (GUID) from a cipp_message_trace row.',
        },
        recipient: {
          type: 'string',
          description: 'The RecipientAddress from the same row. A message has one trace per recipient.',
        },
      },
      required: ['tenantFilter', 'messageTraceId', 'recipient'],
    },
  },
  {
    name: 'cipp_list_mailbox_usage',
    description:
      'Mailbox size and quotas for a tenant, from the Microsoft 365 usage report ' +
      '(reports/getMailboxUsageDetail, refreshed about daily). Per mailbox: storage ' +
      'used, item count, the warning / prohibit-send / prohibit-send-and-receive ' +
      'quotas, percent of the receive quota used, archive yes/no and last activity. ' +
      'Use it to rule a full mailbox in or out when mail stops arriving or sending, ' +
      'and to find mailboxes close to their limit. Pass upn for one mailbox. Read-only. ' +
      'Note: the report can lag a day, and tenants that conceal user names in reports ' +
      'show hashed names (turn that off under Org settings > Reports).',
    annotations: {
      title: 'Mailbox size and quotas',
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        upn: {
          type: 'string',
          description: 'Optional: return only this mailbox (user principal name, case-insensitive).',
        },
        nearLimitPercent: {
          type: 'number',
          description:
            'Optional: return only mailboxes at or above this percent of their ' +
            'prohibit-send-and-receive quota (e.g. 90).',
        },
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_set_out_of_office',
    description:
      '⚠ HIGH-IMPACT. Configures the out-of-office / auto-reply for a mailbox, ' +
      'which causes automated messages to be sent to internal and/or external ' +
      'senders. Reversible by disabling the auto-reply. ' +
      'Confirm with the user before invoking.',
    annotations: {
      title: 'Set out-of-office (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        upn: {
          type: 'string',
          description: 'User Principal Name of the mailbox to configure.',
        },
        enabled: {
          type: 'boolean',
          description: 'Set to true to enable the auto-reply, or false to disable it.',
        },
        internalMessage: {
          type: 'string',
          description:
            'HTML or plain-text auto-reply message sent to senders within the same organisation.',
        },
        externalMessage: {
          type: 'string',
          description:
            'HTML or plain-text auto-reply message sent to senders outside the organisation.',
        },
      },
      required: ['tenantFilter', 'upn', 'enabled'],
    },
  },
  {
    name: 'cipp_set_email_forwarding',
    description:
      '⚠ HIGH-IMPACT. Configures email forwarding on a mailbox, silently ' +
      "redirecting the user's incoming mail to another address. This is a common " +
      'data-exfiltration vector. Reversible by removing the forwarding rule. ' +
      'Confirm with the user before invoking.',
    annotations: {
      title: 'Set email forwarding (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        upn: {
          type: 'string',
          description: 'User Principal Name of the mailbox to configure forwarding on.',
        },
        forwardTo: {
          type: 'string',
          description:
            'Email address to forward incoming messages to. Omit this parameter to disable forwarding.',
        },
        keepCopy: {
          type: 'boolean',
          description:
            'When true (default), a copy of each forwarded message is retained in the original mailbox.',
          default: true,
        },
      },
      required: ['tenantFilter', 'upn'],
    },
  },

  // -------------------------------------------------------------------------
  // Security tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_conditional_access_policies',
    description: 'List Conditional Access policies for a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_list_named_locations',
    description: 'List named locations (trusted IPs) for a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
      },
      required: ['tenantFilter'],
    },
  },

  // -------------------------------------------------------------------------
  // Applications tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_enterprise_apps',
    description:
      "List enterprise applications (service principals) in a tenant — including third-party SaaS apps that customers have integrated via OAuth (Slack, Salesforce, Zoom, etc.). Returns appId, displayName, publisher, owner-org, signInAudience, tags, and creation date. Use tenantFilter='allTenants' for cross-tenant fan-out — CIPP handles per-tenant errors inline, so a 403 from one opt-out tenant returns as an error row rather than failing the call. Excludes Microsoft-built-in apps by default (owner org f8cdef31-…); pass includeBuiltIn=true to include them.",
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        includeBuiltIn: {
          type: 'boolean',
          description:
            "When true, includes Microsoft-built-in service principals (owner org f8cdef31-a31e-4b4a-93e4-5f571e91255a). Defaults to false (third-party / customer-installed apps only).",
        },
      },
      required: ['tenantFilter'],
    },
  },

  // -------------------------------------------------------------------------
  // Standards tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_standards',
    description: 'List compliance standards configured for a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_run_standards_check',
    description: 'Trigger a standards compliance check for a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_list_standard_templates',
    description: 'List the CIPP Standards Templates configured across the partner tenant.',
    inputSchema: {
      type: 'object',
      properties: {},
    },
    annotations: {
      title: 'List standards templates',
      readOnlyHint: true,
      destructiveHint: false,
    },
  },
  {
    name: 'cipp_get_tenant_drift',
    description:
      'Report standards drift — settings that deviate from a tenant\'s assigned ' +
      'Standards Template. Omit tenantFilter to report drift across all tenants.',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: {
          type: 'string',
          description:
            'Optional tenant domain or ID. Omit to report drift across all managed tenants.',
        },
      },
    },
    annotations: {
      title: 'Get tenant standards drift',
      readOnlyHint: true,
      destructiveHint: false,
    },
  },
  {
    name: 'cipp_get_tenant_alignment',
    description:
      "Report each tenant's alignment percentage against its assigned Standards " +
      'Templates — the key signal for deciding which standards are safe to ' +
      'promote to Remediate. Omit tenantFilter to report on all tenants.',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: {
          type: 'string',
          description:
            'Optional tenant domain or ID. Omit to report alignment across all managed tenants.',
        },
      },
    },
    annotations: {
      title: 'Get tenant standards alignment',
      readOnlyHint: true,
      destructiveHint: false,
    },
  },
  {
    name: 'cipp_create_standard_template',
    description:
      '⚠ HIGH-IMPACT. Creates or updates a CIPP Standards Template (upsert by ' +
      'GUID). A template assigned to tenants with any Remediate-action standard ' +
      'WILL modify those tenants on the next standards run. ' +
      'Confirm with the user before invoking.',
    inputSchema: {
      type: 'object',
      properties: {
        template: {
          type: 'object',
          description:
            'The full Standards Template JSON object. Must include a "tenantFilter" ' +
            'assigning it to at least one tenant.',
        },
      },
      required: ['template'],
    },
    annotations: {
      title: 'Create/update standards template (high-impact)',
      readOnlyHint: false,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: true,
    },
  },
  {
    name: 'cipp_delete_standard_template',
    description:
      '⚠ HIGH-IMPACT. Permanently deletes a CIPP Standards Template by ID. ' +
      'Tenants assigned to it lose the standards it enforced. ' +
      'Confirm with the user before invoking.',
    inputSchema: {
      type: 'object',
      properties: {
        templateId: {
          type: 'string',
          description: 'The GUID of the Standards Template to delete.',
        },
      },
      required: ['templateId'],
    },
    annotations: {
      title: 'Delete standards template (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: false,
      openWorldHint: true,
    },
  },
  {
    name: 'cipp_list_bpa',
    description: 'Get Best Practice Analyser results for a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_list_domain_health',
    description: 'Check domain health (DMARC, DKIM, SPF) for a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
      },
      required: ['tenantFilter'],
    },
  },

  // -------------------------------------------------------------------------
  // License tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_licenses',
    description: 'List license assignments and usage for a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_list_csp_licenses',
    description: 'List all CSP licenses across tenants',
    inputSchema: {
      type: 'object',
      properties: {},
    },
  },

  // -------------------------------------------------------------------------
  // Alert tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_audit_logs',
    description: 'List audit log entries for a tenant',
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        days: {
          type: 'number',
          description:
            'Number of days to look back when retrieving log entries. Defaults to 7 when omitted.',
        },
        type: {
          type: 'string',
          description:
            'Filter results to a specific log type (e.g. "AzureActiveDirectory", "Exchange", "SharePoint").',
        },
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_list_signin_logs',
    description:
      'List Entra ID (Azure AD) sign-in log entries for a tenant. Read-only. ' +
      'Each row includes userPrincipalName, appDisplayName, ipAddress, ' +
      'createdDateTime, conditionalAccessStatus, the resolved errorCode, and a ' +
      'human-readable location (locationcipp). Use this to make sign-in patterns ' +
      'visible — e.g. failed auths from unfamiliar source IPs — that a coarse ' +
      '"failed logon" filter would otherwise bury as password-spray noise. ' +
      'failedLogonsOnly narrows to bad-password failures only (error 50126); for ' +
      'ANY other failure class (Conditional-Access blocked, MFA denied, failed ' +
      'Azure Resource Manager auth) pass a raw OData filter instead. Supports ' +
      "'allTenants'.",
    annotations: {
      title: 'List Entra sign-in logs',
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        days: {
          type: 'number',
          description:
            'Look back this many days (builds `createdDateTime ge <date>`). ' +
            'Defaults to 7 server-side when omitted. Ignored when filter is set.',
        },
        failedLogonsOnly: {
          type: 'boolean',
          description:
            'When true, return only bad-password failures (error code 50126). ' +
            'Does NOT include other failure codes — for CA-blocked, MFA-denied, ' +
            'or failed Azure Resource Manager auths use the raw filter instead.',
        },
        failureThreshold: {
          type: 'number',
          description:
            'Only meaningful with failedLogonsOnly: keep only users with at least ' +
            'this many failed logons (groups by userPrincipalName). Surfaces ' +
            'password-spray targets. Ignored without failedLogonsOnly.',
        },
        summarize: {
          type: 'boolean',
          description:
            'When true, return counts instead of raw rows: totals, failures, and the ' +
            'top values by app, resource, IP, device, error code and hour (UTC). Use ' +
            'it for "is something hammering this account?" over a day or more, where ' +
            'raw rows run to megabytes.',
        },
        filter: {
          type: 'string',
          description:
            'Raw Microsoft Graph OData $filter over /auditLogs/signIns. When set ' +
            'it REPLACES the day/failed-logon predicate entirely — the power tool ' +
            "for targeted hunts, e.g. \"status/errorCode ne 0\", " +
            "\"appDisplayName eq 'Azure Resource Manager'\", or \"ipAddress eq '203.0.113.5'\".",
        },
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_list_alert_queue',
    description: 'List queued alerts across all tenants',
    inputSchema: {
      type: 'object',
      properties: {},
    },
  },

  // -------------------------------------------------------------------------
  // GDAP tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_gdap_roles',
    description: 'List available GDAP (Granular Delegated Admin Privileges) roles',
    inputSchema: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'cipp_list_gdap_invites',
    description: 'List pending GDAP relationship invites',
    inputSchema: {
      type: 'object',
      properties: {},
    },
  },

  {
    name: 'cipp_exec_gdap_invite',
    description:
      '⚠ HIGH-IMPACT. Creates a new GDAP (Granular Delegated Admin Privileges) relationship ' +
      'invite via CIPP ExecGDAPInvite (Action=Create) for a 730-day relationship carrying the ' +
      'given Entra roles. Returns inviteUrl (host rewritten to admin.cloud.microsoft; a Global ' +
      'Admin of the customer tenant approves it, best via that tenant\'s admin center > Settings > ' +
      'Partner relationships), onboardingUrl (CIPP onboarding wizard: run it after approval, it ' +
      'assigns our security groups; without it the relationship grants nobody access) and ' +
      'relationshipId. Each roleMappings ' +
      'item needs a roleDefinitionId; the matching security group is filled in from CIPP\'s GDAP ' +
      'role mappings (cipp_list_gdap_roles) and unmapped roles are rejected. This does NOT assign ' +
      'roles to users (CIPP has no add-role endpoint). Report success only when verified is true. ' +
      'Confirm the role list with the user before invoking.',
    annotations: {
      title: 'Create GDAP invite (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: false,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        roleMappings: {
          type: 'array',
          minItems: 1,
          description:
            'Roles to request. Each item: { roleDefinitionId } (Entra role template id), ' +
            'optionally with GroupId / GroupName / RoleName to override the CIPP mapping.',
          items: {
            type: 'object',
            properties: {
              roleDefinitionId: { type: 'string' },
              GroupId: { type: 'string' },
              GroupName: { type: 'string' },
              RoleName: { type: 'string' },
            },
            required: ['roleDefinitionId'],
          },
        },
        reference: {
          type: 'string',
          description: 'Optional free-text reference stored with the invite (e.g. customer name or ticket number).',
        },
      },
      required: ['roleMappings'],
    },
  },

  // -------------------------------------------------------------------------
  // Scheduler tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_scheduled_items',
    description: 'List scheduled tasks in CIPP',
    inputSchema: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'cipp_add_scheduled_item',
    description: 'Create a new scheduled task',
    inputSchema: {
      type: 'object',
      properties: {
        taskName: {
          type: 'string',
          description: 'Human-readable name to identify this scheduled task in the CIPP UI.',
        },
        command: {
          type: 'string',
          description:
            'The CIPP function or command to execute on the schedule (e.g. "Get-CIPPAlerts").',
        },
        scheduledTime: {
          type: 'string',
          description:
            'ISO 8601 datetime string specifying when the task should first run (e.g. "2024-06-01T09:00:00Z").',
        },
        recurrence: {
          type: 'string',
          description:
            'Cron expression or friendly recurrence interval (e.g. "0 9 * * 1" for every Monday at 09:00, or "Daily"). Omit for a one-off task.',
        },
        tenantFilter: {
          type: 'string',
          description:
            "Optional tenant domain name or ID to scope the scheduled task. Use 'allTenants' to run across every managed tenant.",
        },
      },
      required: ['taskName', 'command', 'scheduledTime'],
    },
  },

  // -------------------------------------------------------------------------
  // Core tools
  // -------------------------------------------------------------------------
  {
    name: 'cipp_ping',
    description: 'Check CIPP API connectivity',
    inputSchema: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'cipp_get_version',
    description: 'Get CIPP version information',
    inputSchema: {
      type: 'object',
      properties: {},
    },
  },
  {
    name: 'cipp_list_logs',
    description: 'List CIPP application logs',
    inputSchema: {
      type: 'object',
      properties: {
        dateFilter: {
          type: 'string',
          description:
            'ISO 8601 date string used to filter log entries to a specific day (e.g. "2024-06-01"). Omit to retrieve recent logs.',
        },
      },
    },
  },
  // -------------------------------------------------------------------------
  // Exchange write depth + BEC containment (CIPP-API 10.6.0)
  // Closes CIPP Daily Ops Manual gaps — pdlaskbis/cyberdrain_cipp issue #1.
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_mailbox_rules',
    description:
      'Lists the inbox rules configured on mailboxes in a tenant. Read-only. ' +
      'Primary use is spotting malicious rule-based forwarding or message ' +
      'hiding during compromise review (Manual Task 5/6). Note: CIPP builds ' +
      'this data into a per-tenant cache asynchronously — a cold tenant may ' +
      'first return a "still loading, check back in a minute" queue message ' +
      'instead of rows; call again shortly after.',
    annotations: {
      title: 'List mailbox inbox rules',
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_remove_mailbox_rule',
    description:
      '⚠ HIGH-IMPACT. Permanently removes a single inbox rule from a mailbox. ' +
      'Used to strip attacker-created forwarding/hiding rules during BEC ' +
      'response (Manual Task 5/6). Not reversible — the rule must be recreated ' +
      'by hand if removed in error. Confirm with the user before invoking.',
    annotations: {
      title: 'Remove mailbox inbox rule (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: false,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userPrincipalName: {
          type: 'string',
          description: 'UPN of the mailbox the rule belongs to.',
        },
        ruleId: {
          type: 'string',
          description:
            'The mailbox-qualified rule identifier as returned by cipp_list_mailbox_rules. ' +
            'CIPP derives the mailbox object id from this value.',
        },
        ruleName: {
          type: 'string',
          description: 'Optional display name of the rule, used for logging.',
        },
      },
      required: ['tenantFilter', 'userPrincipalName', 'ruleId'],
    },
  },
  {
    name: 'cipp_bec_remediate',
    description:
      '⚠ HIGH-IMPACT. Runs the full bundled Business Email Compromise ' +
      'containment sequence against a suspected-compromised account, in order: ' +
      'reset password, disable account, revoke all sessions, remove MFA ' +
      'methods, disable inbox rules, and disable OneDrive sharing. Returns a ' +
      'per-step result list. This is the one-call containment path for Manual ' +
      'Task 6. Locks the user out immediately. Confirm with the user before ' +
      'invoking, and prefer raising the Autotask Security Incident ticket and ' +
      'preserving evidence first where time allows.',
    annotations: {
      title: 'BEC remediate — full containment (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: false,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        userId: {
          type: 'string',
          description: "The compromised user's Azure AD object id.",
        },
        username: {
          type: 'string',
          description: "The compromised user's UPN (e.g. alice@contoso.com).",
        },
      },
      required: ['tenantFilter', 'userId', 'username'],
    },
  },
  {
    name: 'cipp_edit_mailbox_permissions',
    description:
      '⚠ HIGH-IMPACT. Adds or removes mailbox delegation — FullAccess, SendAs, ' +
      'or SendOnBehalf — for one or more delegate users on a target mailbox ' +
      '(Manual Task 9). Granting FullAccess or SendAs exposes another user\u2019s ' +
      'mail, so confirm with the user before invoking. Reversible by applying ' +
      'the opposite operation.',
    annotations: {
      title: 'Edit mailbox permissions (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        upn: {
          type: 'string',
          description: 'UPN of the target mailbox whose permissions are being changed.',
        },
        addFullAccess: {
          type: 'array',
          items: { type: 'string' },
          description: 'Delegate UPNs to grant FullAccess (auto-mapping enabled).',
        },
        removeFullAccess: {
          type: 'array',
          items: { type: 'string' },
          description: 'Delegate UPNs to remove FullAccess from.',
        },
        addSendAs: {
          type: 'array',
          items: { type: 'string' },
          description: 'Delegate UPNs to grant SendAs.',
        },
        removeSendAs: {
          type: 'array',
          items: { type: 'string' },
          description: 'Delegate UPNs to remove SendAs from.',
        },
        addSendOnBehalf: {
          type: 'array',
          items: { type: 'string' },
          description: 'Delegate UPNs to grant SendOnBehalf.',
        },
        removeSendOnBehalf: {
          type: 'array',
          items: { type: 'string' },
          description: 'Delegate UPNs to remove SendOnBehalf from.',
        },
      },
      required: ['tenantFilter', 'upn'],
    },
  },
  {
    name: 'cipp_convert_to_shared_mailbox',
    description:
      '⚠ HIGH-IMPACT. Converts a mailbox between Regular, Shared, and Room ' +
      'types (Manual Task 9). Converting a licensed user mailbox to Shared is ' +
      'a common offboarding step so the mailbox can be retained without a ' +
      'license (under 50 GB). Reversible by converting back. Confirm with the ' +
      'user before invoking.',
    annotations: {
      title: 'Convert mailbox type (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        id: {
          type: 'string',
          description: 'UPN or object id of the mailbox to convert.',
        },
        mailboxType: {
          type: 'string',
          enum: ['Regular', 'Shared', 'Room'],
          description: 'Target mailbox type.',
        },
      },
      required: ['tenantFilter', 'id', 'mailboxType'],
    },
  },
  {
    name: 'cipp_edit_group_members',
    description:
      '⚠ HIGH-IMPACT. Adds or removes members of a group (Manual Task 10). ' +
      'Works for Security, Microsoft 365, Distribution, and Mail-Enabled ' +
      'Security groups. Because security-group membership can drive Conditional ' +
      'Access and license assignment, changes here can have broad downstream ' +
      'effect. Reversible by the opposite operation. Confirm before invoking.',
    annotations: {
      title: 'Edit group members (high-impact)',
      readOnlyHint: false,
      destructiveHint: true,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        groupId: {
          type: 'string',
          description: 'The object id of the group to modify.',
        },
        groupType: {
          type: 'string',
          enum: [
            'Security',
            'Microsoft 365',
            'Distribution List',
            'Mail-Enabled Security',
          ],
          description:
            'The group type. Determines whether membership is changed via Graph ' +
            '(security / M365) or Exchange (distribution / mail-enabled security).',
        },
        addMembers: {
          type: 'array',
          items: { type: 'string' },
          description: 'UPNs of users to add to the group.',
        },
        removeMembers: {
          type: 'array',
          items: { type: 'string' },
          description: 'UPNs of users to remove from the group.',
        },
      },
      required: ['tenantFilter', 'groupId', 'groupType'],
    },
  },

  // -------------------------------------------------------------------------
  // Mail flow tools (read-only audit) — CIPP-API Email-Exchange/Transport
  // -------------------------------------------------------------------------
  {
    name: 'cipp_list_transport_rules',
    description:
      'Lists Exchange Online mail flow (transport) rules for a tenant, or a ' +
      'single rule when "id" is supplied. Read-only. Primary use is auditing ' +
      'mail flow for malicious or misconfigured rules — external auto-forwarding, ' +
      'BEC persistence, or a rule left behind by prior mail filtering. Note: with ' +
      "tenantFilter='allTenants' CIPP builds the data into a per-tenant cache " +
      'asynchronously — a cold call may first return a "still loading, check back ' +
      'in a minute" queue message instead of rows; call again shortly after. ' +
      'Single-tenant calls return immediately.',
    annotations: {
      title: 'List transport (mail flow) rules',
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
        id: {
          type: 'string',
          description:
            'Optional transport rule identity. When supplied, returns just that ' +
            'rule (detail view) instead of all rules.',
        },
      },
      required: ['tenantFilter'],
    },
  },
  {
    name: 'cipp_list_exchange_connectors',
    description:
      'Lists Exchange Online mail flow connectors (inbound and outbound) for a ' +
      'tenant. Read-only. Each connector is tagged with cippconnectortype ' +
      '("inbound" / "outbound"). Use alongside transport rules to audit mail ' +
      'routing — e.g. a rogue outbound connector or a smart-host left behind by ' +
      'a prior mail filter.',
    annotations: {
      title: 'List Exchange mail flow connectors',
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        tenantFilter: TENANT_FILTER_PROP,
      },
      required: ['tenantFilter'],
    },
  },

  // -------------------------------------------------------------------------
  // Raw / diagnostics
  // -------------------------------------------------------------------------
  {
    name: 'cipp_raw_request',
    description:
      'READ-ONLY escape hatch to a CIPP endpoint that has no dedicated tool yet. ' +
      'Calls GET or POST {CIPP}/api/<functionName> and returns the response ' +
      'verbatim. SAFE BY CONSTRUCTION: only CIPP read Functions are allowed — the ' +
      'name must start with List, Get or Read. Anything that could change a tenant ' +
      '(Exec/Add/Set/New/Remove/Delete/Edit/Enable/Disable/Push/Start) is refused; ' +
      'those must go through a purpose-built write tool. Use it to answer a one-off ' +
      "question, or to confirm an endpoint's exact response shape before a typed " +
      'tool is built for it. Pass query params for GET, or a JSON body for POST ' +
      '(a few read endpoints such as ListTenants are POST). Prefer a dedicated tool ' +
      'when one exists.',
    annotations: {
      title: 'CIPP raw read request',
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: true,
    },
    inputSchema: {
      type: 'object',
      properties: {
        functionName: {
          type: 'string',
          description:
            'The CIPP Azure Function to call — a bare name (letters and digits only), ' +
            'e.g. "ListDomains" or "ListDomainHealth". Must start with List, Get or Read.',
        },
        method: {
          type: 'string',
          enum: ['GET', 'POST'],
          description:
            'HTTP method. Defaults to GET. Use POST only for a read endpoint that requires it (e.g. ListTenants).',
        },
        query: {
          type: 'object',
          description:
            'Query-string parameters, used for a GET request (ignored for POST). e.g. { "tenantFilter": "contoso.com", "Action": "ReadDkimRecord", "Domain": "contoso.com" }.',
        },
        body: {
          type: 'object',
          description: 'JSON request body, used for a POST request (ignored for GET).',
        },
      },
      required: ['functionName'],
    },
  },
];
// ---------------------------------------------------------------------------
// Tool Categories
// ---------------------------------------------------------------------------

/**
 * Maps a human-readable category label to the names of all tools in that group.
 * Useful for selectively registering or describing subsets of tools.
 */
export const TOOL_CATEGORIES: Record<string, string[]> = {
  tenants: ['cipp_list_tenants', 'cipp_get_tenant_details'],
  users: [
    'cipp_list_users',
    'cipp_create_user',
    'cipp_edit_user',
    'cipp_disable_user',
    'cipp_delete_user',
    'cipp_reset_password',
    'cipp_reset_mfa',
    'cipp_revoke_sessions',
    'cipp_set_per_user_mfa',
    'cipp_offboard_user',
    'cipp_bec_check',
    'cipp_bec_remediate',
    'cipp_list_mfa_users',
    'cipp_list_user_devices',
    'cipp_list_user_groups',
  ],
  groups: [
    'cipp_list_groups',
    'cipp_list_group_members',
    'cipp_create_group',
    'cipp_edit_group_members',
    'cipp_delete_group',
  ],
  mailboxes: [
    'cipp_list_mailboxes',
    'cipp_list_mailbox_permissions',
    'cipp_message_trace',
    'cipp_message_trace_detail',
    'cipp_list_mailbox_usage',
    'cipp_edit_mailbox_permissions',
    'cipp_convert_to_shared_mailbox',
    'cipp_list_mailbox_rules',
    'cipp_remove_mailbox_rule',
    'cipp_set_out_of_office',
    'cipp_set_email_forwarding',
  ],
  security: ['cipp_list_conditional_access_policies', 'cipp_list_named_locations'],
  applications: ['cipp_list_enterprise_apps'],
  standards: [
    'cipp_list_standards',
    'cipp_run_standards_check',
    'cipp_list_standard_templates',
    'cipp_get_tenant_drift',
    'cipp_get_tenant_alignment',
    'cipp_create_standard_template',
    'cipp_delete_standard_template',
    'cipp_list_bpa',
    'cipp_list_domain_health',
  ],
  licenses: ['cipp_list_licenses', 'cipp_list_csp_licenses'],
  alerts: ['cipp_list_audit_logs', 'cipp_list_signin_logs', 'cipp_list_alert_queue'],
  gdap: ['cipp_list_gdap_roles', 'cipp_list_gdap_invites', 'cipp_exec_gdap_invite'],
  scheduler: ['cipp_list_scheduled_items', 'cipp_add_scheduled_item'],
  core: ['cipp_ping', 'cipp_get_version', 'cipp_list_logs', 'cipp_raw_request'],
  mailflow: ['cipp_list_transport_rules', 'cipp_list_exchange_connectors'],
};
