# ADR 0002: Opt-in Write Operations for Files (OneDrive/SharePoint)

## Status

**Accepted** - 2026-07-02

## Context

The server was deliberately read-only (see README "read-only by design" and the
threat model's write-free posture). Users working through LibreChat/Open WebUI
now need write access: uploading, organizing, and deleting files on OneDrive
and SharePoint — and, in follow-up work, sending mail, managing calendar
events, and Microsoft Teams messaging.

Turning a read-only integration into a read-write one changes the security
posture materially:

1. A prompt-injected model can now *modify or destroy* user data, not just read it.
2. The requested Graph scope set grows, which affects consent and existing sessions.
3. The "read-only by design" mitigation cited in the threat model no longer holds unconditionally.

Constraints carried over from ADR 0001:

- **Delegated permissions only** — no application-only flows, ever. Graph
  enforces the signed-in user's actual permissions server-side.
- **No local permission logic** — the server validates tokens for session
  binding; Microsoft Graph is the authorization enforcer.
- **Documented scope justification** for every new permission.

## Decision

### 1. Write support is opt-in per deployment via environment flags

| Flag | Default | Effect |
|------|---------|--------|
| `ENABLE_WRITE_TOOLS` | `false` | When `true`: write scopes are requested at login and write tools are registered. When `false`: the server behaves exactly as before this ADR. |
| `ENABLE_PERMANENT_DELETE` | `false` | When `true` (requires `ENABLE_WRITE_TOOLS=true`, enforced at boot): additionally registers `*_delete_item_permanent` tools that bypass the recycle bin. |

Gating is implemented twice (defense in depth):

- **Registration**: `getEnabledToolDefinitions()` filters `tools/list` output by
  per-definition metadata (`requiresWrite`, `requiresPermanentDelete`); the
  metadata is stripped from MCP-facing output.
- **Execution**: `ToolExecutor.execute()` rejects calls to disabled tools with
  an explanatory error, distinct from "Unknown tool".

Beyond the flags, authorization is deliberately delegated to Graph/Entra: the
tenant's app registration and the user's actual permissions decide what a write
call may touch. The server adds no local ACLs (ADR 0001 invariant).

### 2. Scope additions (only requested when `ENABLE_WRITE_TOOLS=true`)

| Scope | Admin consent | Justification |
|-------|---------------|---------------|
| `Files.ReadWrite.All` | No (delegated) | Write-symmetric to the implemented `Files.Read.All`. Tools address arbitrary drives via `/drives/{driveId}` (SharePoint document libraries, shared files); plain `Files.ReadWrite` covers only the user's own OneDrive and would break the `sp_*` write tools. |
| `Sites.ReadWrite.All` | No (delegated) | Write-symmetric to `Sites.Read.All`; covers site-scoped item operations. |

Note: ADR 0001 documented `Files.Read`, but the implementation has always
requested `Files.Read.All` (required for `/drives/{driveId}` addressing). This
ADR records that drift; the write scopes follow the implemented reality.

### 3. Scope changes and existing sessions

`GRAPH_SCOPES` is computed from the flags at boot. The per-call scope check
requires every configured scope, so:

- **Flipping `ENABLE_WRITE_TOOLS` ON** invalidates existing sessions on their
  next tool call; users re-authenticate once and see an incremental-consent
  prompt for the two new permissions. This is intended behavior.
- **Flipping it OFF is graceful**: the check is subset-based, so sessions
  holding extra write scopes still pass; write tools simply disappear.

### 4. Destructive-operation semantics

- **Soft delete is the default and only baseline**: `od_delete_item` /
  `sp_delete_item` use Graph `DELETE`, which moves items to the recycle bin
  (restorable by the user).
- **Permanent deletion is a separate tool** (`*_delete_item_permanent`), not a
  parameter — MCP clients gate approval per tool name, so deployers can require
  human confirmation for permanent deletes specifically. It is hidden unless
  both flags are on.
- **No silent overwrites**: every create/upload accepts `conflict_behavior`
  with default `rename`; `replace` must be requested explicitly.
- Delete/move tools carry MCP `annotations.destructiveHint: true` and
  descriptions instructing the model to act only on explicit user request.

### 5. Auditability

Every successful mutation emits a structured audit event
(`file.created`, `file.folder_created`, `file.renamed`, `file.moved`,
`file.copied`, `file.deleted`, `file.permanently_deleted`) with user identity,
drive/item ids, and file names — no file content.

### 6. Upload/copy mechanics

- Uploads ≤ 4 MB use a single `PUT`; larger content uses Graph upload sessions
  (5 MiB chunks via the pre-authenticated session URL, which per Graph
  requirements is called *without* an Authorization header).
- The MCP request body limit (1 MB `express.json`) currently caps practical
  uploads at ~700 KB of binary via base64; the session path is in place for a
  future limit increase. Documented in README Known Limitations.
- Graph copies are asynchronous (202 + monitor URL). The server polls briefly
  and otherwise reports `copy_status: "inProgress"` with guidance to re-list.

## Consequences

### Positive

- Deployments that never set the flags are byte-for-byte unaffected — the
  read-only posture remains the default.
- Blast radius of a compromised/confused model is bounded: recycle-bin deletes,
  rename-on-conflict, per-user delegated permissions, full audit trail.
- The gating metadata generalizes to the mail/calendar write tools (PR 2) and
  Teams tools (PR 3).

### Negative

- The threat model gains real write-path threats (see threat model section 7);
  residual risk for prompt-injection-driven writes is not NONE and is accepted
  by the deployer when enabling the flag.
- `executeWithRetry` retries 5xx responses; a non-idempotent POST (folder
  create, copy) that succeeded server-side but failed on the wire can duplicate.
  `conflict_behavior: rename` makes this visible rather than destructive.
- `permanentDelete` is only supported on OneDrive for Business/SharePoint
  drives (not consumer OneDrive) — acceptable for tenant deployments.
- Moves are same-drive only (Graph PATCH limitation); tool descriptions steer
  the model to copy + delete for cross-drive moves.

## Related

- ADR 0001 (authentication architecture, delegated-only invariant)
- Threat model section 7 (write-operation threats)
- Follow-up ADRs: mail/calendar write (PR 2), Teams tools (PR 3)
