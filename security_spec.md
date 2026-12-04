# SheetCraft Studio Security Specification (Phase 0 TDD)

## 1. Data Invariants

1. **Identity & Privilege Isolation**: A user can only create or read their own `users/{userId}` profile and `users/{userId}/private/info` PII document. Users cannot self-assign `role: 'admin'` or elevate `plan` without admin override.
2. **Workspace Master Gate**: Workspace members and invitations under `/workspaces/{workspaceId}` strictly depend on the parent workspace existing and the requester being either the workspace owner or a verified member with appropriate role.
3. **Workbook Ownership & Sharing**: Workbooks under `/workbooks/{workbookId}` can only be created with `ownerId == request.auth.uid`, valid `workspaceId`, and `createdAt == request.time`. Worksheets and versions under `/workbooks/{workbookId}` enforce Master Gate checks against the parent workbook.
4. **Immutable Audit & Version History**: `/workbooks/{workbookId}/versions/{versionId}` and `/auditLogs/{logId}` are append-only (`update` and `delete` denied for non-admins).
5. **Terminal Execution Run Locking**: Once an `ExecutionRun` transitions to `'completed'` or `'stopped'`, non-admin updates are denied.
6. **Temporal Integrity & Path Hardening**: All document IDs match `^[a-zA-Z0-9_\-]+$` (<= 128 chars), and `createdAt` / `updatedAt` must equal `request.time`.
7. **Email Verification & Bootstrapped Admin**: Standard write operations require `request.auth.token.email_verified == true`. Primary admin access is granted via `/admins/{uid}` or verified email matching `mbogokiiru@gmail.com`.

## 2. The "Dirty Dozen" Payloads (Adversarial Tests)

1. **Self-Admin Privilege Escalation**: `create /users/u1` with `{ role: 'admin', ... }` by non-admin user `u1`. -> MUST FAIL.
2. **Shadow Field Injection**: `create /workbooks/wb1` with extra `{ isFeatured: true }`. -> MUST FAIL.
3. **Identity Spoofing**: `create /workbooks/wb2` as `u1` with `{ ownerId: 'u2' }`. -> MUST FAIL.
4. **Path ID Poisoning**: `create /workbooks/bad$id..with.1kb` -> MUST FAIL.
5. **Unverified Email Bypass**: `create /workbooks/wb3` with `email_verified: false`. -> MUST FAIL.
6. **PII Blanket Read**: `get /users/u1/private/info` as user `u2`. -> MUST FAIL.
7. **Unscoped List Query**: `list /workbooks` without `ownerId` / collaborator filter. -> MUST FAIL.
8. **Immutable Field Tamper**: `update /workbooks/wb1` changing `ownerId` or `createdAt`. -> MUST FAIL.
9. **Client Timestamp Forgery**: `create /workbooks/wb4` with `createdAt: "2020-01-01T00:00:00Z"` instead of server `request.time`. -> MUST FAIL.
10. **Terminal State Unlock**: `update /executionRuns/run1` where existing `status == 'completed'`. -> MUST FAIL.
11. **Orphaned Subcollection Write**: `create /workbooks/nonexistent/sheets/s1`. -> MUST FAIL.
12. **Audit Log Tampering**: `update` or `delete /auditLogs/log1` as regular user. -> MUST FAIL.
