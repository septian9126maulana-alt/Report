# Firestore Security Specification — ITR · TOut · TIn Report (Shared Live Workspaces)

## 1. Data Invariants
1. **Default Deny**: Every unmatched path under `/databases/{database}/documents` is denied for both read and write.
2. **Verified Identity**: All reads and writes require `request.auth != null && request.auth.token.email_verified == true`.
3. **PII Isolation**: `/users/{userId}` stores email PII and is strictly readable only by `request.auth.uid == userId` or verified bootstrap admin (`septian09maulana@gmail.com`). Shared `/workspaces/{workspaceId}` and `/workspaces/{workspaceId}/members/{memberId}` documents NEVER store email/phone PII.
4. **Master Gate & Membership Subcollection**: Every operational subcollection (`itr_records`, `itr_report_records`, `so_report_records`, `intercompany_report_records`, `itr_list_records`, `stores`, `sessions`) requires the parent `/workspaces/{workspaceId}` document to exist AND the caller to be an enrolled member in `/workspaces/{workspaceId}/members/{request.auth.uid}` (or workspace owner / verified bootstrap admin).
5. **Share Live Enrollment**: Any verified Google user with a workspace code may join an existing workspace whose `joinMode == 'open'` by creating their own `/workspaces/{workspaceId}/members/{request.auth.uid}` document with `role == 'member'` (never `'owner'`). Listing `/workspaces` globally is restricted to workspaces owned by the caller so arbitrary codes cannot be scraped.
6. **Immutability & Server Timestamps**: `ownerId`, `workspaceId`, `uid`, `createdAt`, and `joinedAt` are strictly immutable after creation. All `createdAt`, `joinedAt`, and `updatedAt` fields must equal `request.time`.
7. **Strict Keys & Volumetric Bounds**: Every entity validator enforces `hasAll`, `hasOnly`, `affectedKeys().hasOnly(...)` on update, `isValidId` regex `^[a-zA-Z0-9_\-]+$`, bounded string `.size()`, numeric types, and transfer status enum `['Open', 'TIn', 'Closed', 'Cancel Y', '']`.
8. **Secure List Queries**: `allow list` never invokes `get()` or `exists()` and always restricts `resource.data` (`resource.data.uid == request.auth.uid`, `resource.data.ownerId == request.auth.uid`, or `resource.data.workspaceId == workspaceId`).

## 2. The "Dirty Dozen" Payloads (All Must Return PERMISSION_DENIED)
1. **Unauthenticated read/write** (`request.auth == null`) on any collection.
2. **Unverified email spoof** (`email == 'septian09maulana@gmail.com'`, `email_verified == false`).
3. **Cross-user PII read** (`get /users/{otherUid}` by non-admin).
4. **Self-assigned admin privilege escalation** (`create /users/{uid}` with `role: 'admin'` by non-admin).
5. **Self-assigned workspace owner escalation** (`create /workspaces/{ws}/members/{uid}` with `role: 'owner'` when caller is not workspace `ownerId`).
6. **Join closed workspace attack** (`create /workspaces/{ws}/members/{uid}` when parent `joinMode == 'closed'`).
7. **Shadow field injection** (`create` or `update` with extra ghost key `isAdmin: true`).
8. **Owner/workspace spoofing** (`create` record with `ownerId != request.auth.uid` or `workspaceId != path workspaceId`).
9. **Immutable field mutation** (`update` modifying `ownerId`, `workspaceId`, `createdAt`, or `joinedAt`).
10. **Client-forged timestamp** (`createdAt != request.time` or `updatedAt != request.time`).
11. **Path ID poisoning & Denial-of-Wallet string overflow** (`recordId` with spaces/slashes or `remarks.size() > 500`).
12. **Non-member write to shared workspace** (`create`/`update`/`delete` on `/workspaces/{ws}/itr_records/{id}` without existing `/members/{uid}`).
