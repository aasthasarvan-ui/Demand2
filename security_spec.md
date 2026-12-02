# GaadiDispatch — Firestore Security Specification (Phase 0)

## 1. Data Invariants & Access Matrix
- **Bootstrapped Admin**: `request.auth.token.email == "sahni.harmesh@gmail.com" && request.auth.token.email_verified == true`.
- **Verified Authentication**: All write operations require `request.auth != null && request.auth.token.email_verified == true`.
- **Default Deny**: All unspecified paths fall through to `match /{document=**} { allow read, write: if false; }`.

### Collection Rules Summary
1. `/users/{userId}`
   - Contains private PII (`email`, `displayName`).
   - `get`: `isOwner(userId) || isAdmin()`.
   - `list`: `isAdmin()` only (prevents user enumeration).
   - `create`: `isVerifiedOwner(userId)`, `role == 'operator'` (unless `isAdmin()`), `uid == userId`, strict `hasOnly`, `createdAt == request.time`, `updatedAt == request.time`.
   - `update`: `isVerifiedOwner(userId) || isAdmin()`, immutable `uid`, `createdAt`, and non-admins cannot change `role`.
   - `delete`: `isAdmin()`.

2. `/workspaces/{workspaceId}`
   - `get`: `isWorkspaceMember(workspaceId) || resource.data.ownerId == request.auth.uid || isAdmin()`.
   - `list`: `isSignedIn() && (isAdmin() || resource.data.ownerId == request.auth.uid || request.auth.uid in resource.data.memberUids)` — **ZERO `get()`/`exists()` inside `allow list`**.
   - `create`: `isVerifiedUser() && incoming().ownerId == request.auth.uid && incoming().memberUids == [request.auth.uid]`, bounded fields, `createdAt == request.time`, `updatedAt == request.time`.
   - `update`:
     - Workspace members (`isWorkspaceMember(workspaceId)`) can update sync state (`colorCounter`, `defaultBagWeightKg`, `pendingShardCount`, `archiveShardCount`, `lastSyncedBy`, `updatedAt`, and owner/admin can update `name`/`memberUids`), while `ownerId`, `joinCode`, and `createdAt` remain strictly immutable.
     - Verified user joining with a valid `members/{uid}` document can ONLY append their own UID to `memberUids` (size `<= 20`) and update `updatedAt`.
   - `delete`: `isVerifiedUser() && (resource.data.ownerId == request.auth.uid || isAdmin())`.

3. `/workspaces/{workspaceId}/members/{memberUid}` (Master Gate Subcollection)
   - `get`: `isSignedIn() && (isOwner(memberUid) || isWorkspaceOwner(workspaceId) || isAdmin())`.
   - `list`: `isSignedIn() && (isAdmin() || resource.data.workspaceOwnerId == request.auth.uid || resource.data.uid == request.auth.uid)` — **ZERO `get()`/`exists()` inside `allow list`**.
   - `create`: `isVerifiedOwner(memberUid)` with parent `get()` verification:
     - `role == 'owner'` ONLY if parent `workspace.ownerId == request.auth.uid`.
     - `role == 'operator'` ONLY if `incoming().joinCode == parentWorkspace.joinCode` and `incoming().workspaceOwnerId == parentWorkspace.ownerId`.
   - `update`: `isVerifiedOwner(memberUid)` for `displayName` + `updatedAt` only (immutable `uid`, `role`, `workspaceOwnerId`, `joinCode`, `createdAt`).
   - `delete`: `isVerifiedUser() && (isOwner(memberUid) || isWorkspaceOwner(workspaceId) || isAdmin())`.

4. `/workspaces/{workspaceId}/shards/{shardId}`
   - Stores operational dispatch data (`pending_0..N`, `archive_0..N`, `meta_0` containing driver mobile numbers).
   - `get`: `isSignedIn() && (isWorkspaceMember(workspaceId) || isWorkspaceOwner(workspaceId) || isAdmin())`.
   - `list`: `false` (deterministic document IDs only; prevents collection scraping and list cost).
   - `create` / `update`: `isVerifiedUser() && (isWorkspaceMember(workspaceId) || isWorkspaceOwner(workspaceId) || isAdmin())`, strict bounds (`payloadJson.size() <= 450000`, `shardIndex >= 0 && shardIndex <= 19`, `itemCount >= 0 && itemCount <= 1000`, `shardType in ['pending', 'archive', 'meta']`), `updatedBy == request.auth.uid`, immutable `shardType`, `shardIndex`, `createdAt`.
   - `delete`: `isVerifiedUser() && (isWorkspaceMember(workspaceId) || isWorkspaceOwner(workspaceId) || isAdmin())`.

5. `/workspaceInvites/{joinCode}`
   - Non-PII lookup (`joinCode`, `workspaceId`, `workspaceName`, `ownerId`, `createdAt`, `updatedAt`).
   - `get`: `isSignedIn()` (must know exact secret `joinCode` to look up).
   - `list`: `false` (strictly prevents enumerating invite codes).
   - `create`: `isVerifiedUser() && incoming().ownerId == request.auth.uid && incoming().joinCode == joinCode`.
   - `update`: `false` (immutable invite mappings; recreate if needed).
   - `delete`: `isVerifiedUser() && (resource.data.ownerId == request.auth.uid || isAdmin())`.

## 2. Adversarial Test Vectors ("Dirty Dozen")
1. **Unauthenticated read of shards/workspaces/users**: Rejected (`request.auth == null`).
2. **Unverified email write**: Rejected (`email_verified != true`).
3. **Self-promotion to admin on `/users/{uid}`**: Rejected (`role` must be `'operator'` unless `isAdmin()`).
4. **Role escalation on `/workspaces/{id}/members/{uid}` (`role: 'owner'`) by non-owner**: Rejected via parent `get()` checking `workspace.ownerId == request.auth.uid`.
5. **Joining workspace with fake/guessed `joinCode`**: Rejected via parent `get()` checking `incoming().joinCode == workspace.joinCode`.
6. **Enumerating `/workspaceInvites` via `list`**: Rejected (`allow list: if false`).
7. **Enumerating `/users` via `list` by non-admin**: Rejected (`allow list: if isAdmin()`).
8. **Shadow update mutating `ownerId`, `joinCode`, or `createdAt`**: Rejected via explicit immutability checks.
9. **Spoofed timestamp (`createdAt` or `updatedAt` != `request.time`)**: Rejected.
10. **Oversized shard payload (`payloadJson.size() > 450000`) or negative `colorCounter`**: Rejected via strict type & range bounds.
11. **Injecting unexpected/rogue fields (e.g., `isAdmin: true`)**: Rejected via `hasOnly([...])`.
12. **Reading another team's `meta_0` shard (containing driver mobile numbers)**: Rejected because caller is neither member nor owner of that workspace.
