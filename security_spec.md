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
   - `create`: `isVerifiedOwner(userId)`, `role == 'operator'` (unless `isAdmin()`), `accountStatus` omitted or `'active'` (unless `isAdmin()`), `uid == userId`, strict `hasAll`/`hasOnly`, `createdAt == request.time`, `updatedAt == request.time`.
   - `update`: `isVerifiedOwner(userId) || isAdmin()`, immutable `uid`, `createdAt`, non-admins can only touch `displayName`, `email`, `activeWorkspaceId`, `lastLoginAt`, `updatedAt` and cannot escalate `role` or `accountStatus`.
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

6. `/appSettings/{settingId}` (Non-PII Global Auth Policy)
   - Only document `settingId == "authPolicy"` is exposed. Zero PII stored (`requireLoginOnStartup`, `updatedBy`, `updatedAt`).
   - `get`: `settingId == "authPolicy"` (readable before sign-in so mobile/PC clients enforce global startup login lock immediately).
   - `list`: `false`.
   - `create`, `update`: `settingId == "authPolicy" && isAdmin() && isValidAppAuthPolicy()` with strict `hasAll`/`hasOnly`, `updatedBy == request.auth.uid`, and `updatedAt == request.time`.
   - `delete`: `false`.

7. `/workspaces/{workspaceId}/botRelay/{relayId}` (Remote SAP Bot Relay — fixed `relayId == 'vl01n'`)
   - `get`: `isValidId(relayId) && relayId == 'vl01n' && isSignedIn() && (isWorkspaceMember(workspaceId) || isWorkspaceOwner(workspaceId) || isAdmin())`.
   - `list`: `false` (deterministic document `vl01n` only).
   - `create`, `update`: `isValidId(relayId) && relayId == 'vl01n' && isAccountEnabled() && (isWorkspaceMember(workspaceId) || isWorkspaceOwner(workspaceId) || isAdmin()) && isValidBotRelayShape(workspaceId, relayId)` with strict `hasAll`/`hasOnly`, allowlisted `commandAction` enum, bounded strings/integers, `updatedBy == request.auth.uid`, immutable `relayId`/`workspaceId`/`createdAt`, and `updatedAt == request.time`.
   - `delete`: `isAccountEnabled() && (isWorkspaceOwner(workspaceId) || isAdmin())`.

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
13. **Non-admin tampering with `/appSettings/authPolicy` to disable startup login**: Rejected (`isAdmin()` required).
14. **Cross-workspace Remote Bot hijack (`botRelay/vl01n` command injection by non-member)**: Rejected because caller is not in `/workspaces/{workspaceId}/members/{uid}`.
