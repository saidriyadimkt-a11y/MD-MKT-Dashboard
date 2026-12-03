# RetailPulse Firestore Security Specification

## 1. Data Invariants
1. **Owner-Only Isolation**: Every document in `/users/{userId}`, `/users/{userId}/aiSessions/{sessionId}`, `/users/{userId}/aiSessions/{sessionId}/messages/{messageId}`, and `/users/{userId}/retailWorkspaces/{workspaceId}` strictly belongs to `userId == request.auth.uid` with `request.auth.token.email_verified == true`.
2. **Master Gate Sync**: Writing to `/users/{userId}/aiSessions/{sessionId}/messages/{messageId}` validates parent `/users/{userId}/aiSessions/{sessionId}` ownership via `get(...)` and verifies `incoming().sessionId == sessionId` and `incoming().userId == userId`.
3. **Strict Shape & Size Bounds**: Every write validates exact allowed keys (`hasAll` & `hasOnly`), string max lengths, array max lengths (including `appUsers <= 100`), and server-side timestamps (`request.time`).
4. **Immortal Ownership & Creation Time**: `uid`, `userId`, `sessionId`, and `createdAt` cannot be modified after creation.

## 2. Dirty Dozen Adversarial Payloads (Expected: PERMISSION_DENIED)
1. Unauthenticated read/write to `/users/u1`
2. Cross-user read on `/users/u2/aiSessions/s1` while signed in as `u1`
3. Unverified email token (`email_verified: false`) writing `/users/u1`
4. Shadow field injection (`{ ..., isAdmin: true }`) on `/users/u1`
5. Identity spoofing (`{ uid: "u2", ... }`) inside `/users/u1`
6. Oversized document ID (`1500 chars` or invalid characters `foo/bar`) in `{sessionId}`
7. Oversized `content` string (`> 40000 chars`) in `AiMessage`
8. Fake client timestamp (`createdAt != request.time`) on create
9. Mutating `createdAt` or `userId` on `AiSession` update
10. Unbounded `groundingSources` array (`> 10 items`) in `AiMessage`
11. Invalid `role` enum (`"system"`) in `AiMessage`
12. Orphaned `AiMessage` referencing a non-existent or unowned parent `AiSession`
