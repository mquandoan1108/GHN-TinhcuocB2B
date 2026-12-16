# Firestore Security Specification (`security_spec.md`)

## 1. Data Invariants

1. **Verified Team Gate**: Unauthenticated users and users with `email_verified != true` cannot read, list, create, update, or delete any document in `allowedMembers`, `customerProfiles`, `chunks`, or `errorLogs`.
2. **Email Allowlist Enforcement**: Only the bootstrapped admins (`doanminhquan1108@gmail.com`, `minhquantyt1108@gmail.com`) or users whose verified lowercase email exists as a document in `/allowedMembers/{email}` can read or write shared team collections (`customerProfiles`, `chunks`, `errorLogs`, `confirmedDiscrepancyRules`).
3. **PII Isolation on `allowedMembers`**: Only admins can list or modify `/allowedMembers`. Non-admin signed-in users may only `get` their own `/allowedMembers/$(callerEmail)` record to check access status.
4. **Master Gate on `chunks`**: A chunk in `/customerProfiles/{profileId}/chunks/{chunkId}` can only be created, read, or deleted if the parent `/customerProfiles/{profileId}` document exists (or `existsAfter` during atomic batch creation) and `chunk.profileId == profileId`.
5. **Immutable Audit & Strict Schema**: Every write uses explicit `hasAll`/`hasOnly` field sets, strict `.size()` limits, server timestamps (`request.time`), immutable `createdAt`/`createdByUid`/`addedByUid`, and action-scoped `affectedKeys().hasOnly(...)` on updates.

## 2. The "Dirty Dozen" Payloads

1. Unauthenticated `get` / `list` on `/customerProfiles` -> `PERMISSION_DENIED`.
2. Signed-in user with `email_verified: false` attempting `create` on `/customerProfiles/{id}` -> `PERMISSION_DENIED`.
3. Signed-in verified user NOT in `/allowedMembers` attempting `list` on `/customerProfiles` -> `PERMISSION_DENIED`.
4. Non-admin team member attempting `list` on `/allowedMembers` -> `PERMISSION_DENIED` (PII protection).
5. Non-admin team member attempting `create` / `delete` on `/allowedMembers/{email}` -> `PERMISSION_DENIED`.
6. Approved member sending a "Shadow Update" adding ghost field `isVerified: true` to `/customerProfiles/{id}` -> `PERMISSION_DENIED`.
7. Approved member forging `createdByUid` to another UID on `create` -> `PERMISSION_DENIED`.
8. Approved member attempting to mutate immutable `createdAt` or `createdByUid` during `update` -> `PERMISSION_DENIED`.
9. Client forging past/future `updatedAt` timestamp (`updatedAt != request.time`) -> `PERMISSION_DENIED`.
10. Resource poisoning with oversized `mkh` (> 120 chars) or oversized `profileId` (> 128 chars) or invalid ID characters (`../`) -> `PERMISSION_DENIED`.
11. Orphaned chunk write to `/customerProfiles/nonexistent/chunks/0` when parent profile does not exist -> `PERMISSION_DENIED`.
12. `errorLogs` write with invalid `source` enum (`'hacked'`) or oversized `reasonOrRule` (> 2000 chars) -> `PERMISSION_DENIED`.
