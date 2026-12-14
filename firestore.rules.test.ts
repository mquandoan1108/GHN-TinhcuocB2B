/**
 * Verification specification for the "Dirty Dozen" adversarial payloads against firestore.rules.
 * Designed for execution with @firebase/rules-unit-testing when a local Firestore emulator is attached.
 */
export const dirtyDozenCases = [
  { name: '01. Unauthenticated read on customerProfiles', expected: 'PERMISSION_DENIED' },
  { name: '02. Unverified email create on customerProfiles', expected: 'PERMISSION_DENIED' },
  { name: '03. Non-member verified user list on customerProfiles', expected: 'PERMISSION_DENIED' },
  { name: '04. Non-admin team member list on allowedMembers (PII)', expected: 'PERMISSION_DENIED' },
  { name: '05. Non-admin team member create on allowedMembers', expected: 'PERMISSION_DENIED' },
  { name: '06. Shadow update injecting ghost field isVerified on customerProfiles', expected: 'PERMISSION_DENIED' },
  { name: '07. Forged createdByUid on customerProfiles create', expected: 'PERMISSION_DENIED' },
  { name: '08. Immutable createdAt mutation on customerProfiles update', expected: 'PERMISSION_DENIED' },
  { name: '09. Forged updatedAt timestamp != request.time', expected: 'PERMISSION_DENIED' },
  { name: '10. Oversized MKH or malformed profileId path poisoning', expected: 'PERMISSION_DENIED' },
  { name: '11. Orphaned chunk create when parent profile does not exist', expected: 'PERMISSION_DENIED' },
  { name: '12. Invalid errorLog source enum or oversized reasonOrRule', expected: 'PERMISSION_DENIED' },
] as const;
