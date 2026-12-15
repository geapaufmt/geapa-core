'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');
const { seed } = require('./fixtures.cjs');
const { decode } = require('../src/firestore.cjs');
const {
  MANIFEST_SCHEMA,
  computeCadastralManifestDigest,
  planCadastralDryRun,
  applyCadastralRegularization,
  repairCurrentStateTechnicalAccount,
  validateApplyOptions
} = require('../scripts/member-cadastral-regularization-manifest.cjs');

function makeMemoryDb(initialDocs) {
  const docs = { ...initialDocs };
  let writes = 0;
  const snap = p => ({
    exists: Object.prototype.hasOwnProperty.call(docs, p),
    id: p.split('/').pop(),
    ref: { path: p },
    data: () => docs[p]
  });
  return {
    docs,
    get writeCount() { return writes; },
    doc: p => ({ path: p, async get() { return snap(p); } }),
    async getAll(...refs) { return refs.map(r => snap(r.path)); },
    async runTransaction(fn) {
      const pending = [];
      const tx = {
        async get(ref) { return snap(ref.path); },
        async getAll(...refs) { return refs.map(r => snap(r.path)); },
        set(ref, data) { pending.push({ path: ref.path, data }); }
      };
      const out = await fn(tx);
      for (const w of pending) {
        docs[w.path] = w.data;
        writes++;
      }
      return out;
    }
  };
}

function makeSyntheticBase() {
  const s = seed();
  const docs = Object.fromEntries(Object.entries(s.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  const p1 = 'PES-000001';
  const p2 = 'PES-000002';
  docs['memberIdentities/' + p2] = { ...docs['memberIdentities/' + p1], idPessoa: p2, id: p2, displayName: 'Second Synthetic Person' };
  docs['memberPrivateProfiles/' + p2] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: p2,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p2,
    contactEmail: 'p2@example.invalid',
    academicReference: '',
    phone: '+5566999112233',
    phoneConfirmationStatus: 'CONFIRMED'
  };
  docs['memberAggregateHeads/' + p2] = {
    ...docs['memberAggregateHeads/' + p1],
    id: p2,
    revision: 1,
    paths: ['memberIdentities/' + p2, 'memberPrivateProfiles/' + p2]
  };
  docs['memberPrivateProfiles/' + p1] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: p1,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p1,
    contactEmail: 'p1@example.invalid',
    academicReference: ''
  };
  docs['memberCourseCatalog/AGRONOMIA_UFMT_SINOP'] = {
    schemaVersion: 'member-course-v1',
    id: 'AGRONOMIA_UFMT_SINOP',
    revision: 1,
    name: 'Agronomia',
    institution: 'UFMT',
    campus: 'Sinop',
    active: true
  };
  return { docs, now: Date.now() };
}

test('cadastral CAS manifest applier: dry-run has zero writes, preserves titular confirmed values, enforces CAS and replays idempotently', async () => {
  const { docs, now } = makeSyntheticBase();
  const db = makeMemoryDb(docs);

  const phoneManifest = {
    schemaVersion: MANIFEST_SCHEMA,
    kind: 'PHONE_E164',
    records: [
      {
        personId: 'PES-000001',
        institutionalCode: 'GEAPA-000001',
        state: 'MEMBRO_EFETIVO',
        expectedProfileRevision: 1,
        classification: 'REQUIRES_CONFIRMATION',
        proposedPatch: { phone: '+5566999001122', phoneConfirmationStatus: 'HISTORICAL_UNCONFIRMED' }
      },
      {
        personId: 'PES-000002',
        institutionalCode: 'GEAPA-000002',
        state: 'MEMBRO_EFETIVO',
        expectedProfileRevision: 1,
        classification: 'REQUIRES_CONFIRMATION',
        proposedPatch: { phone: '+5566999009999', phoneConfirmationStatus: 'HISTORICAL_UNCONFIRMED' }
      }
    ]
  };

  // Dry-run plans PES-000001 APPLY and preserves PES-000002 confirmed phone with zero writes
  const dry = await planCadastralDryRun(db, phoneManifest);
  assert.equal(db.writeCount, 0);
  assert.equal(dry.counts.apply, 1);
  assert.equal(dry.counts.skipTitularPreserved, 1);

  // PROD safety gate blocks without explicit flags
  assert.throws(() => validateApplyOptions('portal-geapa', { approvedManifest: phoneManifest }), /PROD_CADASTRAL_APPLY_BLOCKED/);
  const digest = computeCadastralManifestDigest(phoneManifest);
  assert.throws(() =>
    validateApplyOptions('portal-geapa', {
      approvedManifest: phoneManifest,
      authorizeProd: true,
      confirmEnvironment: 'PROD',
      approvalRef: 'APR_TEST_01',
      approvedManifestSha256: '0'.repeat(64)
    }), /DIGEST_MISMATCH/);

  // Apply in DEV succeeds and updates canonical private profile + projections + fence
  const firstRun = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: phoneManifest,
    approvedManifestSha256: digest,
    approvalRef: 'APR_DEV_CADASTRAL',
    now,
    Timestamp
  });
  assert.equal(firstRun.applied, 1);
  assert.equal(firstRun.skippedPreserved, 1);
  assert.equal(db.docs['memberPrivateProfiles/PES-000001'].phone, '+5566999001122');
  assert.equal(db.docs['memberPrivateProfiles/PES-000001'].phoneConfirmationStatus, 'HISTORICAL_UNCONFIRMED');
  assert.equal(db.docs['memberPrivateProfiles/PES-000001'].revision, 2);
  assert.equal(db.docs['memberPrivateProfiles/PES-000002'].phone, '+5566999112233');

  // Idempotent replay of the already-applied manifest produces zero writes and zero conflicts
  const replayRun = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: phoneManifest,
    approvedManifestSha256: digest,
    approvalRef: 'APR_DEV_CADASTRAL',
    now: now + 1000,
    Timestamp
  });
  assert.equal(replayRun.applied, 0);
  assert.equal(replayRun.conflicts, 0);
  assert.equal(db.docs['memberPrivateProfiles/PES-000001'].revision, 2);

  // Stale expectedProfileRevision under a new operation fails CAS without overwriting
  const staleCasManifest = {
    schemaVersion: MANIFEST_SCHEMA,
    kind: 'PHONE_E164',
    records: [
      {
        personId: 'PES-000001',
        institutionalCode: 'GEAPA-000001',
        state: 'MEMBRO_EFETIVO',
        expectedProfileRevision: 99,
        classification: 'REQUIRES_CONFIRMATION',
        proposedPatch: { phone: '+5566999007777', phoneConfirmationStatus: 'HISTORICAL_UNCONFIRMED' }
      }
    ]
  };
  const staleDigest = computeCadastralManifestDigest(staleCasManifest);
  const casConflictRun = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: staleCasManifest,
    approvedManifestSha256: staleDigest,
    approvalRef: 'APR_DEV_CADASTRAL_STALE',
    now: now + 1500,
    Timestamp
  });
  assert.equal(casConflictRun.applied, 0);
  assert.equal(casConflictRun.conflicts, 1);
  assert.equal(db.docs['memberPrivateProfiles/PES-000001'].phone, '+5566999001122');
  assert.equal(db.docs['memberPrivateProfiles/PES-000001'].revision, 2);

  const courseManifest = {
    schemaVersion: MANIFEST_SCHEMA,
    kind: 'COURSE_RGA',
    records: [
      {
        personId: 'PES-000001',
        institutionalCode: 'GEAPA-000001',
        state: 'MEMBRO_EFETIVO',
        expectedProfileRevision: 2,
        classification: 'RECOVERABLE',
        proposedPatch: { courseId: 'AGRONOMIA_UFMT_SINOP' }
      }
    ]
  };
  const cRun = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: courseManifest,
    approvalRef: 'APR_DEV_COURSE',
    now: now + 2000,
    Timestamp
  });
  assert.equal(cRun.applied, 1);
  assert.equal(db.docs['memberPrivateProfiles/PES-000001'].courseId, 'AGRONOMIA_UFMT_SINOP');
  assert.equal(db.docs['memberPrivateProfiles/PES-000001'].revision, 3);
  assert.equal('memberSelfProfiles/PES-000001' in db.docs, false);

  // Idempotent replay with original expectedProfileRevision (2) recognizes prior apply & preserves audit totals
  const cReplay = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: courseManifest,
    approvalRef: 'APR_DEV_COURSE',
    now: now + 3000,
    Timestamp
  });
  assert.equal(cReplay.applied, 0);
  assert.equal(cReplay.conflicts, 0);
  assert.equal(cReplay.noop, 1);
  assert.equal(db.docs['memberAudit/' + cReplay.auditId].applied, 1);

  // Missing expectedProfileRevision cannot bypass CAS
  const noRevManifest = {
    schemaVersion: MANIFEST_SCHEMA,
    kind: 'LATTES_URL',
    records: [
      { personId: 'PES-000001', institutionalCode: 'GEAPA-000001', state: 'MEMBRO_EFETIVO', classification: 'RECOVERABLE', proposedPatch: { lattes: 'https://lattes.cnpq.br/1234567890123456' } }
    ]
  };
  const noRevDry = await planCadastralDryRun(db, noRevManifest);
  assert.equal(noRevDry.counts.casConflict, 1);
  assert.equal(noRevDry.counts.apply, 0);

  // BIRTHPLACE_IBGE preserves existing conflicting birthCity and detects paused M13 authority per tx
  db.docs['memberPrivateProfiles/PES-000001'].birthCity = 'Cuiabá';
  const bpConflictManifest = {
    schemaVersion: MANIFEST_SCHEMA,
    kind: 'BIRTHPLACE_IBGE',
    records: [
      { personId: 'PES-000001', institutionalCode: 'GEAPA-000001', state: 'MEMBRO_EFETIVO', expectedProfileRevision: 3, classification: 'RECOVERABLE', proposedPatch: { birthplace: { countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909', municipalityName: 'Sinop', isCustom: false } } }
    ]
  };
  const bpRun = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: bpConflictManifest,
    approvalRef: 'APR_DEV_BP',
    now: now + 4000,
    Timestamp
  });
  assert.equal(bpRun.applied, 0);
  assert.equal(bpRun.skippedPreserved, 1);
  assert.equal(db.docs['memberPrivateProfiles/PES-000001'].birthCity, 'Cuiabá');

  db.docs['memberAuthorityControl/MEMBERS'].mode = 'PAUSED';
  await assert.rejects(applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: bpConflictManifest,
    approvalRef: 'APR_DEV_PAUSED',
    now: now + 5000,
    Timestamp
  }), /M13_AUTHORITY_DENIED/);
});

test('cadastral regularization preserves technicalAccount on memberCurrentStates, syncs portalAccessStatus, and supports idempotent forward-fix repair', async () => {
  const { docs, now } = makeSyntheticBase();
  docs['portalAccessStatus/PES-000001/state/current'] = {
    schemaVersion: 'portal-access-status-v1',
    status: 'ACTIVE',
    updatedAt: Timestamp.fromMillis(now - 5000),
    validUntil: Timestamp.fromMillis(now + 86400000)
  };
  const db = makeMemoryDb(docs);

  const semManifest = {
    schemaVersion: MANIFEST_SCHEMA,
    kind: 'PHONE_E164',
    records: [
      {
        personId: 'PES-000001',
        institutionalCode: 'GEAPA-000001',
        state: 'MEMBRO_EFETIVO',
        expectedProfileRevision: 1,
        classification: 'REQUIRES_CONFIRMATION',
        proposedPatch: { phone: '+5566999001122', phoneConfirmationStatus: 'HISTORICAL_UNCONFIRMED' }
      }
    ]
  };
  const digest = computeCadastralManifestDigest(semManifest);
  const run1 = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: semManifest,
    approvedManifestSha256: digest,
    approvalRef: 'APR_DEV_TA_CHECK',
    now,
    Timestamp
  });
  assert.equal(run1.applied, 1);
  assert.equal(db.docs['memberCurrentStates/PES-000001'].technicalAccount, false);
  const syncedPas = db.docs['portalAccessStatus/PES-000001/state/current'];
  assert.equal(syncedPas.status, 'ACTIVE');
  assert.equal(syncedPas.updatedAt.toMillis(), db.docs['memberCurrentStates/PES-000001'].asOf.toMillis());

  // Simulate historical missing technicalAccount + stale portalAccessStatus.updatedAt regression
  delete db.docs['memberCurrentStates/PES-000001'].technicalAccount;
  db.docs['portalAccessStatus/PES-000001/state/current'] = {
    ...syncedPas,
    updatedAt: Timestamp.fromMillis(now - 9000)
  };
  const repairDry = await repairCurrentStateTechnicalAccount(db, 'geapa-convergencia-dev', {
    approvedManifest: semManifest,
    apply: false
  });
  assert.equal(repairDry.toRepair, 1);
  assert.equal(repairDry.toRepairTechnicalAccount, 1);
  assert.equal(repairDry.toRepairAccessStatus, 1);
  assert.equal(repairDry.repaired, 0);
  assert.equal('technicalAccount' in db.docs['memberCurrentStates/PES-000001'], false);

  // PROD gate blocks repair without authorization
  await assert.rejects(repairCurrentStateTechnicalAccount(db, 'portal-geapa', {
    approvedManifest: semManifest,
    apply: true
  }), /PROD_CADASTRAL_APPLY_BLOCKED/);

  const repairApply = await repairCurrentStateTechnicalAccount(db, 'geapa-convergencia-dev', {
    approvedManifest: semManifest,
    apply: true,
    approvalRef: 'APR_DEV_TA_REPAIR',
    approvedManifestSha256: digest,
    now: now + 1000,
    Timestamp
  });
  assert.equal(repairApply.repaired, 1);
  assert.equal(repairApply.repairedTechnicalAccount, 1);
  assert.equal(repairApply.repairedAccessStatus, 1);
  assert.equal(db.docs['memberCurrentStates/PES-000001'].technicalAccount, false);
  assert.equal(
    db.docs['portalAccessStatus/PES-000001/state/current'].updatedAt.toMillis(),
    db.docs['memberCurrentStates/PES-000001'].asOf.toMillis()
  );
  assert.equal(db.docs['memberAudit/' + repairApply.auditId].repaired, 1);

  const repairReplay = await repairCurrentStateTechnicalAccount(db, 'geapa-convergencia-dev', {
    approvedManifest: semManifest,
    apply: true,
    approvalRef: 'APR_DEV_TA_REPAIR',
    approvedManifestSha256: digest,
    now: now + 2000,
    Timestamp
  });
  assert.equal(repairReplay.repaired, 0);
  assert.equal(repairReplay.alreadyConsistent, 1);
  assert.equal(db.docs['memberAudit/' + repairApply.auditId].repaired, 1);
});

test('dry-run distinguishes idempotent replay after prior apply from real concurrent CAS conflicts', async () => {
  const { docs, now } = makeSyntheticBase();
  const db = makeMemoryDb(docs);
  const manifest = {
    schemaVersion: MANIFEST_SCHEMA,
    kind: 'CONSOLIDATED_MULTI_FIELD',
    records: [
      {
        personId: 'PES-000001',
        institutionalCode: 'GEAPA-000001',
        state: 'MEMBRO_EFETIVO',
        expectedProfileRevision: 1,
        fields: [
          {
            kind: 'PHONE_E164',
            classification: 'REQUIRES_CONFIRMATION',
            proposedPatch: { phone: '+5566999001122', phoneConfirmationStatus: 'HISTORICAL_UNCONFIRMED' }
          },
          {
            kind: 'COURSE_RGA',
            classification: 'RECOVERABLE',
            proposedPatch: { courseId: 'AGRONOMIA_UFMT_SINOP' }
          }
        ]
      }
    ]
  };
  const digest = computeCadastralManifestDigest(manifest);
  await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: manifest,
    approvedManifestSha256: digest,
    approvalRef: 'APR_DRY_REPLAY',
    now,
    Timestamp
  });

  // Dry-run with projectId + approvalRef recognizes prior apply -> ALREADY_CONSISTENT, 0 conflicts
  const dryReplay = await planCadastralDryRun(db, manifest, {
    projectId: 'geapa-convergencia-dev',
    approvalRef: 'APR_DRY_REPLAY'
  });
  assert.equal(dryReplay.counts.casConflict, 0);
  assert.equal(dryReplay.counts.alreadyConsistent, 1);
  assert.equal(dryReplay.previouslyAppliedCount, 1);

  // Real concurrent drift (revision 2 -> 3 by another mutation) MUST still report CAS_REVISION_CONFLICT
  db.docs['memberPrivateProfiles/PES-000001'].revision = 3;
  const dryRealConflict = await planCadastralDryRun(db, manifest, {
    projectId: 'geapa-convergencia-dev',
    approvalRef: 'APR_DRY_REPLAY'
  });
  assert.equal(dryRealConflict.counts.casConflict, 1);
  assert.equal(dryRealConflict.counts.alreadyConsistent, 0);
});
