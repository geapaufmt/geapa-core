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

  // Replay with updated expected revision or existing value is idempotent / CAS protected
  const casRun = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: phoneManifest,
    approvedManifestSha256: digest,
    approvalRef: 'APR_DEV_CADASTRAL',
    now: now + 1000,
    Timestamp
  });
  assert.equal(casRun.applied, 0);
  assert.equal(casRun.conflicts, 1);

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

  // Replay matching current revision 3 -> ALREADY_CONSISTENT (idempotent noop)
  courseManifest.records[0].expectedProfileRevision = 3;
  const cReplay = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: courseManifest,
    approvalRef: 'APR_DEV_COURSE',
    now: now + 3000,
    Timestamp
  });
  assert.equal(cReplay.applied, 0);
  assert.equal(cReplay.conflicts, 0);
  assert.equal(cReplay.noop, 1);
});
