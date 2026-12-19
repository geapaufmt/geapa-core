'use strict';

const { test, after } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const savedEnv = {};
const emuEnv = {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197',
  GEAPA_MEMBERS_ENABLED: 'true',
  GEAPA_ACT_READERS_ENABLED: 'true'
};
for (const [k, v] of Object.entries(emuEnv)) {
  savedEnv[k] = process.env[k];
  if (!process.env[k]) process.env[k] = v;
}
after(() => {
  for (const [k, v] of Object.entries(savedEnv)) {
    if (v === undefined) delete process.env[k];
    else process.env[k] = v;
  }
});

const { Timestamp } = require('firebase-admin/firestore');
const { createDomain } = require('../src/domain.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { PROJECT, DEMO } = require('../src/environment.cjs');
const { seed } = require('./fixtures.cjs');
const {
  evaluateRetentionReadiness,
  runSyntheticPurge,
  runPostRestoreSuppression
} = require('../src/retention-prep.cjs');
const {
  assertZeroPiiLedger,
  buildLedger,
  mergeLedgerEntries,
  writeLedgerFile,
  readLedgerFile
} = require('../src/retention-ledger.cjs');
const { computeManifestDigest } = require('../scripts/retention-command-collector.cjs');

const op = s => crypto.createHash('sha256').update(s).digest('hex').slice(0, 32);
const sha = v => crypto.createHash('sha256').update(JSON.stringify(v)).digest('hex');

function makeMemoryDb(docs) {
  const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
  const deepEq = (x, y) => JSON.stringify(x) === JSON.stringify(y);
  function filterMatch(data, wheres) {
    return wheres.every(w => {
      if (w.op === '==' || w.op === 'EQUAL') {
        const val = data?.[w.field];
        return val === w.value || (val && w.value && typeof val === 'object' && deepEq(val, w.value));
      }
      return true;
    });
  }
  function makeQuery(collection, wheres = [], limitVal = 500, startAfterPath = null) {
    return {
      where(field, opName, value) { return makeQuery(collection, [...wheres, { field, op: opName, value }], limitVal, startAfterPath); },
      orderBy() { return makeQuery(collection, wheres, limitVal, startAfterPath); },
      startAfter(cursor) { return makeQuery(collection, wheres, limitVal, cursor?.ref?.path || cursor?.path || null); },
      limit(n) { return makeQuery(collection, wheres, n, startAfterPath); },
      async get() {
        const prefix = collection + '/';
        const matched = Object.entries(docs)
          .filter(([k]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/'))
          .sort(([aKey], [bKey]) => (aKey < bKey ? -1 : aKey > bKey ? 1 : 0))
          .filter(([k, v]) => v && filterMatch(v, wheres) && (!startAfterPath || k > startAfterPath))
          .slice(0, limitVal)
          .map(([k, v]) => ({ id: k.slice(prefix.length), ref: { path: k }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) }));
        return { docs: matched, size: matched.length, empty: matched.length === 0 };
      }
    };
  }
  return {
    projectId: DEMO || PROJECT,
    collection: col => makeQuery(col),
    doc: pathStr => ({
      path: pathStr,
      async get() {
        const v = docs[pathStr];
        return { exists: v !== undefined, ref: { path: pathStr }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
      }
    }),
    async getAll(...refs) {
      return refs.map(r => {
        const v = docs[r.path];
        return { exists: v !== undefined, ref: { path: r.path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
      });
    },
    async runTransaction(fn) {
      const staged = [];
      const tx = {
        get: async target => {
          if (target?.path) {
            const v = docs[target.path];
            return { exists: v !== undefined, ref: { path: target.path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
          }
          return target.get();
        },
        getAll: async (...refs) => refs.map(r => {
          const v = docs[r.path];
          return { exists: v !== undefined, ref: { path: r.path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
        }),
        set: (ref, data) => staged.push({ op: 'set', path: ref.path, data: cloneDoc(data) }),
        update: (ref, data) => staged.push({ op: 'update', path: ref.path, data: cloneDoc(data) }),
        delete: ref => staged.push({ op: 'delete', path: ref.path })
      };
      const out = await fn(tx);
      for (const s of staged) {
        if (s.op === 'delete') delete docs[s.path];
        else if (s.op === 'update') docs[s.path] = { ...(docs[s.path] || {}), ...s.data };
        else docs[s.path] = s.data;
      }
      return out;
    }
  };
}

function makeBaseDocs() {
  const s = seed();
  const docs = {};
  for (const [k, v] of Object.entries(s.docs)) docs[k] = decode({ mapValue: v });
  const now = s.now;
  docs['retentionPrepControl/current'] = {
    schemaVersion: 'retention-prep-control-v1',
    projectId: PROJECT,
    executor: 'SYNTHETIC_LOCAL',
    enabled: true,
    prodPurgeBlocked: true
  };
  docs['memberCourseCatalog/CRS_AGRO'] = {
    schemaVersion: 'member-course-catalog-v1',
    id: 'CRS_AGRO',
    revision: 1,
    active: true,
    name: 'Agronomia',
    institution: 'UFMT',
    campus: 'Sinop'
  };

  const cpfVal = '52998224725';
  const rgaVal = '202311101001';
  const emailVal = 'egresso.3d5@example.invalid';
  const cpfClaim = 'memberIdentifierClaims/' + sha({ kind: 'CPF', value: cpfVal });
  const rgaClaim = 'memberIdentifierClaims/' + sha({ kind: 'RGA', value: rgaVal });
  const emailClaim = 'memberIdentifierClaims/' + sha({ kind: 'EMAIL', value: emailVal });
  const apDigest = sha({ email: emailVal, rga: rgaVal });

  docs['memberIdentities/PES_3D5_OK'] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: 'PES_3D5_OK',
    revision: 1,
    origin: 'SYNTHETIC_3D5',
    idPessoa: 'PES_3D5_OK',
    institutionalCode: 'GEAPA-990801',
    displayName: 'Egresso Tres Cinco',
    givenNames: 'Egresso',
    familyNames: 'Tres Cinco',
    technicalAccount: false,
    active: true
  };
  docs['memberPrivateProfiles/PES_3D5_OK'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PES_3D5_OK',
    revision: 1,
    origin: 'SYNTHETIC_3D5',
    idPessoa: 'PES_3D5_OK',
    contactEmail: emailVal,
    academicReference: rgaVal,
    courseId: 'CRS_AGRO',
    entrySemester: '2023/1',
    entrySemesterSource: 'DECLARED'
  };
  docs['memberIdentifiers/ID_CPF_3D5'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_CPF_3D5', revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: 'PES_3D5_OK', kind: 'CPF', value: cpfVal, active: true };
  docs['memberIdentifiers/ID_RGA_3D5'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_RGA_3D5', revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: 'PES_3D5_OK', kind: 'RGA', value: rgaVal, active: true };
  docs['memberIdentifiers/ID_MAIL_3D5'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_MAIL_3D5', revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: 'PES_3D5_OK', kind: 'EMAIL', value: emailVal, active: true };
  docs[cpfClaim] = { idPessoa: 'PES_3D5_OK', identifierId: 'ID_CPF_3D5', kind: 'CPF', active: true };
  docs[rgaClaim] = { idPessoa: 'PES_3D5_OK', identifierId: 'ID_RGA_3D5', kind: 'RGA', active: true };
  docs[emailClaim] = { idPessoa: 'PES_3D5_OK', identifierId: 'ID_MAIL_3D5', kind: 'EMAIL', active: true };
  docs['memberLinks/L_3D5_OK'] = { schemaVersion: 'm1-memberLinks-v1', id: 'L_3D5_OK', revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: 'PES_3D5_OK', type: 'EGRESSO', startDate: '2026-06-01', endDate: null, exitDate: '2026-05-31' };
  docs['memberAggregateHeads/PES_3D5_OK'] = {
    schemaVersion: 'm11-head-v1',
    id: 'PES_3D5_OK',
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/PES_3D5_OK', 'memberPrivateProfiles/PES_3D5_OK', 'memberIdentifiers/ID_CPF_3D5', 'memberIdentifiers/ID_RGA_3D5', 'memberIdentifiers/ID_MAIL_3D5', 'memberLinks/L_3D5_OK']
  };
  docs['memberAdmissionApprovals/AP_3D5_OK'] = { schemaVersion: 'member-admission-approval-v1', id: 'AP_3D5_OK', personId: 'PES_3D5_OK', active: false, revision: 1, registrationDigest: apDigest };
  docs['memberAdmissionApprovalIndexes/AP_' + apDigest.slice(0, 40)] = { schemaVersion: 'member-admission-approval-index-v1', id: 'AP_' + apDigest.slice(0, 40), personId: 'PES_3D5_OK', revision: 1, registrationDigest: apDigest, approvalIds: ['AP_3D5_OK'] };
  docs['memberAdmissionApprovals/AP_OTHER_PERSON'] = { schemaVersion: 'member-admission-approval-v1', id: 'AP_OTHER_PERSON', personId: 'PES_OTHER', active: false, revision: 1, registrationDigest: sha({ email: 'other@example.invalid', rga: '202299999999' }) };

  return { docs, now, cpfVal, rgaVal, emailVal, cpfClaim, rgaClaim, apDigest };
}

test('3D.5 A1/A2: ownership mismatch, external approval spoofing, positive confirmation flags and RET-03 vs RET-05 inventory reconciliation', async () => {
  const { docs, now } = makeBaseDocs();
  const db = makeMemoryDb(docs);

  // Missing positive flags MUST block BOTH CPF and RGA
  const readNoFlags = await evaluateRetentionReadiness(db, 'PES_3D5_OK', { now });
  a.equal(readNoFlags.cpf.status, 'BLOCKED');
  a.equal(readNoFlags.rga.status, 'BLOCKED');
  a.ok(readNoFlags.cpf.blockers.includes('CERTIFICATION_STATUS_UNVERIFIED'));
  a.ok(readNoFlags.cpf.blockers.includes('ADMIN_HOLD_STATUS_UNVERIFIED'));
  a.ok(readNoFlags.rga.blockers.includes('ADMIN_HOLD_STATUS_UNVERIFIED'));

  // Inventory reconciles RET-03 vs RET-05 window open (<90d)
  const inv = readNoFlags.inventory;
  a.equal(inv.academicReferenceResidual, true);
  a.equal(inv.claims.length, 2);
  a.equal(inv.approvals.length, 1);

  const readWithOpenRet05 = await evaluateRetentionReadiness(db, 'PES_3D5_OK', {
    now,
    knownCorrections: [{ id: op('corr-open'), personId: 'PES_3D5_OK', field: 'cpf', status: 'APLICADA', updatedAt: now - 10 * 86400000 }],
    knownEnrollments: [{ id: op('enr-old'), personId: 'PES_3D5_OK', status: 'COMPLETED', decidedAt: now - 120 * 86400000 }]
  });
  a.ok(readWithOpenRet05.inventory.retainedUnderRet05.some(p => p.startsWith('memberProfileCorrections/')));
  a.equal(readWithOpenRet05.inventory.enrollments[0].classification, 'RET05_ELIGIBLE_FOR_REDACTION');

  // Also verify voluntary workflow canonical terminal status is accepted and active blocks
  docs['memberVoluntaryRequests/VOL_DONE'] = { schemaVersion: 'member-voluntary-request-v1', id: 'VOL_DONE', personId: 'PES_3D5_OK', status: 'CONCLUIDO' };
  docs['memberVoluntaryIndexes/PES_3D5_OK'] = { schemaVersion: 'member-voluntary-index-v1', id: 'PES_3D5_OK', requestIds: ['VOL_DONE'] };
  const readVolDone = await evaluateRetentionReadiness(db, 'PES_3D5_OK', { now, certificationClear: true, administrativeHoldClear: true });
  a.equal(readVolDone.cpf.status, 'READY_FOR_CPF_PURGE');
  docs['memberVoluntaryRequests/VOL_DONE'].status = 'EM_ANALISE';
  const readVolOpen = await evaluateRetentionReadiness(db, 'PES_3D5_OK', { now, certificationClear: true, administrativeHoldClear: true });
  a.ok(readVolOpen.cpf.blockers.some(b => b.startsWith('OPEN_VOLUNTARY_REQUEST:')));
  delete docs['memberVoluntaryRequests/VOL_DONE'];
  delete docs['memberVoluntaryIndexes/PES_3D5_OK'];

  // Passing an approvalId belonging to another person MUST throw OWNERSHIP_MISMATCH
  await a.rejects(
    () => runSyntheticPurge(db, {
      personId: 'PES_3D5_OK',
      operationId: op('spoof-ap'),
      approvalRef: 'APR_3D5_SPOOF',
      scopes: ['CPF'],
      now,
      certificationPending: false,
      certificationClear: true,
      activeHold: false,
      administrativeHoldClear: true,
      approvalIds: ['AP_OTHER_PERSON']
    }),
    e => e.code === 'OWNERSHIP_MISMATCH'
  );
});

test('3D.5 A4: external zero-PII ledger rejects forbidden fields/digests and restores lost tombstones after PITR simulation', async () => {
  const { docs, now, cpfVal, rgaVal, cpfClaim, rgaClaim, apDigest } = makeBaseDocs();
  const db = makeMemoryDb(docs);

  const purgeRes = await runSyntheticPurge(db, {
    personId: 'PES_3D5_OK',
    operationId: op('purge-a4'),
    approvalRef: 'APR_3D5_A4',
    scopes: ['CPF', 'RGA'],
    now,
    certificationPending: false,
    certificationClear: true,
    activeHold: false,
    administrativeHoldClear: true,
    approvalIds: []
  });
  a.equal(purgeRes.status, 'SYNTHETIC_PURGE_APPLIED');

  const ledger = buildLedger({
    environment: 'DEV',
    projectId: PROJECT,
    entries: mergeLedgerEntries([], purgeRes.tombstones),
    exportedAt: now
  });
  assertZeroPiiLedger(ledger);
  a.equal(JSON.stringify(ledger).includes(cpfVal), false);
  a.equal(JSON.stringify(ledger).includes(rgaVal), false);

  // Forbidden field / tampered digest MUST fail validation
  a.throws(() => assertZeroPiiLedger({ ...ledger, ledgerDigest: 'f'.repeat(64) }), /LEDGER_DIGEST_MISMATCH/);
  a.throws(() => assertZeroPiiLedger({
    ...ledger,
    entryCount: 1,
    entries: [{ ...ledger.entries[0], cpf: cpfVal }]
  }), /LEDGER_FORBIDDEN_FIELD/);

  // Round-trip file persistence
  const tmpFile = path.join(os.tmpdir(), `geapa-ledger-${crypto.randomBytes(6).toString('hex')}.json`);
  try {
    writeLedgerFile(tmpFile, ledger);
    const loaded = readLedgerFile(tmpFile);
    a.equal(loaded.ledgerDigest, ledger.ledgerDigest);

    // Simulate total PITR rollback losing BOTH Firestore tombstones AND reintroducing CPF/RGA/claims/approval digest + index
    delete docs['memberPrivacyPurgeTombstones/PES_3D5_OK_CPF'];
    delete docs['memberPrivacyPurgeTombstones/PES_3D5_OK_RGA'];
    docs['memberIdentifiers/ID_CPF_3D5'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_CPF_3D5', revision: 1, origin: 'PITR', idPessoa: 'PES_3D5_OK', kind: 'CPF', value: cpfVal, active: true };
    docs['memberIdentifiers/ID_RGA_3D5'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_RGA_3D5', revision: 1, origin: 'PITR', idPessoa: 'PES_3D5_OK', kind: 'RGA', value: rgaVal, active: true };
    docs[cpfClaim] = { idPessoa: 'PES_3D5_OK', identifierId: 'ID_CPF_3D5', kind: 'CPF', active: true };
    docs[rgaClaim] = { idPessoa: 'PES_3D5_OK', identifierId: 'ID_RGA_3D5', kind: 'RGA', active: true };
    docs['memberAggregateHeads/PES_3D5_OK'].paths.push('memberIdentifiers/ID_CPF_3D5', 'memberIdentifiers/ID_RGA_3D5');
    docs['memberPrivateProfiles/PES_3D5_OK'].academicReference = rgaVal;
    docs['memberAdmissionApprovals/AP_3D5_OK'].registrationDigest = apDigest;
    docs['memberAdmissionApprovalIndexes/AP_' + apDigest.slice(0, 40)] = { schemaVersion: 'member-admission-approval-index-v1', id: 'AP_' + apDigest.slice(0, 40), personId: 'PES_3D5_OK', revision: 1, registrationDigest: apDigest, approvalIds: ['AP_3D5_OK'] };

    const sup = await runPostRestoreSuppression(db, {
      personId: 'PES_3D5_OK',
      operationId: op('pitr-reconcile'),
      now: now + 60000,
      approvalIds: [],
      externalTombstones: loaded.entries
    });
    a.equal(sup.status, 'POST_RESTORE_SUPPRESSED');
    a.deepEqual(sup.restoredTombstones.sort(), ['CPF', 'RGA']);
    a.equal(docs['memberIdentifiers/ID_CPF_3D5'], undefined);
    a.equal(docs['memberIdentifiers/ID_RGA_3D5'], undefined);
    a.equal(docs[cpfClaim], undefined);
    a.equal(docs[rgaClaim], undefined);
    a.equal(docs['memberPrivateProfiles/PES_3D5_OK'].academicReference, '');
    a.equal(docs['memberAdmissionApprovals/AP_3D5_OK'].registrationDigest, '0'.repeat(64));
    a.equal(docs['memberAdmissionApprovalIndexes/AP_' + apDigest.slice(0, 40)], undefined);
    a.equal(docs['memberPrivacyPurgeTombstones/PES_3D5_OK_CPF'].suppressReimport, true);
    a.equal(docs['memberPrivacyPurgeTombstones/PES_3D5_OK_RGA'].suppressReimport, true);
  } finally {
    if (fs.existsSync(tmpFile)) fs.unlinkSync(tmpFile);
  }
});

test('3D.5-R Fase A: dry-run vs apply parity on orphan open knownCorrections, mandatory external ledger, LEDGER_SYNC_PENDING and --reconcile-ledger recovery', async () => {
  const { runIdentifierPurgeCli, reconcileExternalLedgerCli } = require('../scripts/retention-identifier-purge.cjs');
  const { readPendingSyncReceipt, assertZeroPiiLedger, readLedgerFile } = require('../src/retention-ledger.cjs');
  const { docs, now } = makeBaseDocs();
  // Orphan open correction NOT present in memberProfileCorrectionIndexes
  docs['memberProfileCorrections/CORR_ORPHAN_3D5R'] = {
    id: 'CORR_ORPHAN_3D5R',
    personId: 'PES_3D5_OK',
    status: 'PENDENTE_ANALISE'
  };
  const db = makeMemoryDb(docs);

  // 1) Both dry-run AND apply MUST block on orphan open correction
  const dryRes = await evaluateRetentionReadiness(db, 'PES_3D5_OK', {
    now,
    certificationClear: true,
    administrativeHoldClear: true,
    knownCorrections: [{ id: 'CORR_ORPHAN_3D5R', personId: 'PES_3D5_OK', status: 'PENDENTE_ANALISE' }]
  });
  a.equal(dryRes.cpf.status, 'BLOCKED');
  a.equal(dryRes.cpf.blockers.some(b => b.includes('OPEN_PROFILE_CORRECTION:CORR_ORPHAN_3D5R')), true);

  await a.rejects(
    () => runSyntheticPurge(db, {
      personId: 'PES_3D5_OK',
      operationId: op('orphan-corr-apply'),
      approvalRef: 'APR_3D5R_BLK',
      scopes: ['CPF'],
      now,
      certificationPending: false,
      certificationClear: true,
      activeHold: false,
      administrativeHoldClear: true,
      approvalIds: [],
      knownCorrections: [{ id: 'CORR_ORPHAN_3D5R', personId: 'PES_3D5_OK', status: 'PENDENTE_ANALISE' }]
    }),
    e => e.code === 'RETENTION_BLOCKED'
  );

  // 2) Resolve correction -> --apply without external ledger destination MUST fail
  delete docs['memberProfileCorrections/CORR_ORPHAN_3D5R'];
  await a.rejects(
    () => runIdentifierPurgeCli({
      dryRun: false,
      project: PROJECT,
      environment: 'DEV',
      personId: 'PES_3D5_OK',
      scopes: ['RGA'],
      approvalRef: 'APR_3D5R_NOEXT',
      certificationClear: true,
      administrativeHoldClear: true,
      now,
      db
    }),
    /External zero-PII ledger destination/
  );

  // 3) GCS-only guard, GCS external write failure AFTER Firestore purge -> LEDGER_SYNC_PENDING, and pending-receipt verification
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'geapa-3d5r-'));
  const ledgerFile = path.join(tmpDir, 'ledger.json');
  const freshLedgerFile = path.join(tmpDir, 'fresh-ledger.json');
  const pendingFile = `${ledgerFile}.pending.json`;
  try {
    // 3a) GCS-only --apply without --pending-receipt MUST fail before mutating Firestore
    await a.rejects(
      () => runIdentifierPurgeCli({
        dryRun: false,
        project: PROJECT,
        environment: 'DEV',
        personId: 'PES_3D5_OK',
        scopes: ['CPF', 'RGA'],
        approvalRef: 'APR_3D5R_GCSONLY',
        operationId: op('3d5r-gcs-only-nopending'),
        certificationClear: true,
        administrativeHoldClear: true,
        gcsUri: 'gs://synthetic-bucket/ret03/ledger.json',
        now,
        db
      }),
      /Durable pending-receipt destination/
    );
    a.ok(docs['memberIdentifiers/ID_CPF_3D5'], 'CPF must remain untouched when pending receipt path is missing');

    // 3b) Simulate GCS external write failure AFTER Firestore purge -> LEDGER_SYNC_PENDING + zero-PII pending receipt
    let gcsAttempts = 0;
    await a.rejects(
      () => runIdentifierPurgeCli({
        dryRun: false,
        project: PROJECT,
        environment: 'DEV',
        personId: 'PES_3D5_OK',
        scopes: ['CPF', 'RGA'],
        approvalRef: 'APR_3D5R_FAIL',
        operationId: op('3d5r-gcs-fail'),
        certificationClear: true,
        administrativeHoldClear: true,
        ledgerOut: ledgerFile,
        gcsUri: 'gs://synthetic-bucket/ret03/ledger.json',
        readGcsFn: async () => ({ ledger: null, generation: 0 }),
        writeGcsFn: async () => { gcsAttempts++; throw new Error('SIMULATED_GCS_OUTAGE'); },
        now,
        db
      }),
      e => e.code === 'LEDGER_SYNC_PENDING'
    );
    a.equal(gcsAttempts, 1);
    a.equal(fs.existsSync(pendingFile), true);
    const pending = readPendingSyncReceipt(pendingFile);
    a.equal(pending.schemaVersion, 'member-privacy-purge-ledger-pending-v1');
    a.equal(pending.personId, 'PES_3D5_OK');
    a.deepEqual(pending.tombstoneIds.sort(), ['PES_3D5_OK_CPF', 'PES_3D5_OK_RGA']);

    // 3c) Reconciling only LOCAL_FILE (missing GCS target) MUST fail and keep pending receipt intact
    await a.rejects(
      () => reconcileExternalLedgerCli({
        project: PROJECT,
        environment: 'DEV',
        personId: 'PES_3D5_OK',
        ledgerOut: ledgerFile,
        now: now + 2000,
        db
      }),
      e => e.code === 'LEDGER_PENDING_UNSATISFIED'
    );
    a.equal(fs.existsSync(pendingFile), true);

    // 3d) Reconciling an unrelated personId MUST fail and keep pending receipt intact
    await a.rejects(
      () => reconcileExternalLedgerCli({
        project: PROJECT,
        environment: 'DEV',
        personId: 'PES_OTHER_UNRELATED',
        ledgerOut: ledgerFile,
        gcsUri: 'gs://synthetic-bucket/ret03/ledger.json',
        readGcsFn: async () => ({ ledger: null, generation: 0 }),
        writeGcsFn: async (_uri, ledger) => ({ gcsUri: _uri, ledgerDigest: ledger.ledgerDigest, entryCount: ledger.entryCount }),
        now: now + 3000,
        db
      }),
      e => e.code === 'LEDGER_PENDING_UNSATISFIED'
    );
    a.equal(fs.existsSync(pendingFile), true);

    // 3e) Reconciling with a fresh ledger while a pending tombstone is missing from Firestore MUST fail and keep pending receipt intact
    const savedRgaTomb = docs['memberPrivacyPurgeTombstones/PES_3D5_OK_RGA'];
    delete docs['memberPrivacyPurgeTombstones/PES_3D5_OK_RGA'];
    try {
      await a.rejects(
        () => reconcileExternalLedgerCli({
          project: PROJECT,
          environment: 'DEV',
          personId: 'PES_3D5_OK',
          ledgerOut: freshLedgerFile,
          pendingReceipt: pendingFile,
          gcsUri: 'gs://synthetic-bucket/ret03/ledger.json',
          readGcsFn: async () => ({ ledger: null, generation: 0 }),
          writeGcsFn: async (_uri, ledger) => ({ gcsUri: _uri, ledgerDigest: ledger.ledgerDigest, entryCount: ledger.entryCount }),
          now: now + 4000,
          db
        }),
        e => e.code === 'LEDGER_PENDING_UNSATISFIED'
      );
      a.equal(fs.existsSync(pendingFile), true);
    } finally {
      docs['memberPrivacyPurgeTombstones/PES_3D5_OK_RGA'] = savedRgaTomb;
    }

    // 4) Reconcile from Firestore tombstones with simulated 412 precondition retry -> confirms & clears pending receipt
    let recWrites = 0;
    const recRes = await reconcileExternalLedgerCli({
      project: PROJECT,
      environment: 'DEV',
      personId: 'PES_3D5_OK',
      ledgerOut: ledgerFile,
      gcsUri: 'gs://synthetic-bucket/ret03/ledger.json',
      readGcsFn: async () => ({ ledger: null, generation: recWrites }),
      writeGcsFn: async (_uri, ledger) => {
        recWrites++;
        if (recWrites === 1) throw new Error('412 precondition failed');
        return { gcsUri: _uri, ledgerDigest: ledger.ledgerDigest, entryCount: ledger.entryCount };
      },
      now: now + 5000,
      db
    });
    a.equal(recRes.status, 'EXTERNAL_LEDGER_CONFIRMED');
    a.equal(recRes.confirmed, true);
    a.equal(recRes.pendingCleared, true);
    a.equal(recWrites, 2);
    a.equal(fs.existsSync(pendingFile), false);
    const verifiedLedger = assertZeroPiiLedger(readLedgerFile(ledgerFile));
    a.equal(verifiedLedger.entryCount, 2);
    a.equal(verifiedLedger.ledgerDigest, recRes.ledgerDigest);

    // 5) PROD guard remains blocked
    await a.rejects(
      () => runIdentifierPurgeCli({
        dryRun: false,
        project: 'portal-geapa',
        environment: 'PROD',
        personId: 'PES_ANY',
        scopes: ['RGA'],
        approvalRef: 'APR_BLOCK',
        ledgerOut: ledgerFile,
        now
      }),
      /RETENTION_BLOCKED/
    );
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('3D.5 A1: canonical DESLIGADO (state.blocked=true) remains eligible for RET-03 CPF/RGA purge when impediments are cleared', async () => {
  const { docs, now } = makeBaseDocs();
  const db = makeMemoryDb(docs);
  const pid = 'PES_3D5_DESL';
  const cpfVal = '39053344705';
  const rgaVal = '202211109001';
  const emailVal = 'desligado.3d5@example.invalid';
  const cpfClaim = 'memberIdentifierClaims/' + sha({ kind: 'CPF', value: cpfVal });
  const rgaClaim = 'memberIdentifierClaims/' + sha({ kind: 'RGA', value: rgaVal });
  docs[`memberIdentities/${pid}`] = { schemaVersion: 'm1-memberIdentities-v1', id: pid, revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: pid, institutionalCode: 'GEAPA-990802', displayName: 'Desligado Canonico', givenNames: 'Desligado', familyNames: 'Canonico', technicalAccount: false, active: true };
  docs[`memberPrivateProfiles/${pid}`] = { schemaVersion: 'm1-memberPrivateProfiles-v2', id: pid, revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: pid, contactEmail: emailVal, academicReference: rgaVal, courseId: 'CRS_AGRO', entrySemester: '2022/1', entrySemesterSource: 'DECLARED' };
  docs[`memberIdentifiers/ID_CPF_DESL`] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_CPF_DESL', revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: pid, kind: 'CPF', value: cpfVal, active: true };
  docs[`memberIdentifiers/ID_RGA_DESL`] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_RGA_DESL', revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: pid, kind: 'RGA', value: rgaVal, active: true };
  docs[`memberIdentifiers/ID_MAIL_DESL`] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_MAIL_DESL', revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: pid, kind: 'EMAIL', value: emailVal, active: true };
  docs[cpfClaim] = { idPessoa: pid, identifierId: 'ID_CPF_DESL', kind: 'CPF', active: true };
  docs[rgaClaim] = { idPessoa: pid, identifierId: 'ID_RGA_DESL', kind: 'RGA', active: true };
  docs[`memberLinks/L_DESL`] = { schemaVersion: 'm1-memberLinks-v1', id: 'L_DESL', revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: pid, type: 'MEMBRO_EFETIVO', startDate: '2024-01-01', endDate: '2026-05-31', exitDate: null };
  docs[`memberEvents/EV_DESL`] = { schemaVersion: 'm1-memberEvents-v1', id: 'EV_DESL', revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: pid, idVinculo: 'L_DESL', type: 'DESLIGAMENTO', effect: 'DESLIGAMENTO', effectiveDate: '2026-05-31', endDate: null, supersedes: null, correctionPath: null, prior: null };
  docs[`memberAggregateHeads/${pid}`] = { schemaVersion: 'm11-head-v1', id: pid, kind: 'PERSON', revision: 1, paths: [`memberIdentities/${pid}`, `memberPrivateProfiles/${pid}`, 'memberIdentifiers/ID_CPF_DESL', 'memberIdentifiers/ID_RGA_DESL', 'memberIdentifiers/ID_MAIL_DESL', 'memberLinks/L_DESL', 'memberEvents/EV_DESL'] };

  // P1 guard: a future open-ended MEMBRO_EFETIVO link MUST block even if a previous link was dismissed!
  docs[`memberLinks/L_FUTURE`] = { schemaVersion: 'm1-memberLinks-v1', id: 'L_FUTURE', revision: 1, origin: 'SYNTHETIC_3D5', idPessoa: pid, type: 'MEMBRO_EFETIVO', startDate: '2027-01-01', endDate: null, exitDate: null };
  docs[`memberAggregateHeads/${pid}`].paths.push('memberLinks/L_FUTURE');
  const blockedFuture = await evaluateRetentionReadiness(db, pid, { now, certificationClear: true, administrativeHoldClear: true });
  a.equal(blockedFuture.cpf.status, 'BLOCKED');
  a.ok(blockedFuture.cpf.blockers.includes('LINK_TERMINATION_UNVERIFIED'));
  a.equal(blockedFuture.rga.status, 'BLOCKED');
  delete docs[`memberLinks/L_FUTURE`];
  docs[`memberAggregateHeads/${pid}`].paths = docs[`memberAggregateHeads/${pid}`].paths.filter(p => p !== 'memberLinks/L_FUTURE');

  const ready = await evaluateRetentionReadiness(db, pid, { now, certificationClear: true, administrativeHoldClear: true });
  a.equal(ready.cpf.state, 'DESLIGADO');
  a.equal(ready.cpf.status, 'READY_FOR_CPF_PURGE');
  a.equal(ready.rga.status, 'READY_FOR_RGA_PURGE');
  const purged = await runSyntheticPurge(db, {
    personId: pid,
    operationId: op('purge-desligado'),
    approvalRef: 'APR_DESL_TEST',
    scopes: ['CPF', 'RGA'],
    now,
    certificationPending: false,
    certificationClear: true,
    activeHold: false,
    administrativeHoldClear: true,
    approvalIds: []
  });
  a.equal(purged.status, 'SYNTHETIC_PURGE_APPLIED');
  a.equal(docs['memberIdentifiers/ID_CPF_DESL'], undefined);
  a.equal(docs['memberIdentifiers/ID_RGA_DESL'], undefined);
  a.equal(docs[cpfClaim], undefined);
  a.equal(docs[rgaClaim], undefined);
  a.equal(docs[`memberCurrentStates/${pid}`].state, 'DESLIGADO');
  a.equal(docs[`memberCurrentStates/${pid}`].blocked, true);
});

test('3D.5 A3/A2: collector manifest digest stability and enrollment v2-redacted contract compatibility', () => {
  const manifest = {
    schemaVersion: 'retention-command-collector-manifest-v1',
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    prefix: 'syn3d5',
    eligible: [{ path: 'commandRequests/' + op('a'), kind: 'delete', operationId: op('a') }]
  };
  const d1 = computeManifestDigest(manifest);
  const d2 = computeManifestDigest({ ...manifest, eligible: [{ ...manifest.eligible[0] }] });
  a.equal(d1, d2);
  a.notEqual(d1, computeManifestDigest({ ...manifest, projectId: 'portal-geapa' }));

  const domain = createDomain(() => 'null');
  const redacted = {
    schemaVersion: 'member-enrollment-v2-redacted',
    id: op('enr-redacted'),
    personId: 'PES_3D5_OK',
    revision: 3,
    status: 'COMPLETED',
    decidedAt: 1700000000000,
    normAcknowledgement: null,
    imageManifestation: null,
    courseId: 'CRS_AGRO',
    entrySemester: '2023/1',
    redactedAt: 1709000000000,
    redactionOperationId: op('red-op'),
    redactionPolicy: 'RET-05'
  };
  const validated = JSON.parse(domain.run('(e)=>f4MemberEnrollmentContract_().validate(e)', redacted));
  a.equal(validated.schemaVersion, 'member-enrollment-v2-redacted');
  a.equal(validated.redactionPolicy, 'RET-05');
});

test('3D.5-C Fase B.4: purged CPF/RGA tombstones prevent false ESSENTIAL_PENDING while unpurged missing identifiers stay pending', () => {
  const { docs } = makeBaseDocs();
  const pid = 'PES_3D5_OK';
  delete docs['memberIdentifiers/ID_CPF_3D5'];
  delete docs['memberIdentifiers/ID_RGA_3D5'];
  docs['memberPrivateProfiles/' + pid].phone = '+5566999990702';
  docs['memberPrivateProfiles/' + pid].phoneConfirmationStatus = 'CONFIRMED';

  const makeDomainFor = (store) => createDomain((raw) => {
    const q = JSON.parse(raw);
    if (q.kind === 'get' && store[q.path] !== undefined) return JSON.stringify(encode(store[q.path]));
    return 'null';
  });

  // (a) Without purge tombstones, missing CPF/RGA MUST remain ESSENTIAL_PENDING
  const dNoTomb = makeDomainFor(docs);
  const detPending = JSON.parse(dNoTomb.run(`(x)=>{
    const get = (p) => { const v = JSON.parse(__io(JSON.stringify({ kind: 'get', path: p }))); return v === null ? null : f4Firestore_().decode(v); };
    const docMap = {};
    for (const p of x.paths) { const v = get(p); if (v) docMap[p] = v; }
    return f4MemberProfileContract_().detail(docMap, x.pid, get);
  }`, { pid, paths: [`memberIdentities/${pid}`, `memberPrivateProfiles/${pid}`] }));
  a.equal(detPending.completeness.status, 'ESSENTIAL_PENDING');
  a.deepEqual(detPending.completeness.essentialMissing.sort(), ['cpf', 'rga']);
  a.equal(Object.hasOwn(detPending, 'purgedIdentifiers'), false, 'Empty purgedIdentifiers must be omitted for backward compatibility with Portal 3A-3B');

  // (b) With lawful RET-03 purge tombstones (suppressReimport: true), CPF/RGA are NOT reported as pending
  docs[`memberPrivacyPurgeTombstones/${pid}_CPF`] = {
    schemaVersion: 'member-privacy-purge-tombstone-v1', id: `${pid}_CPF`, personId: pid, scope: 'CPF', suppressReimport: true
  };
  docs[`memberPrivacyPurgeTombstones/${pid}_RGA`] = {
    schemaVersion: 'member-privacy-purge-tombstone-v1', id: `${pid}_RGA`, personId: pid, scope: 'RGA', suppressReimport: true
  };
  const dPurged = makeDomainFor(docs);
  const detPurged = JSON.parse(dPurged.run(`(x)=>{
    const get = (p) => { const v = JSON.parse(__io(JSON.stringify({ kind: 'get', path: p }))); return v === null ? null : f4Firestore_().decode(v); };
    const docMap = {};
    for (const p of x.paths) { const v = get(p); if (v) docMap[p] = v; }
    return f4MemberProfileContract_().detail(docMap, x.pid, get);
  }`, { pid, paths: [`memberIdentities/${pid}`, `memberPrivateProfiles/${pid}`] }));
  a.equal(detPurged.completeness.essentialMissing.length, 0);
  a.notEqual(detPurged.completeness.status, 'ESSENTIAL_PENDING');
  a.deepEqual(detPurged.purgedIdentifiers.sort(), ['CPF', 'RGA']);
});

test('3D.5-C Fase D: bidirectional optionalCommunications transition and rollback compatibility', () => {
  const { now } = makeBaseDocs();
  const pid = 'PES_3D5C_COMM';
  const domain = createDomain(() => 'null');
  const res = JSON.parse(domain.run(`(x)=>{
    const P = f4MemberPrivacySelf_();
    // 1) Old Portal 3A-3B writes optionalCommunications=true with HISTORICAL_UNCONFIRMED phone
    const oldPrivOn = { phone: '+5566999990702', phoneConfirmationStatus: 'HISTORICAL_UNCONFIRMED', optionalCommunications: true };
    const commAfterOldOn = P.syncCommunicationPreferences(null, oldPrivOn, x.now, x.pid, { optionalChanged: true, phoneChanged: false });
    const effAfterOldOn = P.resolveEffectiveCommunicationState(oldPrivOn, commAfterOldOn);

    // 2) Phone confirmed + granular update under G2/G4 (user disables phoneWhatsapp & one category)
    const privConfirmed = { ...oldPrivOn, phoneConfirmationStatus: 'CONFIRMED', optionalCommunications: true };
    const commGranular = {
      ...commAfterOldOn,
      revision: commAfterOldOn.revision + 1,
      categories: { ...commAfterOldOn.categories, ALUMNI_AND_RECOGNITION: false },
      channels: { email: true, portal: true, phoneWhatsapp: false }
    };
    const effGranular = P.resolveEffectiveCommunicationState(privConfirmed, commGranular);

    // 3) Rollback read without toggling preserves granular prefs identically
    const effRollbackRead = P.resolveEffectiveCommunicationState(privConfirmed, commGranular);

    // 4) Rollback write optionalCommunications=false revokes all categories/channels fail-closed (single authority)
    const privRollbackOff = { ...privConfirmed, optionalCommunications: false };
    const effRollbackOff = P.resolveEffectiveCommunicationState(privRollbackOff, commGranular);
    const commAfterOff = P.syncCommunicationPreferences(commGranular, privRollbackOff, x.now + 1000, x.pid, { optionalChanged: true, phoneChanged: false });

    // 5) Re-reading after opt-out keeps everything disabled until explicit re-opt-in
    const effAfterSyncOff = P.resolveEffectiveCommunicationState(privRollbackOff, commAfterOff);

    return { effAfterOldOn, effGranular, effRollbackRead, effRollbackOff, commAfterOff, effAfterSyncOff };
  }`, { now, pid }));

  a.equal(res.effAfterOldOn.optionalEnabled, true);
  a.equal(res.effAfterOldOn.channels.phoneWhatsapp, false, 'HISTORICAL_UNCONFIRMED phone must stay blocked');
  a.equal(res.effGranular.categories.ALUMNI_AND_RECOGNITION, false);
  a.equal(res.effGranular.channels.phoneWhatsapp, false);
  a.deepEqual(res.effRollbackRead, res.effGranular, 'Rollback read without toggling must preserve granular preferences');
  a.equal(res.effRollbackOff.optionalEnabled, false, 'Rollback false must immediately revoke effective opt-in');
  a.equal(res.commAfterOff.optionalEnabled, false);
  a.equal(res.commAfterOff.categories.ALUMNI_AND_RECOGNITION, false);
  a.equal(res.commAfterOff.channels.phoneWhatsapp, false);
  a.equal(res.effAfterSyncOff.optionalEnabled, false);
});
