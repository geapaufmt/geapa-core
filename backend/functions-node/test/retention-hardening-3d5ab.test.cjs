'use strict';

const test = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { Timestamp } = require('firebase-admin/firestore');
const { createDomain } = require('../src/domain.cjs');
const { encode } = require('../src/firestore.cjs');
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
  function snap(p) {
    const val = docs[p];
    return { exists: val !== undefined, id: p.split('/').pop(), data: () => (val === undefined ? undefined : val) };
  }
  const db = {
    doc: p => ({ path: p, get: async () => snap(p) }),
    collection: col => ({
      where(field, _op, val) {
        return {
          _filters: [{ field, val }],
          where(f2, _o2, v2) { this._filters.push({ field: f2, val: v2 }); return this; },
          orderBy() { return this; },
          limit() { return this; },
          async get() {
            const matches = Object.keys(docs)
              .filter(k => k.startsWith(col + '/') && !k.slice(col.length + 1).includes('/'))
              .filter(k => this._filters.every(f => docs[k]?.[f.field] === f.val))
              .sort()
              .map(k => ({ id: k.slice(col.length + 1), data: () => docs[k], ref: { path: k } }));
            return { empty: matches.length === 0, docs: matches };
          }
        };
      },
      orderBy() { return { limit() { return { async get() { return { empty: true, docs: [] }; } }; } }; }
    }),
    async runTransaction(fn) {
      const staged = new Map();
      const tx = {
        get: async ref => {
          const p = typeof ref === 'string' ? ref : ref.path;
          if (staged.has(p)) {
            const sv = staged.get(p);
            return { exists: sv !== null, id: p.split('/').pop(), data: () => (sv === null ? undefined : sv) };
          }
          return snap(p);
        },
        set: (ref, data) => staged.set(typeof ref === 'string' ? ref : ref.path, data),
        update: (ref, data) => {
          const p = typeof ref === 'string' ? ref : ref.path;
          staged.set(p, { ...(staged.get(p) ?? docs[p]), ...data });
        },
        delete: ref => staged.set(typeof ref === 'string' ? ref : ref.path, null)
      };
      const out = await fn(tx);
      for (const [p, v] of staged.entries()) {
        if (v === null) delete docs[p];
        else docs[p] = v;
      }
      return out;
    }
  };
  return db;
}

function makeBaseDocs(now) {
  const ts = ms => Timestamp.fromMillis(ms);
  const docs = {
    'retentionPrepControl/current': {
      schemaVersion: 'retention-prep-control-v1',
      projectId: 'geapa-convergencia-dev',
      enabled: true,
      prodPurgeBlocked: true
    },
    'memberAuthorityControl/MEMBERS': {
      schemaVersion: 'member-authority-control-v1',
      id: 'MEMBERS',
      revision: 1,
      epoch: 1,
      policyEpoch: 1,
      readAuthzEpoch: 1,
      environment: 'DEV',
      projectId: 'geapa-convergencia-dev',
      state: 'ACTIVE',
      selfReadPolicy: { enabled: true, eligibleStates: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'] },
      governance: { directors: [] }
    },
    'memberCourseCatalog/CRS_AGRO': {
      schemaVersion: 'member-course-v1',
      id: 'CRS_AGRO',
      revision: 1,
      active: true,
      name: 'Agronomia',
      institution: 'UFMT',
      campus: 'Cuiabá',
      rgaRequired: true
    },
    'portalReaderControl/current': {
      schemaVersion: 'portal-reader-control-v1',
      id: 'current',
      generation: 1,
      enabled: true,
      updatedAt: ts(now)
    },
    'portalReaderResourceFences/members_operations': {
      schemaVersion: 'portal-reader-resource-fence-v1',
      id: 'members_operations',
      revision: 1,
      updatedAt: ts(now)
    }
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

  return { docs, cpfVal, rgaVal, emailVal, cpfClaim, rgaClaim, apDigest };
}

test('3D.5 A1/A2: ownership mismatch, external approval spoofing, positive confirmation flags and RET-03 vs RET-05 inventory reconciliation', async () => {
  const now = Date.UTC(2026, 11, 18, 12, 0, 0);
  const { docs } = makeBaseDocs(now);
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
  const now = Date.UTC(2026, 11, 18, 12, 0, 0);
  const { docs, cpfVal, rgaVal, cpfClaim, rgaClaim, apDigest } = makeBaseDocs(now);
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
    projectId: 'geapa-convergencia-dev',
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
    entries: [{ ...ledger.entries[0], cpf: cpfVal }]
  }), /LEDGER_FORBIDDEN_FIELD/);

  // Round-trip file persistence
  const tmpFile = path.join(os.tmpdir(), `geapa-ledger-${crypto.randomBytes(6).toString('hex')}.json`);
  try {
    writeLedgerFile(tmpFile, ledger);
    const loaded = readLedgerFile(tmpFile);
    a.equal(loaded.ledgerDigest, ledger.ledgerDigest);

    // Simulate total PITR rollback losing BOTH Firestore tombstones AND reintroducing CPF/RGA/claims/approval digest
    delete docs['memberPrivacyPurgeTombstones/PES_3D5_OK_CPF'];
    delete docs['memberPrivacyPurgeTombstones/PES_3D5_OK_RGA'];
    docs['memberIdentifiers/ID_CPF_3D5'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_CPF_3D5', revision: 1, origin: 'PITR', idPessoa: 'PES_3D5_OK', kind: 'CPF', value: cpfVal, active: true };
    docs['memberIdentifiers/ID_RGA_3D5'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_RGA_3D5', revision: 1, origin: 'PITR', idPessoa: 'PES_3D5_OK', kind: 'RGA', value: rgaVal, active: true };
    docs[cpfClaim] = { idPessoa: 'PES_3D5_OK', identifierId: 'ID_CPF_3D5', kind: 'CPF', active: true };
    docs[rgaClaim] = { idPessoa: 'PES_3D5_OK', identifierId: 'ID_RGA_3D5', kind: 'RGA', active: true };
    docs['memberAggregateHeads/PES_3D5_OK'].paths.push('memberIdentifiers/ID_CPF_3D5', 'memberIdentifiers/ID_RGA_3D5');
    docs['memberPrivateProfiles/PES_3D5_OK'].academicReference = rgaVal;
    docs['memberAdmissionApprovals/AP_3D5_OK'].registrationDigest = apDigest;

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
    a.equal(docs['memberPrivacyPurgeTombstones/PES_3D5_OK_CPF'].suppressReimport, true);
    a.equal(docs['memberPrivacyPurgeTombstones/PES_3D5_OK_RGA'].suppressReimport, true);
  } finally {
    if (fs.existsSync(tmpFile)) fs.unlinkSync(tmpFile);
  }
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
