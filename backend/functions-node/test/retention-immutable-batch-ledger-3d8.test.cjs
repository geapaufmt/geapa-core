'use strict';

// Isolated homologation of the immutable per-batch GCS ledger (CAMP-07 Etapa 3D.8).
// Models strict IAM: roles/storage.objectCreator + roles/storage.objectViewer ONLY
// (ZERO storage.objects.delete — any overwrite/delete is rejected with 403/412).
const test = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197',
  GEAPA_MEMBERS_ENABLED: 'true',
  GEAPA_ACT_READERS_ENABLED: 'true'
});

const {
  BATCH_SCHEMA,
  buildLedger,
  buildBatch,
  writeLedgerFile,
  reconcileLedgerFromTombstones,
  writeLedgerBatchGcs,
  readLedgerBatchesGcs
} = require('../src/retention-ledger.cjs');
const {
  runIdentifierPurgeCli
} = require('../scripts/retention-identifier-purge.cjs');
const { runPostRestoreReconcile } = require('../scripts/retention-post-restore-reconcile.cjs');
const { runPostRestoreSuppression } = require('../src/retention-prep.cjs');
const { PROJECT, DEMO } = require('../src/environment.cjs');
const { Timestamp } = require('firebase-admin/firestore');
const { seed } = require('./fixtures.cjs');
const { encode, decode } = require('../src/firestore.cjs');

const hex32 = s => crypto.createHash('sha256').update(s).digest('hex').slice(0, 32);

function makeStrictIamGcsAdapter({ failNextWrite = 0 } = {}) {
  const objects = new Map();
  let remainingFailures = failNextWrite;
  const stats = { creates: 0, gets: 0, lists: 0, preconditions412: 0, denied403: 0 };

  return {
    objects,
    stats,
    setFailNextWrite(n) { remainingFailures = n; },
    async createImmutable(bucket, objectPath, body) {
      if (remainingFailures > 0) {
        remainingFailures--;
        const err = new Error('GCS_TRANSIENT_NETWORK_FAILURE');
        err.code = 503;
        throw err;
      }
      const key = `${bucket}/${objectPath}`;
      if (objects.has(key)) {
        // Under real GCS with ifGenerationMatch: 0 and objectCreator+objectViewer ONLY,
        // overwriting returns 412 Precondition Failed (never requires or uses delete).
        stats.preconditions412++;
        const err = new Error(`Precondition Failed: object already exists (${key})`);
        err.code = 412;
        throw err;
      }
      objects.set(key, body);
      stats.creates++;
    },
    async overwriteWithoutPrecondition(bucket, objectPath, body) {
      const key = `${bucket}/${objectPath}`;
      if (objects.has(key)) {
        stats.denied403++;
        const err = new Error('Forbidden: caller lacks storage.objects.delete to overwrite existing object');
        err.code = 403;
        throw err;
      }
      objects.set(key, body);
      stats.creates++;
    },
    async deleteObject() {
      stats.denied403++;
      const err = new Error('Forbidden: caller lacks storage.objects.delete');
      err.code = 403;
      throw err;
    },
    async getObject(bucket, objectPath) {
      stats.gets++;
      return objects.get(`${bucket}/${objectPath}`) ?? null;
    },
    async listObjects(bucket, prefix) {
      stats.lists++;
      const full = `${bucket}/${prefix}`;
      return [...objects.keys()]
        .filter(k => k.startsWith(full) && k.endsWith('.json'))
        .map(k => k.slice(bucket.length + 1))
        .sort();
    }
  };
}

function makeTombstone(personId, scope, opSeed, purgedAt = 1798200000000) {
  return {
    id: `${personId}_${scope}`,
    personId,
    scope,
    purgedAt,
    policyCode: 'RET-03',
    operationId: hex32(opSeed),
    approvalRef: 'RET_3D8_SYN_APP',
    personRevisionAtPurge: 4,
    suppressReimport: true
  };
}

const GCS_URI = 'gs://portal-geapa-retention-ledger-dev/dev/ledger.json';

test('1. Primeira gravação cria lote imutável sem storage.objects.delete', async () => {
  const adapter = makeStrictIamGcsAdapter();
  const t1 = makeTombstone('PES-000011', 'RGA', 'op-1');
  const res = await reconcileLedgerFromTombstones({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    tombstones: [t1],
    gcsUri: GCS_URI,
    storageAdapter: adapter,
    now: 1798200000100
  });
  assert.equal(res.confirmed, true);
  assert.equal(res.entryCount, 1);
  assert.equal(res.destinations.gcs.mode, 'IMMUTABLE_BATCH');
  assert.equal(res.destinations.gcs.batchCount, 1);
  assert.equal(res.destinations.gcs.batches[0].idempotent, false);
  assert.equal(adapter.stats.creates, 1);
  assert.equal(adapter.stats.denied403, 0);
  const key = `portal-geapa-retention-ledger-dev/dev/batches/${t1.operationId}.json`;
  assert.ok(adapter.objects.has(key));
  const saved = JSON.parse(adapter.objects.get(key));
  assert.equal(saved.schemaVersion, BATCH_SCHEMA);
});

test('2. Segunda gravação e gravações sucessivas consolidam deterministicamente sem sobrescrever objetos anteriores', async () => {
  const adapter = makeStrictIamGcsAdapter();
  const t1 = makeTombstone('PES-000011', 'RGA', 'op-1', 1798200001000);
  const t2 = makeTombstone('PES-000012', 'RGA', 'op-2', 1798200002000);
  const t3 = makeTombstone('PES-000012', 'CPF', 'op-3', 1798200003000);

  for (const t of [t1, t2, t3]) {
    await reconcileLedgerFromTombstones({
      environment: 'DEV',
      projectId: 'geapa-convergencia-dev',
      rootPrefix: '',
      tombstones: [t],
      gcsUri: GCS_URI,
      storageAdapter: adapter,
      now: t.purgedAt + 50
    });
  }
  const consolidated = await readLedgerBatchesGcs(GCS_URI, {
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    storageAdapter: adapter
  });
  assert.equal(consolidated.batchCount, 3);
  assert.equal(consolidated.ledger.entryCount, 3);
  assert.equal(adapter.stats.creates, 3);
  assert.equal(adapter.stats.denied403, 0);
  assert.deepEqual(
    consolidated.ledger.entries.map(e => e.id),
    ['PES-000011_RGA', 'PES-000012_CPF', 'PES-000012_RGA']
  );
});

test('3. Concorrência: lotes simultâneos gravam em paralelo sem contenção nem perda de dados', async () => {
  const adapter = makeStrictIamGcsAdapter();
  const tombstones = Array.from({ length: 8 }, (_, i) => makeTombstone(`PES-CONC-${i}`, 'RGA', `conc-${i}`, 1798200100000 + i));
  await Promise.all(
    tombstones.map(t => reconcileLedgerFromTombstones({
      environment: 'DEV',
      projectId: 'geapa-convergencia-dev',
      rootPrefix: '',
      tombstones: [t],
      gcsUri: GCS_URI,
      storageAdapter: adapter,
      now: t.purgedAt + 10
    }))
  );
  const consolidated = await readLedgerBatchesGcs(GCS_URI, {
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    storageAdapter: adapter
  });
  assert.equal(consolidated.batchCount, 8);
  assert.equal(consolidated.ledger.entryCount, 8);
  assert.equal(adapter.stats.preconditions412, 0);
});

test('4. Reprocessamento do mesmo lote é idempotente (skip em reconcile e 412 -> read-back verificado em retry direto)', async () => {
  const adapter = makeStrictIamGcsAdapter();
  const t1 = makeTombstone('PES-000021', 'RGA', 'op-idem');
  const first = await reconcileLedgerFromTombstones({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    tombstones: [t1],
    gcsUri: GCS_URI,
    storageAdapter: adapter,
    now: 1798200200000
  });
  const second = await reconcileLedgerFromTombstones({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    tombstones: [t1],
    gcsUri: GCS_URI,
    storageAdapter: adapter,
    now: 1798200209999
  });
  assert.equal(first.destinations.gcs.batches[0].idempotent, false);
  assert.equal(second.confirmed, true);
  assert.equal(second.destinations.gcs.batchCount, 0);
  assert.equal(first.ledgerDigest, second.ledgerDigest);
  assert.equal(adapter.stats.creates, 1);

  // Concurrent/direct retry of the exact same batch hits 412 -> read-back verified -> idempotent without delete
  const sameBatch = buildBatch({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    batchId: t1.operationId,
    entries: [t1],
    createdAt: 1798200200000
  });
  const directRetry = await writeLedgerBatchGcs(GCS_URI, sameBatch, { storageAdapter: adapter });
  assert.equal(directRetry.idempotent, true);
  assert.equal(adapter.stats.preconditions412, 1);
  assert.equal(adapter.stats.creates, 1);
});

test('5. Falha intermediária mantém recibo pending e --reconcile-ledger confirma lote imutável e limpa recibo', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'geapa-batch-ledger-'));
  try {
    const ledgerOut = path.join(tmpDir, 'ledger.json');
    const pendingPath = `${ledgerOut}.pending.json`;
    const t1 = makeTombstone('PES-000031', 'RGA', 'op-fail');
    const adapter = makeStrictIamGcsAdapter({ failNextWrite: 1 });

    // Minimal in-memory Firestore supporting query for memberPrivacyPurgeTombstones
    const fakeDb = {
      collection(name) {
        assert.equal(name, 'memberPrivacyPurgeTombstones');
        return {
          where() {
            return {
              async get() {
                return { docs: [{ id: t1.id, data: () => t1 }] };
              }
            };
          },
          async get() {
            return { docs: [{ id: t1.id, data: () => t1 }] };
          }
        };
      }
    };

    // Simulate failed first GCS write -> writes pending receipt
    await assert.rejects(
      () => reconcileLedgerFromTombstones({
        environment: 'DEV',
        projectId: 'geapa-convergencia-dev',
        rootPrefix: '',
        tombstones: [t1],
        ledgerOut,
        gcsUri: GCS_URI,
        storageAdapter: adapter,
        now: 1798200300000
      }),
      /GCS_TRANSIENT_NETWORK_FAILURE/
    );
    fs.writeFileSync(pendingPath, JSON.stringify({
      schemaVersion: 'member-privacy-purge-ledger-pending-v1',
      environment: 'DEV',
      projectId: 'geapa-convergencia-dev',
      rootPrefix: '',
      personId: t1.personId,
      scopes: [t1.scope],
      operationId: t1.operationId,
      approvalRef: t1.approvalRef,
      tombstoneIds: [t1.id],
      failedAt: 1798200300000,
      reasonCode: 'GCS_TRANSIENT_NETWORK_FAILURE',
      externalTargets: ['LOCAL_FILE', 'GCS']
    }));

    const rec = await runIdentifierPurgeCli({
      reconcileLedger: true,
      project: 'geapa-convergencia-dev',
      environment: 'DEV',
      rootPrefix: '',
      personId: t1.personId,
      ledgerOut,
      gcsUri: GCS_URI,
      pendingReceipt: pendingPath,
      db: fakeDb,
      storageAdapter: adapter,
      now: 1798200305000
    });
    assert.equal(rec.status, 'EXTERNAL_LEDGER_CONFIRMED');
    assert.equal(rec.pendingCleared, true);
    assert.equal(fs.existsSync(pendingPath), false);
    assert.equal(rec.entryCount, 1);
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('6. Recuperação após restauração PITR consolida lotes imutáveis e suprime identificadores reintroduzidos', async () => {
  const adapter = makeStrictIamGcsAdapter();
  const tRga = makeTombstone('PES-PITR-1', 'RGA', 'op-pitr-rga', 1798200400000);
  await reconcileLedgerFromTombstones({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    tombstones: [tRga],
    gcsUri: GCS_URI,
    storageAdapter: adapter,
    now: 1798200400100
  });

  // Restore simulation: Firestore backup lost tombstone and reintroduced RGA + claim.
  const s = seed();
  const docs = {};
  for (const [k, v] of Object.entries(s.docs)) docs[k] = decode({ mapValue: v });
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
  docs['memberIdentities/PES-PITR-1'] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: 'PES-PITR-1',
    revision: 3,
    origin: 'SYNTHETIC_3D8',
    idPessoa: 'PES-PITR-1',
    institutionalCode: 'GEAPA-990899',
    displayName: 'Egresso PITR',
    givenNames: 'Egresso',
    familyNames: 'PITR',
    technicalAccount: false,
    active: true
  };
  docs['memberPrivateProfiles/PES-PITR-1'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PES-PITR-1',
    idPessoa: 'PES-PITR-1',
    origin: 'SYNTHETIC_3D8',
    revision: 3,
    contactEmail: 'pitr@example.invalid',
    academicReference: '2020111222',
    courseId: 'CRS_AGRO',
    entrySemester: '2020/1',
    entrySemesterSource: 'DECLARED'
  };
  docs['memberIdentifiers/RGA_PITR'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'RGA_PITR', idPessoa: 'PES-PITR-1', origin: 'SYNTHETIC_3D8', revision: 1, kind: 'RGA', value: '2020111222', active: true };
  docs['memberIdentifierClaims/' + crypto.createHash('sha256').update(JSON.stringify({ kind: 'RGA', value: '2020111222' })).digest('hex')] = { idPessoa: 'PES-PITR-1', identifierId: 'RGA_PITR', kind: 'RGA', active: true };
  docs['memberLinks/L_PITR'] = { schemaVersion: 'm1-memberLinks-v1', id: 'L_PITR', revision: 1, origin: 'SYNTHETIC_3D8', idPessoa: 'PES-PITR-1', type: 'EGRESSO', startDate: '2026-06-01', endDate: null, exitDate: '2026-05-31' };
  docs['memberAggregateHeads/PES-PITR-1'] = {
    schemaVersion: 'm11-head-v1', id: 'PES-PITR-1', kind: 'PERSON', revision: 3,
    paths: ['memberIdentities/PES-PITR-1', 'memberPrivateProfiles/PES-PITR-1', 'memberIdentifiers/RGA_PITR', 'memberLinks/L_PITR']
  };
  const clone = v => (v === undefined ? undefined : decode(encode(v)));
  const fakeDb = {
    projectId: DEMO || PROJECT,
    collection: () => ({ where() { return this; }, orderBy() { return this; }, limit() { return this; }, async get() { return { docs: [], empty: true, size: 0 }; } }),
    doc: p => ({ path: p, async get() { const v = docs[p]; return { exists: v !== undefined, ref: { path: p }, updateTime: Timestamp.fromMillis(1000), data: () => clone(v) }; } }),
    async getAll(...refs) { return refs.map(r => { const v = docs[r.path]; return { exists: v !== undefined, ref: r, updateTime: Timestamp.fromMillis(1000), data: () => clone(v) }; }); },
    async runTransaction(fn) {
      const staged = [];
      const tx = {
        get: async r => { if (!r?.path && typeof r?.get === 'function') return r.get(); const v = docs[r.path]; return { exists: v !== undefined, ref: r, updateTime: Timestamp.fromMillis(1000), data: () => clone(v) }; },
        getAll: async (...refs) => refs.map(r => { const v = docs[r.path]; return { exists: v !== undefined, ref: r, updateTime: Timestamp.fromMillis(1000), data: () => clone(v) }; }),
        set: (r, d) => staged.push({ op: 'set', path: r.path, data: clone(d) }),
        update: (r, d) => staged.push({ op: 'update', path: r.path, data: clone(d) }),
        delete: r => staged.push({ op: 'delete', path: r.path })
      };
      const out = await fn(tx);
      for (const s of staged) { if (s.op === 'delete') delete docs[s.path]; else docs[s.path] = s.data; }
      return out;
    }
  };

  const consolidated = await readLedgerBatchesGcs(GCS_URI, { environment: 'DEV', projectId: 'geapa-convergencia-dev', rootPrefix: '', storageAdapter: adapter });
  const res = await runPostRestoreSuppression(fakeDb, {
    personId: 'PES-PITR-1',
    operationId: hex32('op-restore-run'),
    now: 1798200500000,
    approvalIds: [],
    externalTombstones: consolidated.ledger.entries,
    knownEnrollments: [],
    knownApprovals: []
  });
  assert.ok(res && typeof res === 'object');
  assert.equal(docs['memberIdentifiers/RGA_PITR'], undefined);
  assert.equal(docs['memberPrivateProfiles/PES-PITR-1'].academicReference, '');
  assert.equal(docs['memberPrivacyPurgeTombstones/PES-PITR-1_RGA'].suppressReimport, true);
});

test('7. Tentativa de alteração/exclusão indevida ou adulteração de digest falha fechado', async () => {
  const adapter = makeStrictIamGcsAdapter();
  const t1 = makeTombstone('PES-000041', 'RGA', 'op-tamper');
  const b1 = buildBatch({ environment: 'DEV', projectId: 'geapa-convergencia-dev', rootPrefix: '', batchId: t1.operationId, entries: [t1], createdAt: 1798200600000 });
  await writeLedgerBatchGcs(GCS_URI, b1, { storageAdapter: adapter });

  // IAM denies overwrite without precondition and delete
  await assert.rejects(() => adapter.overwriteWithoutPrecondition('portal-geapa-retention-ledger-dev', `dev/batches/${t1.operationId}.json`, '{}'), err => err.code === 403);
  await assert.rejects(() => adapter.deleteObject(), err => err.code === 403);

  // Divergent payload for same operationId fails with LEDGER_BATCH_CONFLICT
  const divergent = buildBatch({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    batchId: t1.operationId,
    entries: [{ ...t1, personRevisionAtPurge: 99 }],
    createdAt: 1798200600000
  });
  await assert.rejects(() => writeLedgerBatchGcs(GCS_URI, divergent, { storageAdapter: adapter }), /LEDGER_BATCH_CONFLICT/);

  // Tampered digest inside stored batch fails consolidation with LEDGER_BATCH_DIGEST_MISMATCH
  const key = `portal-geapa-retention-ledger-dev/dev/batches/${t1.operationId}.json`;
  const tampered = JSON.parse(adapter.objects.get(key));
  tampered.batchDigest = '0'.repeat(64);
  adapter.objects.set(key, JSON.stringify(tampered));
  await assert.rejects(() => readLedgerBatchesGcs(GCS_URI, { environment: 'DEV', projectId: 'geapa-convergencia-dev', rootPrefix: '', storageAdapter: adapter }), /LEDGER_BATCH_DIGEST_MISMATCH/);
});

test('8. Supersessão pós-restauração (POST_RESTORE_SUPPRESSION) consolida deterministicamente mesmo após rollback de revisão PITR e divergência ilegal bloqueia ANTES da gravação', async () => {
  const adapter = makeStrictIamGcsAdapter();
  const original = { ...makeTombstone('PES-SUP-1', 'RGA', 'op-orig', 1798200700000), personRevisionAtPurge: 10 };
  await reconcileLedgerFromTombstones({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    tombstones: [original],
    gcsUri: GCS_URI,
    storageAdapter: adapter,
    now: 1798200700100
  });
  assert.equal(adapter.stats.creates, 1);

  const recovery = {
    ...original,
    operationId: hex32('op-recovery'),
    approvalRef: 'POST_RESTORE_SUPPRESSION',
    purgedAt: 1798200705000,
    personRevisionAtPurge: 4
  };
  const recRes = await reconcileLedgerFromTombstones({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    tombstones: [recovery],
    gcsUri: GCS_URI,
    storageAdapter: adapter,
    now: 1798200705100
  });
  assert.equal(recRes.confirmed, true);
  assert.equal(recRes.entryCount, 1);
  assert.equal(adapter.stats.creates, 2);

  const consolidated = await readLedgerBatchesGcs(GCS_URI, {
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    storageAdapter: adapter
  });
  assert.equal(consolidated.batchCount, 2);
  assert.equal(consolidated.ledger.entryCount, 1);
  assert.equal(consolidated.ledger.entries[0].operationId, recovery.operationId);
  assert.equal(consolidated.ledger.entries[0].approvalRef, 'POST_RESTORE_SUPPRESSION');
  assert.equal(consolidated.ledger.entries[0].personRevisionAtPurge, 4);

  // Illegal non-recovery divergence for the same personId_scope MUST fail BEFORE writing to GCS
  const illegal = {
    ...original,
    operationId: hex32('op-illegal'),
    approvalRef: 'OTHER_APPROVAL_REF',
    purgedAt: 1798200710000,
    personRevisionAtPurge: 9
  };
  await assert.rejects(
    () => reconcileLedgerFromTombstones({
      environment: 'DEV',
      projectId: 'geapa-convergencia-dev',
      rootPrefix: '',
      tombstones: [illegal],
      gcsUri: GCS_URI,
      storageAdapter: adapter,
      now: 1798200710100
    }),
    /LEDGER_BATCH_CONFLICT:ENTRY_DIVERGENCE:PES-SUP-1_RGA/
  );
  assert.equal(adapter.stats.creates, 2);
});

test('9. Entradas pré-existentes no ledger local ausentes do GCS são exportadas em lotes imutáveis e confirmadas via read-back', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'geapa-batch-local-export-'));
  try {
    const ledgerOut = path.join(tmpDir, 'ledger.json');
    const localOnly = makeTombstone('PES-LOC-1', 'CPF', 'op-local-1', 1798200800000);
    const localLedger = buildLedger({
      environment: 'DEV',
      projectId: 'geapa-convergencia-dev',
      rootPrefix: '',
      entries: [localOnly],
      exportedAt: 1798200800100
    });
    writeLedgerFile(ledgerOut, localLedger);

    const adapter = makeStrictIamGcsAdapter();
    const newTombstone = makeTombstone('PES-LOC-2', 'RGA', 'op-new-2', 1798200801000);
    const res = await reconcileLedgerFromTombstones({
      environment: 'DEV',
      projectId: 'geapa-convergencia-dev',
      rootPrefix: '',
      tombstones: [newTombstone],
      ledgerOut,
      gcsUri: GCS_URI,
      storageAdapter: adapter,
      now: 1798200801100
    });
    assert.equal(res.confirmed, true);
    assert.equal(res.destinations.gcs.confirmed, true);
    assert.equal(res.destinations.gcs.batchCount, 2);
    assert.equal(res.destinations.gcs.entryCount, 2);

    const readBack = await readLedgerBatchesGcs(GCS_URI, {
      environment: 'DEV',
      projectId: 'geapa-convergencia-dev',
      rootPrefix: '',
      storageAdapter: adapter
    });
    assert.equal(readBack.ledger.entryCount, 2);
    assert.equal(readBack.ledger.ledgerDigest, res.destinations.gcs.ledgerDigest);
    assert.deepEqual(
      readBack.ledger.entries.map(e => e.id),
      ['PES-LOC-1_CPF', 'PES-LOC-2_RGA']
    );
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('10. Transição de formato preserva ledger único legado existente antes e depois de novos lotes imutáveis', async () => {
  const adapter = makeStrictIamGcsAdapter();
  const legacyEntry = makeTombstone('PES-LEG-1', 'RGA', 'op-legacy-1', 1798200900000);
  const legacyLedger = buildLedger({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    entries: [legacyEntry],
    exportedAt: 1798200900100
  });
  const legacyKey = 'portal-geapa-retention-ledger-dev/dev/ledger.json';
  const legacyBody = JSON.stringify(legacyLedger, null, 2) + '\n';
  adapter.objects.set(legacyKey, legacyBody);

  // Before any batch exists, readLedgerBatchesGcs reads the legacy single-object ledger
  const before = await readLedgerBatchesGcs(GCS_URI, {
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    storageAdapter: adapter
  });
  assert.equal(before.batchCount, 0);
  assert.equal(before.legacyEntryCount, 1);
  assert.deepEqual(before.ledger.entries.map(e => e.id), ['PES-LEG-1_RGA']);

  // Appending a new immutable batch preserves legacy ledger untouched and consolidates both
  const batchEntry = makeTombstone('PES-NEW-2', 'CPF', 'op-batch-2', 1798200905000);
  const res = await reconcileLedgerFromTombstones({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    tombstones: [batchEntry],
    gcsUri: GCS_URI,
    storageAdapter: adapter,
    now: 1798200905100
  });
  assert.equal(res.entryCount, 2);
  assert.equal(res.destinations.gcs.legacyEntryCount, 1);
  assert.equal(res.destinations.gcs.batchCount, 1);
  assert.equal(adapter.objects.get(legacyKey), legacyBody);
  assert.equal(adapter.stats.denied403, 0);

  // runPostRestoreReconcile (dry-run) sees both legacy and new batch entries
  const emptyDb = {
    collection: () => ({
      where() { return this; },
      async get() { return { docs: [] }; }
    })
  };
  const reconcileReport = await runPostRestoreReconcile({
    dryRun: true,
    project: 'geapa-convergencia-dev',
    environment: 'DEV',
    rootPrefix: '',
    gcsUri: GCS_URI,
    db: emptyDb,
    storageAdapter: adapter
  });
  assert.equal(reconcileReport.checkedPersons, 2);
  assert.deepEqual(
    reconcileReport.results.map(r => r.personId).sort(),
    ['PES-LEG-1', 'PES-NEW-2']
  );
});

test('11. Reconciliação parcial de operação multi-escopo (CPF+RGA no mesmo operationId) ignora entrada já confirmada sem LEDGER_BATCH_CONFLICT', async () => {
  const adapter = makeStrictIamGcsAdapter();
  const tCpf = makeTombstone('PES-MULTI-1', 'CPF', 'op-shared-multi', 1798201000000);
  const tRga = makeTombstone('PES-MULTI-1', 'RGA', 'op-shared-multi', 1798201000000);

  const initial = await reconcileLedgerFromTombstones({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    tombstones: [tCpf, tRga],
    gcsUri: GCS_URI,
    storageAdapter: adapter,
    now: 1798201000100
  });
  assert.equal(initial.confirmed, true);
  assert.equal(initial.entryCount, 2);
  assert.equal(initial.destinations.gcs.batchCount, 1);
  assert.equal(adapter.stats.creates, 1);

  // Partial reconcile passing ONLY the CPF tombstone must NOT rebuild the shared operationId batch
  const partial = await reconcileLedgerFromTombstones({
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    rootPrefix: '',
    tombstones: [tCpf],
    gcsUri: GCS_URI,
    storageAdapter: adapter,
    now: 1798201005000
  });
  assert.equal(partial.confirmed, true);
  assert.equal(partial.destinations.gcs.batchCount, 0);
  assert.equal(partial.entryCount, 2);
  assert.equal(partial.ledgerDigest, initial.ledgerDigest);
  assert.equal(adapter.stats.creates, 1);
  assert.equal(adapter.stats.preconditions412, 0);
});
