'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');

Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GEAPA_ACTIVITY_COMMANDS_ENABLED: 'true',
  GEAPA_ACT_FLOWS_ENABLED: 'true',
  GEAPA_ACT_EXTENSIONS_ENABLED: 'true',
  GEAPA_ACT_STORAGE_ENABLED: 'true',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: process.env.FIRESTORE_EMULATOR_HOST || '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: process.env.FIREBASE_AUTH_EMULATOR_HOST || '127.0.0.1:9197'
});

const { Timestamp } = require('@google-cloud/firestore');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { DEMO, EXECUTOR, PROJECT } = require('../src/environment.cjs');
const { transfer } = require('../src/storage-transfer.cjs');
const { NoticeStore } = require('../src/storage-notice.cjs');
const WS = require('../src/workspace-storage.cjs');

const ORIGIN = 'https://geapa-convergencia-dev.web.app';
const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const sha256Hex = b => crypto.createHash('sha256').update(b).digest('hex');

function makeB13Harness(pdf, options = {}) {
  const f = seed(), now = f.now;
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  docs['memberRoleCatalog/CARGO-001'] = { ...docs['memberRoleCatalog/CARGO-001'], id: 'CARGO-001', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA' };
  docs['memberFunctions/VIG-001'] = { ...docs['memberFunctions/VIG-001'], id: 'VIG-001', idPessoa: 'PES-000001', idCargo: 'CARGO-001', scopeKey: 'ADMINISTRACAO' };
  docs['memberAuthBindings/CF_ADMIN'].active = true;
  docs['memberAuthBindings/CF_ADMIN'].domainVersion = 'm11';
  const put = (col, id, d) => { docs[col + '/' + id] = { id, revision: 1, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2', ...d }; };
  docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'CF_DEV_ACT_POLICY', revision: 1, active: true,
    origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APR',
    issuedAt: Timestamp.fromMillis(now - 60000), expiresAt: Timestamp.fromMillis(now + 3600000),
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: ['PRESENTATION_BOARD_READ', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_MATERIAL_REVIEW'],
    fieldMasks: { PRESENTATION_BOARD_READ: [], PRESENTATION_THEME_REVIEW: [], PRESENTATION_MATERIAL_REVIEW: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['PRESC_SYN_C1'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: [], resourceScope: { kind: 'PRESENTATIONS' } }
  };
  put('presentationPolicyReferences', 'SYN_EXEC', { approved: true, active: true, usage: 'EXECUTOR_RULE', cycleRef: ref('cycle', 'SYN_C1'), commands: ['ACT.OUTBOX_CLAIM', 'ACT.OUTBOX_OBSERVE', 'ACT.OUTBOX_RECONCILE'] });
  put('presentationPolicyReferences', 'SYN_UP', {
    approved: true, active: true, usage: 'MATERIAL_UPLOAD', cycleRef: ref('cycle', 'SYN_C1'), executorRuleRef: ref('policy', 'SYN_EXEC'),
    workspace: { enabled: true, provider: 'GOOGLE_CLOUD_STORAGE', projectId: PROJECT, bucket: WS.BUCKET, prefix: WS.PREFIX, maximumBytes: 50 * 1024 * 1024, mimeTypes: ['application/pdf'] }
  });
  put('presentationCycles', 'SYN_C1', { status: 'OPEN', currentConfigRef: ref('config', 'CFG', 'SYN_C1') });
  docs['presentationCycles/SYN_C1/configRevisions/CFG'] = { id: 'CFG', revision: 1, approved: true, parameters: { planningMode: 'RECOGNIZED_PREAGENDA' } };
  put('presentationUnitHeads', 'SYN_U1', { cycleRef: ref('cycle', 'SYN_C1'), personRef: ref('person', 'PES-000001'), presentationRef: ref('presentation', 'SYN_P1') });
  put('canonicalPresentations', 'SYN_P1', { cycleRef: ref('cycle', 'SYN_C1'), unitRef: ref('unit', 'SYN_U1'), personRef: ref('person', 'PES-000001'), materialRequirementRef: ref('requirement', 'SYN_R1') });
  put('presentationMaterialRequirements', 'SYN_R1', { cycleRef: ref('cycle', 'SYN_C1'), presentationRef: ref('presentation', 'SYN_P1'), uploadPolicyRef: ref('policy', 'SYN_UP'), currentRevisionRef: { kind: 'requirementRevision', id: 'SYN_R1', number: 1 } });

  const opId = options.opId || 'd'.repeat(32);
  const effId = options.effId || 'e'.repeat(32);
  const ticketId = options.ticketId || 'f'.repeat(32);
  const desc = { name: 'b13-slides.pdf', mime: 'application/pdf', size: pdf.length, sha256: sha256Hex(pdf) };
  const reqEnv = {
    schemaVersion: 'geapa-act-command-v13', operationId: opId, commandType: 'ACT.THEME_REGULARIZE_ADMIN',
    target: { scope: { targetRefs: [ref('unit', 'SYN_U1'), ref('presentation', 'SYN_P1')] }, expected: [], authorization: { kind: 'ROLE', sourceId: 'CF_DEV_ACT_POLICY', functionId: 'VIG-001', actorScope: 'ADMINISTRACAO' } },
    payload: { unitRef: ref('unit', 'SYN_U1'), presentationRef: ref('presentation', 'SYN_P1'), section: 'MATERIAL', fileRevision: 1, fileDescriptor: desc, confirmed: true, reason: 'Teste B1.3' },
    evidenceRefs: [], decisionRef: null
  };
  const { createDomain } = require('../src/domain.cjs');
  const digest = JSON.parse(createDomain(() => { throw Error('IO'); }).run(x => f4SharedCommandCatalog_().digest(x.p, { ...x.r, ownerUid: 'CF_ADMIN', expectedRevisions: [] }), { p: PROJECT, r: reqEnv }));
  docs['activityExecutorControl/current'] = { schemaVersion: 'activity-executor-control-v1', projectId: PROJECT, enabled: true, revision: 1, actorUids: ['CF_ADMIN'], policyIds: ['CF_DEV_ACT_POLICY'], startsAt: now - 1000, expiresAt: now + 3600000, browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] } };
  docs['actFlowExecutorScopes/SYN_SC'] = { id: 'SYN_SC', projectId: PROJECT, synthetic: true, revision: 1, resourcePaths: ['presentationUnitHeads/SYN_U1'], operational: { schemaVersion: 'act-cycle-boundary-v1', cycleIds: ['SYN_C1'], readOnlyPaths: ['presentationPolicyReferences/SYN_UP', 'presentationPolicyReferences/SYN_EXEC'], commands: ['ACT.THEME_REGULARIZE_ADMIN', 'ACT.OUTBOX_CLAIM', 'ACT.OUTBOX_OBSERVE', 'ACT.OUTBOX_RECONCILE'] } };
  for (const cmd of ['THEME_REGULARIZE_ADMIN', 'OUTBOX_CLAIM', 'OUTBOX_OBSERVE', 'OUTBOX_RECONCILE']) {
    docs['commandExecutorRoutes/ACT_FLOW_' + cmd] = { schemaVersion: 'geapa-act-flow-route-v1', projectId: PROJECT, routeId: 'ACT_FLOW_' + cmd, commandType: 'ACT.' + cmd, scopeId: 'SYN_SC', syntheticOnly: true, executor: EXECUTOR, state: 'ACTIVE', epoch: 1, revision: 1, actorUids: ['CF_ADMIN'], operationIds: [], maxOperations: 50, availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000 };
  }
  docs['actStorageControl/current'] = { schemaVersion: 'act-storage-control-v1', projectId: PROJECT, enabled: true, syntheticOnly: true, provider: 'GOOGLE_CLOUD_STORAGE', bucket: WS.BUCKET, actorUids: ['CF_ADMIN'], effectIds: [], scopeIds: ['SYN_SC'], noticeUnitIds: [], startsAt: now - 1000, expiresAt: now + 3600000, availabilityMode: 'TIMEBOXED' };
  docs['portalReaderControl/current'] = { enabled: true, generation: 5, operationalWrites: true };
  docs['commandExecutorOwners/' + opId] = { operationId: opId, ownerUid: 'CF_ADMIN', routeId: 'ACT_FLOW_THEME_REGULARIZE_ADMIN', executor: EXECUTOR, digest };
  docs['commandReceipts/' + opId] = { operationId: opId, state: 'COMPLETED' };
  docs['commandRequests/' + opId] = { ...reqEnv, ownerUid: 'CF_ADMIN', digest, ticketId, receivedAt: Timestamp.fromMillis(now - 500), state: 'RECEIVED' };
  docs['memberAdmissionTickets/' + ticketId] = { schemaVersion: 'member-admission-ticket-v13', id: ticketId, operationId: opId, ownerUid: 'CF_ADMIN', idPessoa: 'PES-000001', requestEnvelope: reqEnv, digest, authProofs: [], issuedAt: Timestamp.fromMillis(now - 500), expiresAt: Timestamp.fromMillis(now + 3600000), tokenExpiresAt: Timestamp.fromMillis(now + 3600000), authorityEpoch: 1, status: 'ISSUED' };
  docs['commandProvenance/' + opId] = { schemaVersion: 'member-command-provenance-v13', operationId: opId, ownerUid: 'CF_ADMIN', ticketId, digest, authRequests: [{ schemaVersion: 'act-authz-request-v13', uid: 'CF_ADMIN', kind: 'ROLE', sourceId: 'CF_DEV_ACT_POLICY', functionId: 'VIG-001', actorScope: 'ADMINISTRACAO', capability: 'PRESENTATION_THEME_REVIEW', expected: { authorityEpoch: 1, policyEpoch: 1, readAuthzEpoch: 1, subjectEpoch: 1, bindingVersion: 1, personRevision: 1, authorizationRevision: 1 }, tokenExpiresAt: Timestamp.fromMillis(now + 3600000), admissionExpiresAt: Timestamp.fromMillis(now + 3600000), target: { personId: 'PES-000001', scopeKey: 'PRESC_SYN_C1', boardId: null, roleKey: null, resources: ['presentationUnitHeads/SYN_U1', 'canonicalPresentations/SYN_P1'], fieldMask: [], command: { schemaVersion: 'geapa-command-v2-candidate', operationId: opId, commandType: 'ACT.THEME_REGULARIZE_ADMIN', payload: reqEnv.payload, scope: reqEnv.target.scope, expected: [] } }, evidenceRefs: [] }] };
  docs['jobOutbox/' + effId] = { id: effId, revision: 1, effectKind: 'FILE_CREATE', targetRef: ref('presentation', 'SYN_P1'), cycleRef: ref('cycle', 'SYN_C1'), ownerPersonRef: ref('person', 'PES-000001'), policyRef: ref('policy', 'SYN_UP'), policyRevision: 1, details: { fileDescriptor: desc, administrativeRegistration: { unitRef: ref('unit', 'SYN_U1'), section: 'MATERIAL', fileRevision: 1 } }, actor: { uid: 'CF_ADMIN', personId: 'PES-000001', personRef: ref('person', 'PES-000001'), bindingVersion: 1 }, authorityBasis: { functionBasis: { functionId: 'VIG-001' } }, status: 'PENDING', state: 'PENDING', nextAttemptAt: Timestamp.fromMillis(now - 500), dueAt: Timestamp.fromMillis(now - 500), leaseFence: 0, attemptCount: 0, createdByOperation: opId, createdAt: Timestamp.fromMillis(now) };

  const stamp = Timestamp.fromMillis(now);
  const cloneDoc = d => (d === undefined ? undefined : decode(encode(d)));
  const makeSnap = (p, data) => ({ ref: { path: p }, exists: data !== undefined, data: () => cloneDoc(data), updateTime: stamp });
  const fakeDb = {
    projectId: DEMO, doc: p => ({ path: p }),
    getAll: async (...refs) => refs.map(r => makeSnap(r.path, docs[r.path])),
    runTransaction: async fn => {
      const staged = [];
      const tx = {
        get: async r => (r.filters ? { empty: true, size: 0, docs: [] } : makeSnap(r.path, docs[r.path])),
        getAll: async (...refs) => refs.map(r => makeSnap(r.path, docs[r.path])),
        set: (r, d) => staged.push(['set', r.path, cloneDoc(d)]),
        update: (r, d) => staged.push(['update', r.path, cloneDoc(d)]),
        delete: r => staged.push(['delete', r.path])
      };
      const out = await fn(tx);
      for (const [m, p, d] of staged) {
        if (m === 'delete') delete docs[p];
        else if (m === 'update') docs[p] = { ...(docs[p] || {}), ...d };
        else docs[p] = d;
      }
      return out;
    }
  };
  let revoked = false;
  const auth = {
    verifyIdToken: async (tok, checkRevoked) => {
      a.equal(checkRevoked, true);
      if (revoked) throw Object.assign(new Error('auth/id-token-revoked'), { code: 'auth/id-token-revoked' });
      return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: Math.floor(now / 1000) - 10, auth_time: Math.floor(now / 1000) - 10, exp: Math.floor(now / 1000) + 3600 };
    }
  };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const fakeProvider = {
    initiate: async () => ({ sessionUri: `https://storage.googleapis.com/upload/storage/v1/b/${WS.BUCKET}/o?uploadType=resumable&upload_id=B13` }),
    progress: async () => ({ state: 'UPLOADING', offset: 0 }),
    chunk: async p => ({ state: 'UPLOADED', offset: p.descriptor.size }),
    inspect: async p => ({ outcome: 'CONFIRMED', provider: 'GOOGLE_CLOUD_STORAGE', externalId: p.objectName, versionId: '101', sha256: p.descriptor.sha256, md5: crypto.createHash('md5').update(pdf).digest('hex'), size: pdf.length, mime: 'application/pdf', bucket: WS.BUCKET })
  };
  return { docs, fakeDb, auth, appCheck, fakeProvider, effId, effectRef: ref('outbox', effId), revoke: () => { revoked = true; } };
}

test('B1.3 consolidates 1-chunk upload to <=6 TXs, <=2 authCalls/req, 0-TX replay & status, and persists full M13 state', async () => {
  const pdf = Buffer.from('%PDF-1.4\n%SYNTHETIC-B13\n');
  const h = makeB13Harness(pdf);

  const tStart = {};
  const rStart = await transfer({ body: { action: 'storageStart', request: { effectRef: h.effectRef } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tStart, hooks: { provider: h.fakeProvider } });
  a.equal(rStart.state, 'UPLOADING');
  a.equal(tStart.transactions <= 3, true, 'expected Start TXs <= 3, got ' + tStart.transactions);
  a.equal(tStart.authCalls <= 2, true, 'expected Start authCalls <= 2, got ' + tStart.authCalls);

  const tStatus = {};
  const rStatus = await transfer({ body: { action: 'storageStatus', request: { effectRef: h.effectRef } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tStatus, hooks: { provider: h.fakeProvider } });
  a.equal(rStatus.state, 'UPLOADING');
  a.equal(tStatus.transactions, 0);
  a.equal(tStatus.authCalls, 1);

  const tChunk = {};
  const rChunk = await transfer({ body: { action: 'storageChunk', request: { effectRef: h.effectRef, offset: 0, contentBase64: pdf.toString('base64') } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tChunk, hooks: { provider: h.fakeProvider } });
  a.equal(rChunk.state, 'UPLOADED');
  a.equal(tChunk.transactions <= 2, true, 'expected Chunk TXs <= 2, got ' + tChunk.transactions);
  a.equal(tChunk.authCalls, 1);

  const tFin = {};
  const rFin = await transfer({ body: { action: 'storageFinalize', request: { effectRef: h.effectRef } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tFin, hooks: { provider: h.fakeProvider } });
  a.equal(rFin.state, 'CONFIRMED');
  a.ok(rFin.artifactRef);
  a.equal(tFin.transactions, 1);
  a.equal(tFin.authCalls <= 2, true, 'expected Finalize authCalls <= 2, got ' + tFin.authCalls);
  a.equal(tStart.transactions + tChunk.transactions + tFin.transactions <= 6, true);

  // Idempotent replay on CONFIRMED performs 0 transactions
  const tReplay = {};
  const rReplay = await transfer({ body: { action: 'storageFinalize', request: { effectRef: h.effectRef } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tReplay, hooks: { provider: h.fakeProvider } });
  a.equal(rReplay.state, 'CONFIRMED');
  a.deepEqual(rReplay.artifactRef, rFin.artifactRef);
  a.equal(tReplay.transactions, 0);

  // All M13 & artifact docs persisted atomically + generation bumped
  const cols = Object.keys(h.docs);
  for (const prefix of ['commandRequests/', 'commandProvenance/', 'commandReceipts/', 'commandLedger/', 'commandLeases/', 'memberAudit/', 'commandProjectionInvalidations/', 'presentationArtifacts/']) {
    a.equal(cols.some(k => k.startsWith(prefix)), true, 'missing M13 collection ' + prefix);
  }
  a.equal(h.docs['jobOutbox/' + h.effId].status, 'CONFIRMED');
  a.ok(h.docs['portalReaderResourceFences/activities'], 'targeted projection fence should be written');
});

test('B1.3 terminal beforeCommit auth check blocks commit when session is revoked right before commit', async () => {
  const pdf = Buffer.from('%PDF-1.4\n%SYNTHETIC-B13-REVOKED\n');
  const h = makeB13Harness(pdf);
  await transfer({ body: { action: 'storageStart', request: { effectRef: h.effectRef } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: h.fakeProvider } });
  await transfer({ body: { action: 'storageChunk', request: { effectRef: h.effectRef, offset: 0, contentBase64: pdf.toString('base64') } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: h.fakeProvider } });

  // Simulate revocation occurring between inspect() completion and final Firestore commit
  const revokingProvider = {
    ...h.fakeProvider,
    inspect: async p => {
      const res = await h.fakeProvider.inspect(p);
      h.revoke();
      return res;
    }
  };
  await a.rejects(
    transfer({ body: { action: 'storageFinalize', request: { effectRef: h.effectRef } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: revokingProvider } }),
    err => err.code === 'AUTH_BINDING_INVALID'
  );
  a.notEqual(h.docs['jobOutbox/' + h.effId].status, 'CONFIRMED');
  a.equal(Object.keys(h.docs).some(k => k.startsWith('presentationArtifacts/')), false);

  // Also test session revoked strictly between Start and Finalize
  const h2 = makeB13Harness(pdf, { opId: '1'.repeat(32), effId: '2'.repeat(32), ticketId: '3'.repeat(32) });
  await transfer({ body: { action: 'storageStart', request: { effectRef: h2.effectRef } }, db: h2.fakeDb, auth: h2.auth, token: 'tok', appCheck: h2.appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: h2.fakeProvider } });
  h2.revoke();
  await a.rejects(
    transfer({ body: { action: 'storageFinalize', request: { effectRef: h2.effectRef } }, db: h2.fakeDb, auth: h2.auth, token: 'tok', appCheck: h2.appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: h2.fakeProvider } }),
    err => err.code === 'AUTH_BINDING_INVALID'
  );
  a.notEqual(h2.docs['jobOutbox/' + h2.effId].status, 'CONFIRMED');
});

test('B1.3 preserves hooks.afterSystemReserve fallback and NoticeStore systemOperationId handling', async () => {
  const pdf = Buffer.from('%PDF-1.4\n%SYNTHETIC-B13-HOOKS\n');
  const h = makeB13Harness(pdf);
  let reserveHooks = 0, commitHooks = 0;
  const hooks = {
    provider: h.fakeProvider,
    afterSystemReserve: async () => { reserveHooks++; },
    afterSystemCommit: async () => { commitHooks++; }
  };
  await transfer({ body: { action: 'storageStart', request: { effectRef: h.effectRef } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, hooks });
  await transfer({ body: { action: 'storageChunk', request: { effectRef: h.effectRef, offset: 0, contentBase64: pdf.toString('base64') } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, hooks });
  const rFin = await transfer({ body: { action: 'storageFinalize', request: { effectRef: h.effectRef } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, hooks });
  a.equal(rFin.state, 'CONFIRMED');
  a.equal(reserveHooks >= 2, true);
  a.equal(commitHooks >= 2, true);

  // NoticeStore regression: accepts valid 32-hex systemOperationId and fails closed on invalid format
  const store = Object.create(NoticeStore.prototype);
  store.control = { policyIds: ['P1'] };
  store.operationId = '0'.repeat(32);
  a.equal(store.io(JSON.stringify({ kind: 'systemOperationId', operationId: 'a'.repeat(32) })), 'null');
  a.equal(store.operationId, 'a'.repeat(32));
  a.throws(() => store.io(JSON.stringify({ kind: 'systemOperationId', operationId: 'bad-id' })), err => err.code === 'COMMAND_TYPE_INVALID');
});

test('B1.3 resolves GCS provider before persisting initiationStartedAt so transient init failures stay retryable', async () => {
  const pdf = Buffer.from('%PDF-1.4\n%SYNTHETIC-B13-PROV-FAIL\n');
  const h = makeB13Harness(pdf);
  const origRuntimeProvider = WS.runtimeProvider;
  WS.runtimeProvider = async () => { throw Object.assign(new Error('TRANSIENT_METADATA_ERR'), { code: 'SERVICE_UNAVAILABLE' }); };
  try {
    await a.rejects(
      transfer({ body: { action: 'storageStart', request: { effectRef: h.effectRef } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN }),
      err => err.code === 'SERVICE_UNAVAILABLE'
    );
  } finally {
    WS.runtimeProvider = origRuntimeProvider;
  }
  const mid = h.docs['jobOutbox/' + h.effId];
  a.equal(mid.workspaceReservation.initiationStartedAt, undefined);
  a.equal(mid.workspaceReservation.transferLease.until, 0);

  // Subsequent retry with healthy provider must succeed instead of SESSION_RECONCILIATION_REQUIRED
  const retry = await transfer({ body: { action: 'storageStart', request: { effectRef: h.effectRef } }, db: h.fakeDb, auth: h.auth, token: 'tok', appCheck: h.appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: h.fakeProvider } });
  a.equal(retry.state, 'UPLOADING');
  a.equal(retry.offset, 0);
});
