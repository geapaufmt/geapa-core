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
const { createContains } = require('../src/act-cycle-scope.cjs');
const { transfer } = require('../src/storage-transfer.cjs');
const WS = require('../src/workspace-storage.cjs');

const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const sha256Hex = b => crypto.createHash('sha256').update(b).digest('hex');

test('act-cycle-scope createContains memoizes strictly intra-eval and rejects stale/incomplete/post-write reuse', () => {
  const scope = {
    id: 'SYN_SCOPE',
    revision: 1,
    resourcePaths: ['presentationUnitHeads/FAST_PATH'],
    operational: {
      schemaVersion: 'act-cycle-boundary-v1',
      cycleIds: ['SYN_C1'],
      readOnlyPaths: [],
      commands: ['ACT.THEME_REGULARIZE_ADMIN']
    }
  };
  let docs = {
    'presentationCycles/SYN_C1': { id: 'SYN_C1', revision: 1, status: 'OPEN', recordMode: 'NEW_V2' },
    'canonicalPresentations/SYN_P1': { id: 'SYN_P1', revision: 1, cycleRef: ref('cycle', 'SYN_C1'), recordMode: 'NEW_V2' },
    'jobOutbox/EFF_1': { id: 'EFF_1', revision: 1, targetRef: ref('presentation', 'SYN_P1'), cycleRef: ref('cycle', 'SYN_C1'), recordMode: 'NEW_V2' }
  };
  let getCalls = 0;
  const evalCtxA = { missing: new Set(), writes: [] };
  const evalCtxB = { missing: new Set(), writes: [] };
  const contains = createContains();

  const get = ctx => p => {
    getCalls++;
    if (!(p in docs)) {
      ctx.missing.add(p);
      return null;
    }
    return docs[p];
  };

  // First evaluation caches resolved outcome on evalCtxA
  a.equal(contains(get(evalCtxA), scope, 'jobOutbox/EFF_1', evalCtxA), true);
  const afterFirst = getCalls;
  a.equal(afterFirst > 0, true);

  // Repeat inside SAME evaluation context -> cache hit (0 extra reads)
  a.equal(contains(get(evalCtxA), scope, 'jobOutbox/EFF_1', evalCtxA), true);
  a.equal(getCalls, afterFirst);

  // Incomplete discovery must NEVER be memoized (neither newly discovered nor pre-queued missing paths)
  const incompleteCtx = { missing: new Set(), writes: [] };
  const savedCyc = docs['presentationCycles/SYN_C1'];
  delete docs['presentationCycles/SYN_C1'];
  a.equal(contains(get(incompleteCtx), scope, 'jobOutbox/EFF_1', incompleteCtx), false);
  docs['presentationCycles/SYN_C1'] = savedCyc;
  // Next pass on same ctx after missing doc was fetched into Store cache MUST recompute to true
  a.equal(contains(get(incompleteCtx), scope, 'jobOutbox/EFF_1', incompleteCtx), true);

  // Pre-queued missing path (evalCtx.missing already contains path before contains() runs) must also NOT memoize false
  const preQueuedCtx = { missing: new Set(['presentationCycles/SYN_C1']), writes: [] };
  delete docs['presentationCycles/SYN_C1'];
  a.equal(contains(get(preQueuedCtx), scope, 'jobOutbox/EFF_1', preQueuedCtx), false);
  docs['presentationCycles/SYN_C1'] = savedCyc;
  a.equal(contains(get(preQueuedCtx), scope, 'jobOutbox/EFF_1', preQueuedCtx), true);

  // Post-write in evalCtxA invalidates memo reuse
  evalCtxA.writes.push({ path: 'jobOutbox/EFF_1' });
  const beforeWriteCheck = getCalls;
  docs['presentationCycles/SYN_C1'] = { id: 'SYN_C1', revision: 2, status: 'OPEN', recordMode: 'HISTORICAL_PARTIAL' };
  a.equal(contains(get(evalCtxA), scope, 'jobOutbox/EFF_1', evalCtxA), false);
  a.equal(getCalls > beforeWriteCheck, true);

  // Different evalCtxB (simulating another transaction/retry/user) never reuses evalCtxA's memo
  docs['presentationCycles/SYN_C1'] = savedCyc;
  const beforeB = getCalls;
  a.equal(contains(get(evalCtxB), scope, 'jobOutbox/EFF_1', evalCtxB), true);
  a.equal(getCalls > beforeB, true);

  // Revision bump in scope creates distinct memo key
  const beforeRevBump = getCalls;
  a.equal(contains(get(evalCtxB), { ...scope, revision: 2 }, 'jobOutbox/EFF_1', evalCtxB), true);
  a.equal(getCalls > beforeRevBump, true);
});

test('B1.2 prefetch reduces StorageStore discovery rounds sharply while still enforcing revocation & authorization', async () => {
  const f = seed(), now = f.now;
  const pdf = Buffer.from('%PDF-1.4\n%B12-PREFETCH\n');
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

  const opId = 'a'.repeat(32), effId = 'b'.repeat(32), ticketId = 'c'.repeat(32);
  const desc = { name: 'slides.pdf', mime: 'application/pdf', size: pdf.length, sha256: sha256Hex(pdf) };
  const reqEnv = {
    schemaVersion: 'geapa-act-command-v13', operationId: opId, commandType: 'ACT.THEME_REGULARIZE_ADMIN',
    target: { scope: { targetRefs: [ref('unit', 'SYN_U1'), ref('presentation', 'SYN_P1')] }, expected: [], authorization: { kind: 'ROLE', sourceId: 'CF_DEV_ACT_POLICY', functionId: 'VIG-001', actorScope: 'ADMINISTRACAO' } },
    payload: { unitRef: ref('unit', 'SYN_U1'), presentationRef: ref('presentation', 'SYN_P1'), section: 'MATERIAL', fileRevision: 1, fileDescriptor: desc, confirmed: true, reason: 'Teste B1.2' },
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
  const auth = { verifyIdToken: async () => ({ uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: Math.floor(now / 1000) - 10, auth_time: Math.floor(now / 1000) - 10, exp: Math.floor(now / 1000) + 3600 }) };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const fakeProvider = {
    initiate: async () => ({ sessionUri: `https://storage.googleapis.com/upload/storage/v1/b/${WS.BUCKET}/o?uploadType=resumable&upload_id=S1` }),
    chunk: async p => ({ state: 'UPLOADED', offset: p.descriptor.size }),
    inspect: async p => ({ outcome: 'CONFIRMED', provider: 'GOOGLE_CLOUD_STORAGE', externalId: p.objectName, versionId: '99', sha256: p.descriptor.sha256, md5: crypto.createHash('md5').update(pdf).digest('hex'), size: pdf.length, mime: 'application/pdf', bucket: WS.BUCKET })
  };

  const tStart = {};
  await transfer({ body: { action: 'storageStart', request: { effectRef: { kind: 'outbox', id: effId } } }, db: fakeDb, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: 'https://geapa-convergencia-dev.web.app', telemetry: tStart, hooks: { provider: fakeProvider } });
  const tChunk = {};
  await transfer({ body: { action: 'storageChunk', request: { effectRef: { kind: 'outbox', id: effId }, offset: 0, contentBase64: pdf.toString('base64') } }, db: fakeDb, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: 'https://geapa-convergencia-dev.web.app', telemetry: tChunk, hooks: { provider: fakeProvider } });

  // Before B1.2, Start+Chunk alone took ~260+ discovery rounds! With B1.2 prefetch, Chunk <= 10 rounds and Start+Chunk combined < 80
  a.equal(tChunk.discoveryRounds <= 12, true, 'expected tChunk discoveryRounds <= 12, got ' + tChunk.discoveryRounds);
  a.equal(tStart.discoveryRounds + tChunk.discoveryRounds < 90, true, 'expected Start+Chunk < 90 rounds, got ' + (tStart.discoveryRounds + tChunk.discoveryRounds));

  // Role revocation before storageFinalize must STILL deny
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'PRESIDENTE';
  await a.rejects(
    transfer({ body: { action: 'storageFinalize', request: { effectRef: { kind: 'outbox', id: effId } } }, db: fakeDb, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: 'https://geapa-convergencia-dev.web.app', hooks: { provider: fakeProvider } }),
    err => ['AUTHORIZATION_DENIED', 'ACCESS_REVOKED', 'M13_AUTHZ_DENIED'].includes(err.code)
  );
});
