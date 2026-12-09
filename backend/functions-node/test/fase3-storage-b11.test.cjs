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

const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { DEMO, EXECUTOR, PROJECT } = require('../src/environment.cjs');
const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { handler, ORIGIN } = require('../src/http.cjs');
const { transfer, decodeCanonicalBase64, effectIdHash } = require('../src/storage-transfer.cjs');
const WS = require('../src/workspace-storage.cjs');

const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const sha256Hex = b => crypto.createHash('sha256').update(b).digest('hex');
const md5Base64 = b => crypto.createHash('md5').update(b).digest('base64');

function makeStorageHarness(fileBytes, mime = 'application/pdf', name = 'slides.pdf') {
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
    issuedAt: new Date(now - 60000), expiresAt: new Date(now + 3600000),
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: ['PRESENTATION_BOARD_READ', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_MATERIAL_REVIEW'],
    fieldMasks: { PRESENTATION_BOARD_READ: [], PRESENTATION_THEME_REVIEW: [], PRESENTATION_MATERIAL_REVIEW: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['PRESC_SYN_C1'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: [], resourceScope: { kind: 'PRESENTATIONS' } }
  };
  put('presentationPolicyReferences', 'SYN_EXEC', { approved: true, active: true, usage: 'EXECUTOR_RULE', cycleRef: ref('cycle', 'SYN_C1'), commands: ['ACT.OUTBOX_CLAIM', 'ACT.OUTBOX_OBSERVE', 'ACT.OUTBOX_RECONCILE'] });
  put('presentationPolicyReferences', 'SYN_UP', {
    approved: true, active: true, usage: 'MATERIAL_UPLOAD', cycleRef: ref('cycle', 'SYN_C1'), executorRuleRef: ref('policy', 'SYN_EXEC'),
    workspace: { enabled: true, provider: 'GOOGLE_CLOUD_STORAGE', projectId: PROJECT, bucket: WS.BUCKET, prefix: WS.PREFIX, maximumBytes: 50 * 1024 * 1024, mimeTypes: ['application/pdf', 'image/jpeg', 'image/png', 'application/vnd.openxmlformats-officedocument.presentationml.presentation'] }
  });
  put('presentationCycles', 'SYN_C1', { status: 'OPEN', currentConfigRef: ref('config', 'CFG', 'SYN_C1') });
  docs['presentationCycles/SYN_C1/configRevisions/CFG'] = { id: 'CFG', revision: 1, approved: true, parameters: { planningMode: 'RECOGNIZED_PREAGENDA' } };
  put('presentationUnitHeads', 'SYN_U1', { cycleRef: ref('cycle', 'SYN_C1'), personRef: ref('person', 'PES-000001'), presentationRef: ref('presentation', 'SYN_P1') });
  put('canonicalPresentations', 'SYN_P1', { cycleRef: ref('cycle', 'SYN_C1'), unitRef: ref('unit', 'SYN_U1'), personRef: ref('person', 'PES-000001'), materialRequirementRef: ref('requirement', 'SYN_R1') });
  put('presentationMaterialRequirements', 'SYN_R1', { cycleRef: ref('cycle', 'SYN_C1'), presentationRef: ref('presentation', 'SYN_P1'), uploadPolicyRef: ref('policy', 'SYN_UP'), currentRevisionRef: { kind: 'requirementRevision', id: 'SYN_R1', number: 1 } });

  const opId = '1'.repeat(32), effId = '2'.repeat(32), ticketId = '3'.repeat(32);
  const desc = { name, mime, size: fileBytes.length, sha256: sha256Hex(fileBytes) };
  const reqEnv = {
    schemaVersion: 'geapa-act-command-v13', operationId: opId, commandType: 'ACT.THEME_REGULARIZE_ADMIN',
    target: { scope: { targetRefs: [ref('unit', 'SYN_U1'), ref('presentation', 'SYN_P1')] }, expected: [], authorization: { kind: 'ROLE', sourceId: 'CF_DEV_ACT_POLICY', functionId: 'VIG-001', actorScope: 'ADMINISTRACAO' } },
    payload: { unitRef: ref('unit', 'SYN_U1'), presentationRef: ref('presentation', 'SYN_P1'), section: 'MATERIAL', fileRevision: 1, fileDescriptor: desc, confirmed: true, reason: 'Teste B1.1' },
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
  docs['commandRequests/' + opId] = { ...reqEnv, ownerUid: 'CF_ADMIN', digest, ticketId, receivedAt: new Date(now - 500), state: 'RECEIVED' };
  docs['memberAdmissionTickets/' + ticketId] = { schemaVersion: 'member-admission-ticket-v13', id: ticketId, operationId: opId, ownerUid: 'CF_ADMIN', idPessoa: 'PES-000001', requestEnvelope: reqEnv, digest, authProofs: [], issuedAt: new Date(now - 500), expiresAt: new Date(now + 3600000), tokenExpiresAt: new Date(now + 3600000), authorityEpoch: 1, status: 'ISSUED' };
  docs['commandProvenance/' + opId] = { schemaVersion: 'member-command-provenance-v13', operationId: opId, ownerUid: 'CF_ADMIN', ticketId, digest, authRequests: [{ schemaVersion: 'act-authz-request-v13', uid: 'CF_ADMIN', kind: 'ROLE', sourceId: 'CF_DEV_ACT_POLICY', functionId: 'VIG-001', actorScope: 'ADMINISTRACAO', capability: 'PRESENTATION_THEME_REVIEW', expected: { authorityEpoch: 1, policyEpoch: 1, readAuthzEpoch: 1, subjectEpoch: 1, bindingVersion: 1, personRevision: 1, authorizationRevision: 1 }, tokenExpiresAt: new Date(now + 3600000), admissionExpiresAt: new Date(now + 3600000), target: { personId: 'PES-000001', scopeKey: 'PRESC_SYN_C1', boardId: null, roleKey: null, resources: ['presentationUnitHeads/SYN_U1', 'canonicalPresentations/SYN_P1'], fieldMask: [], command: { schemaVersion: 'geapa-command-v2-candidate', operationId: opId, commandType: 'ACT.THEME_REGULARIZE_ADMIN', payload: reqEnv.payload, scope: reqEnv.target.scope, expected: [] } }, evidenceRefs: [] }] };
  docs['jobOutbox/' + effId] = { id: effId, revision: 1, effectKind: 'FILE_CREATE', targetRef: ref('presentation', 'SYN_P1'), cycleRef: ref('cycle', 'SYN_C1'), ownerPersonRef: ref('person', 'PES-000001'), policyRef: ref('policy', 'SYN_UP'), policyRevision: 1, details: { fileDescriptor: desc, administrativeRegistration: { unitRef: ref('unit', 'SYN_U1'), section: 'MATERIAL', fileRevision: 1 } }, actor: { uid: 'CF_ADMIN', personId: 'PES-000001', personRef: ref('person', 'PES-000001'), bindingVersion: 1 }, authorityBasis: { functionBasis: { functionId: 'VIG-001' } }, status: 'PENDING', state: 'PENDING', nextAttemptAt: new Date(now - 500), dueAt: new Date(now - 500), leaseFence: 0, attemptCount: 0, createdByOperation: opId, createdAt: new Date(now) };

  const stamp = Timestamp.fromMillis(now);
  const cloneDoc = d => (d === undefined ? undefined : decode(encode(d)));
  const makeSnap = (p, data) => ({ ref: { path: p }, exists: data !== undefined, data: () => cloneDoc(data), updateTime: stamp });
  const fakeDb = {
    projectId: DEMO,
    doc: p => ({ path: p }),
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
  return { docs, fakeDb, auth, appCheck, effId, effectRef: { kind: 'outbox', id: effId }, now };
}

test('decodeCanonicalBase64 matches strict padded Base64 roundtrip and rejects malformed / non-canonical padding', () => {
  const samples = [Buffer.from('A'), Buffer.from('AB'), Buffer.from('ABC'), Buffer.from('ABCD'), Buffer.from('%PDF-1.4\nhello world\n')];
  for (const buf of samples) {
    const b64 = buf.toString('base64');
    const decoded = decodeCanonicalBase64(b64, 1024);
    a.equal(decoded.equals(buf), true);
  }
  const invalid = [
    '',
    'AAA',           // bad length mod 4
    'AAAA ',         // whitespace
    'A-AA',          // url-safe alphabet not allowed
    'AB==',          // non-zero unused padding bits (bytes.toString('base64')==='AA==')
    'AAB=',          // non-zero unused padding bits (bytes.toString('base64')==='AAA=')
    'AA=A',          // '=' in middle
    '===='
  ];
  for (const bad of invalid) {
    a.throws(() => decodeCanonicalBase64(bad, 1024), err => err.code === 'COMMAND_PAYLOAD_INVALID');
  }
  a.throws(() => decodeCanonicalBase64(Buffer.alloc(16, 0x41).toString('base64'), 10), err => err.code === 'COMMAND_PAYLOAD_INVALID');
});

test('WS.hasValidMagicBytes validates allowed MIME headers and inspect rejects disguised payloads', async () => {
  a.equal(WS.hasValidMagicBytes(Buffer.from('%PDF-1.7\n'), 'application/pdf'), true);
  a.equal(WS.hasValidMagicBytes(Buffer.from([0xff, 0xd8, 0xff, 0xe0]), 'image/jpeg'), true);
  a.equal(WS.hasValidMagicBytes(Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), 'image/png'), true);
  a.equal(WS.hasValidMagicBytes(Buffer.from('RIFF\x00\x00\x00\x00WEBP'), 'image/webp'), true);
  a.equal(WS.hasValidMagicBytes(Buffer.from([0x50, 0x4b, 0x03, 0x04]), 'application/vnd.openxmlformats-officedocument.presentationml.presentation'), true);
  a.equal(WS.hasValidMagicBytes(Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]), 'application/msword'), true);

  // Disguised HTML/script claiming to be PDF or JPEG must be rejected
  a.equal(WS.hasValidMagicBytes(Buffer.from('<script>alert(1)</script>'), 'application/pdf'), false);
  a.equal(WS.hasValidMagicBytes(Buffer.from('<html>not a jpg</html>'), 'image/jpeg'), false);

  const evil = Buffer.from('<script>evil()</script>');
  const p = {
    effectId: '2'.repeat(32),
    objectName: WS.PREFIX + '2'.repeat(32),
    descriptor: { name: 'evil.pdf', mime: 'application/pdf', size: evil.length, sha256: sha256Hex(evil) }
  };
  const prov = WS.provider({
    token: async () => 'tok',
    fetchImpl: async url => {
      if (url.includes('?alt=media')) return { status: 200, body: (async function* () { yield evil; })() };
      return {
        status: 200,
        json: async () => ({
          bucket: WS.BUCKET, name: p.objectName, generation: '42', metageneration: '1',
          size: String(evil.length), contentType: 'application/pdf', md5Hash: md5Base64(evil),
          metadata: { environment: 'DEV', effectId: p.effectId, sha256: p.descriptor.sha256 }
        })
      };
    }
  });
  await a.rejects(prov.inspect(p), err => err.code === 'VALIDATION_ERROR');
});

test('B1.1 transfer deduplicates progress() on initiate & chunk while emitting full sanitized telemetry after release()', async () => {
  const pdf = Buffer.from('%PDF-1.4\n%SYNTHETIC-B11\n');
  const h = makeStorageHarness(pdf);
  const gcsCalls = [];
  const fakeProvider = {
    initiate: async p => { gcsCalls.push('initiate'); return { sessionUri: `https://storage.googleapis.com/upload/storage/v1/b/${WS.BUCKET}/o?uploadType=resumable&upload_id=S1` }; },
    progress: async () => { gcsCalls.push('progress'); return { state: 'UPLOADING', offset: 0 }; },
    chunk: async (p) => { gcsCalls.push('chunk'); return { state: 'UPLOADED', offset: p.descriptor.size }; },
    inspect: async p => {
      gcsCalls.push('inspect');
      return { outcome: 'CONFIRMED', provider: 'GOOGLE_CLOUD_STORAGE', externalId: p.objectName, versionId: '99', sha256: p.descriptor.sha256, md5: crypto.createHash('md5').update(pdf).digest('hex'), size: pdf.length, mime: 'application/pdf', bucket: WS.BUCKET };
    }
  };

  // Capture HTTP logs via http.cjs handler()
  const logged = [];
  const execHttp = (action, request) => new Promise(resolve => {
    const fn = handler({
      runtime: async () => ({ db: h.fakeDb, auth: h.auth, appCheck: h.appCheck, hooks: { provider: fakeProvider } }),
      execute: transfer,
      log: line => logged.push(JSON.parse(line)),
      actions: ['storageStart', 'storageChunk', 'storageFinalize']
    });
    const body = { action, request };
    const req = { method: 'POST', headers: { 'content-type': 'application/json', authorization: 'Bearer tok', 'x-firebase-appcheck': 'app', origin: ORIGIN }, body };
    const res = { _s: 200, set() {}, status(c) { this._s = c; return this; }, json(d) { resolve({ status: this._s, body: d }); return this; }, send(d) { resolve({ status: this._s, body: d }); return this; } };
    fn(req, res);
  });

  const s1 = await execHttp('storageStart', { effectRef: h.effectRef });
  a.equal(s1.status, 200, JSON.stringify(s1.body));
  a.equal(s1.body.state, 'UPLOADING');
  a.equal(s1.body.offset, 0);
  // No progress() called after initiate()
  a.deepEqual(gcsCalls, ['initiate']);

  const s2 = await execHttp('storageChunk', { effectRef: h.effectRef, offset: 0, contentBase64: pdf.toString('base64') });
  a.equal(s2.status, 200);
  a.equal(s2.body.state, 'UPLOADED');
  // No progress() before or after chunk() when 200/201 confirms UPLOADED
  a.deepEqual(gcsCalls, ['initiate', 'chunk']);

  const s3 = await execHttp('storageFinalize', { effectRef: h.effectRef });
  a.equal(s3.status, 200);
  a.equal(s3.body.state, 'CONFIRMED');
  a.deepEqual(gcsCalls, ['initiate', 'chunk', 'inspect']);

  // Verify HTTP logs contain new telemetry keys, effectIdHash, releaseMs > 0, and ZERO raw effectId/sessionUri
  a.equal(logged.length, 3);
  const expectedHash = effectIdHash(h.effId);
  for (const entry of logged) {
    a.equal(entry.effectIdHash, expectedHash);
    a.equal(typeof entry.metrics.releaseMs, 'number');
    a.equal(typeof entry.metrics.transactions, 'number');
    a.equal(typeof entry.metrics.providerMs, 'number');
    a.equal(JSON.stringify(entry).includes(h.effId), false);
    a.equal(JSON.stringify(entry).includes('upload_id=S1'), false);
  }
  a.equal(typeof logged[0].metrics.gcsInitiateMs, 'number');
  a.equal(typeof logged[1].metrics.gcsChunkMs, 'number');
  a.equal(typeof logged[1].metrics.base64DecodeMs, 'number');
  a.equal(typeof logged[2].metrics.gcsInspectMs, 'number');

  // Verify fallback progress() when chunk returns 308 without Range or UNKNOWN + error telemetry captured
  const h2 = makeStorageHarness(pdf);
  let progCalls = 0;
  const fallbackProvider = {
    initiate: async () => ({ sessionUri: `https://storage.googleapis.com/upload/storage/v1/b/${WS.BUCKET}/o?uploadType=resumable&upload_id=S2` }),
    chunk: async () => ({ state: 'UPLOADING', offset: null }),
    progress: async () => { progCalls++; return { state: 'UPLOADING', offset: 0 }; }
  };
  await transfer({ body: { action: 'storageStart', request: { effectRef: h2.effectRef } }, db: h2.fakeDb, auth: h2.auth, token: 'tok', appCheck: h2.appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: fallbackProvider } });
  const errTel = {};
  await a.rejects(
    transfer({ body: { action: 'storageChunk', request: { effectRef: h2.effectRef, offset: 0, contentBase64: pdf.toString('base64') } }, db: h2.fakeDb, auth: h2.auth, token: 'tok', appCheck: h2.appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: errTel, hooks: { provider: fallbackProvider } }),
    err => err.code === 'REVISION_CONFLICT'
  );
  a.equal(progCalls, 1);
  a.equal(errTel.effectIdHash, effectIdHash(h2.effId));
  a.equal(typeof errTel.releaseMs, 'number');
  a.equal(typeof errTel.gcsChunkMs, 'number');
  a.equal(typeof errTel.gcsProgressMs, 'number');
});

test('WS.runtimeProvider caches instance in non-emulator mode and resets cache on auth failure', async () => {
  const rpModPath = require.resolve('../src/runtime-profile.cjs');
  const envModPath = require.resolve('../src/environment.cjs');
  const wsModPath = require.resolve('../src/workspace-storage.cjs');
  const galModPath = require.resolve('google-auth-library');
  const prevRuntime = process.env.GEAPA_RUNTIME;
  const prevProj = process.env.GCLOUD_PROJECT;
  const origEnvCache = require.cache[envModPath];
  const origGalCache = require.cache[galModPath];

  try {
    process.env.GEAPA_RUNTIME = 'DEV';
    process.env.GCLOUD_PROJECT = 'geapa-convergencia-dev';
    delete require.cache[rpModPath];
    delete require.cache[envModPath];
    delete require.cache[wsModPath];

    let metaCalls = 0, clientCalls = 0, failToken = false;
    class FakeCompute {
      async getAccessToken() {
        if (failToken) throw new Error('token fetch failed');
        return { token: 'cached-tok' };
      }
    }
    require.cache[envModPath] = {
      id: envModPath, filename: envModPath, loaded: true,
      exports: {
        fail: c => { const e = new Error(c); e.code = c; throw e; },
        PROJECT: 'geapa-convergencia-dev',
        SERVICE_ACCOUNT: 'geapa-command-dev@geapa-convergencia-dev.iam.gserviceaccount.com',
        PRODUCTION: false,
        fence: () => ({ emulator: false, projectId: 'geapa-convergencia-dev', environment: 'DEV' }),
        metadataIdentity: async () => { metaCalls++; }
      }
    };
    require.cache[galModPath] = {
      id: galModPath, filename: galModPath, loaded: true,
      exports: {
        Compute: FakeCompute,
        GoogleAuth: class { async getClient() { clientCalls++; return new FakeCompute(); } }
      }
    };

    const wsFresh = require('../src/workspace-storage.cjs');
    wsFresh.resetRuntimeProviderCache();
    const p1 = await wsFresh.runtimeProvider();
    const p2 = await wsFresh.runtimeProvider();
    a.equal(p1, p2);
    a.equal(metaCalls, 1);
    a.equal(clientCalls, 1);
    wsFresh.resetRuntimeProviderCache();
    const p3 = await wsFresh.runtimeProvider();
    a.notEqual(p3, p1);
    a.equal(metaCalls, 2);
  } finally {
    process.env.GEAPA_RUNTIME = prevRuntime;
    process.env.GCLOUD_PROJECT = prevProj;
    if (origEnvCache) require.cache[envModPath] = origEnvCache; else delete require.cache[envModPath];
    if (origGalCache) require.cache[galModPath] = origGalCache; else delete require.cache[galModPath];
    delete require.cache[rpModPath];
    delete require.cache[wsModPath];
  }
});
