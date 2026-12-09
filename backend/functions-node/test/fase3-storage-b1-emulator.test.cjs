'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const http = require('node:http');

const HAS_EMULATOR = process.env.FIRESTORE_EMULATOR_HOST === '127.0.0.1:8187';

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

const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { DEMO, EXECUTOR, PROJECT, ROOT } = require('../src/environment.cjs');
const { transfer } = require('../src/storage-transfer.cjs');
const WS = require('../src/workspace-storage.cjs');

const ORIGIN = 'https://geapa-convergencia-dev.web.app';
const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const sha256Hex = b => crypto.createHash('sha256').update(b).digest('hex');
const md5Base64 = b => crypto.createHash('md5').update(b).digest('base64');

function startMockGcsServer() {
  const objects = new Map();
  const sessions = new Map();
  let seq = 0;
  let nextChunkError = null;

  const server = http.createServer((req, res) => {
    const chunks = [];
    req.on('data', c => chunks.push(c));
    req.on('end', () => {
      const body = Buffer.concat(chunks);
      const url = new URL(req.url, 'http://127.0.0.1');

      if (req.method === 'POST' && url.pathname === `/upload/storage/v1/b/${WS.BUCKET}/o`) {
        const meta = JSON.parse(body.toString('utf8'));
        const ifGenMatch = url.searchParams.get('ifGenerationMatch');
        if (ifGenMatch === '0' && objects.has(meta.name)) {
          res.writeHead(412, { 'content-type': 'application/json' });
          res.end(JSON.stringify({ error: { code: 412, message: 'Precondition Failed' } }));
          return;
        }
        const id = 'EMU_UPLOAD_' + (++seq);
        sessions.set(id, {
          name: meta.name,
          contentType: meta.contentType,
          metadata: meta.metadata || {},
          buf: Buffer.alloc(0),
          offset: 0,
          totalSize: null
        });
        res.writeHead(200, {
          'content-type': 'application/json',
          location: `https://storage.googleapis.com/upload/storage/v1/b/${WS.BUCKET}/o?uploadType=resumable&upload_id=${id}`
        });
        res.end('{}');
        return;
      }

      if (req.method === 'PUT' && url.pathname === `/upload/storage/v1/b/${WS.BUCKET}/o`) {
        const id = url.searchParams.get('upload_id');
        const sess = sessions.get(id);
        if (!sess) {
          res.writeHead(404, { 'content-type': 'application/json' });
          res.end('{}');
          return;
        }
        if (nextChunkError) {
          const errMode = nextChunkError;
          nextChunkError = null;
          if (errMode === 'DROP') {
            req.socket.destroy();
            return;
          }
          res.writeHead(errMode, { 'content-type': 'application/json' });
          res.end(JSON.stringify({ error: { code: errMode, message: 'Transient error' } }));
          return;
        }
        const cr = req.headers['content-range'] || '';
        const queryMatch = /^\s*bytes \*\/(\d+)\s*$/.exec(cr);
        if (queryMatch) {
          if (objects.has(sess.name)) {
            const o = objects.get(sess.name);
            res.writeHead(200, { 'content-type': 'application/json' });
            res.end(JSON.stringify(o.metaJson));
            return;
          }
          const hdrs = { 'content-type': 'application/json' };
          if (sess.offset > 0) hdrs.range = `bytes=0-${sess.offset - 1}`;
          res.writeHead(308, hdrs);
          res.end('{}');
          return;
        }
        const putMatch = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(cr);
        if (!putMatch) {
          res.writeHead(400, { 'content-type': 'application/json' });
          res.end('{}');
          return;
        }
        const start = Number(putMatch[1]);
        const end = Number(putMatch[2]);
        const total = Number(putMatch[3]);
        if (start !== sess.offset || end - start + 1 !== body.length) {
          res.writeHead(412, { 'content-type': 'application/json' });
          res.end(JSON.stringify({ error: { code: 412, message: 'Offset mismatch' } }));
          return;
        }
        if (objects.has(sess.name)) {
          res.writeHead(412, { 'content-type': 'application/json' });
          res.end(JSON.stringify({ error: { code: 412, message: 'Object exists' } }));
          return;
        }
        sess.buf = Buffer.concat([sess.buf, body]);
        sess.offset += body.length;
        sess.totalSize = total;
        if (sess.offset < total) {
          res.writeHead(308, { 'content-type': 'application/json', range: `bytes=0-${sess.offset - 1}` });
          res.end('{}');
          return;
        }
        const metaJson = {
          bucket: WS.BUCKET,
          name: sess.name,
          generation: '777',
          metageneration: '1',
          size: String(sess.buf.length),
          contentType: sess.contentType,
          md5Hash: md5Base64(sess.buf),
          metadata: sess.metadata
        };
        objects.set(sess.name, { data: sess.buf, metaJson });
        res.writeHead(200, { 'content-type': 'application/json' });
        res.end(JSON.stringify(metaJson));
        return;
      }

      const getPrefix = `/storage/v1/b/${WS.BUCKET}/o/`;
      if (req.method === 'GET' && url.pathname.startsWith(getPrefix)) {
        const name = decodeURIComponent(url.pathname.slice(getPrefix.length));
        const obj = objects.get(name);
        if (!obj) {
          res.writeHead(404, { 'content-type': 'application/json' });
          res.end('{}');
          return;
        }
        if (url.searchParams.get('alt') === 'media') {
          res.writeHead(200, { 'content-type': obj.metaJson.contentType, 'content-length': String(obj.data.length) });
          res.end(obj.data);
          return;
        }
        res.writeHead(200, { 'content-type': 'application/json' });
        res.end(JSON.stringify(obj.metaJson));
        return;
      }

      res.writeHead(404);
      res.end();
    });
  });

  return new Promise(resolve => {
    server.listen(0, '127.0.0.1', () => {
      const addr = server.address();
      const baseUrl = `http://127.0.0.1:${addr.port}`;
      const provider = WS.provider({
        token: async () => 'emu-gcs-token',
        fetchImpl: (url, init) => fetch(url.replace(/^https:\/\/storage\.googleapis\.com/, baseUrl), init)
      });
      resolve({
        server,
        provider,
        objects,
        failNextChunk: mode => { nextChunkError = mode; },
        close: () => new Promise(r => server.close(r))
      });
    });
  });
}

async function seedFirestoreScenario(db, { opId, effId, ticketId, buf, mime = 'application/pdf', name = 'emu-file.pdf' }) {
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
    workspace: { enabled: true, provider: 'GOOGLE_CLOUD_STORAGE', projectId: PROJECT, bucket: WS.BUCKET, prefix: WS.PREFIX, maximumBytes: 50 * 1024 * 1024, mimeTypes: ['application/pdf', 'image/jpeg'] }
  });
  put('presentationCycles', 'SYN_C1', { status: 'OPEN', currentConfigRef: ref('config', 'CFG', 'SYN_C1') });
  docs['presentationCycles/SYN_C1/configRevisions/CFG'] = { id: 'CFG', revision: 1, approved: true, parameters: { planningMode: 'RECOGNIZED_PREAGENDA' } };
  put('presentationUnitHeads', 'SYN_U1', { cycleRef: ref('cycle', 'SYN_C1'), personRef: ref('person', 'PES-000001'), presentationRef: ref('presentation', 'SYN_P1') });
  put('canonicalPresentations', 'SYN_P1', { cycleRef: ref('cycle', 'SYN_C1'), unitRef: ref('unit', 'SYN_U1'), personRef: ref('person', 'PES-000001'), materialRequirementRef: ref('requirement', 'SYN_R1') });
  put('presentationMaterialRequirements', 'SYN_R1', { cycleRef: ref('cycle', 'SYN_C1'), presentationRef: ref('presentation', 'SYN_P1'), uploadPolicyRef: ref('policy', 'SYN_UP'), currentRevisionRef: { kind: 'requirementRevision', id: 'SYN_R1', number: 1 } });

  const desc = { name, mime, size: buf.length, sha256: sha256Hex(buf) };
  const reqEnv = {
    schemaVersion: 'geapa-act-command-v13', operationId: opId, commandType: 'ACT.THEME_REGULARIZE_ADMIN',
    target: { scope: { targetRefs: [ref('unit', 'SYN_U1'), ref('presentation', 'SYN_P1')] }, expected: [], authorization: { kind: 'ROLE', sourceId: 'CF_DEV_ACT_POLICY', functionId: 'VIG-001', actorScope: 'ADMINISTRACAO' } },
    payload: { unitRef: ref('unit', 'SYN_U1'), presentationRef: ref('presentation', 'SYN_P1'), section: 'MATERIAL', fileRevision: 1, fileDescriptor: desc, confirmed: true, reason: 'Emulator B1' },
    evidenceRefs: [], decisionRef: null
  };
  const digest = JSON.parse(createDomain(() => { throw Error('IO'); }).run(x => f4SharedCommandCatalog_().digest(x.p, { ...x.r, ownerUid: 'CF_ADMIN', expectedRevisions: [] }), { p: PROJECT, r: reqEnv }));
  docs['activityExecutorControl/current'] = { schemaVersion: 'activity-executor-control-v1', projectId: PROJECT, enabled: true, revision: 1, actorUids: ['CF_ADMIN'], policyIds: ['CF_DEV_ACT_POLICY'], startsAt: now - 1000, expiresAt: now + 3600000, browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] } };
  docs['actFlowExecutorScopes/SYN_SC'] = { id: 'SYN_SC', projectId: PROJECT, synthetic: true, revision: 1, resourcePaths: ['presentationUnitHeads/SYN_U1'], operational: { schemaVersion: 'act-cycle-boundary-v1', cycleIds: ['SYN_C1'], readOnlyPaths: ['presentationPolicyReferences/SYN_UP', 'presentationPolicyReferences/SYN_EXEC'], commands: ['ACT.THEME_REGULARIZE_ADMIN', 'ACT.OUTBOX_CLAIM', 'ACT.OUTBOX_OBSERVE', 'ACT.OUTBOX_RECONCILE'] } };
  for (const cmd of ['THEME_REGULARIZE_ADMIN', 'OUTBOX_CLAIM', 'OUTBOX_OBSERVE', 'OUTBOX_RECONCILE']) {
    docs['commandExecutorRoutes/ACT_FLOW_' + cmd] = { schemaVersion: 'geapa-act-flow-route-v1', projectId: PROJECT, routeId: 'ACT_FLOW_' + cmd, commandType: 'ACT.' + cmd, scopeId: 'SYN_SC', syntheticOnly: true, executor: EXECUTOR, state: 'ACTIVE', epoch: 1, revision: 1, actorUids: ['CF_ADMIN'], operationIds: [], maxOperations: 50, availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000 };
  }
  docs['actStorageControl/current'] = { schemaVersion: 'act-storage-control-v1', projectId: PROJECT, enabled: true, syntheticOnly: true, provider: 'GOOGLE_CLOUD_STORAGE', bucket: WS.BUCKET, actorUids: ['CF_ADMIN'], effectIds: [], scopeIds: ['SYN_SC'], noticeUnitIds: [], startsAt: now - 1000, expiresAt: now + 3600000, availabilityMode: 'TIMEBOXED' };
  docs['portalReaderControl/current'] = { enabled: true, generation: 1, operationalWrites: true };
  docs['commandExecutorOwners/' + opId] = { operationId: opId, ownerUid: 'CF_ADMIN', routeId: 'ACT_FLOW_THEME_REGULARIZE_ADMIN', executor: EXECUTOR, digest };
  docs['commandReceipts/' + opId] = { operationId: opId, state: 'COMPLETED' };
  docs['commandRequests/' + opId] = { ...reqEnv, ownerUid: 'CF_ADMIN', digest, ticketId, receivedAt: Timestamp.fromMillis(now - 500), state: 'RECEIVED' };
  docs['memberAdmissionTickets/' + ticketId] = { schemaVersion: 'member-admission-ticket-v13', id: ticketId, operationId: opId, ownerUid: 'CF_ADMIN', idPessoa: 'PES-000001', requestEnvelope: reqEnv, digest, authProofs: [], issuedAt: Timestamp.fromMillis(now - 500), expiresAt: Timestamp.fromMillis(now + 3600000), tokenExpiresAt: Timestamp.fromMillis(now + 3600000), authorityEpoch: 1, status: 'ISSUED' };
  docs['commandProvenance/' + opId] = { schemaVersion: 'member-command-provenance-v13', operationId: opId, ownerUid: 'CF_ADMIN', ticketId, digest, authRequests: [{ schemaVersion: 'act-authz-request-v13', uid: 'CF_ADMIN', kind: 'ROLE', sourceId: 'CF_DEV_ACT_POLICY', functionId: 'VIG-001', actorScope: 'ADMINISTRACAO', capability: 'PRESENTATION_THEME_REVIEW', expected: { authorityEpoch: 1, policyEpoch: 1, readAuthzEpoch: 1, subjectEpoch: 1, bindingVersion: 1, personRevision: 1, authorizationRevision: 1 }, tokenExpiresAt: Timestamp.fromMillis(now + 3600000), admissionExpiresAt: Timestamp.fromMillis(now + 3600000), target: { personId: 'PES-000001', scopeKey: 'PRESC_SYN_C1', boardId: null, roleKey: null, resources: ['presentationUnitHeads/SYN_U1', 'canonicalPresentations/SYN_P1'], fieldMask: [], command: { schemaVersion: 'geapa-command-v2-candidate', operationId: opId, commandType: 'ACT.THEME_REGULARIZE_ADMIN', payload: reqEnv.payload, scope: reqEnv.target.scope, expected: [] } }, evidenceRefs: [] }] };
  docs['jobOutbox/' + effId] = { id: effId, revision: 1, effectKind: 'FILE_CREATE', targetRef: ref('presentation', 'SYN_P1'), cycleRef: ref('cycle', 'SYN_C1'), ownerPersonRef: ref('person', 'PES-000001'), policyRef: ref('policy', 'SYN_UP'), policyRevision: 1, details: { fileDescriptor: desc, administrativeRegistration: { unitRef: ref('unit', 'SYN_U1'), section: 'MATERIAL', fileRevision: 1 } }, actor: { uid: 'CF_ADMIN', personId: 'PES-000001', personRef: ref('person', 'PES-000001'), bindingVersion: 1 }, authorityBasis: { functionBasis: { functionId: 'VIG-001' } }, status: 'PENDING', state: 'PENDING', nextAttemptAt: Timestamp.fromMillis(now - 500), dueAt: Timestamp.fromMillis(now - 500), leaseFence: 0, attemptCount: 0, createdByOperation: opId, createdAt: Timestamp.fromMillis(now) };

  const entries = Object.entries(docs);
  for (let i = 0; i < entries.length; i += 400) {
    const batch = db.batch();
    for (const [p, d] of entries.slice(i, i + 400)) {
      batch.set(db.doc((ROOT ? ROOT + '/' : '') + p), d);
    }
    await batch.commit();
  }
  return { now };
}

test('Firestore emulator + loopback GCS HTTP server: all 12 B1 security, recovery, multi-chunk and idempotency scenarios', { skip: !HAS_EMULATOR }, async t => {
  const databaseId = process.env.GEAPA_TEST_DATABASE || '(default)';
  const db = new Firestore({ projectId: DEMO, databaseId });
  const rootDoc = ROOT ? db.doc(ROOT) : null;
  const clearDb = async () => {
    if (rootDoc) {
      await clearDb();
      return;
    }
    const cols = await db.listCollections();
    for (const col of cols) await db.recursiveDelete(col);
  };
  const gcs = await startMockGcsServer();
  t.after(async () => {
    await clearDb();
    await gcs.close();
  });

  const makeAuth = (isRevokedFn) => ({
    verifyIdToken: async (tok, checkRevoked) => {
      a.equal(checkRevoked, true);
      if (isRevokedFn()) throw Object.assign(new Error('auth/id-token-revoked'), { code: 'auth/id-token-revoked' });
      const s = Math.floor(Date.now() / 1000);
      return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: s - 10, auth_time: s - 10, exp: s + 3600 };
    }
  });
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const docRef = p => db.doc((ROOT ? ROOT + '/' : '') + p);

  await t.test('1-4, 6-7, 11-12: multi-chunk 308 resume, network failure recovery, release on failure, finalize & idempotent replay', async () => {
    await clearDb();
    const pdf = Buffer.concat([Buffer.from('%PDF-1.4\n'), Buffer.alloc(WS.CHUNK + 256, 0x41)]);
    const opId = 'a0'.repeat(16), effId = 'b0'.repeat(16), ticketId = 'c0'.repeat(16);
    await seedFirestoreScenario(db, { opId, effId, ticketId, buf: pdf });
    const effectRef = ref('outbox', effId);
    const auth = makeAuth(() => false);

    // 1. storageStart
    const tStart = {};
    const s1 = await transfer({ body: { action: 'storageStart', request: { effectRef } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tStart, hooks: { provider: gcs.provider } });
    a.equal(s1.state, 'UPLOADING');
    a.equal(s1.offset, 0);
    a.equal(tStart.transactions <= 3, true);
    a.equal(tStart.authCalls <= 2, true);
    const afterStart = (await docRef('jobOutbox/' + effId).get()).data();
    a.equal(afterStart.workspaceReservation.transferLease.until, 0);

    // 2. First chunk (exact WS.CHUNK) -> HTTP 308 with Range
    const tC1 = {};
    const c1 = await transfer({ body: { action: 'storageChunk', request: { effectRef, offset: 0, contentBase64: pdf.subarray(0, WS.CHUNK).toString('base64') } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tC1, hooks: { provider: gcs.provider } });
    a.equal(c1.state, 'UPLOADING');
    a.equal(c1.offset, WS.CHUNK);
    a.equal(tC1.transactions <= 2, true);
    a.equal(tC1.authCalls, 1);

    // 12. Simulate network failure on second chunk & verify release on failure + 11. storageStatus resume
    gcs.failNextChunk('DROP');
    const tErr = {};
    await a.rejects(
      transfer({ body: { action: 'storageChunk', request: { effectRef, offset: WS.CHUNK, contentBase64: pdf.subarray(WS.CHUNK).toString('base64') } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tErr, hooks: { provider: gcs.provider } })
    );
    a.equal(typeof tErr.releaseMs, 'number');
    const afterDrop = (await docRef('jobOutbox/' + effId).get()).data();
    a.equal(afterDrop.workspaceReservation.transferLease.until, 0);

    // 11. storageStatus recovers real GCS offset after interruption (0 TXs, 1 authCall)
    const tStatus = {};
    const st = await transfer({ body: { action: 'storageStatus', request: { effectRef } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tStatus, hooks: { provider: gcs.provider } });
    a.equal(st.state, 'UPLOADING');
    a.equal(st.offset, WS.CHUNK);
    a.equal(tStatus.transactions, 0);
    a.equal(tStatus.authCalls, 1);

    // Retry final chunk -> HTTP 200 UPLOADED
    const c2 = await transfer({ body: { action: 'storageChunk', request: { effectRef, offset: st.offset, contentBase64: pdf.subarray(st.offset).toString('base64') } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: gcs.provider } });
    a.equal(c2.state, 'UPLOADED');
    a.equal(c2.offset, pdf.length);

    // 3. storageFinalize -> 1 TX atomic commit
    const tFin = {};
    const fin = await transfer({ body: { action: 'storageFinalize', request: { effectRef } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tFin, hooks: { provider: gcs.provider } });
    a.equal(fin.state, 'CONFIRMED');
    a.ok(fin.artifactRef);
    a.equal(tFin.transactions, 1);
    a.equal(tFin.authCalls <= 2, true);

    // 6 & 7. Lost reply + idempotent replay on CONFIRMED -> 0 TXs, identical artifactRef
    const tReplay = {};
    const rep = await transfer({ body: { action: 'storageFinalize', request: { effectRef } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tReplay, hooks: { provider: gcs.provider } });
    a.equal(rep.state, 'CONFIRMED');
    a.deepEqual(rep.artifactRef, fin.artifactRef);
    a.equal(tReplay.transactions, 0);
  });

  await t.test('5: OUTBOX_RECONCILE promotes UNKNOWN outbox effect to CONFIRMED in 1 TX', async () => {
    await clearDb();
    const pdf = Buffer.from('%PDF-1.4\n%RECONCILE\n');
    const opId = 'a1'.repeat(16), effId = 'b1'.repeat(16), ticketId = 'c1'.repeat(16);
    await seedFirestoreScenario(db, { opId, effId, ticketId, buf: pdf });
    const effectRef = ref('outbox', effId);
    const auth = makeAuth(() => false);
    await transfer({ body: { action: 'storageStart', request: { effectRef } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: gcs.provider } });
    await transfer({ body: { action: 'storageChunk', request: { effectRef, offset: 0, contentBase64: pdf.toString('base64') } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: gcs.provider } });

    // Force UNKNOWN outbox state (simulating prior unresolved OUTBOX_OBSERVE failure)
    await docRef('jobOutbox/' + effId).update({ status: 'UNKNOWN', state: 'UNKNOWN', unknownAt: Timestamp.now() });

    const tRec = {};
    const rec = await transfer({ body: { action: 'storageFinalize', request: { effectRef } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tRec, hooks: { provider: gcs.provider } });
    a.equal(rec.state, 'CONFIRMED');
    a.ok(rec.artifactRef);
    a.equal(tRec.transactions, 1);
    const recons = await db.collection((ROOT ? ROOT + '/' : '') + 'commandReconciliation').get();
    a.equal(recons.empty, false);
  });

  await t.test('8: session revoked between Start and Finalize fails closed without confirming', async () => {
    await clearDb();
    const pdf = Buffer.from('%PDF-1.4\n%REVOKED\n');
    const opId = 'a2'.repeat(16), effId = 'b2'.repeat(16), ticketId = 'c2'.repeat(16);
    await seedFirestoreScenario(db, { opId, effId, ticketId, buf: pdf });
    const effectRef = ref('outbox', effId);
    let revoked = false;
    const auth = makeAuth(() => revoked);

    await transfer({ body: { action: 'storageStart', request: { effectRef } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: gcs.provider } });
    await transfer({ body: { action: 'storageChunk', request: { effectRef, offset: 0, contentBase64: pdf.toString('base64') } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: gcs.provider } });

    revoked = true;
    await a.rejects(
      transfer({ body: { action: 'storageFinalize', request: { effectRef } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: gcs.provider } }),
      err => err.code === 'AUTH_BINDING_INVALID'
    );
    a.notEqual((await docRef('jobOutbox/' + effId).get()).data().status, 'CONFIRMED');
  });

  await t.test('9: pre-existing object blocked by ifGenerationMatch=0 (412) and lease released', async () => {
    await clearDb();
    const pdf = Buffer.from('%PDF-1.4\n%COLLISION\n');
    const opId = 'a3'.repeat(16), effId = 'b3'.repeat(16), ticketId = 'c3'.repeat(16);
    await seedFirestoreScenario(db, { opId, effId, ticketId, buf: pdf });
    const objectName = WS.PREFIX + effId;
    gcs.objects.set(objectName, { data: pdf, metaJson: { bucket: WS.BUCKET, name: objectName, generation: '1' } });
    const effectRef = ref('outbox', effId);
    const auth = makeAuth(() => false);
    const tPre = {};
    await a.rejects(
      transfer({ body: { action: 'storageStart', request: { effectRef } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, telemetry: tPre, hooks: { provider: gcs.provider } })
    );
    a.equal((await docRef('jobOutbox/' + effId).get()).data().workspaceReservation.transferLease.until, 0);
    a.equal(typeof tPre.releaseMs, 'number');
  });

  await t.test('10: invalid content disguised as PDF/JPG rejected at chunk(offset=0) and provider.inspect()', async () => {
    await clearDb();
    const evil = Buffer.from('<html><script>alert(1)</script></html>');
    const opId = 'a4'.repeat(16), effId = 'b4'.repeat(16), ticketId = 'c4'.repeat(16);
    await seedFirestoreScenario(db, { opId, effId, ticketId, buf: evil });
    const effectRef = ref('outbox', effId);
    const auth = makeAuth(() => false);
    await transfer({ body: { action: 'storageStart', request: { effectRef } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: gcs.provider } });
    await a.rejects(
      transfer({ body: { action: 'storageChunk', request: { effectRef, offset: 0, contentBase64: evil.toString('base64') } }, db, auth, token: 'tok', appCheck, appCheckToken: 'app', origin: ORIGIN, hooks: { provider: gcs.provider } }),
      err => err.code === 'VALIDATION_ERROR'
    );

    // Also verify provider.inspect() directly rejects disguised JPEG content even if already in GCS
    const evilObj = WS.PREFIX + 'b5'.repeat(16);
    gcs.objects.set(evilObj, {
      data: evil,
      metaJson: {
        bucket: WS.BUCKET, name: evilObj, generation: '55', metageneration: '1',
        size: String(evil.length), contentType: 'image/jpeg', md5Hash: md5Base64(evil),
        metadata: { environment: 'DEV', effectId: 'b5'.repeat(16), sha256: sha256Hex(evil) }
      }
    });
    await a.rejects(
      gcs.provider.inspect({ effectId: 'b5'.repeat(16), objectName: evilObj, descriptor: { name: 'bad.jpg', mime: 'image/jpeg', size: evil.length, sha256: sha256Hex(evil) } }),
      err => err.code === 'VALIDATION_ERROR'
    );
  });
});
