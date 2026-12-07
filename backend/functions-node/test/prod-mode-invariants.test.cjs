'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const path = require('node:path');
const net = require('node:net');
const tls = require('node:tls');
const http = require('node:http');
const https = require('node:https');
const http2 = require('node:http2');
const dgram = require('node:dgram');

const { Timestamp } = require('firebase-admin/firestore');
const { initializeApp, deleteApp } = require('firebase-admin/app');
const { getAuth } = require('firebase-admin/auth');
const { GoogleAuth } = require('google-auth-library');
const { seed } = require('./fixtures.cjs');

const ADMIN_ROOT = path.resolve(path.dirname(require.resolve('firebase-admin/app')), '../..');
const { PublicKeySignatureVerifier } = require(path.join(ADMIN_ROOT, 'lib/utils/jwt.js'));

const SRC_MODULES = [
  '../src/runtime-profile.cjs',
  '../src/environment.cjs',
  '../src/auth.cjs',
  '../src/pilot.cjs',
  '../src/dev-institutional-reader-scope.cjs',
  '../src/dev-linked-reader-scope.cjs',
  '../src/workspace-storage.cjs',
  '../src/execution-window.cjs',
  '../src/act-cycle-scope.cjs',
  '../src/storage-control.cjs',
  '../src/firestore.cjs',
  '../src/projection.cjs',
  '../src/projection-recovery.cjs',
  '../src/member-readers.cjs',
  '../src/workspace-download.cjs',
  '../src/act-flows.cjs',
  '../src/activity-commands.cjs',
  '../src/member-executor.cjs',
  '../src/member-binding-admin.cjs',
  '../src/canonical-catalogs.cjs',
  '../src/act-readers.cjs',
  '../src/http.cjs',
  '../src/executor.cjs',
  '../src/runtime.cjs',
  '../src/index.cjs'
];

const ENV_KEYS = [
  'GEAPA_TARGET_ENVIRONMENT',
  'GEAPA_RUNTIME',
  'GCLOUD_PROJECT',
  'GOOGLE_CLOUD_PROJECT',
  'K_SERVICE',
  'K_REVISION',
  'GEAPA_PILOT_MODE',
  'FUNCTIONS_EMULATOR',
  'FIRESTORE_EMULATOR_HOST',
  'FIREBASE_AUTH_EMULATOR_HOST',
  'FIREBASE_STORAGE_EMULATOR_HOST',
  'STORAGE_EMULATOR_HOST',
  'GOOGLE_APPLICATION_CREDENTIALS',
  'CLOUDSDK_AUTH_CREDENTIAL_FILE_OVERRIDE',
  'GOOGLE_GHA_CREDS_PATH',
  'GCE_METADATA_HOST',
  'GCE_METADATA_IP',
  'GCE_METADATA_ROOT',
  'FIREBASE_CONFIG',
  'GEAPA_ACTIVITY_COMMANDS_ENABLED',
  'GEAPA_ACT_FLOWS_ENABLED',
  'GEAPA_ACT_EXTENSIONS_ENABLED',
  'GEAPA_PROJECTION_RECOVERY_ENABLED',
  'GEAPA_ACT_READERS_ENABLED',
  'GEAPA_ACT_STORAGE_ENABLED',
  'GEAPA_MEMBERS_ENABLED',
  'GEAPA_ACT_WORKSPACE_ENABLED',
  'GEAPA_BOARD_AUTOMATION_ENABLED',
  'GEAPA_NORM_AUTOMATION_ENABLED'
];

function resetSrcCache() {
  for (const rel of SRC_MODULES) {
    try {
      delete require.cache[require.resolve(rel)];
    } catch {}
  }
}

async function withIsolatedProdMode(fn, envOverrides = {}) {
  const prevEnv = Object.fromEntries(ENV_KEYS.map((k) => [k, process.env[k]]));

  // Structural tripwires: any real socket, TLS, HTTP, UDP, fetch, or ADC discovery fails immediately.
  const origNetConnect = net.Socket.prototype.connect;
  const origTlsConnect = tls.connect;
  const origHttpReq = http.request;
  const origHttpGet = http.get;
  const origHttpsReq = https.request;
  const origHttpsGet = https.get;
  const origHttp2Connect = http2.connect;
  const origDgramCreate = dgram.createSocket;
  const origFetch = globalThis.fetch;
  const origGoogleAuthGetClient = GoogleAuth.prototype.getClient;
  const origGoogleAuthGetToken = GoogleAuth.prototype.getAccessToken;

  const trip = (channel) => {
    throw Object.assign(new Error(`PROD_ISOLATION_VIOLATION: outbound ${channel} access blocked`), {
      code: 'PROD_ISOLATION_VIOLATION'
    });
  };

  net.Socket.prototype.connect = function () { return trip('net.Socket.connect'); };
  tls.connect = function () { return trip('tls.connect'); };
  http.request = function () { return trip('http.request'); };
  http.get = function () { return trip('http.get'); };
  https.request = function () { return trip('https.request'); };
  https.get = function () { return trip('https.get'); };
  http2.connect = function () { return trip('http2.connect'); };
  dgram.createSocket = function () { return trip('dgram.createSocket'); };
  globalThis.fetch = async (input) => trip('fetch:' + (typeof input === 'string' ? input : input?.url || 'unknown'));
  GoogleAuth.prototype.getClient = async () => trip('GoogleAuth.getClient');
  GoogleAuth.prototype.getAccessToken = async () => trip('GoogleAuth.getAccessToken');

  for (const k of ENV_KEYS) delete process.env[k];
  Object.assign(process.env, {
    GEAPA_TARGET_ENVIRONMENT: 'PROD',
    GEAPA_RUNTIME: 'PROD',
    GCLOUD_PROJECT: 'portal-geapa',
    K_SERVICE: 'geapaCommand',
    K_REVISION: 'geapacommand-00066-isolated-test',
    GEAPA_ACTIVITY_COMMANDS_ENABLED: 'true',
    GEAPA_ACT_FLOWS_ENABLED: 'true',
    GEAPA_ACT_EXTENSIONS_ENABLED: 'true',
    GEAPA_PROJECTION_RECOVERY_ENABLED: 'true',
    GEAPA_ACT_READERS_ENABLED: 'true',
    GEAPA_ACT_STORAGE_ENABLED: 'true',
    GEAPA_MEMBERS_ENABLED: 'true',
    ...envOverrides
  });
  resetSrcCache();

  try {
    return await fn();
  } finally {
    net.Socket.prototype.connect = origNetConnect;
    tls.connect = origTlsConnect;
    http.request = origHttpReq;
    http.get = origHttpGet;
    https.request = origHttpsReq;
    https.get = origHttpsGet;
    http2.connect = origHttp2Connect;
    dgram.createSocket = origDgramCreate;
    globalThis.fetch = origFetch;
    GoogleAuth.prototype.getClient = origGoogleAuthGetClient;
    GoogleAuth.prototype.getAccessToken = origGoogleAuthGetToken;

    for (const k of ENV_KEYS) {
      if (prevEnv[k] === undefined) delete process.env[k];
      else process.env[k] = prevEnv[k];
    }
    resetSrcCache();
  }
}

function createProdMemoryDb(docs, projectId = 'portal-geapa') {
  let tick = Date.now();
  const versions = new Map();
  for (const p of Object.keys(docs)) versions.set(p, tick);

  const doc = (p) => ({ path: p, id: p.split('/').pop() });
  const snap = (ref) => ({
    exists: Object.hasOwn(docs, ref.path) && docs[ref.path] !== undefined,
    ref,
    data: () => docs[ref.path],
    updateTime: Timestamp.fromMillis(versions.get(ref.path) || tick)
  });

  const getAll = async (...refs) => refs.map(snap);

  const collection = (name) => {
    const filters = [];
    const orders = [];
    let lim = 100;
    const q = {
      where(field, op, val) { filters.push([typeof field === 'string' ? field : '__name__', op, val]); return q; },
      orderBy(field, dir = 'asc') { orders.push([typeof field === 'string' ? field : '__name__', dir]); return q; },
      limit(n) { lim = n; return q; },
      startAfter() { return q; },
      async get() {
        const prefix = name + '/';
        const rows = Object.entries(docs)
          .filter(([p, v]) => v !== undefined && p.startsWith(prefix) && p.slice(prefix.length).indexOf('/') === -1)
          .filter(([, d]) => filters.every(([f, op, v]) => {
            const actual = f.split('.').reduce((acc, part) => acc?.[part], d);
            if (op === '==') return JSON.stringify(actual) === JSON.stringify(v);
            if (op === '>') return actual > v;
            if (op === '>=') return actual >= v;
            if (op === '<') return actual < v;
            return false;
          }))
          .sort(([pa], [pb]) => pa.localeCompare(pb))
          .slice(0, lim)
          .map(([p]) => snap(doc(p)));
        return { docs: rows, size: rows.length, empty: rows.length === 0 };
      }
    };
    return q;
  };

  return {
    projectId,
    doc,
    getAll,
    collection,
    async runTransaction(fn) {
      const writes = [];
      const tx = {
        getAll,
        get: async (refOrQ) => (typeof refOrQ.get === 'function' ? refOrQ.get() : snap(refOrQ)),
        set: (r, v) => writes.push(['set', r.path, v]),
        update: (r, v) => writes.push(['update', r.path, v]),
        delete: (r) => writes.push(['delete', r.path, null])
      };
      const result = await fn(tx);
      tick++;
      for (const [kind, p, v] of writes) {
        if (kind === 'delete') {
          delete docs[p];
          versions.delete(p);
        } else {
          docs[p] = v;
          versions.set(p, tick);
        }
      }
      return result;
    }
  };
}

test('PROD Isolation Block 1: outbound network, metadata, and real runtime() ADC discovery are structurally blocked', async () => {
  await withIsolatedProdMode(async () => {
    assert.throws(() => net.connect(443, 'firestore.googleapis.com'), /PROD_ISOLATION_VIOLATION/);
    assert.throws(() => tls.connect(443, 'portal-geapa.web.app'), /PROD_ISOLATION_VIOLATION/);
    assert.throws(() => https.request('https://portal-geapa.web.app'), /PROD_ISOLATION_VIOLATION/);
    assert.throws(() => dgram.createSocket('udp4'), /PROD_ISOLATION_VIOLATION/);
    await assert.rejects(() => globalThis.fetch('https://firestore.googleapis.com/v1/projects/portal-geapa'), /PROD_ISOLATION_VIOLATION/);
    await assert.rejects(() => globalThis.fetch('http://169.254.169.254/computeMetadata/v1/project/project-id'), /PROD_ISOLATION_VIOLATION/);

    const { runtime } = require('../src/runtime.cjs');
    await assert.rejects(() => runtime(), /PROD_ISOLATION_VIOLATION/);
  });
});

test('PROD Isolation Block 2: environment.cjs & runtime-profile.cjs enforce PROD invariants and reject DEV/emulator/ADC overrides', async () => {
  await withIsolatedProdMode(async () => {
    const env = require('../src/environment.cjs');
    const profileMod = require('../src/runtime-profile.cjs');

    assert.equal(env.PRODUCTION, true);
    assert.equal(env.PROJECT, 'portal-geapa');
    assert.equal(env.ROOT, '');
    assert.equal(env.SHARED, true);
    assert.equal(env.EXECUTOR, 'CF_GEN2_PROD_V1');
    assert.equal(env.SERVICE_ACCOUNT, 'geapa-command-prod@portal-geapa.iam.gserviceaccount.com');
    assert.equal(profileMod.profile.origin, 'https://portal-geapa.web.app');
    assert.equal(profileMod.profile.functionName, 'geapaCommand');
    assert.equal(profileMod.profile.prefix, 'act-prod/');

    const fenced = env.fence();
    assert.equal(fenced.emulator, false);
    assert.equal(fenced.projectId, 'portal-geapa');
    assert.equal(fenced.root, '');

    const badPatches = [
      { GEAPA_PILOT_MODE: 'SHARED_DEV' },
      { GEAPA_RUNTIME: 'EMULATOR' },
      { GEAPA_RUNTIME: 'DEV' },
      { GCLOUD_PROJECT: 'geapa-convergencia-dev' },
      { GOOGLE_CLOUD_PROJECT: 'geapa-convergencia-dev' },
      { FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187' },
      { FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197' },
      { FUNCTIONS_EMULATOR: 'true' },
      { GOOGLE_APPLICATION_CREDENTIALS: '/tmp/fake-prod-key.json' },
      { CLOUDSDK_AUTH_CREDENTIAL_FILE_OVERRIDE: '/tmp/adc.json' },
      { GCE_METADATA_HOST: '127.0.0.1:9999' },
      { K_SERVICE: '' },
      { K_REVISION: '' },
      { FIREBASE_CONFIG: '{"projectId":"geapa-convergencia-dev"}' }
    ];
    for (const patch of badPatches) {
      assert.throws(() => env.fence({ ...process.env, ...patch }), /DESTINATION_INVALID/, `Failed to reject patch ${JSON.stringify(patch)}`);
    }

    const mockMeta = (project, email, flavor = 'Google') => async (url) => ({
      ok: true,
      headers: new Map([['metadata-flavor', flavor]]),
      text: async () => (url.endsWith('project/project-id') ? project : email)
    });
    const meta = await env.metadataIdentity(mockMeta('portal-geapa', 'geapa-command-prod@portal-geapa.iam.gserviceaccount.com'));
    assert.equal(meta.project, 'portal-geapa');
    await assert.rejects(env.metadataIdentity(mockMeta('geapa-convergencia-dev', 'geapa-command-prod@portal-geapa.iam.gserviceaccount.com')), /DESTINATION_INVALID/);
    await assert.rejects(env.metadataIdentity(mockMeta('portal-geapa', 'geapa-command-dev@geapa-convergencia-dev.iam.gserviceaccount.com')), /DESTINATION_INVALID/);
    await assert.rejects(env.metadataIdentity(mockMeta('portal-geapa', 'geapa-command-prod@portal-geapa.iam.gserviceaccount.com', '')), /DESTINATION_INVALID/);
  });
});

test('PROD Isolation Block 3: http.cjs & index.cjs enforce strict PROD CORS, component logs, and exclude DEV-only actions', async () => {
  await withIsolatedProdMode(async () => {
    const { handler, ORIGIN } = require('../src/http.cjs');
    assert.equal(ORIGIN, 'https://portal-geapa.web.app');

    const dispatch = async (reqOverrides) => {
      let runtimeCalls = 0;
      const logs = [];
      const res = {
        statusCode: 200,
        headers: {},
        set(k, v) { this.headers[k] = v; return this; },
        status(n) { this.statusCode = n; return this; },
        json(v) { this.body = v; return this; },
        send(v) { this.body = v; return this; }
      };
      await handler({
        runtime: async () => { runtimeCalls++; return {}; },
        execute: async () => ({ ok: true }),
        actions: ['actRead', 'execute', 'status'],
        log: (s) => logs.push(JSON.parse(s))
      })({
        method: 'POST',
        headers: { origin: 'https://portal-geapa.web.app', authorization: 'Bearer tok', 'content-type': 'application/json' },
        body: { action: 'status', request: { operationId: 'a'.repeat(32) } },
        ...reqOverrides
      }, res);
      return { res, runtimeCalls, logs };
    };

    // Valid PROD preflight & POST
    const preflight = await dispatch({
      method: 'OPTIONS',
      headers: {
        origin: 'https://portal-geapa.web.app',
        'access-control-request-method': 'POST',
        'access-control-request-headers': 'authorization, content-type, x-firebase-appcheck'
      }
    });
    assert.equal(preflight.res.statusCode, 204);
    assert.equal(preflight.res.headers['Access-Control-Allow-Origin'], 'https://portal-geapa.web.app');
    assert.equal(preflight.runtimeCalls, 0);

    // DEV origin and unknown origins MUST be denied before runtime()
    for (const badOrigin of ['https://geapa-convergencia-dev.web.app', 'https://evil.invalid', 'http://localhost:5000']) {
      const r = await dispatch({ headers: { origin: badOrigin, authorization: 'Bearer tok', 'content-type': 'application/json' } });
      assert.equal(r.res.statusCode, 403);
      assert.equal(r.res.body.error.code, 'ORIGIN_DENIED');
      assert.equal(r.runtimeCalls, 0);
      assert.equal(r.logs[0].component, 'geapa-command-prod');
      assert.equal(r.logs[0].environment, 'PROD');
    }

    // Disallowed preflight method or header
    const badHeaderPre = await dispatch({
      method: 'OPTIONS',
      headers: {
        origin: 'https://portal-geapa.web.app',
        'access-control-request-method': 'POST',
        'access-control-request-headers': 'x-custom-bypass'
      }
    });
    assert.equal(badHeaderPre.res.statusCode, 403);

    // Confirm index.cjs exports ONLY geapaCommand (not geapaCommandDevPilot) and blocks memberLegacyRegistrationStatus in PROD
    const indexSrc = require('node:fs').readFileSync(path.resolve(__dirname, '../src/index.cjs'), 'utf8');
    assert.ok(indexSrc.includes('!require(\'./environment.cjs\').PRODUCTION)actions.push(\'memberLegacyRegistrationStatus\')'));
    const idxExports = require('../src/index.cjs');
    assert.ok(typeof idxExports.geapaCommand === 'function');
    assert.equal(idxExports.geapaCommandDevPilot, undefined);
  });
});

test('PROD Isolation Block 4: auth.cjs enforces RS256 verification, revocation, and rejects simulated/missing App Check in PROD', async () => {
  await withIsolatedProdMode(async () => {
    const { authenticate, appCheckGate } = require('../src/auth.cjs');
    const { fence } = require('../src/environment.cjs');
    const { ORIGIN } = require('../src/http.cjs');

    const app = initializeApp({ projectId: 'portal-geapa' }, 'prod-offline-auth-' + Date.now());
    try {
      const auth = getAuth(app);
      const pair = crypto.generateKeyPairSync('rsa', { modulusLength: 2048 });
      auth.idTokenVerifier.signatureVerifier = new PublicKeySignatureVerifier({
        fetchPublicKeys: async () => ({ prodKey1: pair.publicKey.export({ type: 'spki', format: 'pem' }) })
      });

      let userRecord = { uid: 'PROD_UID_1', disabled: false, tokensValidAfterTime: new Date(0).toISOString() };
      auth.getUser = async () => userRecord;

      const nowSec = Math.floor(Date.now() / 1000);
      const makeJwt = (claims = {}, key = pair.privateKey, header = { alg: 'RS256', kid: 'prodKey1' }) => {
        const h = Buffer.from(JSON.stringify(header)).toString('base64url');
        const b = Buffer.from(JSON.stringify({
          aud: 'portal-geapa',
          iss: 'https://securetoken.google.com/portal-geapa',
          sub: 'PROD_UID_1',
          iat: nowSec,
          exp: nowSec + 3600,
          auth_time: nowSec,
          ...claims
        })).toString('base64url');
        const sig = header.alg === 'none'
          ? ''
          : crypto.sign('RSA-SHA256', Buffer.from(h + '.' + b), key).toString('base64url');
        return h + '.' + b + '.' + sig;
      };

      const envCfg = fence();
      assert.equal(envCfg.emulator, false);

      // Valid RS256 PROD token passes
      const verified = await authenticate(auth, makeJwt(), envCfg);
      assert.equal(verified.uid, 'PROD_UID_1');

      // Unsigned emulator-style token rejected immediately before SDK
      await assert.rejects(authenticate(auth, makeJwt({}, pair.privateKey, { alg: 'none' }), envCfg), /AUTH_BINDING_INVALID/);
      await assert.rejects(authenticate(auth, makeJwt({ aud: 'geapa-convergencia-dev' }), envCfg), /AUTH_BINDING_INVALID/);
      await assert.rejects(authenticate(auth, makeJwt({ iss: 'https://securetoken.google.com/geapa-convergencia-dev' }), envCfg), /AUTH_BINDING_INVALID/);
      await assert.rejects(authenticate(auth, makeJwt({ exp: nowSec - 10 }), envCfg), /AUTH_BINDING_INVALID/);
      await assert.rejects(authenticate(auth, makeJwt({ firebase: { tenant: 'tenant-1' } }), envCfg), /AUTH_BINDING_INVALID/);

      // Revocation & disabled user checks
      userRecord = { ...userRecord, disabled: true };
      await assert.rejects(authenticate(auth, makeJwt(), envCfg), /AUTH_BINDING_INVALID/);
      userRecord = { uid: 'PROD_UID_1', disabled: false, tokensValidAfterTime: new Date((nowSec + 5) * 1000).toISOString() };
      await assert.rejects(authenticate(auth, makeJwt(), envCfg), /AUTH_BINDING_INVALID/);

      // Transient network error maps to SERVICE_UNAVAILABLE (not AUTH_BINDING_INVALID)
      const flakyAuth = {
        verifyIdToken: async () => { throw new Error('Error fetching public keys: ETIMEDOUT'); }
      };
      await assert.rejects(authenticate(flakyAuth, makeJwt(), envCfg), /SERVICE_UNAVAILABLE/);

      // App Check in PROD: real verification via appCheck.verifyToken, rejects OBSERVE/missing/wrong appId
      const prodAppId = '1:913092907585:web:prodapp';
      const controlReq = { browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: [prodAppId] } };
      const controlObs = { browserEnabled: true, appCheck: { mode: 'OBSERVE', appIds: [prodAppId] } };
      const fakeAppCheck = { verifyToken: async (tok) => {
        if (tok === 'valid-prod-appcheck') return { appId: prodAppId };
        if (tok === 'wrong-app-token') return { appId: '1:000:web:devapp' };
        throw new Error('APP_CHECK_VERIFY_FAILED');
      } };

      assert.equal(await appCheckGate(fakeAppCheck, 'valid-prod-appcheck', controlReq, ORIGIN), 'VERIFIED');
      await assert.rejects(appCheckGate(fakeAppCheck, undefined, controlReq, ORIGIN), /APP_CHECK_REQUIRED/);
      await assert.rejects(appCheckGate(fakeAppCheck, 'valid-prod-appcheck', controlObs, ORIGIN), /APP_CHECK_REQUIRED/);
      await assert.rejects(appCheckGate(fakeAppCheck, 'wrong-app-token', controlReq, ORIGIN), /APP_CHECK_INVALID/);
      await assert.rejects(appCheckGate(fakeAppCheck, 'bad-token', controlReq, ORIGIN), /APP_CHECK_INVALID/);
    } finally {
      await deleteApp(app);
    }
  });
});

test('PROD Isolation Block 5: storage-control.cjs enforces PROD syntheticOnly=false, 128 actor cap, CF_GEN2_PROD_V1, and actor isolation', async () => {
  await withIsolatedProdMode(async () => {
    const { check, effect, MAX_STORAGE_ACTORS_PROD } = require('../src/storage-control.cjs');
    assert.equal(MAX_STORAGE_ACTORS_PROD, 128);

    const now = Date.now();
    const parent = {
      projectId: 'portal-geapa',
      enabled: true,
      availabilityMode: 'PERMANENT',
      expiresAt: null,
      startsAt: now - 1000,
      mode: 'PROD_SCOPED_OPERATIONAL'
    };
    const baseControl = {
      projectId: 'portal-geapa',
      enabled: true,
      syntheticOnly: false,
      provider: 'GOOGLE_CLOUD_STORAGE',
      bucket: 'portal-geapa.firebasestorage.app',
      availabilityMode: 'PERMANENT',
      expiresAt: null,
      startsAt: now - 1000,
      mode: 'PROD_SCOPED_OPERATIONAL',
      actorUids: ['UID_A', 'UID_B'],
      effectIds: ['EFF_1'],
      scopeIds: ['SCP_1'],
      noticeUnitIds: []
    };

    assert.ok(check((p) => ({ 'actStorageControl/current': baseControl })[p], 'UID_A', parent));
    assert.throws(() => check((p) => ({ 'actStorageControl/current': { ...baseControl, syntheticOnly: true } })[p], 'UID_A', parent), /PILOT_DISABLED/);
    assert.throws(() => check((p) => ({ 'actStorageControl/current': { ...baseControl, bucket: 'geapa-convergencia-dev.firebasestorage.app' } })[p], 'UID_A', parent), /PILOT_DISABLED/);
    assert.throws(() => check((p) => ({
      'actStorageControl/current': { ...baseControl, actorUids: Array.from({ length: 129 }, (_, i) => 'U_' + i) }
    })[p], 'U_0', parent), /PILOT_DISABLED/);

    const docs = {
      'jobOutbox/EFF_1': {
        createdByOperation: 'a'.repeat(32),
        actor: { uid: 'UID_A' },
        effectKind: 'FILE_CREATE',
        createdAt: Timestamp.fromMillis(now - 500)
      },
      ['commandExecutorOwners/' + 'a'.repeat(32)]: {
        ownerUid: 'UID_A',
        routeId: 'ACT_FLOW_ARTIFACT_UPLOAD_REQUEST',
        executor: 'CF_GEN2_PROD_V1'
      },
      ['commandReceipts/' + 'a'.repeat(32)]: { state: 'COMPLETED' },
      'commandExecutorRoutes/ACT_FLOW_ARTIFACT_UPLOAD_REQUEST': {
        scopeId: 'SCP_1',
        state: 'ACTIVE',
        actorUids: ['UID_A'],
        startsAt: now - 1000,
        expiresAt: now + 60000
      },
      'actFlowExecutorScopes/SCP_1': {
        projectId: 'portal-geapa',
        synthetic: false,
        resourcePaths: ['jobOutbox/EFF_1']
      }
    };
    const get = (p) => docs[p];
    const contains = () => true;

    assert.ok(effect(get, baseControl, 'EFF_1', 'UID_A', true, contains));
    // Multi-user write isolation: UID_B is in actorUids, but cannot write to UID_A's outbox effect.
    assert.throws(() => effect(get, baseControl, 'EFF_1', 'UID_B', true, contains), /AUTHORIZATION_DENIED/);
    // Synthetic scope rejected in PROD.
    assert.throws(() => effect((p) => (p === 'actFlowExecutorScopes/SCP_1' ? { ...docs[p], synthetic: true } : docs[p]), baseControl, 'EFF_1', 'UID_A', true, contains), /AUTHORIZATION_DENIED/);
  });
});

test('PROD Isolation Block 6: projection-recovery.cjs & act-readers.cjs enforce PROD limits, blocked routes, beforeCommit revocation, and multi-user isolation', async () => {
  await withIsolatedProdMode(async () => {
    const { validateControl, recoverProjection, MAX_READ_POLICIES } = require('../src/projection-recovery.cjs');
    const { control, readAct, MAX_SPECIALIZED_ROUTES } = require('../src/act-readers.cjs');
    const { READER_ROUTES, BLOCKED_OPERATIONAL_READER_ROUTES } = require('../src/canonical-catalogs.cjs');

    assert.equal(MAX_READ_POLICIES, 64);
    assert.equal(MAX_SPECIALIZED_ROUTES, 64);
    assert.deepEqual([...BLOCKED_OPERATIONAL_READER_ROUTES].sort(), ['/admin/apresentacoes/cotas', '/admin/apresentacoes/incidencia']);

    const now = Date.now();
    const prodAppId = '1:913092907585:web:prodapp';
    const validRoutes = [...READER_ROUTES].filter((r) => !BLOCKED_OPERATIONAL_READER_ROUTES.has(r));
    const baseControl = {
      schemaVersion: 'activity-projection-recovery-v1',
      projectId: 'portal-geapa',
      namespace: '',
      enabled: true,
      revision: 22,
      mode: 'PROD_READERS_OPERATIONAL',
      availabilityMode: 'PERMANENT',
      startsAt: now - 1000,
      expiresAt: null,
      actorUids: ['UID_A', 'UID_B'],
      policyIds: ['POL_1'],
      readModelCommands: ['ACTIVITY_SAVE'],
      browserEnabled: true,
      appCheck: { mode: 'REQUIRED', appIds: [prodAppId] },
      specializedReaders: { enabled: true, actorUids: ['UID_A', 'UID_B'], routes: validRoutes.slice(0, 54) }
    };

    assert.ok(validateControl(baseControl));
    assert.throws(() => validateControl({ ...baseControl, mode: 'DEV_READERS_OPERATIONAL' }), /PILOT_DISABLED/);
    assert.throws(() => validateControl({ ...baseControl, availabilityMode: undefined }), /PILOT_DISABLED/);
    assert.throws(() => validateControl({ ...baseControl, namespace: 'coreDevValidation/CF_DEV_EDIT_PILOT_V1' }), /PILOT_DISABLED/);

    // Blocked operational reader routes fail with CONFIG_CAPABILITY_DISABLED
    for (const blockedRoute of BLOCKED_OPERATIONAL_READER_ROUTES) {
      assert.throws(() => control({
        ...baseControl,
        specializedReaders: { ...baseControl.specializedReaders, routes: [blockedRoute] }
      }, 'UID_A', blockedRoute), /CONFIG_CAPABILITY_DISABLED/);
    }

    // DEV synthetic scopes never grant access in PROD even if documents exist in DB
    const linkedScope = require('../src/dev-linked-reader-scope.cjs');
    assert.equal(linkedScope.admitted(() => ({ uid: 'UID_DEV', active: true, environment: 'DEV' }), 'UID_DEV', '/act/context', now, true), false);

    // Non-empty hooks are rejected in PROD (DESTINATION_INVALID)
    const rs256Header = Buffer.from(JSON.stringify({ alg: 'RS256', kid: 'prodKey1' })).toString('base64url');
    const makeTok = (uid) => `${rs256Header}.${Buffer.from(JSON.stringify({ sub: uid })).toString('base64url')}.sig`;
    const fakeAuth = { verifyIdToken: async (tok) => {
      const uid = JSON.parse(Buffer.from(tok.split('.')[1], 'base64url').toString()).sub;
      return { uid, sub: uid, aud: 'portal-geapa', iss: 'https://securetoken.google.com/portal-geapa', exp: Math.floor(now / 1000) + 3600, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000) };
    } };
    const tokA = makeTok('CF_ADMIN');
    const tokB = makeTok('UID_B');
    const fakeAppCheck = { verifyToken: async () => ({ appId: prodAppId }) };
    const { decode, encode } = require('../src/firestore.cjs');
    const { createDomain } = require('../src/domain.cjs');
    const clone = (v) => decode(encode(v));
    const seeded = Object.fromEntries(Object.entries(seed().docs).map(([k, v]) => [k, decode({ mapValue: v })]));
    const cleanSeed = () => {
      const d = clone(seeded);
      for (const k of Object.keys(d)) if (k.startsWith('coreDevAdmins/')) delete d[k];
      return d;
    };

    const makeActDocs = () => {
      const docs = cleanSeed();
      docs['projectionRecoveryControl/current'] = {
        ...baseControl,
        actorUids: ['CF_ADMIN', 'UID_B'],
        policyIds: ['CF_DEV_ACT_POLICY', 'POL_ACT_SELF'],
        specializedReaders: {
          ...baseControl.specializedReaders,
          actorUids: ['CF_ADMIN', 'UID_B'],
          routes: ['/act/context', '/admin/atividades']
        }
      };
      docs['memberAuthzPolicies/POL_ACT_SELF'] = {
        schemaVersion: 'act-authz-policy-v13',
        id: 'POL_ACT_SELF',
        revision: 1,
        active: true,
        origin: 'ACT_CANONICAL_APPROVAL',
        approvalRef: 'SYN_APPROVAL',
        issuedAt: Timestamp.fromMillis(now - 5000),
        expiresAt: Timestamp.fromMillis(now + 3600000),
        proofKind: 'SELF',
        capabilities: ['ACTIVITY_ATTENDANCE_READ_SELF', 'ACTIVITY_AGENDA_READ_SELF', 'PRESENTATION_SELF_READ'],
        actorSelector: { kind: 'SELF' },
        targets: {
          ownPerson: true,
          allowedTargetScopes: ['SELF'],
          allowedBoards: [],
          allowedRoles: [],
          allowedPersons: [],
          allowedResources: [],
          resourceScope: { kind: 'OWN_ATTENDANCE' }
        },
        fieldMasks: {
          ACTIVITY_ATTENDANCE_READ_SELF: [],
          ACTIVITY_AGENDA_READ_SELF: [],
          PRESENTATION_SELF_READ: []
        }
      };
      docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'] = {
        ...docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'],
        capabilities: ['ACTIVITY_BOARD_READ', 'PRESENTATION_BOARD_READ'],
        fieldMasks: { ACTIVITY_BOARD_READ: [], PRESENTATION_BOARD_READ: [] }
      };
      const own = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
      docs['memberAuthzPolicies/' + own.policyId] = {
        schemaVersion: 'member-authz-policy-v13',
        id: own.policyId,
        revision: own.policyRevision,
        active: true,
        origin: 'F4_M621_INSTITUTIONAL',
        approvalRef: 'SYN_SELF',
        issuedAt: own.issuedAt,
        expiresAt: own.expiresAt,
        proofKind: 'SELF',
        capabilities: ['MEMBERS_SELF_READ'],
        actorSelector: { kind: 'SELF' },
        targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: ['memberCurrentStates/PES-000001'] },
        fieldMasks: own.fieldMasks
      };
      docs['portalReaderControl/current'] = {
        generation: 17,
        enabled: true,
        operationalWrites: true,
        projectId: 'portal-geapa',
        startsAt: now - 1000,
        expiresAt: null,
        availabilityMode: 'PERMANENT'
      };
      docs['portalReaderResourceFences/activities'] = { revision: 1 };
      docs['activityAttendanceRegistry/current'] = { epoch: 1 };
      return docs;
    };

    const actDb = createProdMemoryDb(makeActDocs());
    await assert.rejects(
      readAct({
        db: actDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokA, appCheckToken: 'ok',
        origin: 'https://portal-geapa.web.app',
        body: { action: 'actRead', request: { route: '/act/context', params: {} } },
        hooks: { beforeReturn: async () => {} }
      }),
      /DESTINATION_INVALID/
    );

    await assert.rejects(
      recoverProjection({
        db: actDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokA, appCheckToken: 'ok',
        origin: 'https://portal-geapa.web.app',
        body: { action: 'projectionStatus', request: { viewId: 'activities' } },
        hooks: { afterClaim: async () => {} }
      }),
      /DESTINATION_INVALID/
    );

    // Sanity: valid PROD readAct on /admin/atividades succeeds when not revoked
    const okRead = await readAct({
      db: actDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokA, appCheckToken: 'ok',
      origin: 'https://portal-geapa.web.app',
      body: { action: 'actRead', request: { route: '/admin/atividades', params: {} } }
    });
    assert.equal(okRead.route, '/admin/atividades');

    // beforeCommit revocation check: revoking CF_ADMIN mid-request aborts readAct with AUTH_BINDING_INVALID
    let authCalls = 0;
    const revokingAuth = {
      verifyIdToken: async (tok) => {
        authCalls++;
        if (authCalls > 1) {
          throw Object.assign(new Error('Token revoked'), { code: 'auth/id-token-revoked' });
        }
        return fakeAuth.verifyIdToken(tok);
      }
    };
    await assert.rejects(
      readAct({
        db: actDb, auth: revokingAuth, appCheck: fakeAppCheck, token: tokA, appCheckToken: 'ok',
        origin: 'https://portal-geapa.web.app',
        body: { action: 'actRead', request: { route: '/admin/atividades', params: {} } }
      }),
      /AUTH_BINDING_INVALID/
    );

    // Multi-user isolation in projection-recovery: UID_B cannot use a commandKey owned by CF_ADMIN
    const opA = 'a'.repeat(32);
    const docsRec = makeActDocs();
    docsRec['commandLedger/' + opA] = { state: 'COMPLETED', ownerUid: 'CF_ADMIN', digest: 'b'.repeat(64) };
    docsRec['commandRequests/' + opA] = { ownerUid: 'CF_ADMIN', digest: 'b'.repeat(64), commandType: 'ACT.ACTIVITY_SAVE', payload: { activityRef: { kind: 'activity', id: 'ATV_1' } } };
    docsRec['commandProjectionInvalidations/' + opA] = { fences: ['activities'] };
    const recDb = createProdMemoryDb(docsRec);

    await assert.rejects(
      recoverProjection({
        db: recDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokB, appCheckToken: 'ok',
        origin: 'https://portal-geapa.web.app',
        body: { action: 'projectionRecover', request: { viewId: 'activities' } },
        commandKey: { operationId: opA, commandType: 'ACT.ACTIVITY_SAVE', digest: 'b'.repeat(64) }
      }),
      /ACCESS_REVOKED/
    );

    // Authorized recoverProjection for CF_ADMIN publishes portalReaderViews/CF_ADMIN/items/activities and marks lease CURRENT
    const recOut = await recoverProjection({
      db: recDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokA, appCheckToken: 'ok',
      origin: 'https://portal-geapa.web.app',
      body: { action: 'projectionRecover', request: { viewId: 'activities' } }
    });
    assert.equal(recOut.state, 'CURRENT');
    assert.ok(docsRec['portalReaderViews/CF_ADMIN/items/activities']);
    assert.equal(docsRec['portalReaderViews/UID_B/items/activities'], undefined);
  });
});

test('PROD Isolation Block 7: member-executor.cjs enforces non-synthetic PROD scopes, idempotency, conflict detection, recovery, and multi-user isolation', async () => {
  await withIsolatedProdMode(async () => {
    const { executeMember } = require('../src/member-executor.cjs');
    const { decode, encode } = require('../src/firestore.cjs');
    const clone = (v) => decode(encode(v));

    const now = Date.now();
    const seeded = Object.fromEntries(Object.entries(seed().docs).map(([k, v]) => [k, decode({ mapValue: v })]));
    const prodAppId = '1:913092907585:web:prodapp';

    const buildProdMemberDocs = (syntheticScope = false) => {
      const docs = clone(seeded);
      for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];

      docs['memberAuthzPolicies/POL_SELF'] = {
        schemaVersion: 'member-authz-policy-v13',
        id: 'POL_SELF',
        revision: 1,
        active: true,
        origin: 'F4_M621_INSTITUTIONAL',
        approvalRef: 'APPR_SELF',
        issuedAt: Timestamp.fromMillis(now - 5000),
        expiresAt: Timestamp.fromMillis(now + 3600000),
        proofKind: 'SELF',
        actorSelector: { kind: 'SELF' },
        capabilities: ['MEMBERS_SELF_UPDATE'],
        fieldMasks: { MEMBERS_SELF_UPDATE: ['preferredName'] },
        targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] }
      };
      docs['memberOperationalConfig/portal'] = {
        schemaVersion: 'member-operational-portal-v1',
        enabled: true,
        approvalRef: 'APPR_PORTAL',
        commands: ['members.self.update'],
        policyIds: ['POL_SELF']
      };
      docs['memberExecutorControl/current'] = {
        schemaVersion: 'member-executor-control-v1',
        projectId: 'portal-geapa',
        enabled: true,
        revision: 1,
        mode: 'PROD_SCOPED_OPERATIONAL',
        availabilityMode: 'PERMANENT',
        actorUids: ['CF_ADMIN', 'UID_OTHER'],
        scopeIds: ['SCP_PROD_MEMBERS'],
        startsAt: now - 1000,
        expiresAt: null,
        browserEnabled: true,
        appCheck: { mode: 'REQUIRED', appIds: [prodAppId] }
      };
      docs['memberExecutorScopes/SCP_PROD_MEMBERS'] = {
        schemaVersion: 'member-executor-scope-v1',
        id: 'SCP_PROD_MEMBERS',
        projectId: 'portal-geapa',
        synthetic: syntheticScope,
        revision: 1,
        personIds: ['PES-000001'],
        approvalRefs: []
      };
      docs['commandExecutorRoutes/MEMBERS_SELF_UPDATE'] = {
        schemaVersion: 'member-executor-route-v1',
        projectId: 'portal-geapa',
        routeId: 'MEMBERS_SELF_UPDATE',
        commandType: 'members.self.update',
        scopeId: 'SCP_PROD_MEMBERS',
        syntheticOnly: syntheticScope,
        executor: 'CF_GEN2_PROD_V1',
        state: 'ACTIVE',
        epoch: 1,
        revision: 1,
        actorUids: ['CF_ADMIN', 'UID_OTHER'],
        operationIds: [],
        maxOperations: null,
        rateLimit: { windowMs: 3600000, maxAdmissions: 40, maxPending: 40 },
        rateUsage: { windowStart: now, count: 0 },
        mode: 'PROD_SCOPED_OPERATIONAL',
        startsAt: now - 1000,
        expiresAt: null,
        availabilityMode: 'PERMANENT'
      };
      const own = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
      docs['memberAuthzPolicies/' + own.policyId] = {
        schemaVersion: 'member-authz-policy-v13',
        id: own.policyId,
        revision: own.policyRevision,
        active: true,
        origin: 'F4_M621_INSTITUTIONAL',
        approvalRef: 'SYN_SELF',
        issuedAt: own.issuedAt,
        expiresAt: own.expiresAt,
        proofKind: 'SELF',
        capabilities: ['MEMBERS_SELF_READ'],
        actorSelector: { kind: 'SELF' },
        targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: ['memberCurrentStates/PES-000001'] },
        fieldMasks: own.fieldMasks
      };
      docs['portalReaderControl/current'] = {
        generation: 1,
        enabled: true,
        operationalWrites: true,
        projectId: 'portal-geapa',
        startsAt: now - 1000,
        expiresAt: null,
        availabilityMode: 'PERMANENT'
      };
      docs['portalReaderResourceFences/members_operations'] = { revision: 1 };
      return docs;
    };

    const rs256Header = Buffer.from(JSON.stringify({ alg: 'RS256', kid: 'prodKey1' })).toString('base64url');
    const makeTok = (uid) => `${rs256Header}.${Buffer.from(JSON.stringify({ sub: uid })).toString('base64url')}.sig`;
    const fakeAuth = {
      verifyIdToken: async (tok) => {
        const uid = JSON.parse(Buffer.from(tok.split('.')[1], 'base64url').toString()).sub;
        return {
          uid, sub: uid, aud: 'portal-geapa',
          iss: 'https://securetoken.google.com/portal-geapa',
          exp: Math.floor(now / 1000) + 3600,
          iat: Math.floor(now / 1000),
          auth_time: Math.floor(now / 1000)
        };
      }
    };
    const tokAdmin = makeTok('CF_ADMIN');
    const tokOther = makeTok('UID_OTHER');
    const fakeAppCheck = { verifyToken: async () => ({ appId: prodAppId }) };
    const opId = 'c'.repeat(32);

    const selfPayload = {
      patch: { preferredName: 'Nome Prod Teste' },
      profileRevision: seeded['memberPrivateProfiles/PES-000001']?.revision || 1,
      personRevision: seeded['memberAggregateHeads/PES-000001']?.revision || 1
    };

    // 1) Synthetic scope MUST be rejected in PROD mode
    const synthDb = createProdMemoryDb(buildProdMemberDocs(true));
    await assert.rejects(
      executeMember({
        db: synthDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokAdmin, appCheckToken: 'ok',
        origin: 'https://portal-geapa.web.app',
        body: {
          action: 'memberPrepare',
          request: { operationId: opId, route: '/meu-perfil/salvar', payload: selfPayload }
        }
      }),
      /ACCESS_REVOKED|PILOT_RESOURCE_DENIED/
    );

    // 2) Full prepare -> execute -> idempotent replay -> conflict -> multi-user isolation in PROD
    const prodDocs = buildProdMemberDocs(false);
    const prodDb = createProdMemoryDb(prodDocs);

    // Non-empty hooks must fail in PROD
    await assert.rejects(
      executeMember({
        db: prodDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokAdmin, appCheckToken: 'ok',
        origin: 'https://portal-geapa.web.app',
        body: { action: 'memberStatus', request: { operationId: opId, commandType: 'members.self.update', digest: 'd'.repeat(64) } },
        hooks: { afterClaim: async () => {} }
      }),
      /DESTINATION_INVALID/
    );

    // memberLegacyRegistrationStatus is blocked in PROD
    await assert.rejects(
      executeMember({
        db: prodDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokAdmin, appCheckToken: 'ok',
        origin: 'https://portal-geapa.web.app',
        body: { action: 'memberLegacyRegistrationStatus', request: {} }
      }),
      /DESTINATION_INVALID/
    );

    const prepared = await executeMember({
      db: prodDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokAdmin, appCheckToken: 'ok',
      origin: 'https://portal-geapa.web.app',
      body: {
        action: 'memberPrepare',
        request: {
          operationId: opId,
          route: '/meu-perfil/salvar',
          payload: { ...selfPayload, patch: { preferredName: 'Nome Prod Valido' } }
        }
      }
    });
    assert.equal(prepared.key.commandType, 'members.self.update');
    assert.equal(prepared.key.operationId, opId);

    const exec1 = await executeMember({
      db: prodDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokAdmin, appCheckToken: 'ok',
      origin: 'https://portal-geapa.web.app',
      body: { action: 'memberExecute', request: prepared.request }
    });
    assert.equal(exec1.dto.receipt.state, 'COMPLETED');
    assert.equal(prodDocs['memberPrivateProfiles/PES-000001'].preferredName, 'Nome Prod Valido');
    const revAfterFirst = prodDocs['memberPrivateProfiles/PES-000001'].revision;

    // Idempotent replay with same operationId & digest does NOT duplicate mutation
    const execReplay = await executeMember({
      db: prodDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokAdmin, appCheckToken: 'ok',
      origin: 'https://portal-geapa.web.app',
      body: { action: 'memberExecute', request: prepared.request }
    });
    assert.equal(execReplay.dto.receipt.state, 'COMPLETED');
    assert.equal(prodDocs['memberPrivateProfiles/PES-000001'].revision, revAfterFirst);

    // Recovery status for UID_ADMIN returns COMPLETED
    const statusRes = await executeMember({
      db: prodDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokAdmin, appCheckToken: 'ok',
      origin: 'https://portal-geapa.web.app',
      body: { action: 'memberStatus', request: prepared.key }
    });
    assert.equal(statusRes.dto.receipt.state, 'COMPLETED');

    // Digest mismatch on same operationId triggers OPERATION_CONFLICT
    await assert.rejects(
      executeMember({
        db: prodDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokAdmin, appCheckToken: 'ok',
        origin: 'https://portal-geapa.web.app',
        body: {
          action: 'memberExecute',
          request: { ...prepared.request, payload: { ...prepared.request.payload, newValue: 'Outro Nome Conflitante' } }
        }
      }),
      /OPERATION_CONFLICT|ACCESS_REVOKED/
    );

    // Multi-user isolation: UID_OTHER cannot read status or recover UID_ADMIN's operation
    await assert.rejects(
      executeMember({
        db: prodDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokOther, appCheckToken: 'ok',
        origin: 'https://portal-geapa.web.app',
        body: { action: 'memberStatus', request: prepared.key }
      }),
      /ACCESS_REVOKED/
    );
    await assert.rejects(
      executeMember({
        db: prodDb, auth: fakeAuth, appCheck: fakeAppCheck, token: tokOther, appCheckToken: 'ok',
        origin: 'https://portal-geapa.web.app',
        body: { action: 'memberRecover', request: prepared.key }
      }),
      /ACCESS_REVOKED/
    );
  });
});
