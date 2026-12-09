'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const util = require('node:util');
const { Timestamp } = require('firebase-admin/firestore');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');

const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const clone = (v) => (v === undefined ? undefined : decode(encode(v)));
const resolveField = (obj, p) => p.split('.').reduce((acc, k) => (acc == null ? undefined : acc[k]), obj);

function setupSelectiveHarness(customizeFn) {
  const prevEnv = { ...process.env };
  Object.assign(process.env, {
    GEAPA_RUNTIME: 'EMULATOR',
    GCLOUD_PROJECT: 'demo-geapa-functions-local',
    FUNCTIONS_EMULATOR: 'true',
    FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
    FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197',
    GEAPA_ACT_FLOWS_ENABLED: 'true',
    GEAPA_PROJECTION_RECOVERY_ENABLED: 'true'
  });
  for (const m of ['../src/environment.cjs', '../src/projection-recovery.cjs', '../src/act-flows.cjs']) {
    delete require.cache[require.resolve(m)];
  }
  const emuEnv = require('../src/environment.cjs');
  const { recoverProjection } = require('../src/projection-recovery.cjs');
  const actFlows = require('../src/act-flows.cjs');

  const base = seed();
  const decoded = Object.fromEntries(Object.entries(base.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  decoded['activityAttendanceRegistry/current'] = { epoch: 1 };
  decoded['presentationCapacityHeads/registry'] = { kind: 'DOMAIN_FENCE', membersEpoch: 1, cycleRegistryEpoch: 1 };
  decoded['portalReaderControl/current'] = {
    schemaVersion: 'portal-reader-control-v1',
    enabled: true,
    operationalWrites: true,
    generation: 1,
    startsAt: Timestamp.fromMillis(base.now - 1000),
    expiresAt: Timestamp.fromMillis(base.now + 3600000)
  };
  decoded['memberAuthzPolicies/POL_SELF_ACT'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'POL_SELF_ACT', revision: 1, active: true,
    origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL',
    issuedAt: Timestamp.fromMillis(base.now - 10000), expiresAt: Timestamp.fromMillis(base.now + 3600000),
    proofKind: 'SELF', actorSelector: { kind: 'SELF' },
    capabilities: ['ACTIVITY_AGENDA_READ_SELF', 'ACTIVITY_ATTENDANCE_READ_SELF', 'PRESENTATION_SELF_READ'],
    fieldMasks: { ACTIVITY_AGENDA_READ_SELF: [], ACTIVITY_ATTENDANCE_READ_SELF: [], PRESENTATION_SELF_READ: [] },
    targets: { ownPerson: true, allowedTargetScopes: ['SELF'], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], resourceScope: { kind: 'OWN_ATTENDANCE' } }
  };
  const sampleAct = clone(Object.entries(decoded).find(([p]) => p.startsWith('canonicalActivities/'))[1]);
  decoded['presentationCycles/CYC_2026'] = { id: 'CYC_2026', status: 'OPEN', cycleLabel: 'Ciclo 2026', civilStart: '2026-01-01', civilEnd: '2026-12-31', recordMode: 'NEW_V2' };
  decoded['canonicalActivities/ACT_X1'] = { ...sampleAct, id: 'ACT_X1', cycleId: 'CYC_2026', cycleRef: ref('cycle', 'CYC_2026') };
  decoded['activityAgendaViews/ACT_X1'] = { id: 'ACT_X1', schemaVersion: 'act-activity-agenda-v1', sourceActivityRevision: 1, data: { idAtividade: 'ACT_X1', tituloPublico: sampleAct.title } };
  decoded['publicPresentations/APR_PUB_1'] = { publicId: 'APR_PUB_1', published: true, sanitized: true, schemaVersion: 1, title: 'Tema Publico Preservado' };
  decoded['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: emuEnv.PROJECT,
    namespace: emuEnv.ROOT,
    enabled: true,
    revision: 1,
    startsAt: base.now - 1000,
    expiresAt: base.now + 3600000,
    policyIds: ['CF_DEV_ACT_POLICY', 'POL_SELF_ACT'],
    readModelCommands: ['ACTIVITY_SAVE'],
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  if (customizeFn) customizeFn(decoded, base.now);

  const rootPrefix = emuEnv.ROOT ? emuEnv.ROOT + '/' : '';
  const strip = (p) => (typeof p === 'string' && rootPrefix && p.startsWith(rootPrefix) ? p.slice(rootPrefix.length) : (p || ''));
  const full = (rel) => rootPrefix + strip(rel);
  const upd = Timestamp.fromMillis(base.now);
  const mkSnap = (p) => {
    const rel = strip(p);
    return { exists: !!decoded[rel], id: rel.split('/').pop(), ref: { path: full(rel) }, updateTime: upd, data: () => (decoded[rel] ? clone(decoded[rel]) : undefined) };
  };
  const db = {
    projectId: emuEnv.DEMO,
    _store: decoded,
    doc: (p) => ({ path: full(p), get: async () => mkSnap(p), set: (v) => { decoded[strip(p)] = clone(v); } }),
    getAll: async (...refs) => refs.map((r) => mkSnap(r.path)),
    collection: (col) => {
      const filters = [];
      let lim = 20;
      let startId = null;
      const q = {
        where: (field, op, val) => { filters.push({ field, op, val }); return q; },
        orderBy: () => q,
        limit: (n) => { lim = n; return q; },
        startAfter: (r) => { startId = r?.path ? strip(r.path) : null; return q; },
        get: async () => {
          const c = strip(col);
          let rows = Object.entries(decoded)
            .filter(([p, v]) => p.split('/').length === 2 && p.startsWith(c + '/') &&
              filters.every((fl) => fl.op === '==' && util.isDeepStrictEqual(resolveField(v, fl.field), fl.val)))
            .sort(([x], [y]) => x.localeCompare(y));
          if (startId) rows = rows.filter(([p]) => p > startId);
          rows = rows.slice(0, lim);
          return { size: rows.length, empty: rows.length === 0, docs: rows.map(([p]) => mkSnap(p)) };
        }
      };
      return q;
    },
    runTransaction: async (fn) => fn({
      get: async (r) => (r && typeof r.get === 'function' && !r.path ? r.get() : mkSnap(r.path)),
      getAll: async (...refs) => refs.map((r) => mkSnap(r.path)),
      set: (r, v) => { decoded[strip(r.path)] = clone(v); }
    })
  };
  const svc = {
    auth: {
      verifyIdToken: async () => ({
        uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: emuEnv.DEMO,
        iss: 'https://securetoken.google.com/' + emuEnv.DEMO,
        exp: Math.floor(base.now / 1000) + 3600,
        iat: Math.floor(base.now / 1000) - 60,
        auth_time: Math.floor(base.now / 1000) - 60
      })
    },
    token: 'test-token',
    appCheck: { verifyToken: async () => ({ appId: 'SYN_APP' }) },
    appCheckToken: 'test-appcheck',
    origin: 'https://geapa-convergencia-dev.web.app',
    identityUid: 'CF_ADMIN'
  };

  return {
    db,
    decoded,
    svc,
    actFlows,
    recoverProjection,
    cleanup: () => {
      process.env = prevEnv;
      for (const m of ['../src/environment.cjs', '../src/projection-recovery.cjs', '../src/act-flows.cjs']) {
        delete require.cache[require.resolve(m)];
      }
    }
  };
}

test('A1.4: selective cycle/catalog fences skip synchronous activities rebuild and keep telemetry zero-stale', async () => {
  const opId = 'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa';
  const digest = 'd'.repeat(64);
  const h = setupSelectiveHarness((decoded) => {
    decoded['commandProjectionInvalidations/' + opId] = {
      fences: ['activities', 'activities', 'activities_cycle_CYC_2026', 'cycles_catalog', 'activity_ACT_X1', 'frequency_OTHER_PERSON']
    };
    decoded['commandLedger/' + opId] = { state: 'COMPLETED', ownerUid: 'CF_ADMIN', digest };
    decoded['commandRequests/' + opId] = { ownerUid: 'CF_ADMIN', digest, commandType: 'ACT.SESSION_CONFIGURE', payload: {} };
  });
  try {
    const telemetry = {};
    const res = await h.actFlows.refresh({ db: h.db, ...h.svc, projectionTelemetry: telemetry }, null, {
      commandType: 'ACT.SESSION_CONFIGURE', operationId: opId, digest
    });
    a.equal(res.state, 'CURRENT');
    a.equal(res.rebuildRequired, false);
    a.deepEqual(res.skippedLegacyViews, ['activities']);
    a.deepEqual(res.views.map((v) => v.viewId), ['activities_cycle_CYC_2026', 'cycles_catalog', 'activity_ACT_X1']);
    a.equal(res.deferredViewCount, 1);
    a.equal(telemetry.projectionViewsCount, 3);
    a.equal(telemetry.projectionStaleCount, 0);
    a.equal(telemetry.projectionBreakdown.length, 3);
    a.equal(h.decoded['portalReaderViews/CF_ADMIN/items/activities'], undefined, 'Legacy activities view must not be rebuilt synchronously');
    a.ok(h.decoded['portalReaderViews/CF_ADMIN/items/activities_cycle_CYC_2026'], 'Cycle view must be rebuilt');
    a.ok(h.decoded['portalReaderViews/CF_ADMIN/items/cycles_catalog'], 'Catalog view must be rebuilt');
    a.ok(h.decoded['portalReaderViews/CF_ADMIN/items/activity_ACT_X1'], 'Activity detail view must be rebuilt');
  } finally {
    h.cleanup();
  }
});

test('A1.4: fallback rebuilds activities synchronously when no selective cycle/catalog fence exists', async () => {
  const opId = 'bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb';
  const digest = 'e'.repeat(64);
  const h = setupSelectiveHarness((decoded) => {
    decoded['commandProjectionInvalidations/' + opId] = {
      fences: ['activities', 'activity_ACT_X1']
    };
    decoded['commandLedger/' + opId] = { state: 'COMPLETED', ownerUid: 'CF_ADMIN', digest };
    decoded['commandRequests/' + opId] = { ownerUid: 'CF_ADMIN', digest, commandType: 'ACT.SESSION_CONFIGURE', payload: {} };
  });
  try {
    const telemetry = {};
    const res = await h.actFlows.refresh({ db: h.db, ...h.svc, projectionTelemetry: telemetry }, null, {
      commandType: 'ACT.SESSION_CONFIGURE', operationId: opId, digest
    });
    a.equal(res.state, 'CURRENT');
    a.equal(res.rebuildRequired, false);
    a.deepEqual(res.skippedLegacyViews, []);
    a.deepEqual(res.views.map((v) => v.viewId), ['activities', 'activity_ACT_X1']);
    a.equal(telemetry.projectionViewsCount, 2);
    a.ok(h.decoded['portalReaderViews/CF_ADMIN/items/activities'], 'Legacy activities view must rebuild when no selective fence covers it');

    // Early return axis content commands keep zero telemetry cleanly
    const axisTel = {};
    const axisRes = await h.actFlows.refresh({ db: h.db, ...h.svc, projectionTelemetry: axisTel }, null, {
      commandType: 'ACT.AXIS_CONTENT_SAVE', operationId: opId, digest
    });
    a.equal(axisRes.state, 'CURRENT');
    a.equal(axisTel.projectionViewsCount, 0);
  } finally {
    h.cleanup();
  }
});

test('A1.4: on-demand recoverProjection rebuilds legacy activities with updated generation/fence and preserves public views & idempotency', async () => {
  const opId = 'cccccccccccccccccccccccccccccccc';
  const digest = 'f'.repeat(64);
  const h = setupSelectiveHarness((decoded) => {
    decoded['portalReaderResourceFences/activities'] = { revision: 2 };
    decoded['portalReaderControl/current'].generation = 2;
    decoded['canonicalActivities/ACT_X1'].title = 'Titulo AtualizadoPosSelective';
    decoded['canonicalActivities/ACT_X1'].revision = 2;
    decoded['canonicalActivities/ACT_X1'].publicationStatus = 'PUBLICADO';
    decoded['canonicalActivities/ACT_X1'].publishedVisibility = 'MEMBERS';
    decoded['commandProjectionInvalidations/' + opId] = {
      fences: ['activities', 'activities_cycle_CYC_2026', 'cycles_catalog']
    };
    decoded['commandLedger/' + opId] = { state: 'COMPLETED', ownerUid: 'CF_ADMIN', digest };
    decoded['commandRequests/' + opId] = { ownerUid: 'CF_ADMIN', digest, commandType: 'ACT.CALENDAR_RESERVE', payload: {} };
  });
  try {
    const key = { commandType: 'ACT.CALENDAR_RESERVE', operationId: opId, digest };
    // Concurrent invalidation settles cleanly without throwing and produces valid selective views
    const [r1, r2] = await Promise.all([
      h.actFlows.refresh({ db: h.db, ...h.svc }, null, key),
      h.actFlows.refresh({ db: h.db, ...h.svc }, null, key)
    ]);
    a.ok(r1.state === 'CURRENT' || r2.state === 'CURRENT', 'At least one concurrent caller must complete CURRENT');
    a.deepEqual(r1.skippedLegacyViews, ['activities']);
    // Idempotent replay after lease completes is strictly CURRENT and still skips legacy activities
    const replay = await h.actFlows.refresh({ db: h.db, ...h.svc }, null, key);
    a.equal(replay.state, 'CURRENT');
    a.deepEqual(replay.skippedLegacyViews, ['activities']);
    a.equal(h.decoded['portalReaderViews/CF_ADMIN/items/activities'], undefined);

    // On-demand recovery for legacy consumer still works with fresh generation & fence
    const rec = await h.recoverProjection({
      db: h.db,
      ...h.svc,
      body: { action: 'projectionRecover', request: { viewId: 'activities' } }
    });
    a.equal(rec.state, 'CURRENT');
    const viewDoc = h.decoded['portalReaderViews/CF_ADMIN/items/activities'];
    a.ok(viewDoc);
    a.equal(viewDoc.basis.generation, 2);
    a.equal(viewDoc.basis.dataFence.revision, 2);
    a.equal(viewDoc.data.bundle.data.calendario.find((x) => x.idAtividade === 'ACT_X1').tituloPublico, 'Titulo AtualizadoPosSelective');
    a.equal(viewDoc.data.admin.data.atividades.find((x) => x.idAtividade === 'ACT_X1').tituloPublico, 'Titulo AtualizadoPosSelective');

    // Public projections remain intact
    a.equal(h.decoded['publicPresentations/APR_PUB_1'].title, 'Tema Publico Preservado');
    a.equal(h.decoded['activityAgendaViews/ACT_X1'].schemaVersion, 'act-activity-agenda-v1');
  } finally {
    h.cleanup();
  }
});
