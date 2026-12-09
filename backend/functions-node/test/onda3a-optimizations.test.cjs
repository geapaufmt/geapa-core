'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const util = require('node:util');
const { Timestamp } = require('firebase-admin/firestore');

const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { readerQuery } = require('../src/reader-query.cjs');
const { queryPlan } = require('../src/query.cjs');
const env = require('../src/environment.cjs');

const hash = (s) => crypto.createHash('sha256').update(s).digest('hex');
const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const clone = (v) => (v === undefined ? undefined : decode(encode(v)));
const resolveField = (obj, p) => p.split('.').reduce((acc, k) => (acc == null ? undefined : acc[k]), obj);

function fakeFirestore(docs, initialControl, nowMs) {
  const store = { ...docs };
  if (initialControl) store['projectionRecoveryControl/current'] = initialControl;
  const upd = Timestamp.fromMillis(nowMs);
  const strip = (p) => (typeof p === 'string' && env.ROOT && p.startsWith(env.ROOT + '/') ? p.slice(env.ROOT.length + 1) : (p || ''));
  const full = (rel) => (env.ROOT ? env.ROOT + '/' : '') + strip(rel);
  const mkSnap = (p) => {
    const rel = strip(p);
    return { exists: !!store[rel], id: rel.split('/').pop(), ref: { path: full(rel) }, updateTime: upd, data: () => (store[rel] ? clone(store[rel]) : undefined) };
  };
  const docRef = (p) => ({
    path: full(p),
    get: async () => mkSnap(p),
    set: (v) => { store[strip(p)] = clone(v); }
  });
  const txObj = () => ({
    get: async (r) => (r && typeof r.get === 'function' && !r.path ? r.get() : mkSnap(r.path)),
    getAll: async (...refs) => refs.map((r) => mkSnap(r.path)),
    set: (r, v) => { store[strip(r.path)] = clone(v); }
  });
  return {
    projectId: env.PROJECT,
    _store: store,
    doc: (p) => docRef(p),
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
          let rows = Object.entries(store)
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
    runTransaction: async (fn) => fn(txObj())
  };
}

function fakeServices(now) {
  return {
    auth: {
      verifyIdToken: async () => ({
        uid: 'CF_ADMIN',
        sub: 'CF_ADMIN',
        aud: env.PROJECT,
        iss: 'https://securetoken.google.com/' + env.PROJECT,
        exp: Math.floor(now / 1000) + 3600,
        iat: Math.floor(now / 1000) - 60,
        auth_time: Math.floor(now / 1000) - 60
      })
    },
    token: 'test-token',
    appCheck: { verifyToken: async () => ({ appId: 'SYN_APP' }) },
    appCheckToken: 'test-appcheck',
    origin: 'https://geapa-convergencia-dev.web.app'
  };
}

test('PRB-14: RecoveryStore isolates budget per (uid, viewId), keeps legacy activities key, and enforces MAX_BUILDS per view', async () => {
  const base = seed();
  const decoded = Object.fromEntries(Object.entries(base.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  decoded['activityAttendanceRegistry/current'] = { epoch: 1 };
  decoded['presentationCapacityHeads/registry'] = { kind: 'DOMAIN_FENCE', membersEpoch: 1, cycleRegistryEpoch: 1 };
  decoded['portalReaderControl/current'] = { schemaVersion: 'portal-reader-control-v1', enabled: true, operationalWrites: true, generation: 1, startsAt: Timestamp.fromMillis(base.now - 1000), expiresAt: Timestamp.fromMillis(base.now + 3600000) };
  decoded['memberAuthzPolicies/POL_SELF_ACT'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'POL_SELF_ACT', revision: 1, active: true,
    origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL',
    issuedAt: Timestamp.fromMillis(base.now - 10000), expiresAt: Timestamp.fromMillis(base.now + 3600000),
    proofKind: 'SELF', actorSelector: { kind: 'SELF' },
    capabilities: ['ACTIVITY_AGENDA_READ_SELF', 'ACTIVITY_ATTENDANCE_READ_SELF', 'PRESENTATION_SELF_READ'],
    fieldMasks: { ACTIVITY_AGENDA_READ_SELF: [], ACTIVITY_ATTENDANCE_READ_SELF: [], PRESENTATION_SELF_READ: [] },
    targets: { ownPerson: true, allowedTargetScopes: ['SELF'], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], resourceScope: { kind: 'OWN_ATTENDANCE' } }
  };

  const prevEnv = { ...process.env };
  try {
    Object.assign(process.env, {
      GEAPA_RUNTIME: 'EMULATOR',
      GCLOUD_PROJECT: 'demo-geapa-functions-local',
      FUNCTIONS_EMULATOR: 'true',
      FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
      FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
    });
    delete require.cache[require.resolve('../src/projection-recovery.cjs')];
    delete require.cache[require.resolve('../src/environment.cjs')];
    const emuEnv = require('../src/environment.cjs');
    const { recoverProjection, RecoveryStore, MAX_BUILDS } = require('../src/projection-recovery.cjs');
    const s = new RecoveryStore({ projectId: emuEnv.DEMO }, { uid: 'CF_ADMIN' }, 'activities');
    a.equal(s.budgetPath, 'projectionRecoveryBudgets/' + hash('CF_ADMIN'), 'Legacy activities budget path preserved');
    const sCyc = new RecoveryStore({ projectId: emuEnv.DEMO }, { uid: 'CF_ADMIN' }, 'activities_cycle_C1');
    a.equal(sCyc.budgetPath, 'projectionRecoveryBudgets/' + hash('CF_ADMIN|activities_cycle_C1'));
    const svc = {
      ...fakeServices(base.now),
      auth: {
        verifyIdToken: async () => ({
          uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: emuEnv.DEMO, iss: 'https://securetoken.google.com/' + emuEnv.DEMO,
          exp: Math.floor(base.now / 1000) + 3600, iat: Math.floor(base.now / 1000) - 60, auth_time: Math.floor(base.now / 1000) - 60
        })
      }
    };
    const db = fakeFirestore(decoded, {
      schemaVersion: 'activity-projection-recovery-v1', projectId: emuEnv.PROJECT, namespace: emuEnv.ROOT,
      enabled: true, revision: 1, startsAt: base.now - 1000, expiresAt: base.now + 3600000,
      policyIds: ['CF_DEV_ACT_POLICY', 'POL_SELF_ACT'], readModelCommands: [], browserEnabled: true,
      appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
    }, base.now);
    db.projectId = emuEnv.DEMO;

    const views = ['cycles_catalog', 'activities_unclassified', 'activities_cycle_C1', 'activities_cycle_C2', 'activities_cycle_C3', 'activities_cycle_C4', 'activities'];
    for (const viewId of views) {
      const r = await recoverProjection({ db, ...svc, body: { action: 'projectionRecover', request: { viewId } } });
      a.equal(r.state, 'CURRENT', `Expected ${viewId} to recover independently`);
    }

    // Re-trigger rebuilds on the SAME view (activities_cycle_C1) past MAX_BUILDS = 5 must still fail closed
    for (let i = 1; i < MAX_BUILDS; i++) {
      db._store['portalReaderViews/CF_ADMIN/items/activities_cycle_C1'].state = 'STALE';
      delete db._store['portalReaderViews/CF_ADMIN/items/activities_cycle_C1'];
      const r = await recoverProjection({ db, ...svc, body: { action: 'projectionRecover', request: { viewId: 'activities_cycle_C1' } } });
      a.equal(r.state, 'CURRENT');
    }
    delete db._store['portalReaderViews/CF_ADMIN/items/activities_cycle_C1'];
    await a.rejects(
      recoverProjection({ db, ...svc, body: { action: 'projectionRecover', request: { viewId: 'activities_cycle_C1' } } }),
      (e) => e.code === 'PILOT_LIMIT_REACHED'
    );
  } finally {
    process.env = prevEnv;
    delete require.cache[require.resolve('../src/projection-recovery.cjs')];
    delete require.cache[require.resolve('../src/environment.cjs')];
  }
});

test('PRB-13: act-flows.refresh and activity-commands.refresh rebuild selective cycle/catalog/detail fences including cross-cycle moves', async () => {
  const prevEnv = { ...process.env };
  try {
    Object.assign(process.env, {
      GEAPA_RUNTIME: 'EMULATOR',
      GCLOUD_PROJECT: 'demo-geapa-functions-local',
      FUNCTIONS_EMULATOR: 'true',
      FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
      FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197',
      GEAPA_ACT_FLOWS_ENABLED: 'true'
    });
    for (const m of ['../src/environment.cjs', '../src/projection-recovery.cjs', '../src/act-flows.cjs', '../src/activity-commands.cjs']) {
      delete require.cache[require.resolve(m)];
    }
    const emuEnv = require('../src/environment.cjs');
    const actFlows = require('../src/act-flows.cjs');
    const activityCommands = require('../src/activity-commands.cjs');

    const base = seed();
    const decoded = Object.fromEntries(Object.entries(base.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
    decoded['activityAttendanceRegistry/current'] = { epoch: 1 };
    decoded['presentationCapacityHeads/registry'] = { kind: 'DOMAIN_FENCE', membersEpoch: 1, cycleRegistryEpoch: 1 };
    decoded['portalReaderControl/current'] = { schemaVersion: 'portal-reader-control-v1', enabled: true, operationalWrites: true, generation: 1, startsAt: Timestamp.fromMillis(base.now - 1000), expiresAt: Timestamp.fromMillis(base.now + 3600000) };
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
    decoded['presentationCycles/CYC_2025'] = { id: 'CYC_2025', status: 'CLOSED', cycleLabel: 'Ciclo 2025', civilStart: '2025-01-01', civilEnd: '2025-12-31', recordMode: 'NEW_V2' };
    decoded['canonicalActivities/ACT_X1'] = { ...sampleAct, id: 'ACT_X1', cycleId: 'CYC_2026', cycleRef: ref('cycle', 'CYC_2026') };

    const opFlow = '11111111111111111111111111111111';
    const opCmd = '22222222222222222222222222222222';
    const digest = 'd'.repeat(64);
    decoded['commandProjectionInvalidations/' + opFlow] = { fences: ['activities', 'activities_cycle_CYC_2026', 'cycles_catalog', 'activity_ACT_X1'] };
    decoded['commandLedger/' + opFlow] = { state: 'COMPLETED', ownerUid: 'CF_ADMIN', digest };
    decoded['commandRequests/' + opFlow] = { ownerUid: 'CF_ADMIN', digest, commandType: 'ACT.SESSION_CONFIGURE', payload: {} };
    decoded['commandProjectionInvalidations/' + opCmd] = { fences: ['activities_cycle_CYC_2026', 'activities_cycle_CYC_2025', 'cycles_catalog'] };
    decoded['commandLedger/' + opCmd] = { state: 'COMPLETED', ownerUid: 'CF_ADMIN', digest };
    decoded['commandRequests/' + opCmd] = { ownerUid: 'CF_ADMIN', digest, commandType: 'ACT.ACTIVITY_SAVE', payload: { activityRef: ref('activity', 'ACT_X1') } };

    const db = fakeFirestore(decoded, {
      schemaVersion: 'activity-projection-recovery-v1', projectId: emuEnv.PROJECT, namespace: emuEnv.ROOT,
      enabled: true, revision: 1, startsAt: base.now - 1000, expiresAt: base.now + 3600000,
      policyIds: ['CF_DEV_ACT_POLICY', 'POL_SELF_ACT'], readModelCommands: ['ACTIVITY_SAVE'], browserEnabled: true,
      appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
    }, base.now);
    db.projectId = emuEnv.DEMO;
    const svc = {
      ...fakeServices(base.now),
      auth: {
        verifyIdToken: async () => ({
          uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: emuEnv.DEMO, iss: 'https://securetoken.google.com/' + emuEnv.DEMO,
          exp: Math.floor(base.now / 1000) + 3600, iat: Math.floor(base.now / 1000) - 60, auth_time: Math.floor(base.now / 1000) - 60
        })
      }
    };

    const fRes = await actFlows.refresh({ db, ...svc, identityUid: 'CF_ADMIN' }, null, { commandType: 'ACT.SESSION_CONFIGURE', operationId: opFlow, digest });
    a.equal(fRes.state, 'CURRENT');
    a.equal(fRes.rebuildRequired, false);
    a.deepEqual(fRes.views.map((v) => v.viewId), ['activities_cycle_CYC_2026', 'cycles_catalog', 'activity_ACT_X1']);
    a.deepEqual(fRes.skippedLegacyViews, ['activities']);

    const cRes = await activityCommands.refresh({ db, ...svc, identityUid: 'CF_ADMIN' }, 'ACT_X1', { commandType: 'ACT.ACTIVITY_SAVE', operationId: opCmd, digest });
    a.equal(cRes.state, 'CURRENT');
    a.deepEqual(cRes.viewIds, ['activity_ACT_X1', 'activities_cycle_CYC_2026', 'activities_cycle_CYC_2025', 'cycles_catalog']);
  } finally {
    process.env = prevEnv;
    for (const m of ['../src/environment.cjs', '../src/projection-recovery.cjs', '../src/act-flows.cjs', '../src/activity-commands.cjs']) {
      delete require.cache[require.resolve(m)];
    }
  }
});

test('PRB-22: params.modo streaming preserves exact semantics, combined filters, cursor pagination and batched priorJustification', () => {
  const f = seed();
  const now = f.now;
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  for (const p of Object.keys(docs)) if (p.startsWith('coreDevAdmins/') || p.startsWith('presentationCycles/') || p.startsWith('canonicalActivities/')) delete docs[p];

  const futureDay = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(now + 3 * 86400000));
  const pastDay = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(now - 5 * 86400000));
  const put = (col, id, data) => { docs[col + '/' + id] = { id, revision: 1, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2', ...data }; };

  docs['memberAuthzPolicies/POL_SELF'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'POL_SELF', revision: 1, active: true, origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL',
    issuedAt: decode({ timestampValue: new Date(now - 10000).toISOString() }), expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
    proofKind: 'SELF', actorSelector: { kind: 'SELF' }, capabilities: ['ACTIVITY_AGENDA_READ_SELF', 'ACTIVITY_ATTENDANCE_READ_SELF'],
    fieldMasks: { ACTIVITY_AGENDA_READ_SELF: [], ACTIVITY_ATTENDANCE_READ_SELF: [] },
    targets: { ownPerson: true, allowedTargetScopes: ['SELF'], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], resourceScope: { kind: 'OWN_ATTENDANCE' } }
  };
  docs['portalReaderControl/current'] = { schemaVersion: 'portal-reader-control-v1', enabled: true, operationalWrites: true, generation: 1, startsAt: decode({ timestampValue: new Date(now - 60000).toISOString() }), expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }) };
  put('presentationCycles', 'CYC_2026', { status: 'OPEN', cycleLabel: 'Ciclo 2026', civilStart: '2026-01-01', civilEnd: '2026-12-31', academicSemesterRefs: [ref('academicSemester', 'SEM_2026_1'), ref('academicSemester', 'SEM_2026_2')] });
  put('academicSemesters', 'SEM_2026_1', { label: '2026/1', semesterLabel: '2026/1', cycleId: 'CYC_2026', cycleRef: ref('cycle', 'CYC_2026') });
  put('academicSemesters', 'SEM_2026_2', { label: '2026/2', semesterLabel: '2026/2', cycleId: 'CYC_2026', cycleRef: ref('cycle', 'CYC_2026') });
  put('activityAttendanceRegistry', 'current', { epoch: 1 });
  put('activityTypes', 'TYP_BASE', { name: 'Reuniao', countsAttendance: true, countsAbsence: true, allowsJustification: true, durationMinutes: 60, visibility: 'MEMBERS', status: 'ACTIVE', portalModel: { type: 'REUNIAO', subtype: 'ORDINARIA', group: 'Reunioes', description: 'R', principalRole: 'P', materialInstructions: 'PDF', generatesCertificate: false, requiresTitle: true, requiresAxis: false, allowsSecondaryAxis: false, requiresPrincipal: false, allowsExternalPrincipal: false, allowsMemberPrincipal: true, allowsProfessorPrincipal: false, requiresPrincipalEmail: false, requiresPrincipalInstitution: false, requiresMaterial: false, showCalendar: true, showUpcoming: true, reviewBeforePublish: false, memberPresentation: false, allowedPrincipalTypes: ['MEMBRO'], materialExtensions: ['pdf'], maxMaterialMb: 10, displayOrder: 1 } });
  docs['institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA'] = { schemaVersion: 'institutional-operational-parameter-v1', id: 'ATIVIDADES_ITENS_POR_PAGINA', mode: 'DIRECT', value: 10, revision: 1 };

  const expectedUpcoming = [];
  const expectedHistoric = [];
  for (let i = 1; i <= 45; i++) {
    const id = 'M_' + String(i).padStart(3, '0');
    const isUpcoming = i % 2 === 0;
    if (isUpcoming) expectedUpcoming.push(id);
    else expectedHistoric.push(id);
    put('canonicalActivities', id, {
      cycleRef: ref('cycle', 'CYC_2026'), cycleId: 'CYC_2026', academicSemesterId: i <= 25 ? 'SEM_2026_1' : 'SEM_2026_2',
      typeRef: ref('activityType', 'TYP_BASE'), typeRevision: 1, typeSnapshot: docs['activityTypes/TYP_BASE'],
      title: 'Atv ' + id, civilDate: isUpcoming ? futureDay : pastDay, startsAt: decode({ timestampValue: new Date(now + (isUpcoming ? i : -i) * 60000).toISOString() }),
      endsAt: decode({ timestampValue: new Date(now + (isUpcoming ? i : -i) * 60000 + 3600000).toISOString() }),
      status: isUpcoming ? 'SCHEDULED' : 'OCCURRED', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS'
    });
    put('activityAttendanceCollections', id, { activityRef: ref('activity', id), cycleRef: ref('cycle', 'CYC_2026'), state: 'OPEN', justificationOpensAt: decode({ timestampValue: new Date(now - 1000).toISOString() }) });
  }

  let getAllBatches = 0;
  let singleGets = 0;
  const domain = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'query') {
      const fakeDb = { doc: (p) => ({ _path: p }), collection: () => ({ where() { return this; }, orderBy() { return this; }, limit() { return this; }, startAfter() { return this; } }) };
      readerQuery(fakeDb, x.plan, decode);
      let rows = Object.entries(docs)
        .filter(([p, v]) => p.split('/').length === 2 && p.startsWith(x.plan.collection + '/') &&
          x.plan.filters.every((fl) => util.isDeepStrictEqual(resolveField(v, fl.field), decode(fl.value))))
        .sort(([aPath], [bPath]) => aPath.localeCompare(bPath));
      if (x.plan.cursor?.[0]?.referenceValue) {
        const after = x.plan.cursor[0].referenceValue.split('/').slice(-2).join('/');
        rows = rows.filter(([p]) => p > after);
      }
      return JSON.stringify(rows.slice(0, x.plan.limit).map(([p, data]) => ({ path: p, data: encode(data) })));
    }
    if (x.kind === 'get') { singleGets++; const p = env.ROOT && x.path.startsWith(env.ROOT + '/') ? x.path.slice(env.ROOT.length + 1) : x.path; return JSON.stringify(docs[p] ? encode(docs[p]) : null); }
    if (x.kind === 'getAll') { getAllBatches++; return JSON.stringify((x.paths || []).map((rp) => { const p = env.ROOT && rp.startsWith(env.ROOT + '/') ? rp.slice(env.ROOT.length + 1) : rp; return docs[p] ? encode(docs[p]) : null; })); }
    if (x.kind === 'auditClock' || x.kind === 'preparationClock') return JSON.stringify(now);
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: env.ROOT, executor: 'CANONICAL_READ_ONLY', settings: { commands: ['ACTIVITY_SAVE'], policyIds: ['CF_DEV_ACT_POLICY', 'POL_SELF'] } });
    return JSON.stringify(null);
  });

  const collectPages = (params) => {
    let cursor = null;
    const ids = [];
    for (let p = 0; p < 10; p++) {
      const r = JSON.parse(domain.run((arg) => { nodeIdentity({ uid: 'CF_ADMIN', expiresAt: arg.now + 60000 }); return nodeActRead({ route: '/atividades/listar', params: arg.params }); }, { now, params: { scope: 'CYCLE', cycleId: 'CYC_2026', ...params, ...(cursor ? { cursor } : {}) } }));
      a.equal(r.ok, true);
      ids.push(...r.data.calendario.map((x) => x.idAtividade));
      if (p === 0) a.equal(r.data.pagination.mode, 'CURSOR');
      cursor = r.data.pagination.nextCursor;
      if (!cursor) break;
    }
    return ids;
  };

  getAllBatches = 0; singleGets = 0;
  a.deepEqual(collectPages({ modo: 'proximas' }), expectedUpcoming);
  a.ok(getAllBatches > 0, 'priorJustification paths should be batched with getMany');
  a.deepEqual(collectPages({ modo: 'historico' }), expectedHistoric);
  a.deepEqual(collectPages({ modo: 'proximas', semesterId: 'SEM_2026_1' }), expectedUpcoming.filter((id) => Number(id.slice(2)) <= 25));
});

test('PRB-24: /admin/atividades/detalhe calls activityRelations once and query allowlists single-field queries without composite index', () => {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const db = { doc: (p) => ({ _path: p }), collection: () => ({ where() { return this; }, orderBy() { return this; }, limit() { return this; }, startAfter() { return this; } }) };
  // New queryPlan & readerQuery allowlists must succeed cleanly
  a.doesNotThrow(() => queryPlan(db, { collection: 'canonicalActivities', filters: [{ field: 'cycleId', op: 'EQUAL', value: encode('CYC_2026') }], limit: 100, order: [{ field: '__name__', direction: 'ASCENDING' }] }, decode, false));
  a.doesNotThrow(() => queryPlan(db, { collection: 'canonicalActivities', filters: [{ field: 'academicSemesterId', op: 'EQUAL', value: encode('SEM_2026_1') }], limit: 100, order: [{ field: '__name__', direction: 'ASCENDING' }] }, decode, true));
  a.doesNotThrow(() => queryPlan(db, { collection: 'activityAttendance', filters: [{ field: 'activityRef.id', op: 'EQUAL', value: encode('ACT_1') }], limit: 100, order: [{ field: '__name__', direction: 'ASCENDING' }] }, decode, false));
  a.throws(() => readerQuery(db, { collection: 'activityJustifications', filters: [], limit: 20, order: [{ field: '__name__', direction: 'ASCENDING' }] }, decode), /QUERY_NOT_IN_PILOT/);
  a.throws(() => readerQuery(db, { collection: 'activityJustifications', filters: [{ field: 'state', op: 'EQUAL', value: encode('PENDING') }], limit: 21, order: [{ field: '__name__', direction: 'ASCENDING' }] }, decode), /QUERY_NOT_IN_PILOT/);

  const src136 = fs.readFileSync(path.resolve(__dirname, '../../../activities/v2/136_act_activity_compat.gs'), 'utf8');
  let relationCalls = 0;
  const ctx = vm.createContext({
    Utilities: { formatDate: () => '12:00' },
    f4ActivitiesModel_: () => ({ need: (v, c) => { if (!v) throw Error(c); }, path: (r) => r.kind + '/' + r.id, ref: (kind, id) => ({ kind, id }), id: () => true, ms: (v) => v, hash: () => 'h'.repeat(32) }),
    f4Core_: () => ({ exact: () => {}, hash: () => 'h'.repeat(32) }),
    f4Firestore_: () => ({ connect: () => ({ get: () => null, getMany: () => [], query: () => [] }), DocumentReference: class {} }),
    f4DevBoundary_: () => ({ root: '' }),
    f4Pagination_: () => ({}),
    f4ActivityPortalDto_: (a) => ({ idAtividade: a.id, titulo: a.title, podeEditar: false, podeConferir: false, podeRegistrarChamadaAgora: false, podeRegistrarChamada: false }),
    f4ActivityPublishedPresentations_: () => [],
    f4ActivityHasHistoricalRelations_: () => false,
    f4ActivitiesPresentationCompat_: () => ({
      activityRelations: () => {
        relationCalls++;
        return { apresentacoes: [{ id: 'P1' }], envolvidos: [], pendencias: [], qtdApresentacoes: 1 };
      }
    }),
    f4ActivityDimensions_: () => ({}),
    f4ActivityEditPolicy_: () => ({ evaluate: () => ({ podeEditar: false, campos: {}, camposEditaveisLista: [] }) }),
    f4AttendanceOperationalWindow_: () => false,
    f4ActivityHistoricalDetails_: () => ({}),
    f4ActivityPortalModelDto_: () => ({}),
    f4ActivityContentFromPortal_: () => ({}),
    f4ActivityPortalDetails_: () => ({}),
    f4ActivityCreationContext_: () => ({}),
    f4ActivityModelCyclePolicy_: () => ({}),
    f4OriginalModelUsage_: () => true,
    f4ActivitiesMemberActivityCompat_: () => ({}),
    f4ActivitiesPrepareActivityCalendar_: () => ({}),
    f4ActivityProjectionCalendarRow_: (x) => x,
    f4ActivityProjectionAdminList_: (x) => x,
    f4ActivityProjectionListPack_: (x) => x,
    f4ActivityDocumentaryRows_: (x) => x
  });
  vm.runInContext(src136, ctx);
  const compat = ctx.f4ActivitiesActivityCompat_({
    config: { projectId: 'demo' },
    clock: () => 1790000000000,
    ports: {
      readWithAuthoritySnapshot: (fn) => fn(() => {}),
      readAuthority: () => ({ personId: 'PES-1' }),
      commandAvailable: () => false,
      commandAccess: () => false
    }
  });
  // Point db.get at an activity with presentationSessionRef
  const sampleActivity = { id: 'A1', revision: 1, recordMode: 'NEW_V2', status: 'SCHEDULED', presentationSessionRef: { kind: 'session', id: 'S1' }, typeSnapshot: { name: 'T', allowsJustification: false } };
  ctx.f4Firestore_ = () => ({
    connect: () => ({
      get: (p) => (p === 'canonicalActivities/A1' ? sampleActivity : p === 'activityAttendanceCollections/A1' ? { revision: 1 } : null),
      getMany: () => [],
      query: () => []
    }),
    DocumentReference: class {}
  });
  const compat2 = ctx.f4ActivitiesActivityCompat_({
    config: { projectId: 'demo' },
    clock: () => 1790000000000,
    ports: {
      readWithAuthoritySnapshot: (fn) => fn(() => {}),
      readAuthority: () => ({ personId: 'PES-1' }),
      commandAvailable: () => false,
      commandAccess: () => false
    }
  });
  compat2.read('/admin/atividades/detalhe', { idAtividade: 'A1' });
  a.equal(relationCalls, 1, 'activityRelations must execute only once in /admin/atividades/detalhe');
  a.ok(docs['memberAuthBindings/CF_ADMIN']);
});

test('PRB-24 (137): central avoids cross-cycle scans & duplicate semester queries; pendingPage ALL runs 1 query and filtered queues preserve stream state', () => {
  const src137 = fs.readFileSync(path.resolve(__dirname, '../../../activities/v2/137_act_frequency_compat.gs'), 'utf8');
  const queryLog = [];
  const docs = {
    'activityAttendanceRegistry/current': { epoch: 1 },
    'presentationCycles/C1': { id: 'C1', status: 'OPEN', cycleLabel: 'Ciclo 1', revision: 1, frequencyPlanning: { periods: [] } },
    'academicSemesters/S1': { id: 'S1', cycleId: 'C1', cycleRef: { kind: 'cycle', id: 'C1' }, label: '2026/1' },
    'canonicalActivities/A1': { id: 'A1', cycleRef: { kind: 'cycle', id: 'C1' }, cycleId: 'C1', academicSemesterId: 'S1', status: 'OCCURRED', civilDate: '2026-10-01', typeSnapshot: { countsAttendance: true, portalModel: {} } },
    'canonicalActivities/A2_CYCLEID': { id: 'A2_CYCLEID', cycleId: 'C1', status: 'OCCURRED', civilDate: '2026-10-02', typeSnapshot: { countsAttendance: true, portalModel: {} } },
    'canonicalActivities/OTHER_CYC': { id: 'OTHER_CYC', cycleRef: { kind: 'cycle', id: 'C2' }, cycleId: 'C2', status: 'OCCURRED', civilDate: '2025-10-01', typeSnapshot: { countsAttendance: true, portalModel: {} } },
    'activityAttendanceCollections/A1': { id: 'A1', lastFinalizedAt: 1000, frequencyBasis: { unit: 'ACTIVITY', justifiedMode: 'EXCLUDE', excusedMode: 'EXCLUDE' } },
    'memberAggregateHeads/P1': { id: 'P1', kind: 'PERSON', revision: 1, paths: ['memberIdentities/P1', 'memberLinks/L1'] },
    'memberIdentities/P1': { id: 'P1', idPessoa: 'P1', displayName: 'Pessoa 1' },
    'memberLinks/L1': { id: 'L1', idPessoa: 'P1', type: 'MEMBRO_EFETIVO', startDate: '2025-01-01' },
    'activityAttendance/F1': { id: 'F1', personRef: { kind: 'person', id: 'P1' }, ownerPersonRef: 'P1', activityRef: { kind: 'activity', id: 'A1' }, cycleId: 'C1', status: 'PRESENT', countable: true, durationMinutes: 60, frequencyBasis: { unit: 'ACTIVITY', justifiedMode: 'EXCLUDE', excusedMode: 'EXCLUDE' } }
  };
  for (let i = 1; i <= 25; i++) {
    const jid = 'J' + String(i).padStart(3, '0');
    const st = i <= 8 ? 'PENDING' : i <= 16 ? 'PREVIOUS' : 'APPROVED';
    docs['activityJustifications/' + jid] = { id: jid, state: st, activityRef: { kind: 'activity', id: 'A1' }, attendanceRef: { kind: 'attendance', id: 'F1' }, personRef: { kind: 'person', id: 'P1' }, submittedAt: 1000 };
  }

  const db = {
    get: (p) => docs[p] || null,
    getMany: (ps) => ps.map((p) => docs[p] || null),
    query: (q) => {
      queryLog.push({ collection: q.collection, filters: q.filters || [], limit: q.limit, hasCursor: !!q.cursor });
      let rows = Object.entries(docs)
        .filter(([p, d]) => p.split('/').length === 2 && p.startsWith(q.collection + '/') && (q.filters || []).every((f) => util.isDeepStrictEqual(resolveField(d, f.field), f.value)))
        .sort(([x], [y]) => x.localeCompare(y));
      if (q.cursor?.[0]?.name) {
        const afterId = q.cursor[0].name.split('/').pop();
        rows = rows.filter(([p]) => p.split('/').pop() > afterId);
      }
      return rows.slice(0, q.limit).map(([, d]) => ({ data: d }));
    }
  };
  const cols = { activity: 'canonicalActivities', attendance: 'activityAttendance', attendanceCollection: 'activityAttendanceCollections', cycle: 'presentationCycles', academicSemester: 'academicSemesters', frequencyPeriod: 'activityFrequencyPeriods', justification: 'activityJustifications', person: 'memberIdentities' };
  const ctx = vm.createContext({
    Utilities: { formatDate: () => '2026-11-01' },
    f4ActivitiesModel_: () => ({ need: (v, c) => { if (!v) throw Object.assign(Error(c), { code: c }); }, ref: (k, id) => ({ kind: k, id }), path: (r) => cols[r.kind] + '/' + r.id, id: () => true, ms: (v) => Number(v) || 0, stamp: (v) => v }),
    f4Core_: () => ({ need: (v, c) => { if (!v) throw Error(c); }, civilStart: (d) => Date.parse(d + 'T04:00:00Z'), exact: () => {} }),
    f4Firestore_: () => ({ connect: () => db, DocumentReference: class { constructor(name) { this.name = name; } } }),
    f4DevBoundary_: () => ({ root: '' }),
    f4AttendanceExceptionalWindow_: () => null,
    f4ActivityAcademicMetadata_: () => ({ academicSemesterId: 'S1', academicSemesterLabel: '2026/1' }),
    f4ActivityFrequencyCycle_: (a) => ({ cycleId: a.cycleId || a.cycleRef?.id, cycleResolution: 'CANONICAL' }),
    f4AttendanceFrequency_: () => ({ numerator: 1, denominator: 1, pending: 0, counts: { PRESENT: 1, ABSENT: 0, JUSTIFIED: 0, EXCUSED: 0, NOT_APPLICABLE: 0 }, complete: true, percentage: 100 }),
    f4MemberModel_: () => ({ derive: () => ({ state: { state: 'MEMBRO_EFETIVO' } }) }),
    f4MemberAttendanceCases_: () => ({ rules: () => ({ established: false }) }),
    f4JustificationDecisionReadiness_: (j) => ({ eligible: j.state === 'PENDING' }),
    f4ActivityPortalCompat_: () => ({}),
    f4ActivityAttendancePairing_: (x) => x,
    f4JustificationPairing_: () => ({}),
    f4ActivityAttendanceCompat_: () => ({}),
    f4ActivityAttendanceStatusLabel_: () => 'Presente'
  });
  for (const n of ['131_activity_attendance', '133_act_portal_compat', '177_act_justification_pairing']) {
    const dir = path.resolve(__dirname, '../../../activities/v2');
    const file = fs.readdirSync(dir).find((f) => f.startsWith(n));
    vm.runInContext(fs.readFileSync(path.join(dir, file), 'utf8'), ctx);
  }
  vm.runInContext(src137, ctx);

  const reader = ctx.f4ActivitiesFrequencyCompat_({
    config: { projectId: 'demo' },
    clock: () => Date.UTC(2026, 10, 1),
    ports: { readWithAuthoritySnapshot: (fn) => fn(() => {}), readAuthority: () => ({ personId: 'P1' }), recheckAuthority: () => {}, commandAccess: () => false }
  });

  queryLog.length = 0;
  const rh = reader.read('/admin/frequencia-rh', { cycleId: 'C1' }).data;
  a.equal(rh.activities.map((x) => x.id).join(','), 'A1,A2_CYCLEID');
  a.equal(queryLog.some((q) => q.collection === 'canonicalActivities' && q.filters.length === 0), false, 'central must never issue unfiltered canonicalActivities scan');
  a.equal(queryLog.filter((q) => q.collection === 'academicSemesters').length, 1, 'academicSemesters must be queried only once per central read');

  queryLog.length = 0;
  const pAll = reader.read('/v2/justificativas/pendencias', { cycleId: 'C1', queue: 'ALL' }).data;
  a.equal(pAll.justificativas.length, 10);
  a.equal(queryLog.filter((q) => q.collection === 'activityJustifications').length, 8, 'ALL queue queries each state at most once when items fit within buffered limit');
  a.equal(pAll.pagination.hasMore, true);

  // Verify ACTION_REQUIRED k-way merge stream paginates completely without losing buffered items
  queryLog.length = 0;
  const pAction1 = reader.read('/v2/justificativas/pendencias', { cycleId: 'C1', queue: 'ACTION_REQUIRED' }).data;
  a.equal(pAction1.justificativas.length, 10);
  a.equal(pAction1.pagination.hasMore, true);
  const pAction2 = reader.read('/v2/justificativas/pendencias', { cycleId: 'C1', queue: 'ACTION_REQUIRED', cursor: pAction1.pagination.nextCursor }).data;
  const actionIds = [...pAction1.justificativas, ...pAction2.justificativas].map((x) => x.idJustificativa);
  a.equal(actionIds.length, 16);
  a.equal(new Set(actionIds).size, 16);
  a.equal(pAction2.pagination.hasMore, false);
});
