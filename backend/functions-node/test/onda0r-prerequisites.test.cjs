'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { readerQuery } = require('../src/reader-query.cjs');

const MODULES_TO_RESET = [
  '../src/runtime-profile.cjs',
  '../src/environment.cjs',
  '../src/workspace-storage.cjs',
  '../src/execution-window.cjs',
  '../src/act-cycle-scope.cjs',
  '../src/storage-control.cjs',
  '../src/firestore.cjs',
  '../src/projection-recovery.cjs',
  '../src/member-readers.cjs',
  '../src/act-readers.cjs',
  '../src/http.cjs',
  '../src/executor.cjs'
];

function resetSrcCache() {
  for (const rel of MODULES_TO_RESET) {
    try {
      delete require.cache[require.resolve(rel)];
    } catch {}
  }
}

async function withTargetEnv(targetEnv, fn) {
  const prevTarget = process.env.GEAPA_TARGET_ENVIRONMENT;
  const prevPilotMode = process.env.GEAPA_PILOT_MODE;
  const prevRuntime = process.env.GEAPA_RUNTIME;
  const prevProject = process.env.GCLOUD_PROJECT;
  const prevEmuFs = process.env.FIRESTORE_EMULATOR_HOST;
  const prevEmuAuth = process.env.FIREBASE_AUTH_EMULATOR_HOST;
  const prevFuncsEmu = process.env.FUNCTIONS_EMULATOR;
  const prevKService = process.env.K_SERVICE;
  const prevKRev = process.env.K_REVISION;

  resetSrcCache();
  if (targetEnv === 'EMULATOR') {
    delete process.env.GEAPA_TARGET_ENVIRONMENT;
    process.env.GEAPA_RUNTIME = 'EMULATOR';
    process.env.GEAPA_PILOT_MODE = 'SHARED_DEV';
    process.env.GCLOUD_PROJECT = 'demo-geapa-functions-local';
    process.env.FUNCTIONS_EMULATOR = 'true';
    process.env.FIRESTORE_EMULATOR_HOST = '127.0.0.1:8187';
    process.env.FIREBASE_AUTH_EMULATOR_HOST = '127.0.0.1:9197';
  } else {
    process.env.GEAPA_TARGET_ENVIRONMENT = targetEnv;
  }
  if (targetEnv === 'DEV') {
    delete process.env.GEAPA_PILOT_MODE;
    delete process.env.FIRESTORE_EMULATOR_HOST;
    delete process.env.FIREBASE_AUTH_EMULATOR_HOST;
    delete process.env.FUNCTIONS_EMULATOR;
    process.env.GEAPA_RUNTIME = 'DEV';
    process.env.GCLOUD_PROJECT = 'geapa-convergencia-dev';
    process.env.K_SERVICE = 'geapaCommandDevPilot';
    process.env.K_REVISION = 'geapacommanddevpilot-00001';
  }
  if (targetEnv === 'PROD') {
    delete process.env.GEAPA_PILOT_MODE;
    delete process.env.FIRESTORE_EMULATOR_HOST;
    delete process.env.FIREBASE_AUTH_EMULATOR_HOST;
    delete process.env.FUNCTIONS_EMULATOR;
    process.env.GEAPA_RUNTIME = 'PROD';
    process.env.GCLOUD_PROJECT = 'portal-geapa';
    process.env.K_SERVICE = 'geapaCommand';
    process.env.K_REVISION = 'geapacommand-00065-zey';
  }
  try {
    return await fn();
  } finally {
    const restore = (k, v) => {
      if (v === undefined) delete process.env[k];
      else process.env[k] = v;
    };
    restore('GEAPA_TARGET_ENVIRONMENT', prevTarget);
    restore('GEAPA_PILOT_MODE', prevPilotMode);
    restore('GEAPA_RUNTIME', prevRuntime);
    restore('GCLOUD_PROJECT', prevProject);
    restore('FIRESTORE_EMULATOR_HOST', prevEmuFs);
    restore('FIREBASE_AUTH_EMULATOR_HOST', prevEmuAuth);
    restore('FUNCTIONS_EMULATOR', prevFuncsEmu);
    restore('K_SERVICE', prevKService);
    restore('K_REVISION', prevKRev);
    resetSrcCache();
  }
}

test('Frente A (PRB-01): calendarAssignments query enforces unitRef, createdAt DESC, __name__ ASC, limit <= 20 and valid cursor', () => {
  const calls = [];
  const makeQuery = () => ({
    where(f, op, v) { calls.push(['where', f, op, v]); return this; },
    orderBy(f, d) { calls.push(['orderBy', typeof f === 'string' ? f : '__name__', d]); return this; },
    limit(n) { calls.push(['limit', n]); return this; },
    startAfter(...vals) { calls.push(['startAfter', vals.length]); return this; }
  });
  const fakeDb = {
    collection(name) { calls.push(['collection', name]); return makeQuery(); },
    doc(p) { return { path: p }; }
  };
  const { PROJECT, ROOT } = require('../src/environment.cjs');
  const prefix = `projects/${PROJECT}/databases/(default)/documents/${ROOT ? ROOT + '/' : ''}calendarAssignments/`;
  const plan = {
    collection: 'calendarAssignments',
    filters: [{ field: 'unitRef', op: 'EQUAL', value: encode({ kind: 'unit', id: 'U-2026-01' }) }],
    order: [{ field: 'createdAt', direction: 'DESCENDING' }, { field: '__name__', direction: 'ASCENDING' }],
    limit: 20,
    cursor: [{ timestampValue: new Date('2026-12-01T12:00:00.000Z').toISOString() }, { referenceValue: prefix + 'ASG_01' }]
  };
  readerQuery(fakeDb, plan, decode);
  a.deepEqual(
    calls.filter(c => c[0] === 'orderBy'),
    [['orderBy', 'createdAt', 'desc'], ['orderBy', '__name__', 'asc']]
  );
  a.deepEqual(calls.find(c => c[0] === 'limit'), ['limit', 20]);
  a.deepEqual(calls.find(c => c[0] === 'startAfter'), ['startAfter', 2]);

  // Descending __name__ must continue to be rejected so the additive index aligns with canonical code.
  a.throws(() => readerQuery(fakeDb, {
    ...plan,
    order: [{ field: 'createdAt', direction: 'DESCENDING' }, { field: '__name__', direction: 'DESCENDING' }]
  }, decode), /QUERY_NOT_IN_PILOT/);
});

test('Frente B (PRB-03): voluntary exit canonical contract requires externalReview.basis >= 10, rejects extra fields, active functions, stale revisions and missing capability', async () => {
  await withTargetEnv('EMULATOR', async () => {
  const { Timestamp } = require('firebase-admin/firestore');
  const { Store } = require('../src/firestore.cjs');
  const { DEMO } = require('../src/environment.cjs');
  const PROJECT = DEMO;
  const f = seed();
  const now = f.now;
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const clone = v => (v === undefined ? undefined : decode(encode(v)));
  const reqId = 'a'.repeat(32);

  // Add second person as target for voluntary exit (with PES-000001 as PRESIDENTE acting)
  docs['memberIdentities/PES-000002'] = { ...clone(docs['memberIdentities/PES-000001']), id: 'PES-000002', idPessoa: 'PES-000002', displayName: 'Membro Saida' };
  docs['memberLinks/VINC-002'] = { ...clone(docs['memberLinks/VINC-001']), id: 'VINC-002', idPessoa: 'PES-000002', type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null };
  docs['memberPrivateProfiles/PES-000002'] = { ...clone(docs['memberPrivateProfiles/PES-000001']), id: 'PES-000002', idPessoa: 'PES-000002' };
  docs['memberCurrentStates/PES-000002'] = { ...clone(docs['memberCurrentStates/PES-000001']), idPessoa: 'PES-000002' };
  docs['memberPortalProfiles/PES-000002'] = { ...clone(docs['memberPortalProfiles/PES-000001']), idPessoa: 'PES-000002' };
  docs['memberAuthzSubjects/PES-000002'] = { ...clone(docs['memberAuthzSubjects/PES-000001']), idPessoa: 'PES-000002' };
  docs['memberAggregateHeads/PES-000002'] = {
    schemaVersion: 'm11-head-v1',
    id: 'PES-000002',
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/PES-000002', 'memberLinks/VINC-002', 'memberPrivateProfiles/PES-000002']
  };
  const minutesObj = {
    parametroId: 'DESLIGAMENTO_VOLUNTARIO_DECISAO_FINAL_EXIGE_ATA',
    valor: false,
    tipoValor: 'BOOLEANO',
    unidade: 'NAO_APLICAVEL',
    baseLegal: 'REGIMENTO_INTERNO',
    vigente: true,
    moduloSistema: 'MEMBROS'
  };
  docs['memberOperationalConfig/voluntaryExit'] = {
    schemaVersion: 'member-voluntary-policy-v1',
    revision: 1,
    enabled: true,
    minutes: minutesObj,
    presentationBlockDays: 0,
    approvalRef: 'APPR_VOL_EXIT',
    source: { document: 'regimento' }
  };
  docs['memberVoluntaryIndexes/PES-000002'] = {
    schemaVersion: 'member-voluntary-index-v1',
    personId: 'PES-000002',
    revision: 1,
    activeRequestId: reqId,
    requestIds: [reqId]
  };
  docs['memberVoluntaryRequests/' + reqId] = {
    schemaVersion: 'member-voluntary-request-v1',
    id: reqId,
    revision: 2,
    personId: 'PES-000002',
    linkId: 'VINC-002',
    modality: 'DESLIGAMENTO_APOS_HOMOLOGACAO',
    status: 'EM_ANALISE',
    reason: 'Solicito desligamento voluntario regular.',
    semesterId: null,
    semesterEndSnapshot: null,
    minutesSnapshot: clone(minutesObj),
    policyRevision: 1,
    createdAt: decode({ timestampValue: new Date(now - 5000).toISOString() }),
    updatedAt: decode({ timestampValue: new Date(now - 1000).toISOString() }),
    createdByUid: 'CF_ADMIN',
    history: [{ action: 'SUBMIT', actorUid: 'CF_ADMIN', at: decode({ timestampValue: new Date(now - 5000).toISOString() }), before: null, after: 'RECEBIDO', note: '' }],
    decision: null,
    submission: { reasonCategory: 'PESSOAL', documentReference: 'DOC-1', acknowledged: true, version: 'PORTAL_VINCULO_V2' }
  };
  docs['memberAuthzPolicies/POL_EXIT'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_EXIT',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_APPROVAL',
    issuedAt: decode({ timestampValue: new Date(now - 10000).toISOString() }),
    expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
    capabilities: ['MEMBERS_VOLUNTARY_EXIT_EXECUTE'],
    fieldMasks: { MEMBERS_VOLUNTARY_EXIT_EXECUTE: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['RECURSOS_HUMANOS'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000002'], allowedResources: [], commandScopes: ['VOLUNTARY_REVIEW'] }
  };
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1',
    enabled: true,
    approvalRef: 'APPR_PORTAL',
    commands: ['members.membership.voluntaryExit', 'members.voluntary.review'],
    policyIds: ['POL_EXIT']
  };
  // Configure PES-000001 as DIRETOR_RECURSOS_HUMANOS in RECURSOS_HUMANOS
  docs['memberRoleCatalog/CARGO_RH'] = { ...clone(docs['memberRoleCatalog/CARGO-001']), id: 'CARGO_RH', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA' };
  docs['memberFunctions/VIG-001'] = { ...clone(docs['memberFunctions/VIG-001']), idCargo: 'CARGO_RH', scopeKey: 'RECURSOS_HUMANOS' };

  const nodeConfig = { environment: 'DEV', projectId: PROJECT, database: '(default)', host: 'firestore.googleapis.com', port: 443 };
  const makeDb = map => ({
    projectId: PROJECT,
    doc: p => ({ path: p, id: p.split('/').pop() }),
    collection: col => {
      const filters = [];
      const q = {
        where(f, op, v) { filters.push([f, op, v]); return q; },
        orderBy() { return q; },
        limit() { return q; },
        get: async () => {
          const base = col.split('/').pop();
          const matched = Object.entries(map)
            .filter(([k]) => k.startsWith(base + '/'))
            .filter(([, d]) => filters.every(([f, , v]) => d?.[f] === v))
            .map(([k, d]) => ({ ref: { path: k }, exists: true, data: () => d, updateTime: Timestamp.fromMillis(now) }));
          return { docs: matched, empty: matched.length === 0, size: matched.length };
        }
      };
      return q;
    },
    getAll: async (...refs) => refs.map(ref => ({ ref, exists: !!map[ref.path], data: () => map[ref.path], updateTime: Timestamp.fromMillis(now) })),
    runTransaction: async fn => {
      const writes = [];
      const tx = {
        get: async refOrQuery => refOrQuery.get ? refOrQuery.get() : { ref: refOrQuery, exists: !!map[refOrQuery.path], data: () => map[refOrQuery.path], updateTime: Timestamp.fromMillis(now) },
        getAll: async (...refs) => refs.map(ref => ({ ref, exists: !!map[ref.path], data: () => map[ref.path], updateTime: Timestamp.fromMillis(now) })),
        set: (ref, data) => writes.push(['set', ref.path, data]),
        update: (ref, data) => writes.push(['update', ref.path, data]),
        delete: ref => writes.push(['delete', ref.path])
      };
      const res = await fn(tx);
      for (const [kind, p, d] of writes) {
        if (kind === 'delete') delete map[p];
        else map[p] = d;
      }
      return res;
    }
  });

  const runPrepare = async (uid, payload, extraDocs = {}) => {
    const map = Object.fromEntries(Object.entries({ ...docs, ...extraDocs }).map(([k, v]) => [k, clone(v)]));
    class TestStore extends Store { guard() {} validateWrites() {} }
    const store = new TestStore(makeDb(map), { uid });
    store.specializedReaders = true;
    store.preparation = true;
    const domain = createDomain(raw => store.io(raw));
    domain.run('(x)=>nodeIdentity(x)', { uid, expiresAt: now + 60000 });
    return await store.transaction(() => JSON.parse(domain.run(x => f4MemberPortalPrepare_({ config: nodeConfig, identity: nodeActor, clock: () => x.now }).prepare(x.q), {
      now,
      q: { operationId: 'e'.repeat(32).slice(0, 30) + String(Math.floor(Math.random() * 90 + 10)), route: '/admin/solicitacoes-vinculo/acao', payload }
    })));
  };

  const validReview = { presentations: 'REVIEWED', materials: 'REVIEWED', functions: 'REVIEWED', basis: 'Conferencia regular sem pendencias.' };
  const prepared = await runPrepare('CF_ADMIN', {
    requestId: reqId, revision: 2, action: 'APPROVE', reason: 'Aprovado pela diretoria.', minutesReference: '', confirmed: true,
    externalReview: validReview
  });
  a.equal(prepared.commandType, 'members.membership.voluntaryExit');

  // Missing externalReview.basis (<10 chars) fails even when request has no pendencies
  await a.rejects(runPrepare('CF_ADMIN', {
    requestId: reqId, revision: 2, action: 'APPROVE', reason: 'Aprovado pela diretoria.', minutesReference: '', confirmed: true,
    externalReview: { ...validReview, basis: 'curta' }
  }), /COMMAND_PAYLOAD_INVALID/);

  // Stale revision rejected
  await a.rejects(runPrepare('CF_ADMIN', {
    requestId: reqId, revision: 1, action: 'APPROVE', reason: 'Aprovado pela diretoria.', minutesReference: '', confirmed: true,
    externalReview: validReview
  }), /REVISION_CONFLICT/);

  // Extra fields (tratamentoTransicao / confirmacaoFuncaoRegularizada) rejected by C.exact
  await a.rejects(runPrepare('CF_ADMIN', {
    requestId: reqId, revision: 2, action: 'APPROVE', reason: 'Aprovado pela diretoria.', minutesReference: '', confirmed: true,
    tratamentoTransicao: 'APLICAR_VIGENTE',
    externalReview: validReview
  }), /SCHEMA_INVALID/);

  // Active function on member rejects voluntary exit
  await a.rejects(runPrepare('CF_ADMIN', {
    requestId: reqId, revision: 2, action: 'APPROVE', reason: 'Aprovado pela diretoria.', minutesReference: '', confirmed: true,
    externalReview: validReview
  }, {
    'memberAggregateHeads/PES-000002': {
      ...docs['memberAggregateHeads/PES-000002'],
      paths: [...docs['memberAggregateHeads/PES-000002'].paths, 'memberFunctions/VIG-002']
    },
    'memberFunctions/VIG-002': { ...clone(docs['memberFunctions/VIG-001']), id: 'VIG-002', idPessoa: 'PES-000002', idVinculo: 'VINC-002' }
  }), /DOMAIN_STATE_INVALID/);

  // Unauthorized actor (no MEMBERS_VOLUNTARY_EXIT_EXECUTE)
  await a.rejects(runPrepare('CF_OTHER', {
    requestId: reqId, revision: 2, action: 'APPROVE', reason: 'Aprovado pela diretoria.', minutesReference: '', confirmed: true,
    externalReview: validReview
  }, {
    'memberAuthBindings/CF_OTHER': { ...clone(docs['memberAuthBindings/CF_ADMIN']), id: 'CF_OTHER', uid: 'CF_OTHER', idPessoa: 'PES-000099' },
    'portalUsers/CF_OTHER': { ...clone(docs['portalUsers/CF_ADMIN']), uid: 'CF_OTHER', idPessoa: 'PES-000099' },
    'memberIdentities/PES-000099': { ...clone(docs['memberIdentities/PES-000001']), id: 'PES-000099', idPessoa: 'PES-000099' },
    'memberCurrentStates/PES-000099': { ...clone(docs['memberCurrentStates/PES-000001']), idPessoa: 'PES-000099' },
    'memberLinks/VINC-099': { ...clone(docs['memberLinks/VINC-001']), id: 'VINC-099', idPessoa: 'PES-000099', startDate: '2025-01-01', endDate: null },
    'memberAuthzSubjects/PES-000099': { ...clone(docs['memberAuthzSubjects/PES-000001']), idPessoa: 'PES-000099' },
    'memberAggregateHeads/PES-000099': { schemaVersion: 'm11-head-v1', id: 'PES-000099', kind: 'PERSON', revision: 1, paths: ['memberIdentities/PES-000099', 'memberLinks/VINC-099'] }
  }), /ACCESS_REVOKED/);
  });
});

test('Frente C (PRB-06): storage-control allows 128 actorUids in PROD while keeping 16 in DEV and preserving allowlist check', async () => {
  // DEV mode keeps 16 ceiling
  await withTargetEnv('DEV', () => {
    const { check } = require('../src/storage-control.cjs');
    const { PROJECT } = require('../src/environment.cjs');
    const now = Date.now();
    const parent = { projectId: PROJECT, enabled: true, availabilityMode: 'PERMANENT', expiresAt: null, startsAt: now - 1000, mode: 'DEV_SCOPED_OPERATIONAL' };
    const mk = count => ({
      'actStorageControl/current': {
        projectId: PROJECT, enabled: true, syntheticOnly: true, provider: 'GOOGLE_CLOUD_STORAGE',
        bucket: 'geapa-convergencia-dev.firebasestorage.app', availabilityMode: 'PERMANENT',
        expiresAt: null, startsAt: now - 1000, mode: 'DEV_SCOPED_OPERATIONAL',
        actorUids: Array.from({ length: count }, (_, i) => 'UID_' + i),
        effectIds: [], scopeIds: [], noticeUnitIds: []
      }
    });
    a(check(p => mk(16)[p], 'UID_0', parent));
    a.throws(() => check(p => mk(17)[p], 'UID_0', parent), /PILOT_DISABLED/);
  });

  // PROD mode allows 17..128 actorUids, rejects 129, duplicates, and unlisted UID
  await withTargetEnv('PROD', () => {
    const { check } = require('../src/storage-control.cjs');
    const { PROJECT } = require('../src/environment.cjs');
    const now = Date.now();
    const parent = { projectId: PROJECT, enabled: true, availabilityMode: 'PERMANENT', expiresAt: null, startsAt: now - 1000, mode: 'PROD_SCOPED_OPERATIONAL' };
    const mk = actorUids => ({
      'actStorageControl/current': {
        projectId: PROJECT, enabled: true, syntheticOnly: false, provider: 'GOOGLE_CLOUD_STORAGE',
        bucket: 'portal-geapa.firebasestorage.app', availabilityMode: 'PERMANENT',
        expiresAt: null, startsAt: now - 1000, mode: 'PROD_SCOPED_OPERATIONAL',
        actorUids, effectIds: [], scopeIds: [], noticeUnitIds: []
      }
    });
    const list17 = Array.from({ length: 17 }, (_, i) => 'UID_' + i);
    a(check(p => mk(list17)[p], 'UID_16', parent));
    const list128 = Array.from({ length: 128 }, (_, i) => 'UID_' + i);
    a(check(p => mk(list128)[p], 'UID_127', parent));
    a.throws(() => check(p => mk(list17)[p], 'UNLISTED_UID', parent), /PILOT_DISABLED/);
    a.throws(() => check(p => mk([...list128, 'UID_128'])[p], 'UID_0', parent), /PILOT_DISABLED/);
    a.throws(() => check(p => mk(['UID_0', 'UID_0'])[p], 'UID_0', parent), /PILOT_DISABLED/);
  });
});

test('Frente C (PRB-11): projectionRecoveryControl supports up to 64 policyIds and act-readers validates routes as set up to 64 without fragile arithmetic', async () => {
  await withTargetEnv('PROD', () => {
    const { validateControl, MAX_READ_POLICIES } = require('../src/projection-recovery.cjs');
    const { control, MAX_SPECIALIZED_ROUTES } = require('../src/act-readers.cjs');
    const { PROJECT, ROOT } = require('../src/environment.cjs');
    a.equal(MAX_READ_POLICIES, 64);
    a.equal(MAX_SPECIALIZED_ROUTES, 64);
    const now = Date.now();
    const baseRoutes = Array.from({ length: 56 }, (_, i) => `/rota/teste-${i}`);
    const mk = (policyIds, routes = baseRoutes) => ({
      schemaVersion: 'activity-projection-recovery-v1',
      projectId: PROJECT,
      namespace: ROOT,
      enabled: true,
      revision: 22,
      mode: 'PROD_READERS_OPERATIONAL',
      availabilityMode: 'PERMANENT',
      startsAt: now - 1000,
      expiresAt: null,
      actorUids: ['UID_1'],
      policyIds,
      readModelCommands: ['ACTIVITY_SAVE'],
      browserEnabled: true,
      appCheck: { mode: 'REQUIRED', appIds: ['prod-app'] },
      specializedReaders: { enabled: true, actorUids: ['UID_1'], routes: ['/act/context', ...routes] }
    });

    const policies33 = Array.from({ length: 33 }, (_, i) => 'POL_' + i);
    const policies64 = Array.from({ length: 64 }, (_, i) => 'POL_' + i);
    const policies65 = Array.from({ length: 65 }, (_, i) => 'POL_' + i);
    a(validateControl(mk(policies33)));
    a(validateControl(mk(policies64)));
    a.throws(() => validateControl(mk(policies65)), /PILOT_DISABLED/);

    // act-readers accepts 57..64 routes regardless of specific optional route combinations
    a(control(mk(policies33, baseRoutes), 'UID_1', '/act/context'));
    const routes64 = Array.from({ length: 63 }, (_, i) => `/rota/r-${i}`);
    a(control(mk(policies33, routes64), 'UID_1', '/act/context'));
    const routes65 = Array.from({ length: 64 }, (_, i) => `/rota/r-${i}`);
    a.throws(() => control(mk(policies33, routes65), 'UID_1', '/act/context'), /PILOT_DISABLED/);
    a.throws(() => control(mk(policies33, ['invalid-no-slash']), 'UID_1', '/act/context'), /PILOT_DISABLED/);
    a.throws(() => control(mk(policies33, ['/admin/apresentacoes/cotas']), 'UID_1', '/admin/apresentacoes/cotas'), /CONFIG_CAPABILITY_DISABLED/);
  });
});

test('Frente D (PRB-05): pagination supports [10, 15, 20, 25] in f4ActivitiesOwnPresentationPage_ with hyphenated IDs and mixed NEW_V2 + HISTORICAL_PARTIAL without duplicates or omissions', () => {
  const { PROJECT, ROOT } = require('../src/environment.cjs');
  const prefix = (col) => `projects/${PROJECT}/databases/(default)/documents/${ROOT ? ROOT + '/' : ''}${col}/`;
  const docs = {};
  const expectedIds = [];

  for (let i = 1; i <= 18; i++) {
    const id = 'APR-2026-1-' + String(i).padStart(4, '0');
    expectedIds.push(id);
    docs['canonicalPresentations/' + id] = {
      id, revision: 1, recordMode: 'HISTORICAL_PARTIAL',
      personRef: { resolution: 'RESOLVED', ref: { kind: 'person', id: 'PES-000001' } },
      activityRef: { resolution: 'RESOLVED', ref: { kind: 'activity', id: 'ATV-2026-1-' + String(i).padStart(4, '0') } }
    };
  }
  for (let i = 1; i <= 17; i++) {
    const id = 'U-2026-' + String(i).padStart(4, '0');
    expectedIds.push(id);
    docs['presentationUnitHeads/' + id] = {
      id, revision: 1, recordMode: 'NEW_V2',
      personRef: { kind: 'person', id: 'PES-000001' },
      cycleRef: { kind: 'cycle', id: 'CYC_2026' }
    };
  }
  expectedIds.sort((x, y) => (x < y ? -1 : x > y ? 1 : 0));

  // Verify readerQuery limit ceilings directly
  const noopDb = {
    collection() { return { where() { return this; }, orderBy() { return this; }, limit() { return this; }, startAfter() { return this; } }; },
    doc(p) { return { path: p }; }
  };
  a(readerQuery(noopDb, {
    collection: 'presentationUnitHeads',
    filters: [{ field: 'personRef', op: 'EQUAL', value: encode({ kind: 'person', id: 'PES-000001' }) }],
    order: [{ field: '__name__', direction: 'ASCENDING' }],
    limit: 26
  }, decode));
  a(readerQuery(noopDb, {
    collection: 'canonicalPresentations',
    filters: [{ field: 'personRef.ref.id', op: 'EQUAL', value: encode('PES-000001') }],
    order: [{ field: '__name__', direction: 'ASCENDING' }],
    limit: 26
  }, decode));
  a.throws(() => readerQuery(noopDb, {
    collection: 'presentationUnitHeads',
    filters: [{ field: 'personRef', op: 'EQUAL', value: encode({ kind: 'person', id: 'PES-000001' }) }],
    order: [{ field: '__name__', direction: 'ASCENDING' }],
    limit: 27
  }, decode), /QUERY_NOT_IN_PILOT/);
  a(readerQuery(noopDb, {
    collection: 'canonicalActivities',
    filters: [{ field: 'cycleRef', op: 'EQUAL', value: encode({ kind: 'cycle', id: 'CYC_2026' }) }],
    order: [{ field: '__name__', direction: 'ASCENDING' }],
    limit: 35
  }, decode));
  a.throws(() => readerQuery(noopDb, {
    collection: 'activityJustifications',
    filters: [{ field: 'state', op: 'EQUAL', value: encode('PENDING') }],
    order: [{ field: '__name__', direction: 'ASCENDING' }],
    limit: 21
  }, decode), /QUERY_NOT_IN_PILOT/);

  const mockDb = {
    collection(col) {
      const state = { col, filters: [], lim: 20, afterId: null };
      const q = {
        where(f, op, v) { state.filters.push([f, op, v]); return q; },
        orderBy() { return q; },
        limit(n) { state.lim = n; return q; },
        startAfter(docRef) { state.afterId = docRef.id; return q; },
        _run() {
          const base = col.split('/').pop();
          return Object.entries(docs)
            .filter(([k]) => k.startsWith(base + '/'))
            .map(([, d]) => d)
            .filter(d => state.filters.every(([f, , v]) => {
              const val = f.split('.').reduce((acc, part) => acc?.[part], d);
              return JSON.stringify(val) === JSON.stringify(v);
            }))
            .sort((x, y) => (x.id < y.id ? -1 : x.id > y.id ? 1 : 0))
            .filter(d => !state.afterId || d.id > state.afterId)
            .slice(0, state.lim)
            .map(d => ({ path: base + '/' + d.id, data: d }));
        }
      };
      return q;
    },
    doc(p) { return { path: p, id: p.split('/').pop() }; }
  };

  const domain = createDomain(raw => {
    const q = JSON.parse(raw);
    if (q.kind === 'pilotConfig') return JSON.stringify({ root: ROOT, shared: true });
    if (q.kind === 'get') return JSON.stringify(null);
    if (q.kind === 'query') {
      const rows = readerQuery(mockDb, q.plan, decode)._run();
      return JSON.stringify(rows.map(r => ({ path: r.path, data: encode(r.data) })));
    }
    throw Error('UNEXPECTED_IO_' + q.kind);
  });

  for (const pageSize of [10, 15, 20, 25]) {
    let cursor = null;
    const collected = [];
    const pages = [];
    for (let guard = 0; guard < 10; guard++) {
      const out = JSON.parse(domain.run(x => {
        return f4ActivitiesOwnPresentationPage_({
          db: nodeDb,
          config: { projectId: x.projectId },
          personId: 'PES-000001',
          fence: 7,
          cursor: x.cursor,
          includeHistorical: true,
          pageSize: x.pageSize
        });
      }, { projectId: PROJECT, cursor, pageSize }));
      pages.push(out.items.length);
      collected.push(...out.items.map(i => i.id));
      if (!out.pagination.hasMore) {
        a.equal(out.pagination.nextCursor, null);
        break;
      }
      a(out.pagination.nextCursor);
      cursor = out.pagination.nextCursor;
    }
    a.equal(collected.length, expectedIds.length, `pageSize ${pageSize} length mismatch (pages=${pages.join(',')})`);
    a.deepEqual(collected, expectedIds, `pageSize ${pageSize} order/omission mismatch`);
    a.equal(new Set(collected).size, expectedIds.length, `pageSize ${pageSize} duplicate detected`);
    a(pages.length >= 2, `pageSize ${pageSize} should span multiple pages`);
  }
});

test('Frente G (PRB-15): http.cjs logs environment/component, httpStatus, route, commandType, viewType, correlationId and partial metrics on error without leaking PII', async () => {
  for (const envName of ['DEV', 'PROD']) {
    await withTargetEnv(envName, async () => {
      const { handler, ORIGIN } = require('../src/http.cjs');
      const expectedComponent = envName === 'PROD' ? 'geapa-command-prod' : 'geapa-command-dev-pilot';

      // 1) Success path on actRead
      {
        const logs = [];
        const res = { headers: {}, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } };
        const req = {
          method: 'POST',
          headers: { origin: ORIGIN, authorization: 'Bearer SECRET_BEARER_TOKEN', 'content-type': 'application/json' },
          body: { action: 'actRead', request: { route: '/atividades/listar', params: { nomePrivado: 'PRIVATE_NAME_LEAK' } } }
        };
        await handler({
          runtime: async () => ({}),
          execute: async () => ({ ok: true, metrics: { reads: 12, writes: 0, queryCalls: 2, emptyQueries: 1, firestoreMs: 44 } }),
          actions: ['actRead'],
          log: s => logs.push(JSON.parse(s))
        })(req, res);

        a.equal(logs.length, 1);
        const log = logs[0];
        a.equal(log.component, expectedComponent);
        a.equal(log.environment, envName);
        a.equal(log.httpStatus, 200);
        a.equal(log.route, '/atividades/listar');
        a.equal(log.correlationId, res.headers['X-GEAPA-Correlation-ID']);
        a.equal(log.metrics.reads, 12);
        a.equal(log.metrics.emptyQueries, 1);
        a(!JSON.stringify(logs).includes('PRIVATE_NAME_LEAK'));
        a(!JSON.stringify(logs).includes('SECRET_BEARER_TOKEN'));
      }

      // 2) Error path preserves partial telemetry metrics, internalCode, dependencyCount and sanitized viewType without leaking HTTP details
      {
        const logs = [];
        const res = { headers: {}, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } };
        const req = {
          method: 'POST',
          headers: { origin: ORIGIN, authorization: 'Bearer SECRET_TOKEN_2', 'content-type': 'application/json' },
          body: { action: 'projectionRecover', request: { viewId: 'activities_cycle_GEAPA_2026', email: 'secret@example.invalid' } }
        };
        await handler({
          runtime: async () => ({}),
          execute: async ({ telemetry }) => {
            Object.assign(telemetry, { reads: 9, queryCalls: 3, dependencyCount: 49 });
            const err = Object.assign(Error('PRIVATE_USER_EMAIL_secret@example.invalid'), { code: 9 });
            throw err;
          },
          actions: ['projectionRecover'],
          log: s => logs.push(JSON.parse(s))
        })(req, res);

        a.equal(res.statusCode, 503);
        a.deepEqual(res.body, { error: { code: 'RECONCILIATION_REQUIRED' } });
        const log = logs[0];
        a.equal(log.component, expectedComponent);
        a.equal(log.environment, envName);
        a.equal(log.httpStatus, 503);
        a.equal(log.code, 'RECONCILIATION_REQUIRED');
        a.equal(log.internalCode, 'SDK_9');
        a.equal(log.viewType, 'activities_cycle');
        a.equal(log.correlationId, res.headers['X-GEAPA-Correlation-ID']);
        a.equal(log.metrics.reads, 9);
        a.equal(log.metrics.queryCalls, 3);
        a.equal(log.metrics.dependencyCount, 49);
        const serialized = JSON.stringify(logs) + JSON.stringify(res.body);
        a(!serialized.includes('secret@example.invalid'));
        a(!serialized.includes('PRIVATE_USER_EMAIL'));
        a(!serialized.includes('SECRET_TOKEN_2'));
        a(!JSON.stringify(res.body).includes('SDK_9'));
      }

      // 3) flowPortalPrepare logs commandType and dependencyCount safely
      {
        const logs = [];
        const res = { headers: {}, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } };
        const req = {
          method: 'POST',
          headers: { origin: ORIGIN, authorization: 'Bearer SECRET_TOKEN_3', 'content-type': 'application/json' },
          body: { action: 'flowPortalPrepare', request: { route: '/v2/apresentacoes/agenda', commandType: 'ACT.CALENDAR_RESERVE', operationId: 'e'.repeat(32) } }
        };
        await handler({
          runtime: async () => ({}),
          execute: async ({ telemetry }) => {
            Object.assign(telemetry, { reads: 15, dependencyCount: 18 });
            return { request: { commandType: 'ACT.CALENDAR_RESERVE', target: { expected: new Array(18).fill({}) } }, metrics: { reads: 15 } };
          },
          actions: ['flowPortalPrepare'],
          log: s => logs.push(JSON.parse(s))
        })(req, res);
        a.equal(logs[0].route, '/v2/apresentacoes/agenda');
        a.equal(logs[0].commandType, 'ACT.CALENDAR_RESERVE');
        a.equal(logs[0].metrics.dependencyCount, 18);
      }
    });
  }
});
