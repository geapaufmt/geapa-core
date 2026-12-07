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
  '../src/auth.cjs',
  '../src/pilot.cjs',
  '../src/dev-institutional-reader-scope.cjs',
  '../src/dev-linked-reader-scope.cjs',
  '../src/workspace-storage.cjs',
  '../src/execution-window.cjs',
  '../src/act-cycle-scope.cjs',
  '../src/storage-control.cjs',
  '../src/firestore.cjs',
  '../src/projection-recovery.cjs',
  '../src/member-readers.cjs',
  '../src/workspace-download.cjs',
  '../src/act-flows.cjs',
  '../src/activity-commands.cjs',
  '../src/member-executor.cjs',
  '../src/canonical-catalogs.cjs',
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
    const { READER_ROUTES } = require('../src/canonical-catalogs.cjs');
    const now = Date.now();
    const baseRoutes = [...READER_ROUTES].filter(r => r !== '/act/context').slice(0, 55);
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

    // act-readers accepts canonical routes (up to 64 total capacity) and rejects non-catalog/duplicate routes
    a(control(mk(policies33, baseRoutes), 'UID_1', '/act/context'));
    const allCanonical = [...READER_ROUTES].filter(r => r !== '/act/context');
    a(control(mk(policies33, allCanonical), 'UID_1', '/act/context'));
    const overflowRoutes = [...allCanonical, ...allCanonical].slice(0, 64);
    a.throws(() => control(mk(policies33, overflowRoutes), 'UID_1', '/act/context'), /PILOT_DISABLED/);
    a.throws(() => control(mk(policies33, ['/rota/non-canonical']), 'UID_1', '/act/context'), /PILOT_DISABLED/);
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
          execute: async ({ telemetry }) => {
            telemetry.route = '/atividades/listar';
            return { ok: true, metrics: { reads: 12, writes: 0, queryCalls: 2, emptyQueries: 1, firestoreMs: 44 } };
          },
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
            Object.assign(telemetry, { viewType: 'activities_cycle', reads: 9, queryCalls: 3, dependencyCount: 49 });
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
            Object.assign(telemetry, { route: '/v2/apresentacoes/agenda', reads: 15, dependencyCount: 18 });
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

test('R0-01 (telemetry provenance): http.cjs sanitizes unknown routes/commandTypes/viewIds and coerces non-string operationId to null', async () => {
  await withTargetEnv('EMULATOR', async () => {
    const { handler, ORIGIN } = require('../src/http.cjs');
    const logs = [];
    const res = { headers: {}, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } };
    const evilReq = {
      method: 'POST',
      headers: { origin: ORIGIN, authorization: 'Bearer TOKEN_ABC', 'content-type': 'application/json' },
      body: {
        action: 'actRead',
        request: {
          route: '/evil/synthetic-probe',
          commandType: 'FAKE.INJECTED_COMMAND',
          viewId: 'evil_view_probe',
          operationId: { toString: () => 'a'.repeat(32) }
        }
      }
    };
    await handler({
      runtime: async () => ({}),
      execute: async () => {
        const err = Object.assign(Error('denied'), { code: 'PILOT_DISABLED' });
        throw err;
      },
      actions: ['actRead'],
      log: s => logs.push(JSON.parse(s))
    })(evilReq, res);

    a.equal(res.statusCode, 403);
    a.ok(res.headers['X-GEAPA-Correlation-ID']);
    const log = logs[0];
    a.equal(log.route, undefined);
    a.equal(log.commandType, undefined);
    a.equal(log.viewType, undefined);
    a.equal(log.operationId, null);
    const serialized = JSON.stringify(logs);
    a(!serialized.includes('/evil/synthetic-probe'));
    a(!serialized.includes('FAKE.INJECTED_COMMAND'));
    a(!serialized.includes('evil_view_probe'));

    // Also validate preserved 405 Method Not Allowed with throwing log
    const res405 = { headers: {}, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } };
    await handler({
      runtime: async () => ({}),
      execute: async () => ({ ok: true }),
      actions: ['actRead'],
      log: () => { throw Error('LOGGER_DOWN'); }
    })({ method: 'GET', headers: {} }, res405);
    a.equal(res405.statusCode, 405);
    a.deepEqual(res405.body, { error: { code: 'COMMAND_TYPE_INVALID' } });
  });
});

test('R0-02 (logger isolation): throwing logger before or after executor completion cannot alter response, receipt, or trigger double execution', async () => {
  await withTargetEnv('EMULATOR', async () => {
    const { handler, ORIGIN } = require('../src/http.cjs');
    const opId = 'f'.repeat(32);

    // 1) Success path: logger throws after execute returns terminal receipt
    let execCountSuccess = 0;
    const resOk = { headers: {}, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } };
    await handler({
      runtime: async () => ({}),
      execute: async ({ telemetry }) => {
        execCountSuccess++;
        telemetry.operationId = opId;
        return {
          key: { operationId: opId, commandType: 'ACT.ACTIVITY_SAVE', digest: 'd'.repeat(64) },
          result: { state: 'COMPLETED', receiptId: 'REC_01' },
          metrics: { reads: 4, writes: 2 }
        };
      },
      actions: ['execute'],
      log: () => { throw Error('CLOUD_LOGGING_SINK_FAILURE'); }
    })({
      method: 'POST',
      headers: { origin: ORIGIN, authorization: 'Bearer OK_TOKEN', 'content-type': 'application/json' },
      body: { action: 'execute', request: { operationId: opId, commandType: 'ACT.ACTIVITY_SAVE' } }
    }, resOk);
    a.equal(execCountSuccess, 1);
    a.equal(resOk.statusCode, undefined); // res.json sets body directly with default 200
    a.equal(resOk.body.result.state, 'COMPLETED');
    a.equal(resOk.body.result.receiptId, 'REC_01');

    // 2) Error path: execute throws AFTER runtime, logger throws too
    let execCountErr = 0;
    const resErr = { headers: {}, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } };
    await handler({
      runtime: async () => ({}),
      execute: async () => {
        execCountErr++;
        throw Object.assign(Error('conflict'), { code: 'REVISION_CONFLICT' });
      },
      actions: ['execute'],
      log: () => { throw Error('LOGGER_CRASH'); }
    })({
      method: 'POST',
      headers: { origin: ORIGIN, authorization: 'Bearer OK_TOKEN', 'content-type': 'application/json' },
      body: { action: 'execute', request: { operationId: opId, commandType: 'ACT.ACTIVITY_SAVE' } }
    }, resErr);
    a.equal(execCountErr, 1);
    a.equal(resErr.statusCode, 409);
    a.deepEqual(resErr.body, { error: { code: 'REVISION_CONFLICT' } });
  });
});

test('R0-03 (canonical reader allowlist): validates 58 Core reader+download routes, DEV 56 / PROD 54 real subsets, and blocks unknown regex-matching or disabled routes', async () => {
  await withTargetEnv('EMULATOR', () => {
    const { control } = require('../src/act-readers.cjs');
    const { PROJECT, ROOT } = require('../src/environment.cjs');
    const { READER_ROUTES, BLOCKED_OPERATIONAL_READER_ROUTES, ACT_READER_ROUTES, MEMBER_READER_ROUTES, DOWNLOAD_READER_ROUTES, COMMAND_TYPES } = require('../src/canonical-catalogs.cjs');

    const domain = createDomain(() => 'null');
    const gsActRoutes = JSON.parse(domain.run('()=>f4ActivitiesPortalReaderRoutes_()'));
    a.deepEqual([...ACT_READER_ROUTES].sort(), [...gsActRoutes].sort());
    a.deepEqual([...DOWNLOAD_READER_ROUTES].sort(), [...require('../src/workspace-download.cjs').routes].sort());
    a.deepEqual([...MEMBER_READER_ROUTES].sort(), [...require('../src/member-readers.cjs').routes].sort());
    const expectedCmds = [...new Set([
      ...require('../src/act-flows.cjs').types,
      ...require('../src/activity-commands.cjs').types,
      ...require('../src/member-executor.cjs').types,
      'members.binding.associate'
    ])].sort();
    a.deepEqual([...COMMAND_TYPES].sort(), expectedCmds);
    a.equal(ACT_READER_ROUTES.length, 37);
    a.equal(MEMBER_READER_ROUTES.length, 18);
    a.equal(DOWNLOAD_READER_ROUTES.length, 3);
    a.equal(READER_ROUTES.size, 58);

    const nonBlocked56 = [...READER_ROUTES].filter(r => !BLOCKED_OPERATIONAL_READER_ROUTES.has(r));
    const prodSubset54 = nonBlocked56.filter(r => r !== '/admin/frequencia-rh' && r !== '/admin/frequencia-rh/providencias');
    a.equal(nonBlocked56.length, 56);
    a.equal(prodSubset54.length, 54);

    const baseControl = routes => ({
      schemaVersion: 'activity-projection-recovery-v1',
      projectId: PROJECT,
      namespace: ROOT,
      enabled: true,
      revision: 1,
      startsAt: Date.now() - 1000,
      expiresAt: Date.now() + 60000,
      readModelCommands: [],
      policyIds: ['SYN_POLICY'],
      browserEnabled: true,
      appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
      specializedReaders: { enabled: true, actorUids: ['UID_1'], routes }
    });

    a.ok(control(baseControl(nonBlocked56), 'UID_1', '/v2/apresentacoes/material/arquivo'));
    a.ok(control(baseControl(prodSubset54), 'UID_1', '/meu-vinculo/notificacoes'));
    // Syntactically valid regex route NOT in Core catalog MUST fail closed
    a.throws(() => control(baseControl(['/act/context', '/evil/synthetic']), 'UID_1', '/act/context'), /PILOT_DISABLED/);
    // Blocked operational route in operational mode fails with CONFIG_CAPABILITY_DISABLED
    a.throws(() => control({
      ...baseControl(['/admin/apresentacoes/cotas']),
      mode: 'DEV_READERS_OPERATIONAL',
      availabilityMode: 'PERMANENT',
      expiresAt: null,
      actorUids: ['UID_1']
    }, 'UID_1', '/admin/apresentacoes/cotas'), /CONFIG_CAPABILITY_DISABLED/);
  });
});

test('R0-04 (reconciler MAX_READ_POLICIES=64): validates policy limits at 32, 33, 64 (pass) and 65 (fail) across Core control and reconciler script', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const { MAX_READ_POLICIES, validateControl } = require('../src/projection-recovery.cjs');
  const { PROJECT, ROOT } = require('../src/environment.cjs');

  a.equal(MAX_READ_POLICIES, 64);
  const reconcilerSource = fs.readFileSync(path.join(__dirname, '../scripts/reconcile-dev-homologation-authz.cjs'), 'utf8');
  a(reconcilerSource.includes('MAX_READ_POLICIES'), 'reconciler must import and use MAX_READ_POLICIES');
  a(!reconcilerSource.includes('<= 32'), 'reconciler must not hardcode <= 32');

  const mkCtrl = n => ({
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: PROJECT,
    namespace: ROOT,
    enabled: true,
    revision: 1,
    startsAt: Date.now() - 1000,
    expiresAt: Date.now() + 60000,
    readModelCommands: [],
    policyIds: Array.from({ length: n }, (_, i) => `POL_${i}`),
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  });
  for (const okCount of [32, 33, 64]) a.equal(validateControl(mkCtrl(okCount)).policyIds.length, okCount);
  a.throws(() => validateControl(mkCtrl(65)), /PILOT_DISABLED/);
});

test('R0-08 (partial metrics accuracy): records App Check failure timing, Promise.allSettled batch attempts/failures, and concurrent isolated telemetry', async () => {
  await withTargetEnv('EMULATOR', async () => {
    const { Store } = require('../src/firestore.cjs');
    const { readAct } = require('../src/act-readers.cjs');
    const { handler, ORIGIN } = require('../src/http.cjs');
    const { PROJECT, DEMO } = require('../src/environment.cjs');

    // 1) Partial batch query failure (queryConcurrency=4) counts queryAttempts=2, queryCalls=1, queryFailures=1, emptyQueries=1
    const store = new Store({ projectId: DEMO, doc: p => p }, { uid: 'UID_1' });
    store.queryConcurrency = 4;
    store.guard = () => ({});
    let callN = 0;
    const goodQuery = {
      get: async () => ({ size: 0, empty: true, docs: [] })
    };
    const badQuery = {
      get: async () => { throw Error('FIRESTORE_UNAVAILABLE'); }
    };
    await a.rejects(() => store.evaluate(() => {
      store.active.pendingQueries.set('q1', goodQuery);
      store.active.pendingQueries.set('q2', badQuery);
      callN++;
      return 'never';
    }, {
      get: async q => q.get(),
      getAll: async (...refs) => refs.map(r => ({ exists: false, id: r }))
    }), /FIRESTORE_UNAVAILABLE/);
    a.equal(callN, 1);
    a.equal(store.metrics.queryAttempts, 2);
    a.equal(store.metrics.queryCalls, 1);
    a.equal(store.metrics.queryFailures, 1);
    a.equal(store.metrics.emptyQueries, 1);

    // 2) readAct records appCheckMs even when App Check fails
    const ctrl = {
      schemaVersion: 'activity-projection-recovery-v1',
      projectId: PROJECT,
      namespace: '',
      enabled: true,
      revision: 1,
      startsAt: Date.now() - 1000,
      expiresAt: Date.now() + 60000,
      readModelCommands: [],
      policyIds: ['SYN_POLICY'],
      browserEnabled: true,
      appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
      specializedReaders: { enabled: true, actorUids: ['UID_1'], routes: ['/act/context'] }
    };
    const fakeDb = {
      projectId: DEMO,
      doc: p => p,
      getAll: async (...refs) => refs.map(r => (r === 'projectionRecoveryControl/current'
        ? { exists: true, data: () => ctrl, updateTime: { seconds: 1, nanoseconds: 0 } }
        : { exists: false, id: r }))
    };
    const telemetry = {};
    await a.rejects(() => readAct({
      db: fakeDb,
      auth: { verifyIdToken: async () => ({ uid: 'UID_1', sub: 'UID_1', aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: Math.floor(Date.now() / 1000), exp: Math.floor(Date.now() / 1000) + 3600, auth_time: Math.floor(Date.now() / 1000) }) },
      appCheck: { verifyToken: async () => { throw Error('appcheck_fail'); } },
      token: 'tok',
      appCheckToken: 'bad',
      origin: ORIGIN,
      body: { action: 'actRead', request: { route: '/act/context', params: {} } },
      telemetry
    }), /APP_CHECK_INVALID/);
    a.ok(Number.isFinite(telemetry.appCheckMs) && telemetry.appCheckMs >= 0);

    // 3) Concurrent HTTP calls keep isolated metrics & never leak dependencyCount on unvalidated preparation failure
    const logsA = [];
    const logsB = [];
    const mkRes = () => ({ headers: {}, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } });
    await Promise.all([
      handler({
        runtime: async () => ({}),
        execute: async ({ telemetry: t }) => {
          Object.assign(t, { reads: 11, queryAttempts: 2, queryCalls: 2, queryFailures: 0, dependencyCount: 7 });
          return { request: { commandType: 'ACT.CALENDAR_RESERVE', target: { expected: new Array(7).fill({}) } }, metrics: { reads: 11 } };
        },
        actions: ['flowPortalPrepare'],
        log: s => logsA.push(JSON.parse(s))
      })({
        method: 'POST',
        headers: { origin: ORIGIN, authorization: 'Bearer T1', 'content-type': 'application/json' },
        body: { action: 'flowPortalPrepare', request: { route: '/v2/apresentacoes/agenda', commandType: 'ACT.CALENDAR_RESERVE', operationId: 'a'.repeat(32) } }
      }, mkRes()),
      handler({
        runtime: async () => ({}),
        execute: async ({ telemetry: t }) => {
          Object.assign(t, { reads: 3, queryAttempts: 1, queryCalls: 0, queryFailures: 1 });
          throw Object.assign(Error('prep_fail'), { code: 'COMMAND_PAYLOAD_INVALID' });
        },
        actions: ['flowPortalPrepare'],
        log: s => logsB.push(JSON.parse(s))
      })({
        method: 'POST',
        headers: { origin: ORIGIN, authorization: 'Bearer T2', 'content-type': 'application/json' },
        body: { action: 'flowPortalPrepare', request: { route: '/v2/apresentacoes/agenda', commandType: 'ACT.CALENDAR_RESERVE', operationId: 'b'.repeat(32) } }
      }, mkRes())
    ]);
    a.equal(logsA[0].metrics.dependencyCount, 7);
    a.equal(logsA[0].metrics.queryFailures, 0);
    a.equal(logsB[0].metrics.dependencyCount, undefined);
    a.equal(logsB[0].metrics.queryFailures, 1);
  });
});

test('R0-01/R0-02/R0-08 remediation: server-provenance telemetry, async rejecting logger isolation, real executor preliminary timing, and catalog/reconciler verification', async () => {
  await withTargetEnv('EMULATOR', async () => {
    const { handler, ORIGIN } = require('../src/http.cjs');
    const { execute } = require('../src/executor.cjs');
    const { executeMember } = require('../src/member-executor.cjs');
    const { download } = require('../src/workspace-download.cjs');
    const { ACT_COMMAND_TYPES, MEMBER_COMMAND_TYPES, COMMAND_TYPES, ALL_PORTAL_ROUTES } = require('../src/canonical-catalogs.cjs');
    const { DEMO, PROJECT } = require('../src/environment.cjs');
    const { validatePlannedWrites } = require('../scripts/reconcile-dev-homologation-authz.cjs');

    const mkRes = () => ({ headers: {}, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } });

    // 1) Client canonical-looking route/commandType/operationId on unauthenticated error NEVER enters log as trusted
    {
      const logs = [];
      const res = mkRes();
      await handler({
        runtime: async () => ({}),
        execute: async ({ telemetry }) => {
          telemetry.authCalls = 1;
          telemetry.authMs = 4;
          throw Object.assign(Error('auth_required'), { code: 'AUTH_BINDING_INVALID' });
        },
        actions: ['actRead'],
        log: s => logs.push(JSON.parse(s))
      })({
        method: 'POST',
        headers: { origin: ORIGIN, authorization: 'Bearer INVALID_TOKEN', 'content-type': 'application/json' },
        body: {
          action: 'actRead',
          request: {
            route: '/act/context',
            commandType: 'ACT.ACTIVITY_SAVE',
            operationId: 'a'.repeat(32)
          }
        }
      }, res);
      a.equal(res.statusCode, 401);
      a.equal(logs[0].route, undefined);
      a.equal(logs[0].commandType, undefined);
      a.equal(logs[0].operationId, null);
      a.equal(logs[0].metrics.authCalls, 1);
      a.equal(logs[0].metrics.reads, undefined);
    }

    // 2) memberStatus with invalid token + unrelated route omits route & commandType and emits operationId: null
    {
      const logs = [];
      const res = mkRes();
      await handler({
        runtime: async () => ({}),
        execute: async ({ telemetry }) => {
          telemetry.authCalls = 1;
          telemetry.authMs = 2;
          throw Object.assign(Error('auth_invalid'), { code: 'AUTH_BINDING_INVALID' });
        },
        actions: ['memberStatus'],
        log: s => logs.push(JSON.parse(s))
      })({
        method: 'POST',
        headers: { origin: ORIGIN, authorization: 'Bearer BAD_TOKEN', 'content-type': 'application/json' },
        body: {
          action: 'memberStatus',
          request: { route: '/act/context', operationId: 'b'.repeat(32), commandType: 'members.voluntary.submit', digest: 'c'.repeat(64) }
        }
      }, res);
      a.equal(res.statusCode, 401);
      a.equal(logs[0].route, undefined);
      a.equal(logs[0].commandType, undefined);
      a.equal(logs[0].operationId, null);
    }

    // 3) Cross-action mismatch: flowPortalPrepare + client member commandType fails closed and never emits ACT or Member command label
    {
      const logs = [];
      const res = mkRes();
      await handler({
        runtime: async () => ({}),
        execute: async () => { throw Object.assign(Error('bad_cmd'), { code: 'COMMAND_TYPE_INVALID' }); },
        actions: ['flowPortalPrepare'],
        log: s => logs.push(JSON.parse(s))
      })({
        method: 'POST',
        headers: { origin: ORIGIN, authorization: 'Bearer T', 'content-type': 'application/json' },
        body: {
          action: 'flowPortalPrepare',
          request: { route: '/v2/apresentacoes/agenda', commandType: 'members.voluntary.submit' }
        }
      }, res);
      a.equal(res.statusCode, 403);
      a.equal(logs[0].route, undefined);
      a.equal(logs[0].commandType, undefined);
    }

    // 4) Async Promise-rejecting logger sink cannot reject handler response or cause unhandledRejection
    {
      const unhandled = [];
      const onUnhandled = err => unhandled.push(err);
      process.on('unhandledRejection', onUnhandled);
      try {
        const resOk = mkRes();
        await handler({
          runtime: async () => ({}),
          execute: async ({ telemetry }) => {
            telemetry.operationId = 'e'.repeat(32);
            return {
              key: { operationId: 'e'.repeat(32), commandType: 'ACT.ACTIVITY_SAVE', digest: 'd'.repeat(64) },
              result: { state: 'COMPLETED', receiptId: 'REC_ASYNC' },
              metrics: { reads: 2, writes: 1 }
            };
          },
          actions: ['execute'],
          log: () => Promise.reject(Error('ASYNC_LOGGER_DOWN'))
        })({
          method: 'POST',
          headers: { origin: ORIGIN, authorization: 'Bearer OK', 'content-type': 'application/json' },
          body: { action: 'execute', request: { operationId: 'e'.repeat(32), commandType: 'ACT.ACTIVITY_SAVE' } }
        }, resOk);
        a.equal(resOk.body.result.state, 'COMPLETED');

        const resErr = mkRes();
        await handler({
          runtime: async () => ({}),
          execute: async () => { throw Object.assign(Error('conflict'), { code: 'REVISION_CONFLICT' }); },
          actions: ['execute'],
          log: () => Promise.reject(Error('ASYNC_LOGGER_DOWN_ERR'))
        })({
          method: 'POST',
          headers: { origin: ORIGIN, authorization: 'Bearer OK', 'content-type': 'application/json' },
          body: { action: 'execute', request: { operationId: 'e'.repeat(32), commandType: 'ACT.ACTIVITY_SAVE' } }
        }, resErr);
        a.equal(resErr.statusCode, 409);
        await new Promise(r => setImmediate(r));
        a.equal(unhandled.length, 0);
      } finally {
        process.off('unhandledRejection', onUnhandled);
      }
    }

    // 5) Real executor.cjs captures preliminary auth + preliminary owner read timing without fabricating zeros
    {
      const prevExpanded = process.env.GEAPA_ACTIVITY_COMMANDS_ENABLED;
      const prevFlows = process.env.GEAPA_ACT_FLOWS_ENABLED;
      process.env.GEAPA_ACTIVITY_COMMANDS_ENABLED = 'true';
      process.env.GEAPA_ACT_FLOWS_ENABLED = 'true';
      try {
        const telemetryAuthFail = {};
        await a.rejects(() => execute({
          db: { projectId: DEMO, doc: p => p, get: async () => ({ exists: false }) },
          auth: { verifyIdToken: async () => { throw Object.assign(Error('bad_token'), { code: 'auth/invalid-id-token' }); } },
          appCheck: { verifyToken: async () => ({}) },
          token: 'bad',
          appCheckToken: 'app',
          origin: ORIGIN,
          body: { action: 'execute', request: { commandType: 'ACT.ACTIVITY_SAVE', operationId: 'a'.repeat(32), target: { expected: [] }, payload: { activityRef: { id: 'ACT_OTHER' } }, evidenceRefs: [], decisionRef: null } },
          telemetry: telemetryAuthFail
        }), /AUTH_BINDING_INVALID/);
        a.equal(telemetryAuthFail.authCalls, 1);
        a.ok(telemetryAuthFail.authMs >= 0);
        a.equal(telemetryAuthFail.reads, undefined);
        a.equal(telemetryAuthFail.commandType, undefined);

        const telemetryPrelimOwner = {};
        const opId = 'c'.repeat(32);
        await a.rejects(() => execute({
          db: {
            projectId: DEMO,
            doc: p => ({ path: p, get: async () => ({ exists: p.endsWith(opId), data: () => ({ ownerUid: 'UID_OWNER_1', activityId: 'ACT_X' }) }) })
          },
          auth: { verifyIdToken: async () => ({ uid: 'UID_OTHER_2', sub: 'UID_OTHER_2', aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: Math.floor(Date.now() / 1000), exp: Math.floor(Date.now() / 1000) + 3600, auth_time: Math.floor(Date.now() / 1000) }) },
          appCheck: { verifyToken: async () => ({}) },
          token: 'tok2',
          appCheckToken: 'app',
          origin: ORIGIN,
          body: { action: 'status', request: { operationId: opId, commandType: 'ACT.ACTIVITY_SAVE', digest: 'd'.repeat(64) } },
          telemetry: telemetryPrelimOwner
        }), /ACCESS_REVOKED/);
        a.equal(telemetryPrelimOwner.authCalls, 1);
        a.equal(telemetryPrelimOwner.reads, 1);
        a.equal(telemetryPrelimOwner.sdkCalls, 1);
        a.ok(telemetryPrelimOwner.firestoreMs >= 0);
        a.equal(telemetryPrelimOwner.operationId, undefined);
        a.equal(telemetryPrelimOwner.commandType, undefined);
      } finally {
        process.env.GEAPA_ACTIVITY_COMMANDS_ENABLED = prevExpanded;
        process.env.GEAPA_ACT_FLOWS_ENABLED = prevFlows;
      }
    }

    // 6) Real member-executor.cjs early auth failure captures authCalls: 1 and authMs without fabricated zero reads
    {
      const telemetryMemberFail = {};
      await a.rejects(() => executeMember({
        db: { projectId: DEMO, doc: p => p },
        auth: { verifyIdToken: async () => { throw Object.assign(Error('bad_member_token'), { code: 'auth/invalid-id-token' }); } },
        appCheck: { verifyToken: async () => ({}) },
        token: 'bad',
        appCheckToken: 'app',
        origin: ORIGIN,
        body: { action: 'memberStatus', request: { operationId: 'a'.repeat(32), commandType: 'members.voluntary.submit', digest: 'b'.repeat(64) } },
        telemetry: telemetryMemberFail
      }), /AUTH_BINDING_INVALID/);
      a.equal(telemetryMemberFail.authCalls, 1);
      a.ok(telemetryMemberFail.authMs >= 0);
      a.equal(telemetryMemberFail.reads, undefined);
      a.equal(telemetryMemberFail.commandType, undefined);
    }

    // 7) Real workspace-download.cjs telemetry before plan resolution emits no route or providerMs
    {
      const prevWs = process.env.GEAPA_ACT_WORKSPACE_ENABLED;
      process.env.GEAPA_ACT_WORKSPACE_ENABLED = 'true';
      try {
        const telemetryWs = {};
        const ctrl = {
          schemaVersion: 'activity-projection-recovery-v1',
          projectId: PROJECT,
          namespace: '',
          enabled: true,
          revision: 1,
          startsAt: Date.now() - 1000,
          expiresAt: Date.now() + 60000,
          readModelCommands: [],
          policyIds: ['SYN_POLICY'],
          browserEnabled: true,
          appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
          specializedReaders: { enabled: true, actorUids: ['UID_1'], routes: ['/v2/apresentacoes/material/arquivo'] }
        };
        await a.rejects(() => download({
          db: { projectId: DEMO, doc: p => p, getAll: async (...refs) => refs.map(r => (r === 'projectionRecoveryControl/current' ? { exists: true, data: () => ctrl, updateTime: { seconds: 1, nanoseconds: 0 } } : { exists: false, id: r })) },
          auth: { verifyIdToken: async () => ({ uid: 'UID_1', sub: 'UID_1', aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: Math.floor(Date.now() / 1000), exp: Math.floor(Date.now() / 1000) + 3600, auth_time: Math.floor(Date.now() / 1000) }) },
          appCheck: { verifyToken: async () => { throw Error('appcheck_fail'); } },
          token: 'tok',
          appCheckToken: 'bad',
          origin: ORIGIN,
          body: { action: 'workspaceDownload', request: { route: '/v2/apresentacoes/material/arquivo', params: {} } },
          telemetry: telemetryWs
        }), /APP_CHECK_INVALID/);
        a.equal(telemetryWs.route, undefined);
        a.equal(telemetryWs.providerMs, undefined);
        a.equal(telemetryWs.authCalls, 1);
        a.ok(telemetryWs.appCheckMs >= 0);
        a.ok(telemetryWs.controlReads >= 1);
        a.ok(telemetryWs.controlSdkCalls >= 1);
        a.equal(telemetryWs.reads, undefined);
      } finally {
        process.env.GEAPA_ACT_WORKSPACE_ENABLED = prevWs;
      }
    }

    // 8) Exact catalog sizes (89 ACT + 10 Member = 99 commands; 129 total portal routes) & reconciler.validatePlannedWrites 32/33/64/65
    a.equal(ACT_COMMAND_TYPES.size, 89);
    a.equal(MEMBER_COMMAND_TYPES.size, 10);
    a.equal(COMMAND_TYPES.size, 99);
    a.equal(ALL_PORTAL_ROUTES.size, 129);

    const now = Date.now();
    const mkRecoveryWrite = n => ({
      'projectionRecoveryControl/current': {
        schemaVersion: 'activity-projection-recovery-v1',
        projectId: 'geapa-convergencia-dev',
        namespace: '',
        enabled: true,
        revision: 1,
        startsAt: now - 1000,
        expiresAt: now + 60000,
        readModelCommands: [],
        policyIds: Array.from({ length: n }, (_, i) => `POL_${i}`),
        actorUids: ['UID_1'],
        specializedReaders: { enabled: true, actorUids: ['UID_1'], routes: ['/act/context'] },
        browserEnabled: true,
        appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
      }
    });
    for (const okCount of [32, 33, 64]) {
      validatePlannedWrites(mkRecoveryWrite(okCount), now);
    }
    a.throws(() => validatePlannedWrites(mkRecoveryWrite(65), now), /policyIds out of bounds/);
  });
});
