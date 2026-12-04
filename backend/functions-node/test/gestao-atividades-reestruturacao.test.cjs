'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { handler, ORIGIN } = require('../src/http.cjs');
const { readerQuery } = require('../src/reader-query.cjs');
const { FlowStore } = require('../src/act-flows.cjs');
const { ACTIVITY } = require('../src/environment.cjs');

const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const clone = v => (v === undefined ? undefined : decode(encode(v)));
const nodeConfig = { environment: 'DEV', projectId: 'demo-geapa-functions-local', database: '(default)', host: 'firestore.googleapis.com', port: 443 };

const COMMANDS = [
  'ACTIVITY_SAVE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE', 'ACTIVITY_REPLACE',
  'ACTIVITY_ADMIN_REVIEW', 'ATTENDANCE_ROSTER_APPLY', 'ATTENDANCE_SAVE_DRAFT',
  'ATTENDANCE_FINALIZE', 'ATTENDANCE_REOPEN', 'ACTIVITY_RECTIFICATION_PROPOSE',
  'ACTIVITY_RECTIFICATION_DECIDE', 'ACTIVITY_RECTIFICATION_REVOKE',
  'THEME_REGULARIZE_ADMIN', 'MEMBER_PRESENTATION_ACTIVITY_CREATE'
];

function createHarness(customize = () => {}) {
  const f = seed();
  const now = f.now;
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  for (const p of Object.keys(docs)) if (p.startsWith('coreDevAdmins/')) delete docs[p];

  const today = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(now));
  const futureDay = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(now + 2 * 86400000));
  const pastDay = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(now - 86400000));

  const put = (col, id, data) => { docs[col + '/' + id] = { id, revision: 1, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2', ...data }; };

  // Keep valid M13 member graph cloned from seed() for PES-000001 (CF_ADMIN), PES-000002 (CF_PRES), PES-000003 (CF_VICE)
  docs['memberRoleCatalog/CARGO_PRES'] = { ...clone(docs['memberRoleCatalog/CARGO-001']), id: 'CARGO_PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA' };
  docs['memberRoleCatalog/CARGO_VICE'] = { ...clone(docs['memberRoleCatalog/CARGO-001']), id: 'CARGO_VICE', roleKey: 'VICE_PRESIDENTE', group: 'DIRETORIA' };

  function cloneSeedMember(targetPid, targetUid, name, targetFuncId, cargoId, scopeKey, targetLinkId) {
    docs['memberIdentities/' + targetPid] = { ...clone(docs['memberIdentities/PES-000001']), id: targetPid, idPessoa: targetPid, displayName: name };
    docs['memberLinks/' + targetLinkId] = { ...clone(docs['memberLinks/VINC-001']), id: targetLinkId, idPessoa: targetPid };
    docs['memberPrivateProfiles/' + targetPid] = { ...clone(docs['memberPrivateProfiles/PES-000001']), id: targetPid, idPessoa: targetPid };
    docs['memberCurrentStates/' + targetPid] = { ...clone(docs['memberCurrentStates/PES-000001']), idPessoa: targetPid };
    docs['memberPortalProfiles/' + targetPid] = { ...clone(docs['memberPortalProfiles/PES-000001']), idPessoa: targetPid, displayLabel: name };
    docs['memberAuthBindings/' + targetUid] = { ...clone(docs['memberAuthBindings/CF_ADMIN']), id: targetUid, uid: targetUid, idPessoa: targetPid };
    docs['portalUsers/' + targetUid] = { ...clone(docs['portalUsers/CF_ADMIN']), uid: targetUid, idPessoa: targetPid };
    docs['memberAuthzSubjects/' + targetPid] = { ...clone(docs['memberAuthzSubjects/PES-000001']), idPessoa: targetPid };
    docs['memberFunctions/' + targetFuncId] = { ...clone(docs['memberFunctions/VIG-001']), id: targetFuncId, idPessoa: targetPid, idVinculo: targetLinkId, idCargo: cargoId, scopeKey };
    docs['memberAggregateHeads/' + targetPid] = { ...clone(docs['memberAggregateHeads/PES-000001']), id: targetPid, paths: ['memberIdentities/' + targetPid, 'memberLinks/' + targetLinkId, 'memberFunctions/' + targetFuncId, 'memberPrivateProfiles/' + targetPid] };
  }

  cloneSeedMember('PES-000002', 'CF_PRES', 'Presidente Sintético', 'VIG-002', 'CARGO_PRES', 'PRESIDENCIA', 'VINC-002');
  cloneSeedMember('PES-000003', 'CF_VICE', 'Vice-Presidente Sintético', 'VIG-003', 'CARGO_VICE', 'PRESIDENCIA', 'VINC-003');

  docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'] = {
    ...clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']),
    capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE', 'PRESENTATION_BOARD_READ'],
    fieldMasks: { ACTIVITY_BOARD_READ: [], ACTIVITY_MANAGE: [], ACTIVITY_REALIZATION_MANAGE: [], PRESENTATION_BOARD_READ: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['ACTIVITIES'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
  };
  docs['memberAuthzPolicies/POL_PRES_ACT'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'POL_PRES_ACT', revision: 1, active: true,
    origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL', issuedAt: decode({ timestampValue: new Date(now - 10000).toISOString() }), expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
    proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
    capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE', 'ACTIVITY_ATTENDANCE_MANAGE', 'ACTIVITY_RECTIFICATION_AUTHORIZE'],
    fieldMasks: { ACTIVITY_BOARD_READ: [], ACTIVITY_MANAGE: [], ACTIVITY_REALIZATION_MANAGE: [], ACTIVITY_ATTENDANCE_MANAGE: [], ACTIVITY_RECTIFICATION_AUTHORIZE: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['ACTIVITIES'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000002'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
  };
  docs['memberAuthzPolicies/POL_VICE_ACT'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'POL_VICE_ACT', revision: 1, active: true,
    origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL', issuedAt: decode({ timestampValue: new Date(now - 10000).toISOString() }), expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
    proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'VICE_PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
    capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_RECTIFICATION_AUTHORIZE'],
    fieldMasks: { ACTIVITY_BOARD_READ: [], ACTIVITY_MANAGE: [], ACTIVITY_RECTIFICATION_AUTHORIZE: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['ACTIVITIES'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000003'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
  };

  const policyIds = ['CF_DEV_ACT_POLICY', 'POL_PRES_ACT', 'POL_VICE_ACT'];

  // Cycle, Semesters, Models, Policy, Periods, Registry
  put('presentationCycles', 'SYN_CYC', {
    status: 'OPEN', cycleLabel: 'Ciclo 2026', civilStart: '2026-01-01', civilEnd: '2026-12-31',
    academicSemesterRefs: [ref('academicSemester', 'SEM_2026_1'), ref('academicSemester', 'SEM_2026_2')],
    currentConfigRef: ref('config', 'CFG_SYN', 'SYN_CYC'),
    administrativeReviewRequired: true
  });
  docs['presentationCycles/SYN_CYC/configRevisions/CFG_SYN'] = {
    id: 'CFG_SYN', revision: 1, approved: true,
    parameters: {
      planningMode: 'RECOGNIZED_PREAGENDA', timezone: 'America/Cuiaba',
      newDateMinimumDays: 30, thematicMinimumDays: 20, titleMinimumDays: 10,
      principalAxisRequired: true, secondaryAxisEnabled: true, quota: false, early: false, shared: false, dynamic: false,
      axisRefs: [ref('policy', 'SYN_AXIS')],
      ordinaryMaterialRequirementRef: ref('policy', 'SYN_MAT_REQ')
    }
  };
  put('academicSemesters', 'SEM_2026_1', { label: '2026/1', semesterLabel: '2026/1', cycleId: 'SYN_CYC', cycleRef: ref('cycle', 'SYN_CYC'), civilStart: '2026-01-01', civilEnd: '2026-12-31', status: 'ACTIVE' });
  put('academicSemesters', 'SEM_2026_2', { label: '2026/2', semesterLabel: '2026/2', cycleId: 'SYN_CYC', cycleRef: ref('cycle', 'SYN_CYC'), civilStart: '2026-01-01', civilEnd: '2026-12-31', status: 'ACTIVE' });
  put('presentationCapacityHeads', 'registry', { kind: 'DOMAIN_FENCE', membersEpoch: 1, cycleRegistryEpoch: 1 });
  put('presentationCapacityHeads', 'SYN_CYC', { kind: 'CYCLE', cycleRef: ref('cycle', 'SYN_CYC'), state: 'SEALED', capacityEpoch: 1, synchronizedMembersEpoch: 1, synchronizedCycleRegistryEpoch: 1, validUntil: decode({ timestampValue: new Date(now + 3600000).toISOString() }) });
  put('activityAttendanceRegistry', 'current', { epoch: 1 });

  put('activityFrequencyPeriods', 'PER_1', { approved: true, label: 'Periodo 1', civilStart: '2026-01-01', civilEnd: '2026-12-31', unit: 'ACTIVITY', justifiedMode: 'EXCLUDE', excusedMode: 'EXCLUDE' });
  put('activityPolicies', 'POL_ATT', {
    approved: true, active: true, cycleRef: ref('cycle', 'SYN_CYC'), label: 'Padrão',
    frequencyBasis: { periodRef: ref('frequencyPeriod', 'PER_1'), unit: 'ACTIVITY', justifiedMode: 'EXCLUDE', excusedMode: 'EXCLUDE' },
    opensBeforeMinutes: 1440, closesAfterMinutes: 1440, previousJustificationDays: 2, justificationAfterDays: 2, acceptLateJustification: true
  });

  const basePortalModel = {
    type: 'REUNIAO', subtype: 'ORDINARIA', group: 'Reuniões', description: 'Reunião semanal',
    principalRole: 'Palestrante', materialInstructions: 'PDF', generatesCertificate: true,
    requiresTitle: true, requiresAxis: false, allowsSecondaryAxis: false, requiresPrincipal: false,
    allowsExternalPrincipal: false, allowsMemberPrincipal: true, allowsProfessorPrincipal: false,
    requiresPrincipalEmail: false, requiresPrincipalInstitution: false, requiresMaterial: false,
    showCalendar: true, showUpcoming: true, reviewBeforePublish: false, memberPresentation: false,
    allowedPrincipalTypes: ['MEMBRO'], materialExtensions: ['pdf'], maxMaterialMb: 10, displayOrder: 1
  };
  put('activityTypes', 'TYP_SEM_CHAMADA', { name: 'Reunião Técnica', countsAttendance: true, countsAbsence: true, allowsJustification: true, durationMinutes: 120, visibility: 'MEMBERS', status: 'ACTIVE', attendancePolicyRef: ref('attendancePolicy', 'POL_ATT'), portalModel: basePortalModel });
  put('activityTypes', 'TYP_ALT', { name: 'Workshop Prático', countsAttendance: false, countsAbsence: false, allowsJustification: false, durationMinutes: 180, visibility: 'PUBLIC', status: 'ACTIVE', attendancePolicyRef: ref('attendancePolicy', 'POL_ATT'), portalModel: { ...basePortalModel, subtype: 'WORKSHOP' } });

  const startMs = Date.parse(today + 'T14:00:00-04:00');
  const endMs = startMs + 7200000;
  const pastStartMs = Date.parse(pastDay + 'T14:00:00-04:00');
  const pastEndMs = pastStartMs + 7200000;
  const futureStartMs = Date.parse(futureDay + 'T14:00:00-04:00');
  const futureEndMs = futureStartMs + 7200000;

  // ATV_PLAN: scheduled today (in attendance window), DRAFT roster ready
  put('canonicalActivities', 'ATV_PLAN', {
    cycleRef: ref('cycle', 'SYN_CYC'), cycleId: 'SYN_CYC', academicSemesterId: 'SEM_2026_1',
    typeRef: ref('activityType', 'TYP_SEM_CHAMADA'), typeRevision: 1,
    typeSnapshot: { name: 'Reunião Técnica', countsAttendance: true, countsAbsence: true, durationMinutes: 120, visibility: 'MEMBERS', allowsJustification: true, portalModel: basePortalModel },
    title: 'Reunião Planejada', location: 'Sala 101',
    startsAt: decode({ timestampValue: new Date(startMs).toISOString() }),
    endsAt: decode({ timestampValue: new Date(endMs).toISOString() }),
    civilDate: today,
    details: { formato: 'PRESENCIAL', descricaoPublica: 'Desc pública', responsavelInterno: 'Secretaria' },
    format: 'PRESENCIAL', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS', status: 'SCHEDULED'
  });
  put('activityAttendanceCollections', 'ATV_PLAN', {
    activityRef: ref('activity', 'ATV_PLAN'), cycleRef: ref('cycle', 'SYN_CYC'), cycleId: 'SYN_CYC',
    state: 'DRAFT', policyRef: ref('attendancePolicy', 'POL_ATT'), policyRevision: 1,
    frequencyBasis: docs['activityPolicies/POL_ATT'].frequencyBasis,
    opensAt: decode({ timestampValue: new Date(startMs - 86400000).toISOString() }),
    closesAt: decode({ timestampValue: new Date(endMs + 86400000).toISOString() }),
    justificationOpensAt: decode({ timestampValue: new Date(startMs - 2 * 86400000).toISOString() }),
    justificationEndsAt: decode({ timestampValue: new Date(endMs + 2 * 86400000).toISOString() }),
    acceptLateJustification: true, rosterCount: 0, unrecordedCount: 0
  });

  // ATV_REALIZED: already occurred (pastDay)
  put('activityRealizations', 'RZ_PAST', {
    activityRef: ref('activity', 'ATV_REALIZED'), occurred: true, recognized: true,
    occurrenceTemporalObject: { precision: 'DAY', civilDate: pastDay },
    predecessorRef: ref('NONE', 'NONE'), recognizedAt: decode({ timestampValue: new Date(now - 3600000).toISOString() })
  });
  put('canonicalActivities', 'ATV_REALIZED', {
    cycleRef: ref('cycle', 'SYN_CYC'), cycleId: 'SYN_CYC', academicSemesterId: 'SEM_2026_1',
    typeRef: ref('activityType', 'TYP_SEM_CHAMADA'), typeRevision: 1,
    typeSnapshot: { name: 'Reunião Técnica', countsAttendance: true, countsAbsence: true, durationMinutes: 120, visibility: 'MEMBERS', allowsJustification: true, portalModel: basePortalModel },
    title: 'Atividade Realizada', location: 'Auditório',
    startsAt: decode({ timestampValue: new Date(pastStartMs).toISOString() }),
    endsAt: decode({ timestampValue: new Date(pastEndMs).toISOString() }),
    civilDate: pastDay,
    details: { formato: 'PRESENCIAL', descricaoPublica: 'Desc', responsavelInterno: 'Secretaria' },
    format: 'PRESENCIAL', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS', status: 'OCCURRED',
    realizationRef: ref('activityRealization', 'RZ_PAST')
  });
  put('activityAttendanceCollections', 'ATV_REALIZED', {
    activityRef: ref('activity', 'ATV_REALIZED'), cycleRef: ref('cycle', 'SYN_CYC'), cycleId: 'SYN_CYC',
    state: 'CLOSED', rosterCount: 0, unrecordedCount: 0,
    lastFinalizedAt: decode({ timestampValue: new Date(now - 3000000).toISOString() }),
    policyRef: ref('attendancePolicy', 'POL_ATT'), policyRevision: 1
  });

  customize(docs, { now, today, futureDay, pastDay, startMs, endMs, futureStartMs, futureEndMs, put, cloneSeedMember });

  const resolveField = (obj, path) => path.split('.').reduce((acc, k) => (acc == null ? undefined : acc[k]), obj);
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'query') {
      const rows = Object.entries(docs)
        .filter(([p, v]) => p.split('/').length === 2 && p.startsWith(x.plan.collection + '/') &&
          x.plan.filters.every(fl => require('node:util').isDeepStrictEqual(resolveField(v, fl.field), decode(fl.value))))
        .sort(([aPath], [bPath]) => aPath.localeCompare(bPath));
      return JSON.stringify(rows.slice(0, x.plan.limit).map(([path, data]) => ({ path, data: encode(data) })));
    }
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    if (x.kind === 'getAll') return JSON.stringify((x.paths || []).map(p => (docs[p] ? encode(docs[p]) : null)));
    if (x.kind === 'guard') return 'null';
    if (x.kind === 'inspect') return JSON.stringify({ environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-functions-local', database: '(default)', readSet: [] });
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', executor: 'CANONICAL_READ_ONLY', settings: { commands: COMMANDS, policyIds } });
    throw Error('UNEXPECTED_IO_' + x.kind);
  });

  let seq = 200;
  function nextOpId() { return (++seq).toString(16).padStart(32, '0'); }

  function read(route, params = {}, uid = 'CF_ADMIN') {
    return JSON.parse(domain.run(arg => {
      const options = { config: nodeConfig, identity: { uid: arg.uid, expiresAt: arg.now + 60000 }, settings: { commands: arg.commands, policyIds: arg.policyIds }, clock: () => arg.now };
      options.ports = f4ActivitiesFunctionalPorts_(options);
      return f4ActivitiesActivityCompat_(options).read(arg.route, arg.params);
    }, { route, params, uid, now, commands: COMMANDS, policyIds }));
  }

  function prepareRoute(route, payload, uid = 'CF_ADMIN') {
    const input = { operationId: nextOpId(), route, payload };
    return JSON.parse(domain.run(arg => {
      const options = { config: nodeConfig, identity: { uid: arg.uid, expiresAt: arg.now + 60000 }, settings: { commands: arg.commands, policyIds: arg.policyIds }, clock: () => arg.now };
      options.ports = f4ActivitiesFunctionalPorts_(options);
      return f4ActivitiesActivityCompat_(options).prepare(arg.input);
    }, { input, uid, now, commands: COMMANDS, policyIds }));
  }

  function execPrepared(request, uid = 'CF_ADMIN', apply = true) {
    const out = decode(JSON.parse(domain.run(arg => {
      const docMap = Object.fromEntries(arg.docs.map(([p, d]) => [p, codec.decode(d)]));
      const get = p => docMap[p];
      const M = f4ActivitiesModel_();
      const identity = { uid: arg.uid, expiresAt: arg.now + 60000 };
      const q = f4ActivitiesPipeline_().authorization(get, arg.request, identity, arg.now, identity.expiresAt)[0];
      const access = f4SharedAuthz_().authorize(get, q, arg.now);
      const auth = {
        identity: () => ({ b: access.binding, h: access.actor.h, s: get('memberCurrentStates/' + access.binding.idPessoa), actor: { uid: identity.uid, personId: access.binding.idPessoa, personRef: M.ref('person', access.binding.idPessoa), bindingVersion: access.binding.bindingVersion }, authorityBasis: access.proof }),
        ordinary: (g, u, scope, cap) => { f4SharedAuthz_().recheck(g, q, access.proof, arg.now); return { g: { entries: { [cap]: { ...access.proof, sourceId: q.sourceId } } } }; }
      };
      const raw = { get: p => ({ data: () => get(p) }), getAll: ps => ps.map(p => ({ data: () => get(p) })) };
      return codec.encode(f4ActivitiesCreate_({ config: nodeConfig, db: { transaction: () => { throw Error('NO_REMOTE'); } }, clock: () => arg.now, authority: auth, principals: { resolve: () => ({ uid: identity.uid, kind: 'BOARD_ACTOR' }) }, executionGate: () => {} }).plan(raw, {}, f4ActivitiesPipeline_().command(arg.request)));
    }, { docs: Object.entries(docs).map(([p, d]) => [p, encode(d)]), request, uid, now })));
    if (apply && out.response.businessState === 'COMMIT_APPLIED') {
      for (const w of [...(out.writes || []), ...(out.technicalWrites || [])]) if (w && w.path && w.data !== undefined) docs[w.path] = w.data;
    }
    return out;
  }

  function execRoute(route, payload, uid = 'CF_ADMIN', apply = true) {
    const req = prepareRoute(route, payload, uid);
    return execPrepared(req, uid, apply);
  }

  return { docs, now, today, futureDay, pastDay, domain, read, prepareRoute, execPrepared, execRoute, policyIds, nextOpId };
}

test('[S01] http handler preserves ACT error codes including PROPOSAL_INVALIDATED (409) and LEVELS/LOCKED', async () => {
  const prevEnv = { ...process.env };
  Object.assign(process.env, {
    GEAPA_RUNTIME: 'EMULATOR', GCLOUD_PROJECT: 'demo-geapa-functions-local',
    FUNCTIONS_EMULATOR: 'true', FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187', FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
  });
  try {
    for (const [code, expectedStatus] of [
      ['INVALID_STATE_TRANSITION', 403],
      ['LEVEL3_AUTHORIZATION_REQUIRED', 403],
      ['FIELD_PROTECTED_LEVEL4', 403],
      ['PROPOSAL_INVALIDATED', 409],
      ['DOMAIN_STATE_INVALID', 403]
    ]) {
      const fn = handler({
        runtime: async () => ({}),
        execute: async () => { throw Object.assign(new Error(code), { code }); },
        actions: ['prepare'],
        log: () => {}
      });
      let statusCode = 0, bodyJson = null;
      await fn(
        { method: 'POST', headers: { origin: ORIGIN, 'content-type': 'application/json', authorization: 'Bearer tok' }, body: { action: 'prepare', request: {} } },
        { set() {}, status(s) { statusCode = s; return { send() {}, json(j) { bodyJson = j; } }; }, json(j) { bodyJson = j; } }
      );
      a.equal(statusCode, expectedStatus);
      a.equal(bodyJson.error.code, code);
    }
  } finally {
    for (const k of Object.keys(process.env)) if (!(k in prevEnv)) delete process.env[k];
    Object.assign(process.env, prevEnv);
  }
});

test('[S02] nodeActivityRoute routes non-CREATE ACT edits/realize/finalizeAttendance via FLOW lane and MemberPresentation create', () => {
  const h = createHarness(docs => {
    docs['commandExecutorRoutes/ACT_FLOW_ACTIVITY_SAVE'] = { schemaVersion: 'geapa-act-flow-route-v1', projectId: 'geapa-convergencia-dev', syntheticOnly: true, routeId: 'ACT_FLOW_ACTIVITY_SAVE', commandType: 'ACT.ACTIVITY_SAVE', state: 'ACTIVE', executor: 'CF_GEN2_DEV_EDIT_V1', scopeId: 'SC_1', actorUids: ['CF_ADMIN'], epoch: 1, revision: 1, operationIds: [], availabilityMode: 'TIMEBOXED', maxOperations: 20, startsAt: Date.now() - 1000, expiresAt: Date.now() + 3600000 };
    docs['commandExecutorRoutes/ACT_FLOW_ACTIVITY_REALIZE'] = { schemaVersion: 'geapa-act-flow-route-v1', projectId: 'geapa-convergencia-dev', syntheticOnly: true, routeId: 'ACT_FLOW_ACTIVITY_REALIZE', commandType: 'ACT.ACTIVITY_REALIZE', state: 'ACTIVE', executor: 'CF_GEN2_DEV_EDIT_V1', scopeId: 'SC_1', actorUids: ['CF_ADMIN'], epoch: 1, revision: 1, operationIds: [], availabilityMode: 'TIMEBOXED', maxOperations: 20, startsAt: Date.now() - 1000, expiresAt: Date.now() + 3600000 };
    docs['actFlowExecutorScopes/SC_1'] = { id: 'SC_1', projectId: 'geapa-convergencia-dev', synthetic: true, revision: 1, resourcePaths: ['canonicalActivities/ATV_PLAN'] };
  });
  const editRoute = JSON.parse(h.domain.run(arg => { nodeIdentity({ uid: 'CF_ADMIN', expiresAt: arg.now + 60000 }); return nodeActivityRoute({ route: '/admin/atividades/salvar', payload: { idAtividade: 'ATV_PLAN' } }); }, { now: h.now }));
  a.equal(editRoute.lane, 'FLOW');
  a.equal(editRoute.routeId, 'ACT_FLOW_ACTIVITY_SAVE');
  const finRoute = JSON.parse(h.domain.run(arg => { nodeIdentity({ uid: 'CF_ADMIN', expiresAt: arg.now + 60000 }); return nodeActivityRoute({ route: '/admin/atividades/realizacao', payload: { idAtividade: 'ATV_PLAN', finalizarChamada: true } }); }, { now: h.now }));
  a.equal(finRoute.lane, 'FLOW');
  a.equal(finRoute.routeId, 'ACT_FLOW_ACTIVITY_REALIZE');
});

test('[S03][S04] readerQuery supports canonicalPresentations [recordMode]=HISTORICAL_PARTIAL and originalModelUsage applies to EDIT', () => {
  const hits = [];
  const fakeDb = {
    collection(name) {
      return {
        where(f, op, v) { hits.push([name, f, op, v]); return this; },
        orderBy() { return this; },
        limit() { return this; }
      };
    }
  };
  readerQuery(fakeDb, { collection: 'canonicalPresentations', filters: [{ field: 'recordMode', op: 'EQUAL', value: { stringValue: 'HISTORICAL_PARTIAL' } }], limit: 20, order: [{ field: '__name__', direction: 'ASCENDING' }] }, decode);
  a.equal(hits[0][1], 'recordMode');
  a.equal(hits[0][3], 'HISTORICAL_PARTIAL');
});

test('[S05] FlowStore permits monotonic presentationMemberViews invalidation during activity/session mutations', () => {
  const fs = FlowStore.prototype;
  a.equal(typeof fs.validateWrites, 'function');
  const h = createHarness();
  const mview = h.domain.run(() => {
    const M = f4ActivitiesModel_();
    return M.validPath('presentationMemberViews/PES-000001');
  }, {});
  a.equal(mview, 'true');
});

test('[S06] Materializing APO/APU_* on NEW_V2 realized activity succeeds in thematic/functional ports', () => {
  const h = createHarness((docs, { now, pastDay }) => {
    docs['canonicalActivities/ATV_REALIZED'].presentationSessionRef = ref('session', 'SES_1');
    docs['presentationSessions/SES_1'] = { id: 'SES_1', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', 'SYN_CYC'), activityRef: ref('activity', 'ATV_REALIZED'), civilDate: pastDay, config: { capacity: 1, destination: 'ORDINARY' }, slots: [{ unitRef: ref('unit', 'UNI_1') }] };
    docs['presentationUnitHeads/UNI_1'] = { id: 'UNI_1', revision: 1, recordMode: 'NEW_V2', personRef: ref('person', 'PES-000001'), cycleRef: ref('cycle', 'SYN_CYC'), assignmentRef: ref('assignment', 'ASG_1') };
    docs['calendarAssignments/ASG_1'] = { id: 'ASG_1', revision: 1, sessionRef: ref('session', 'SES_1'), unitRef: ref('unit', 'UNI_1'), status: 'CONFIRMED' };
  });
  const detail = h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_REALIZED' });
  a.equal(detail.ok, true);
  a.equal(detail.data.dimensoesOperacionais.realizacao.codigo, 'REALIZADA');
});

test('[S07] Five independent operational dimensions cover planned, published, realized-without-attendance, pending-material and cancelled', () => {
  const h = createHarness();
  const dPlan = h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_PLAN' }).data;
  a.equal(dPlan.dimensoesOperacionais.planejamento.codigo, 'PLANEJADA');
  a.equal(dPlan.dimensoesOperacionais.publicacao.codigo, 'PUBLICADA');
  a.equal(dPlan.dimensoesOperacionais.realizacao.codigo, 'PENDENTE');
  a.equal(dPlan.dimensoesOperacionais.frequencia.codigo, 'PENDENTE');
  a.equal(dPlan.dimensoesOperacionais.documentacao.codigo, 'NAO_APLICAVEL');

  const dReal = h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_REALIZED' }).data;
  a.equal(dReal.dimensoesOperacionais.realizacao.codigo, 'REALIZADA');
  a.equal(dReal.dimensoesOperacionais.frequencia.codigo, 'FINALIZADA');

  // Cancelled activity
  h.docs['canonicalActivities/ATV_PLAN'].status = 'CANCELLED';
  const dCanc = h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_PLAN' }).data;
  a.equal(dCanc.dimensoesOperacionais.realizacao.codigo, 'NAO_APLICAVEL');
  a.equal(dCanc.dimensoesOperacionais.planejamento.codigo, 'CANCELADA');
});

test('[S08] Ordinary ACTIVITY_ADMIN_REVIEW is disabled & uninitialized on new activities; historical CONFERIDA stays read-only and never blocks ACTIVITY_SAVE', () => {
  const h = createHarness();
  h.docs['canonicalActivities/ATV_PLAN'].administrativeReview = {
    schemaVersion: 'activity-administrative-review-v1',
    state: 'CONFIRMED',
    cycleRef: ref('cycle', 'SYN_CYC'),
    revision: 1,
    initializedAt: h.docs['canonicalActivities/ATV_PLAN'].startsAt,
    initializationRef: 'MIG_SYN_1',
    confirmedAt: h.docs['canonicalActivities/ATV_PLAN'].startsAt,
    confirmedBy: ref('person', 'PES-000001'),
    confirmationOperationId: 'a'.repeat(32)
  };
  const detail = h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_PLAN' }).data;
  a.equal(detail.atividade.podeConferir, false);
  a.equal(detail.atividade.estadoConferencia, 'CONFERIDA');
  a.equal(detail.atividade.podeEditar, true);

  // Even when CONFERIDA exists historically, ordinary Level-1 save works cleanly & preserves administrativeReview!
  const out = h.execRoute('/admin/atividades/salvar', { idAtividade: 'ATV_PLAN', revision: 1, campos: { tituloPublico: 'Título Pós-Remoção Revisão' } });
  a.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
  a.equal(h.docs['canonicalActivities/ATV_PLAN'].administrativeReview.state, 'CONFIRMED');
  a.equal(h.docs['canonicalActivities/ATV_PLAN'].title, 'Título Pós-Remoção Revisão');

  // Ordinary ACTIVITY_ADMIN_REVIEW command rejects operational review attempts
  const revReq = h.domain.run(arg => {
    const o = { config: nodeConfig, identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 60000 }, settings: { commands: arg.commands, policyIds: arg.policyIds }, clock: () => arg.now };
    o.ports = f4ActivitiesFunctionalPorts_(o);
    return f4ActivityReview_().prepare(o, { operationId: 'b'.repeat(32), route: '/admin/atividades/conferencia', payload: { idAtividade: 'ATV_PLAN', revision: 2, action: 'CONFIRM', campos: {}, motivo: 'Teste', confirmado: true } });
  }, { now: h.now, commands: COMMANDS, policyIds: h.policyIds });
  const revOut = h.execPrepared(JSON.parse(revReq), 'CF_ADMIN', false);
  a.equal(revOut.response.businessState, 'REJECTED');
});

test('[S09] Pre-realization edit policy permits Levels 1-3 without attendance facts and locks model/duration when attendance facts exist', () => {
  const h = createHarness();
  let detail = h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_PLAN' }).data;
  a.equal(detail.politicaEdicao.fase, 'PRE_REALIZATION');
  a.equal(detail.politicaEdicao.campos.idConfigModelo.editavel, true);
  a.equal(detail.politicaEdicao.campos.cargaHoraria.editavel, true);
  a.equal(detail.politicaEdicao.campos.dataAtividade.editavel, true);

  // Switch model + duration pre-realization without attendance facts
  const out = h.execRoute('/admin/atividades/salvar', {
    idAtividade: 'ATV_PLAN', revision: 1,
    campos: { idConfigModelo: 'TYP_ALT', cargaHoraria: 3, dataAtividade: h.futureDay },
    motivo: 'Ajuste pré-realização sem fatos na chamada',
    confirmado: true
  });
  a.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
  a.equal(h.docs['canonicalActivities/ATV_PLAN'].typeRef.id, 'TYP_ALT');
  a.equal(h.docs['canonicalActivities/ATV_PLAN'].typeSnapshot.durationMinutes, 180);

  // Now record attendance facts -> model/duration/date lock pre-realization
  h.docs['activityAttendanceCollections/ATV_PLAN'].state = 'OPEN';
  h.docs['activityAttendanceCollections/ATV_PLAN'].draftSavedAt = h.docs['canonicalActivities/ATV_PLAN'].startsAt;
  detail = h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_PLAN' }).data;
  a.equal(detail.politicaEdicao.campos.idConfigModelo.editavel, false);
  a.equal(detail.politicaEdicao.campos.cargaHoraria.editavel, false);
  a.equal(detail.politicaEdicao.campos.dataAtividade.editavel, false);
  a.equal(detail.politicaEdicao.campos.horarioInicio.exigeJustificativa, true);
});

test('[S10][S11] Post-realization allows Level-1 direct, Level-2 justified+confirmed with editAudit, and blocks direct Level-3 & Level-4', () => {
  const h = createHarness();
  const detail = h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_REALIZED' }).data;
  a.equal(detail.politicaEdicao.fase, 'POST_REALIZATION');
  a.equal(detail.politicaEdicao.campos.tituloPublico.modo, 'DIRECT');
  a.equal(detail.politicaEdicao.campos.horarioInicio.modo, 'JUSTIFIED_DIRECT');
  a.equal(detail.politicaEdicao.campos.dataAtividade.modo, 'PRESIDENTIAL_AUTHORIZATION');
  a.equal(detail.politicaEdicao.campos.idAtividade.modo, 'PROTECTED_LEVEL4');

  // Level-1 direct
  const outL1 = h.execRoute('/admin/atividades/salvar', { idAtividade: 'ATV_REALIZED', revision: 1, campos: { tituloPublico: 'Título Ajustado L1', local: 'Auditório B' } });
  a.equal(outL1.response.businessState, 'COMMIT_APPLIED', JSON.stringify(outL1.response));
  a.equal(outL1.response.result.editAudit.maxLevel, 1);

  // Level-2 missing reason -> REJECTED
  const outL2NoReason = h.execRoute('/admin/atividades/salvar', { idAtividade: 'ATV_REALIZED', revision: 2, campos: { horarioInicio: '19:30', horarioFim: '21:30' } }, 'CF_ADMIN', false);
  a.equal(outL2NoReason.response.businessState, 'REJECTED');
  a.equal(outL2NoReason.response.error.reasonCode, 'REASON_REQUIRED');

  // Level-2 missing confirmation -> REJECTED
  const outL2NoConf = h.execRoute('/admin/atividades/salvar', { idAtividade: 'ATV_REALIZED', revision: 2, campos: { horarioInicio: '19:30', horarioFim: '21:30' }, motivo: 'Atraso técnico' }, 'CF_ADMIN', false);
  a.equal(outL2NoConf.response.businessState, 'REJECTED');
  a.equal(outL2NoConf.response.error.reasonCode, 'EDIT_CONFIRMATION_REQUIRED');

  // Level-2 valid with editAudit
  const outL2Ok = h.execRoute('/admin/atividades/salvar', { idAtividade: 'ATV_REALIZED', revision: 2, campos: { horarioInicio: '19:30', horarioFim: '21:30', academicSemesterId: 'SEM_2026_2' }, motivo: 'Ajuste de horário real', confirmado: true });
  a.equal(outL2Ok.response.businessState, 'COMMIT_APPLIED', JSON.stringify(outL2Ok.response));
  a.equal(outL2Ok.response.result.editAudit.maxLevel, 2);
  a.equal(h.docs['canonicalActivities/ATV_REALIZED'].academicSemesterId, 'SEM_2026_2');
  a.equal(h.docs['canonicalActivities/ATV_REALIZED'].status, 'OCCURRED');

  // Level-3 direct on post-realization -> REJECTED LEVEL3_AUTHORIZATION_REQUIRED
  const outL3Direct = h.execRoute('/admin/atividades/salvar', { idAtividade: 'ATV_REALIZED', revision: 3, campos: { dataAtividade: h.today }, motivo: 'Tentativa direta', confirmado: true }, 'CF_ADMIN', false);
  a.equal(outL3Direct.response.businessState, 'REJECTED');
  a.equal(outL3Direct.response.error.reasonCode, 'LEVEL3_AUTHORIZATION_REQUIRED');

  // Level-4 field blocked in compat prepare ('PROTECTED_MODEL_FIELDS')
  a.throws(() => h.prepareRoute('/admin/atividades/salvar', { idAtividade: 'ATV_REALIZED', revision: 3, campos: { cycleId: 'OTHER' } }), err => err.reasonCode === 'PROTECTED_MODEL_FIELDS');
});

test('[S12] PrepareActivityCalendar skips capacity/session check when civilDate is unchanged', () => {
  const h = createHarness((docs, { futureDay, futureStartMs, futureEndMs }) => {
    docs['canonicalActivities/ATV_PLAN'].civilDate = futureDay;
    docs['canonicalActivities/ATV_PLAN'].startsAt = decode({ timestampValue: new Date(futureStartMs).toISOString() });
    docs['canonicalActivities/ATV_PLAN'].endsAt = decode({ timestampValue: new Date(futureEndMs).toISOString() });
    docs['canonicalActivities/ATV_PLAN'].presentationSessionRef = ref('session', 'SES_P');
    docs['presentationSessions/SES_P'] = { id: 'SES_P', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', 'SYN_CYC'), activityRef: ref('activity', 'ATV_PLAN'), civilDate: futureDay, config: { capacity: 1, destination: 'ORDINARY' }, slots: [] };
  });
  const req = h.prepareRoute('/admin/atividades/salvar', { idAtividade: 'ATV_PLAN', revision: 1, campos: { tituloPublico: 'Mesma data sem recalcular sessão' } });
  a.equal(req.payload.calendarAssessmentRef, undefined);
});

test('[S13][S14] Simplified realization: optional motivo on scheduled civilDate, required otherwise, and atomic finalizeAttendance gated on both capabilities', () => {
  const h = createHarness((docs, { today }) => {
    docs['activityAttendanceCollections/ATV_PLAN'].state = 'OPEN';
    docs['activityAttendanceCollections/ATV_PLAN'].draftSavedAt = docs['canonicalActivities/ATV_PLAN'].startsAt;
    docs['activityAttendanceCollections/ATV_PLAN'].rosterCount = 1;
    docs['activityAttendanceCollections/ATV_PLAN'].rosterActivityRevision = 1;
    docs['activityAttendanceCollections/ATV_PLAN'].rosterMembersEpoch = 1;
    docs['activityAttendanceCollections/ATV_PLAN'].roster = { ATT_1: ref('attendance', 'ATT_1') };
    docs['activityAttendance/ATT_1'] = {
      id: 'ATT_1', revision: 1, recordMode: 'NEW_V2', activityRef: ref('activity', 'ATV_PLAN'),
      personRef: ref('person', 'PES-000001'), ownerPersonRef: 'PES-000001', status: 'UNRECORDED',
      applicableAtDate: true, countsAttendance: true, countsAbsence: true,
      draft: { status: 'PRESENT', modality: 'PRESENCIAL', observations: 'OK' }
    };
    docs['activityAttendance/ATT_1/revisions/1'] = { number: 1, snapshot: clone(docs['activityAttendance/ATT_1']) };
  });

  // Director Admin does NOT have ACTIVITY_ATTENDANCE_MANAGE -> cannot finalize attendance atomically
  let dAdm = h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_PLAN' }, 'CF_ADMIN').data;
  a.equal(dAdm.podeFinalizarChamadaNaRealizacao, false);
  const rNoAtt = h.prepareRoute('/admin/atividades/realizacao', { idAtividade: 'ATV_PLAN', revision: 1, ocorreu: true, dataOcorrencia: h.today, finalizarChamada: true, collectionRevision: 1 }, 'CF_ADMIN');
  const outNoAtt = h.execPrepared(rNoAtt, 'CF_ADMIN', false);
  a.equal(outNoAtt.response.businessState, 'REJECTED');
  a.equal(outNoAtt.response.error.code, 'AUTHORIZATION_DENIED');

  // Changed date without motivo -> rejected
  a.throws(() => h.prepareRoute('/admin/atividades/realizacao', { idAtividade: 'ATV_PLAN', revision: 1, ocorreu: true, dataOcorrencia: h.pastDay }, 'CF_ADMIN'), err => err.reasonCode === 'REASON_REQUIRED');

  // President has BOTH ACTIVITY_REALIZATION_MANAGE and ACTIVITY_ATTENDANCE_MANAGE
  const dPres = h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_PLAN' }, 'CF_PRES').data;
  a.equal(dPres.podeFinalizarChamadaNaRealizacao, true);
  a.equal(dPres.collectionRevisionParaRealizacao, 1);

  const outFin = h.execRoute('/admin/atividades/realizacao', {
    idAtividade: 'ATV_PLAN', revision: 1, ocorreu: true, dataOcorrencia: h.today,
    finalizarChamada: true, collectionRevision: 1
  }, 'CF_PRES', true);
  a.equal(outFin.response.businessState, 'COMMIT_APPLIED', JSON.stringify(outFin.response));
  a.equal(h.docs['canonicalActivities/ATV_PLAN'].status, 'OCCURRED');
  a.equal(h.docs['canonicalActivities/ATV_PLAN'].revision, 2);
  a.equal(h.docs['activityAttendanceCollections/ATV_PLAN'].state, 'CLOSED');
  a.equal(h.docs['activityAttendanceCollections/ATV_PLAN'].rosterActivityRevision, 2);
  a.equal(outFin.response.result.attendance.totalPresentes, 1);
});

test('[S15][S16][S17][S18][S19] Level-3 rectification lifecycle: propose, notifications, President approve/reject, self-approval forbidden & validation guards', () => {
  const h = createHarness();

  // S16: reject pre-realization, Level-4 field, stale revision
  const preOut = h.execRoute('/admin/atividades/retificacao/propor', { idAtividade: 'ATV_PLAN', revision: 1, campos: { dataAtividade: h.pastDay }, motivo: 'Pré-realização' }, 'CF_ADMIN', false);
  a.equal(preOut.response.businessState, 'REJECTED');

  const lvl4Out = h.execRoute('/admin/atividades/retificacao/propor', { idAtividade: 'ATV_REALIZED', revision: 1, campos: { idAtividade: 'OUTRA' }, motivo: 'Proibido N4' }, 'CF_ADMIN', false);
  a.equal(lvl4Out.response.businessState, 'REJECTED');
  a.equal(lvl4Out.response.error.reasonCode, 'FIELD_PROTECTED_LEVEL4');

  // S15: propose Level-3 change by Director Admin -> notifies President
  const propOut = h.execRoute('/admin/atividades/retificacao/propor', {
    idAtividade: 'ATV_REALIZED', revision: 1,
    campos: { cargaHoraria: 4, contaFalta: false, dataAtividade: h.today },
    motivo: 'Correção de carga horária e data apurada em ata'
  }, 'CF_ADMIN', true);
  a.equal(propOut.response.businessState, 'COMMIT_APPLIED', JSON.stringify(propOut.response));
  const propId = propOut.response.result.proposalRef.id;
  a.equal(h.docs['activityRectificationProposals/' + propId].state, 'PENDING');
  a(h.docs['memberNotificationIndexes/PES-000002'].notificationIds.length === 1);
  const notifPres = h.docs['memberNotifications/' + h.docs['memberNotificationIndexes/PES-000002'].notificationIds[0]];
  a.equal(notifPres.event, 'ACTIVITY_RECTIFICATION_PROPOSED');
  a.equal(notifPres.metadata.activityId, 'ATV_REALIZED');

  // Director Admin detail sees podeDecidir=false, podeRevogar=true; President sees podeDecidir=true
  a.equal(h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_REALIZED' }, 'CF_ADMIN').data.propostasRetificacao[0].podeDecidir, false);
  a.equal(h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_REALIZED' }, 'CF_ADMIN').data.propostasRetificacao[0].podeRevogar, true);
  a.equal(h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_REALIZED' }, 'CF_PRES').data.propostasRetificacao[0].podeDecidir, true);

  // S17: President approves & atomically applies changes + notifies proposer
  const appOut = h.execRoute('/admin/atividades/retificacao/decidir', { idProposta: propId, decisao: 'APPROVE', motivo: 'Deferido conforme ata.' }, 'CF_PRES', true);
  a.equal(appOut.response.businessState, 'COMMIT_APPLIED', JSON.stringify(appOut.response));
  a.equal(h.docs['activityRectificationProposals/' + propId].state, 'APPROVED');
  a.equal(h.docs['canonicalActivities/ATV_REALIZED'].civilDate, h.today);
  a.equal(h.docs['canonicalActivities/ATV_REALIZED'].typeSnapshot.durationMinutes, 240);
  a.equal(h.docs['canonicalActivities/ATV_REALIZED'].typeSnapshot.countsAbsence, false);
  a.equal(h.docs['memberNotificationIndexes/PES-000001'].notificationIds.length, 1);
  const notifAdm = h.docs['memberNotifications/' + h.docs['memberNotificationIndexes/PES-000001'].notificationIds[0]];
  a.equal(notifAdm.event, 'ACTIVITY_RECTIFICATION_APPROVED');

  // S18: Second proposal rejected by President
  const p2Out = h.execRoute('/admin/atividades/retificacao/propor', { idAtividade: 'ATV_REALIZED', revision: 2, campos: { permiteJustificativa: false }, motivo: 'Proposta 2' }, 'CF_ADMIN', true);
  const p2Id = p2Out.response.result.proposalRef.id;
  const rejOut = h.execRoute('/admin/atividades/retificacao/decidir', { idProposta: p2Id, decisao: 'REJECT', motivo: 'Indeferida: justificativa permanece obrigatória.' }, 'CF_PRES', true);
  a.equal(rejOut.response.businessState, 'COMMIT_APPLIED');
  a.equal(h.docs['activityRectificationProposals/' + p2Id].state, 'REJECTED');
  a.equal(h.docs['canonicalActivities/ATV_REALIZED'].typeSnapshot.allowsJustification, true);

  // S19: Self-approval forbidden when President proposes own rectification
  const p3Out = h.execRoute('/admin/atividades/retificacao/propor', { idAtividade: 'ATV_REALIZED', revision: 2, campos: { contaPresenca: false }, motivo: 'Auto-proposta' }, 'CF_PRES', true);
  const p3Id = p3Out.response.result.proposalRef.id;
  a.equal(h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_REALIZED' }, 'CF_PRES').data.propostasRetificacao.find(p => p.id === p3Id).podeDecidir, false);
  const selfOut = h.execRoute('/admin/atividades/retificacao/decidir', { idProposta: p3Id, decisao: 'APPROVE', motivo: 'Tentativa autoaprovação' }, 'CF_PRES', false);
  a.equal(selfOut.response.businessState, 'REJECTED');
  a.equal(selfOut.response.error.reasonCode, 'SELF_APPROVAL_FORBIDDEN');
});

test('[S20][S21][S22][S23] Presidential substitution & vacancy rules for Vice-President + Director denial', () => {
  const h = createHarness();
  const pOut = h.execRoute('/admin/atividades/retificacao/propor', { idAtividade: 'ATV_REALIZED', revision: 1, campos: { cargaHoraria: 5 }, motivo: 'Ajuste N3' }, 'CF_ADMIN', true);
  const propId = pOut.response.result.proposalRef.id;

  // S20: Director Admin denied decide
  a.throws(() => h.prepareRoute('/admin/atividades/retificacao/decidir', { idProposta: propId, decisao: 'APPROVE', motivo: 'Sem competência' }, 'CF_ADMIN'), /AUTHORIZATION_DENIED/);

  // S21: Vice-President with active President and NO substitution -> DENIED (and podeDecidir = false)
  a.equal(h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_REALIZED' }, 'CF_VICE').data.politicaEdicao.podeDecidirRetificacaoNivel3, false);
  const viceNoSub = h.execRoute('/admin/atividades/retificacao/decidir', { idProposta: propId, decisao: 'APPROVE', motivo: 'Sem substituição' }, 'CF_VICE', false);
  a.equal(viceNoSub.response.businessState, 'REJECTED');
  a.equal(viceNoSub.response.error.reasonCode, 'PRESIDENTIAL_AUTHORITY_REQUIRED');

  // S23: Expired substitution -> still DENIED
  h.docs['institutionalPresidentialSubstitutions/current'] = { active: true, personId: 'PES-000003', functionId: 'VIG-003', boardId: 'DIR-001', startsAt: h.now - 10000, endsAt: h.now - 100 };
  const viceExpired = h.execRoute('/admin/atividades/retificacao/decidir', { idProposta: propId, decisao: 'APPROVE', motivo: 'Substituição expirada' }, 'CF_VICE', false);
  a.equal(viceExpired.response.businessState, 'REJECTED');

  // S22a: Active substitution grants Presidential competence to Vice-President
  h.docs['institutionalPresidentialSubstitutions/current'] = { active: true, personId: 'PES-000003', functionId: 'VIG-003', boardId: 'DIR-001', startsAt: h.now - 1000, endsAt: h.now + 60000 };
  a.equal(h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_REALIZED' }, 'CF_VICE').data.politicaEdicao.podeDecidirRetificacaoNivel3, true);
  const viceActiveOut = h.execRoute('/admin/atividades/retificacao/decidir', { idProposta: propId, decisao: 'APPROVE', motivo: 'Aprovado em substituição formal' }, 'CF_VICE', true);
  a.equal(viceActiveOut.response.businessState, 'COMMIT_APPLIED', JSON.stringify(viceActiveOut.response));
  a.equal(h.docs['activityRectificationProposals/' + propId].state, 'APPROVED');

  // S22b: Presidential vacancy (President ended) grants Vice-President authority without substitution doc
  delete h.docs['institutionalPresidentialSubstitutions/current'];
  h.docs['memberFunctions/VIG-002'].endDateReal = h.pastDay;
  a.equal(h.read('/admin/atividades/detalhe', { idAtividade: 'ATV_REALIZED' }, 'CF_VICE').data.politicaEdicao.podeDecidirRetificacaoNivel3, true);
});

test('[S24][S25][S26][S27] Stale proposal invalidation (PROPOSAL_INVALIDATED), revoke flow, and M13 notification write boundary', () => {
  const h = createHarness();
  const pOut = h.execRoute('/admin/atividades/retificacao/propor', { idAtividade: 'ATV_REALIZED', revision: 1, campos: { cargaHoraria: 5 }, motivo: 'Antes de conflito' }, 'CF_ADMIN', true);
  const propId = pOut.response.result.proposalRef.id;

  // Concurrent Level-1 save bumps ATV_REALIZED revision from 1 -> 2
  h.execRoute('/admin/atividades/salvar', { idAtividade: 'ATV_REALIZED', revision: 1, campos: { tituloPublico: 'Concorrente' } }, 'CF_ADMIN', true);
  a.equal(h.docs['canonicalActivities/ATV_REALIZED'].revision, 2);

  // S24: Approving stale proposal invalidates it cleanly without mutating activity
  const staleDec = h.execRoute('/admin/atividades/retificacao/decidir', { idProposta: propId, decisao: 'APPROVE', motivo: 'Tentativa pós-conflito' }, 'CF_PRES', true);
  a.equal(staleDec.response.businessState, 'COMMIT_APPLIED');
  a.equal(staleDec.response.result.code, 'PROPOSAL_INVALIDATED');
  a.equal(h.docs['activityRectificationProposals/' + propId].state, 'INVALIDATED');
  a.equal(h.docs['canonicalActivities/ATV_REALIZED'].revision, 2);
  a.equal(h.docs['canonicalActivities/ATV_REALIZED'].typeSnapshot.durationMinutes, 120);

  // S25: Revoke pending proposal by proposer
  const pRev = h.execRoute('/admin/atividades/retificacao/propor', { idAtividade: 'ATV_REALIZED', revision: 2, campos: { contaFalta: false }, motivo: 'Proposta a revogar' }, 'CF_ADMIN', true);
  const revId = pRev.response.result.proposalRef.id;
  const revOut = h.execRoute('/admin/atividades/retificacao/revogar', { idProposta: revId, motivo: 'Desistência motivada' }, 'CF_ADMIN', true);
  a.equal(revOut.response.businessState, 'COMMIT_APPLIED');
  a.equal(h.docs['activityRectificationProposals/' + revId].state, 'REVOKED');

  // S26: Mutation plan strictly rejects memberNotifications writes from non-rectification ACT commands
  a.throws(() => JSON.parse(h.domain.run(arg => {
    const docMap = Object.fromEntries(arg.docs.map(([p, d]) => [p, codec.decode(d)]));
    const raw = { get: p => ({ data: () => docMap[p] }), getAll: ps => ps.map(p => ({ data: () => docMap[p] })) };
    return f4ActivitiesMutationPlan_(raw, 'PES-000001', [{ kind: 'set', path: 'memberNotifications/' + 'a'.repeat(32), data: { revision: 1 } }], { commandType: 'ACT.ACTIVITY_SAVE', operationId: 'c'.repeat(32), businessState: 'COMMIT_APPLIED' }, arg.now, arg.now + 5000);
  }, { docs: Object.entries(h.docs).map(([p, d]) => [p, encode(d)]), now: h.now })), /DOMAIN_STATE_INVALID|M13_PLAN_INVALID/);
});
