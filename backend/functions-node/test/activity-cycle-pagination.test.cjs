'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const util = require('node:util');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { readerQuery } = require('../src/reader-query.cjs');
const { queryPlan } = require('../src/query.cjs');
const env = require('../src/environment.cjs');

const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const clone = v => (v === undefined ? undefined : decode(encode(v)));
const nodeConfig = { environment: 'DEV', projectId: env.PROJECT, database: '(default)', host: 'firestore.googleapis.com', port: 443 };
const stripRoot = p => (env.ROOT && p.startsWith(env.ROOT + '/')) ? p.slice(env.ROOT.length + 1) : p;

const COMMANDS = [
  'ACTIVITY_SAVE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE', 'ACTIVITY_REPLACE',
  'ACTIVITY_ADMIN_REVIEW', 'ATTENDANCE_ROSTER_APPLY', 'ATTENDANCE_SAVE_DRAFT',
  'ATTENDANCE_FINALIZE', 'ATTENDANCE_REOPEN', 'ACTIVITY_RECTIFICATION_PROPOSE',
  'ACTIVITY_RECTIFICATION_DECIDE', 'ACTIVITY_RECTIFICATION_REVOKE',
  'THEME_REGULARIZE_ADMIN', 'MEMBER_PRESENTATION_ACTIVITY_CREATE',
  'PORTAL_OPERATIONAL_PREFERENCE_SET'
];

function createCycleHarness(customize = () => {}) {
  const f = seed();
  const now = f.now;
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  for (const p of Object.keys(docs)) if (p.startsWith('coreDevAdmins/') || p.startsWith('presentationCycles/') || p.startsWith('canonicalActivities/')) delete docs[p];

  const today = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(now));
  const futureDay = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(now + 2 * 86400000));
  const pastDay = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(now - 86400000));
  const put = (col, id, data) => { docs[col + '/' + id] = { id, revision: 1, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2', ...data }; };

  docs['memberRoleCatalog/CARGO_PRES'] = { ...clone(docs['memberRoleCatalog/CARGO-001']), id: 'CARGO_PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA' };
  docs['memberRoleCatalog/CARGO_DA'] = { ...clone(docs['memberRoleCatalog/CARGO-001']), id: 'CARGO_DA', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA' };

  function cloneMember(pid, uid, name, funcId, cargoId, scopeKey, linkId) {
    docs['memberIdentities/' + pid] = { ...clone(docs['memberIdentities/PES-000001']), id: pid, idPessoa: pid, displayName: name };
    docs['memberLinks/' + linkId] = { ...clone(docs['memberLinks/VINC-001']), id: linkId, idPessoa: pid };
    docs['memberPrivateProfiles/' + pid] = { ...clone(docs['memberPrivateProfiles/PES-000001']), id: pid, idPessoa: pid };
    docs['memberCurrentStates/' + pid] = { ...clone(docs['memberCurrentStates/PES-000001']), idPessoa: pid };
    docs['memberPortalProfiles/' + pid] = { ...clone(docs['memberPortalProfiles/PES-000001']), idPessoa: pid, displayLabel: name };
    docs['memberAuthBindings/' + uid] = { ...clone(docs['memberAuthBindings/CF_ADMIN']), id: uid, uid, idPessoa: pid };
    docs['portalUsers/' + uid] = { ...clone(docs['portalUsers/CF_ADMIN']), uid, idPessoa: pid };
    docs['memberAuthzSubjects/' + pid] = { ...clone(docs['memberAuthzSubjects/PES-000001']), idPessoa: pid };
    docs['memberFunctions/' + funcId] = { ...clone(docs['memberFunctions/VIG-001']), id: funcId, idPessoa: pid, idVinculo: linkId, idCargo: cargoId, scopeKey };
    docs['memberAggregateHeads/' + pid] = { ...clone(docs['memberAggregateHeads/PES-000001']), id: pid, paths: ['memberIdentities/' + pid, 'memberLinks/' + linkId, 'memberFunctions/' + funcId, 'memberPrivateProfiles/' + pid] };
  }

  cloneMember('PES-000002', 'CF_DA', 'Diretor Administrativo Sintetico', 'VIG-002', 'CARGO_DA', 'ADMINISTRACAO', 'VINC-002');

  docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'] = {
    ...clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']),
    capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE'],
    fieldMasks: { ACTIVITY_BOARD_READ: [], ACTIVITY_MANAGE: [], ACTIVITY_REALIZATION_MANAGE: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['ACTIVITIES'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
  };
  docs['memberAuthzPolicies/POL_PRES_ADMIN'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'POL_PRES_ADMIN', revision: 1, active: true,
    origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL',
    issuedAt: decode({ timestampValue: new Date(now - 10000).toISOString() }),
    expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
    proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: ['PRESENTATION_BOARD_READ', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_PLAN_MANAGE', 'PRESENTATION_REALIZATION_RECOGNIZE'],
    fieldMasks: { PRESENTATION_BOARD_READ: [], PRESENTATION_THEME_REVIEW: [], PRESENTATION_PLAN_MANAGE: [], PRESENTATION_REALIZATION_RECOGNIZE: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['PRESENTATIONS_PLAN', 'PRESC_CYC_2026', 'PRESC_CYC_2025'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: [], resourceScope: { kind: 'PRESENTATIONS', cycleAccess: 'ALL' } }
  };
  docs['memberAuthzPolicies/POL_SELF_ACT'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'POL_SELF_ACT', revision: 1, active: true,
    origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL',
    issuedAt: decode({ timestampValue: new Date(now - 10000).toISOString() }),
    expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
    proofKind: 'SELF', actorSelector: { kind: 'SELF' },
    capabilities: ['ACTIVITY_AGENDA_READ_SELF', 'PRESENTATION_SELF_READ'],
    fieldMasks: { ACTIVITY_AGENDA_READ_SELF: [], PRESENTATION_SELF_READ: [] },
    targets: { ownPerson: true, allowedTargetScopes: ['SELF'], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], resourceScope: { kind: 'OWN_ATTENDANCE' } }
  };
  docs['memberAuthzPolicies/POL_DA_ACT'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'POL_DA_ACT', revision: 1, active: true,
    origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL',
    issuedAt: decode({ timestampValue: new Date(now - 10000).toISOString() }),
    expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
    proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE'],
    fieldMasks: { ACTIVITY_BOARD_READ: [], ACTIVITY_MANAGE: [], ACTIVITY_REALIZATION_MANAGE: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['ACTIVITIES'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000002'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
  };
  docs['memberAuthzPolicies/POL_DA_PRES'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'POL_DA_PRES', revision: 1, active: true,
    origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL',
    issuedAt: decode({ timestampValue: new Date(now - 10000).toISOString() }),
    expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
    proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: ['PRESENTATION_BOARD_READ', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_PLAN_MANAGE', 'PRESENTATION_REALIZATION_RECOGNIZE'],
    fieldMasks: { PRESENTATION_BOARD_READ: [], PRESENTATION_THEME_REVIEW: [], PRESENTATION_PLAN_MANAGE: [], PRESENTATION_REALIZATION_RECOGNIZE: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['PRESENTATIONS_PLAN', 'PRESC_CYC_2026', 'PRESC_CYC_2025'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000002'], allowedResources: [], resourceScope: { kind: 'PRESENTATIONS', cycleAccess: 'ALL' } }
  };
  const policyIds = ['CF_DEV_ACT_POLICY', 'POL_PRES_ADMIN', 'POL_SELF_ACT', 'POL_SELF_PRES', 'POL_DA_ACT', 'POL_DA_PRES', 'POL_DA_READ'];
  docs['portalReaderControl/current'] = {
    ...(docs['portalReaderControl/current'] ? clone(docs['portalReaderControl/current']) : {}),
    schemaVersion: 'portal-reader-control-v1',
    enabled: true,
    operationalWrites: true,
    generation: docs['portalReaderControl/current']?.generation || 1,
    startsAt: decode({ timestampValue: new Date(now - 60000).toISOString() }),
    expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() })
  };

  put('presentationCycles', 'CYC_2026', {
    status: 'OPEN', cycleLabel: 'Ciclo 2026', civilStart: '2026-01-01', civilEnd: '2026-12-31',
    academicSemesterRefs: [ref('academicSemester', 'SEM_2026_1'), ref('academicSemester', 'SEM_2026_2')],
    currentConfigRef: ref('config', 'CFG_2026', 'CYC_2026')
  });
  docs['presentationCycles/CYC_2026/configRevisions/CFG_2026'] = {
    id: 'CFG_2026', revision: 1, approved: true,
    parameters: {
      planningMode: 'RECOGNIZED_PREAGENDA', timezone: 'America/Cuiaba',
      newDateMinimumDays: 30, thematicMinimumDays: 20, titleMinimumDays: 10,
      principalAxisRequired: true, secondaryAxisEnabled: true, quota: false, early: false, shared: false, dynamic: false,
      axisRefs: [ref('policy', 'SYN_AXIS')], ordinaryMaterialRequirementRef: ref('policy', 'SYN_MAT_REQ')
    }
  };
  put('academicSemesters', 'SEM_2026_1', { label: '2026/1', semesterLabel: '2026/1', cycleId: 'CYC_2026', cycleRef: ref('cycle', 'CYC_2026'), civilStart: '2026-01-01', civilEnd: '2026-06-30', status: 'ACTIVE' });
  put('academicSemesters', 'SEM_2026_2', { label: '2026/2', semesterLabel: '2026/2', cycleId: 'CYC_2026', cycleRef: ref('cycle', 'CYC_2026'), civilStart: '2026-07-01', civilEnd: '2026-12-31', status: 'ACTIVE' });
  put('presentationCapacityHeads', 'registry', { kind: 'DOMAIN_FENCE', membersEpoch: 1, cycleRegistryEpoch: 1 });
  put('activityAttendanceRegistry', 'current', { epoch: 1 });
  put('activityFrequencyPeriods', 'PER_1', { approved: true, label: 'Periodo 1', civilStart: '2026-01-01', civilEnd: '2026-12-31', unit: 'ACTIVITY', justifiedMode: 'EXCLUDE', excusedMode: 'EXCLUDE' });
  put('activityPolicies', 'POL_ATT', {
    approved: true, active: true, cycleRef: ref('cycle', 'CYC_2026'), label: 'Padrao',
    frequencyBasis: { periodRef: ref('frequencyPeriod', 'PER_1'), unit: 'ACTIVITY', justifiedMode: 'EXCLUDE', excusedMode: 'EXCLUDE' },
    opensBeforeMinutes: 1440, closesAfterMinutes: 1440, previousJustificationDays: 2, justificationAfterDays: 2, acceptLateJustification: true
  });

  const basePortalModel = {
    type: 'REUNIAO', subtype: 'ORDINARIA', group: 'Reunioes', description: 'Reuniao semanal',
    principalRole: 'Palestrante', materialInstructions: 'PDF', generatesCertificate: true,
    requiresTitle: true, requiresAxis: false, allowsSecondaryAxis: false, requiresPrincipal: false,
    allowsExternalPrincipal: false, allowsMemberPrincipal: true, allowsProfessorPrincipal: false,
    requiresPrincipalEmail: false, requiresPrincipalInstitution: false, requiresMaterial: false,
    showCalendar: true, showUpcoming: true, reviewBeforePublish: false, memberPresentation: false,
    allowedPrincipalTypes: ['MEMBRO'], materialExtensions: ['pdf'], maxMaterialMb: 10, displayOrder: 1
  };
  put('activityTypes', 'TYP_BASE', { name: 'Reuniao Tecnica', countsAttendance: true, countsAbsence: true, allowsJustification: true, durationMinutes: 120, visibility: 'MEMBERS', status: 'ACTIVE', attendancePolicyRef: ref('attendancePolicy', 'POL_ATT'), portalModel: basePortalModel });

  customize(docs, { now, today, futureDay, pastDay, put, clone, ref, cloneMember, basePortalModel });

  const metrics = { docReads: 0, queryCalls: 0, queryDocs: 0 };
  const resetMetrics = () => { metrics.docReads = 0; metrics.queryCalls = 0; metrics.queryDocs = 0; };
  const resolveField = (obj, path) => path.split('.').reduce((acc, k) => (acc == null ? undefined : acc[k]), obj);

  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'query') {
      metrics.queryCalls++;
      // Validate query contract against queryPlan / readerQuery allowlist (no live DB hit: use fake db builder)
      const fakeDb = {
        doc: p => ({ _path: p }),
        collection: col => {
          const chain = {
            where: () => chain,
            orderBy: () => chain,
            limit: () => chain,
            startAfter: () => chain
          };
          return chain;
        }
      };
      readerQuery(fakeDb, x.plan, decode);
      let rows = Object.entries(docs)
        .filter(([p, v]) => p.split('/').length === 2 && p.startsWith(x.plan.collection + '/') &&
          x.plan.filters.every(fl => util.isDeepStrictEqual(resolveField(v, fl.field), decode(fl.value))))
        .sort(([aPath], [bPath]) => aPath.localeCompare(bPath));
      const fullPrefix = 'projects/' + nodeConfig.projectId + '/databases/(default)/documents/' + (env.ROOT ? env.ROOT + '/' : '');
      if (x.plan.cursor && x.plan.cursor[0]?.referenceValue) {
        const afterPath = x.plan.cursor[0].referenceValue.slice(fullPrefix.length);
        rows = rows.filter(([p]) => p > afterPath);
      }
      const sliced = rows.slice(0, x.plan.limit);
      metrics.queryDocs += sliced.length;
      return JSON.stringify(sliced.map(([path, data]) => ({ path, data: encode(data) })));
    }
    if (x.kind === 'get') {
      metrics.docReads++;
      const p = stripRoot(x.path);
      return JSON.stringify(docs[p] ? encode(docs[p]) : null);
    }
    if (x.kind === 'getAll') {
      metrics.docReads += (x.paths || []).length;
      return JSON.stringify((x.paths || []).map(rawPath => { const p = stripRoot(rawPath); return docs[p] ? encode(docs[p]) : null; }));
    }
    if (x.kind === 'write') return JSON.stringify(null);
    if (x.kind === 'guard') return JSON.stringify({ environment: 'DEV', projectId: nodeConfig.projectId, database: '(default)', readSet: [] });
    if (x.kind === 'inspect') return JSON.stringify({ environment: 'DEV', projectId: nodeConfig.projectId, database: '(default)', readSet: [] });
    if (x.kind === 'auditClock' || x.kind === 'preparationClock') return JSON.stringify(now);
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: env.ROOT, executor: 'CANONICAL_READ_ONLY', settings: { commands: COMMANDS, policyIds } });
    throw Error('UNEXPECTED_IO_' + x.kind);
  });

  function read(route, params = {}, uid = 'CF_ADMIN') {
    resetMetrics();
    const res = JSON.parse(domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 60000 });
      return nodeActRead({ route: arg.route, params: arg.params });
    }, { route, params, uid, now }));
    return { result: res, metrics: { ...metrics }, bytes: Buffer.byteLength(JSON.stringify(res)) };
  }

  function readPres(route, params = {}, uid = 'CF_ADMIN') {
    return read(route, params, uid);
  }

  function project(viewIds, uid = 'CF_ADMIN') {
    resetMetrics();
    const raw = domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 60000 });
      return nodeProject(arg.viewIds);
    }, { viewIds, uid, now });
    const map = JSON.parse(raw);
    const key = 'portalReaderViews/' + uid + '/items/' + viewIds[0];
    return { view: map[key], map, metrics: { ...metrics }, encodedBytes: Buffer.byteLength(JSON.stringify(encode(map[key]))) };
  }

  function checkQueryAllowlist(collection, filters, specialized = false) {
    const fakeDb = { doc: p => ({ _path: p }), collection: () => ({ where() { return this; }, orderBy() { return this; }, limit() { return this; }, startAfter() { return this; } }) };
    queryPlan(fakeDb, { collection, filters, limit: 20, order: [{ field: '__name__', direction: 'ASCENDING' }] }, decode, specialized);
  }

  return { docs, domain, now, today, futureDay, pastDay, read, readPres, project, checkQueryAllowlist, ref, put, cloneMember };
}

test('Step 1 & query allowlist: 6 activity detail categories succeed for DEV_ADMIN and DA without QUERY_NOT_IN_PILOT, VALIDATION_ERROR or SCHEMA_INVALID', () => {
  const h = createCycleHarness((docs, { futureDay, pastDay, now, put, ref, basePortalModel }) => {
    const addAct = (id, extra) => put('canonicalActivities', id, {
      cycleRef: ref('cycle', 'CYC_2026'), cycleId: 'CYC_2026', academicSemesterId: 'SEM_2026_1',
      typeRef: ref('activityType', 'TYP_BASE'), typeRevision: 1,
      typeSnapshot: { name: 'Reuniao Tecnica', countsAttendance: true, durationMinutes: 120, portalModel: basePortalModel },
      title: 'Atividade ' + id, location: 'Auditório',
      startsAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
      endsAt: decode({ timestampValue: new Date(now + 7200000).toISOString() }),
      civilDate: futureDay, format: 'PRESENCIAL', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS', status: 'SCHEDULED',
      ...extra
    });
    // 1. Pre-edit planned
    addAct('CAT_PRE_EDIT', {});
    // 2. Realized V2
    put('activityRealizations', 'RZ_2', { activityRef: ref('activity', 'CAT_REALIZED'), occurred: true, recognized: true, occurrenceTemporalObject: { precision: 'DAY', civilDate: pastDay }, predecessorRef: ref('NONE', 'NONE'), recognizedAt: decode({ timestampValue: new Date(now - 3600000).toISOString() }) });
    addAct('CAT_REALIZED', { status: 'OCCURRED', civilDate: pastDay, realizationRef: ref('activityRealization', 'RZ_2') });
    // 3. With presentation session
    put('presentationSessions', 'SESS_3', { activityRef: ref('activity', 'CAT_SESSION'), cycleRef: ref('cycle', 'CYC_2026'), civilDate: futureDay, slots: [{ slotIndex: 0, unitRef: ref('unit', 'UNIT_3') }] });
    put('presentationUnitHeads', 'UNIT_3', { cycleRef: ref('cycle', 'CYC_2026'), personRef: ref('person', 'PES-000002'), assignmentRef: ref('assignment', 'ASG_3'), presentationRef: ref('presentation', 'PRES_3') });
    put('calendarAssignments', 'ASG_3', { unitRef: ref('unit', 'UNIT_3'), sessionRef: ref('session', 'SESS_3'), status: 'CONFIRMED' });
    put('canonicalPresentations', 'PRES_3', { unitRef: ref('unit', 'UNIT_3'), cycleRef: ref('cycle', 'CYC_2026'), personRef: ref('person', 'PES-000002'), title: 'Tema 3' });
    addAct('CAT_SESSION', { presentationSessionRef: ref('session', 'SESS_3') });
    // 4. Historical partial with NOT_RECONSTRUCTED cycleRef and undefined optional academic metadata
    put('canonicalActivities', 'ATV-0000-HIST', {
      id: 'ATV-0000-HIST', revision: 1, recordMode: 'HISTORICAL_PARTIAL', sourceSnapshotState: 'PRESENT',
      cycleRef: { resolution: 'NOT_RECONSTRUCTED', evidenceRef: ref('evidence', 'EV_HIST'), dependencies: [] },
      typeSnapshot: { name: 'Historica', portalModel: { type: 'REUNIAO', subtype: 'HISTORICA' } },
      title: 'Atividade Historica Sem Ciclo', civilDate: '2023-05-10',
      publicationStatus: 'RASCUNHO', publishedVisibility: 'BOARD', status: 'OCCURRED', legacyStatus: 'REALIZADA'
    });
    // 5. Activity with historicalPresentationRefs
    put('activityRealizations', 'RZ_5', { activityRef: ref('activity', 'CAT_HIST_PRES'), occurred: true, recognized: true, occurrenceTemporalObject: { precision: 'DAY', civilDate: pastDay }, predecessorRef: ref('NONE', 'NONE'), recognizedAt: decode({ timestampValue: new Date(now - 3600000).toISOString() }) });
    put('canonicalPresentations', 'APR-2026-1-0001', {
      id: 'APR-2026-1-0001', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
      activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'CAT_HIST_PRES') },
      personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-000002') },
      title: 'Placeholder Hist', legacyStatus: 'REALIZADA'
    });
    addAct('CAT_HIST_PRES', { status: 'OCCURRED', civilDate: pastDay, realizationRef: ref('activityRealization', 'RZ_5'), historicalPresentationRefs: [ref('presentation', 'APR-2026-1-0001')] });
    // 6. Activity with rectification proposal queryable via activityRef.id
    put('activityRealizations', 'RZ_6', { activityRef: ref('activity', 'CAT_RECT'), occurred: true, recognized: true, occurrenceTemporalObject: { precision: 'DAY', civilDate: pastDay }, predecessorRef: ref('NONE', 'NONE'), recognizedAt: decode({ timestampValue: new Date(now - 3600000).toISOString() }) });
    addAct('CAT_RECT', { status: 'OCCURRED', civilDate: pastDay, realizationRef: ref('activityRealization', 'RZ_6') });
    put('activityRectificationProposals', 'RECT_6', { activityRef: { kind: 'activity', id: 'CAT_RECT' }, state: 'OPEN', proposedAt: decode({ timestampValue: new Date(now - 1000).toISOString() }) });
    // Cycle with undefined civilStart/civilEnd to ensure no SCHEMA_INVALID in F.encode
    put('presentationCycles', 'CYC_CLOSED_OPT', { status: 'CLOSED', cycleLabel: 'Ciclo Antigo' });
  });

  // Verify base queryPlan (recovery path) allowlists the exact queries that previously threw QUERY_NOT_IN_PILOT
  h.checkQueryAllowlist('activityRectificationProposals', [{ field: 'activityRef.id', op: 'EQUAL', value: encode('CAT_RECT') }], false);
  h.checkQueryAllowlist('memberFunctions', [{ field: 'idDiretoria', op: 'EQUAL', value: encode('PRES') }], false);
  h.checkQueryAllowlist('canonicalActivities', [{ field: 'cycleRef', op: 'EQUAL', value: encode(ref('cycle', 'CYC_2026')) }], false);
  h.checkQueryAllowlist('canonicalActivities', [{ field: 'recordMode', op: 'EQUAL', value: encode('HISTORICAL_PARTIAL') }], false);

  for (const id of ['CAT_PRE_EDIT', 'CAT_REALIZED', 'CAT_SESSION', 'ATV-0000-HIST', 'CAT_HIST_PRES', 'CAT_RECT']) {
    for (const uid of ['CF_ADMIN', 'CF_DA']) {
      const p = h.project(['activity_' + id], uid);
      a.equal(p.view.viewId, 'activity_' + id, `${uid} ${id}`);
      a.equal(p.view.data.admin.ok, true, `${uid} admin ok for ${id}`);
      a.equal(p.view.data.admin.data.atividade?.idAtividade || p.view.data.admin.data.idAtividade || p.view.data.admin.data.id, id);
      a(p.encodedBytes < 100_000, `Detail payload compact for ${id}: ${p.encodedBytes}`);
    }
  }
});

test('Cycles catalog resolves UNIQUE_OPEN_CYCLE, EXPLICIT_CURRENT, MULTIPLE_OPEN_CYCLES and NO_OPEN_CYCLE without civil-year inference', () => {
  // 1. Unique open cycle (even if titled 2024 while today is 2026)
  const h1 = createCycleHarness((docs, { put }) => {
    docs['presentationCycles/CYC_2026'].status = 'CLOSED';
    put('presentationCycles', 'CYC_CUSTOM', { status: 'OPEN', cycleLabel: 'Ciclo Especial 2024', civilStart: '2024-01-01', civilEnd: '2024-12-31' });
  });
  const cat1 = h1.project(['cycles_catalog']).view.data;
  a.equal(cat1.currentCycleResolution, 'UNIQUE_OPEN_CYCLE');
  a.equal(cat1.currentCycleId, 'CYC_CUSTOM');
  a.equal(cat1.requiresCycleSelection, false);

  // 2. Multiple open cycles without explicit currentCycleRef -> NEVER guesses 2026
  const h2 = createCycleHarness((docs, { put }) => {
    put('presentationCycles', 'CYC_OTHER', { status: 'OPEN', cycleLabel: 'Ciclo Extra', civilStart: '2025-01-01', civilEnd: '2025-12-31' });
  });
  const cat2 = h2.project(['cycles_catalog']).view.data;
  a.equal(cat2.currentCycleResolution, 'MULTIPLE_OPEN_CYCLES');
  a.equal(cat2.currentCycleId, null);
  a.equal(cat2.requiresCycleSelection, true);

  // 3. Multiple open cycles WITH explicit currentCycleRef -> UNIQUE_EXPLICIT_CURRENT
  const h3 = createCycleHarness((docs, { put, ref }) => {
    put('presentationCycles', 'CYC_OTHER', { status: 'OPEN', cycleLabel: 'Ciclo Extra' });
    docs['presentationCapacityHeads/registry'].currentCycleRef = ref('cycle', 'CYC_OTHER');
  });
  const cat3 = h3.project(['cycles_catalog']).view.data;
  a.equal(cat3.currentCycleResolution, 'UNIQUE_EXPLICIT_CURRENT');
  a.equal(cat3.currentCycleId, 'CYC_OTHER');
  a.equal(cat3.requiresCycleSelection, false);

  // 4. No open cycles -> requires explicit selection
  const h4 = createCycleHarness(docs => { docs['presentationCycles/CYC_2026'].status = 'CLOSED'; });
  const cat4 = h4.project(['cycles_catalog']).view.data;
  a.equal(cat4.currentCycleResolution, 'NO_OPEN_CYCLE');
  a.equal(cat4.currentCycleId, null);
  a.equal(cat4.requiresCycleSelection, true);
});

test('Cycle segmentation, unclassified bucket, origin pagination, full-cycle search, semester filter, sort and ATIVIDADES_ITENS_POR_PAGINA', () => {
  const h = createCycleHarness((docs, { futureDay, now, put, ref, basePortalModel }) => {
    for (let i = 1; i <= 35; i++) {
      const id = 'ACT_' + String(i).padStart(3, '0');
      put('canonicalActivities', id, {
        cycleRef: ref('cycle', 'CYC_2026'), cycleId: 'CYC_2026',
        academicSemesterId: i <= 20 ? 'SEM_2026_1' : 'SEM_2026_2',
        typeRef: ref('activityType', 'TYP_BASE'), typeRevision: 1,
        typeSnapshot: { name: 'Reuniao Tecnica', countsAttendance: true, durationMinutes: 120, portalModel: basePortalModel },
        title: i === 33 ? 'Alvo Especial Pagina Tres' : 'Atividade Regular ' + id,
        location: i % 2 === 0 ? 'Auditório B' : 'Sala 101',
        startsAt: decode({ timestampValue: new Date(now + i * 3600000).toISOString() }),
        endsAt: decode({ timestampValue: new Date(now + (i + 1) * 3600000).toISOString() }),
        civilDate: futureDay, format: 'PRESENCIAL', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS', status: 'SCHEDULED'
      });
    }
    put('canonicalActivities', 'HIST_NO_CYC_1', {
      recordMode: 'HISTORICAL_PARTIAL', cycleRef: { resolution: 'NOT_RECONSTRUCTED', dependencies: [] },
      typeSnapshot: { name: 'Historica', portalModel: { type: 'REUNIAO', subtype: 'ANTIGA' } },
      title: 'Sem Ciclo 1', civilDate: '2022-04-01', publicationStatus: 'RASCUNHO', publishedVisibility: 'BOARD', status: 'OCCURRED', legacyStatus: 'REALIZADA'
    });
    put('institutionalParameterControl', 'current', {
      schemaVersion: 'institutional-parameter-control-v1',
      parameterIds: ['ATIVIDADES_DESTACAR_PROXIMA', 'ATIVIDADES_ITENS_POR_PAGINA'],
      policyIds: ['CF_DEV_ACT_POLICY'], revision: 1, epoch: 1
    });
    docs['institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA'] = {
      schemaVersion: 'institutional-operational-parameter-v1',
      id: 'ATIVIDADES_ITENS_POR_PAGINA',
      mode: 'DIRECT',
      value: 20,
      revision: 2
    };
  });

  // Catalog honors ATIVIDADES_ITENS_POR_PAGINA = 20
  const cat = h.project(['cycles_catalog']).view.data;
  a.equal(cat.defaultPageSize, 20);
  a.deepEqual(cat.allowedPageSizes, [10, 15, 20, 25, 30]);

  // Direct cycle view honors pageSize=20 on Page 1
  const cycView = h.project(['activities_cycle_CYC_2026']).view.data;
  a.equal(cycView.admin.data.atividades.length, 20);
  a.equal(cycView.admin.data.pagination.pageSize, 20);
  a.equal(cycView.admin.data.pagination.hasMore, true);

  // Cursor traversal yields all 35 unique IDs under ATIVIDADES_ITENS_POR_PAGINA=10 (no client pageSize allowed)
  h.docs['institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA'] = {
    schemaVersion: 'institutional-operational-parameter-v1',
    id: 'ATIVIDADES_ITENS_POR_PAGINA',
    mode: 'DIRECT',
    value: 10,
    revision: 3
  };
  const seen = [];
  let cursor = null;
  for (let p = 0; p < 5; p++) {
    const r = h.read('/admin/atividades', { scope: 'CYCLE', cycleId: 'CYC_2026', ...(cursor ? { cursor } : {}) });
    seen.push(...r.result.data.atividades.map(x => x.idAtividade));
    cursor = r.result.data.pagination.nextCursor;
    if (!cursor) break;
  }
  a.equal(seen.length, 35);
  a.equal(new Set(seen).size, 35);

  // Full-cycle search finds item #33 beyond page 1
  const searched = h.read('/admin/atividades', { scope: 'CYCLE', cycleId: 'CYC_2026', search: 'Alvo Especial' });
  a.deepEqual(searched.result.data.atividades.map(x => x.idAtividade), ['ACT_033']);

  // Complementary semester filter under ATIVIDADES_ITENS_POR_PAGINA=30
  h.docs['institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA'].value = 30;
  const sem2 = h.read('/admin/atividades', { scope: 'CYCLE', cycleId: 'CYC_2026', semesterId: 'SEM_2026_2' });
  a.equal(sem2.result.data.atividades.length, 15);
  a(sem2.result.data.atividades.every(x => Number(x.idAtividade.slice(4)) > 20));

  // Missing operational parameter falls back safely to 15
  delete h.docs['institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA'];
  const fallbackPage = h.read('/atividades/listar', { scope: 'CYCLE', cycleId: 'CYC_2026' });
  a.equal(fallbackPage.result.data.calendario.length, 15);
  a.equal(fallbackPage.result.data.pagination.pageSize, 15);

  // Unclassified bucket isolates missing-cycle items
  const unclass = h.project(['activities_unclassified']).view.data;
  a.deepEqual(unclass.admin.data.atividades.map(x => x.idAtividade), ['HIST_NO_CYC_1']);

  // Client pageSize manipulation fails closed (7, 10, 30, 50)
  for (const sz of [7, 10, 30, 50]) {
    a.throws(() => h.read('/admin/atividades', { scope: 'CYCLE', cycleId: 'CYC_2026', pageSize: sz }), /VALIDATION_ERROR/);
    a.throws(() => h.read('/atividades/listar', { scope: 'CYCLE', cycleId: 'CYC_2026', pageSize: sz }), /VALIDATION_ERROR/);
  }

  // Stale cursor rejected when cycle fence advances
  h.docs['institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA'] = {
    schemaVersion: 'institutional-operational-parameter-v1',
    id: 'ATIVIDADES_ITENS_POR_PAGINA',
    mode: 'DIRECT',
    value: 10,
    revision: 4
  };
  const p1 = h.read('/admin/atividades', { scope: 'CYCLE', cycleId: 'CYC_2026' });
  h.docs['portalReaderResourceFences/activities_cycle_CYC_2026'] = { revision: 9 };
  a.throws(() => h.read('/admin/atividades', { scope: 'CYCLE', cycleId: 'CYC_2026', cursor: p1.result.data.pagination.nextCursor }), /STALE_REVISION/);
});

test('Selective invalidation targets only affected cycles, details, or catalog (never cross-cycle cascade)', () => {
  const h = createCycleHarness((docs, { put, ref, basePortalModel, futureDay }) => {
    put('canonicalActivities', 'ACT_1', {
      cycleRef: ref('cycle', 'CYC_2026'), cycleId: 'CYC_2026', typeRef: ref('activityType', 'TYP_BASE'), typeRevision: 1,
      typeSnapshot: { name: 'Reuniao', portalModel: basePortalModel }, title: 'Act 1', civilDate: futureDay, status: 'SCHEDULED', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS'
    });
    put('presentationCycles', 'CYC_B', { status: 'CLOSED', cycleLabel: 'Ciclo B' });
  });

  const runInv = (writes, opId) => JSON.parse(h.domain.run(arg => {
    const storeDocs = arg.docs;
    const snap = p => ({ data: () => storeDocs[p] || undefined, exists: !!storeDocs[p] });
    const tx = { get: snap, getAll: paths => paths.map(snap) };
    return f4PortalProjectionInvalidation_(tx, arg.writes, arg.opId, arg.now);
  }, { docs: h.docs, writes, opId, now: h.now }));

  // 1. Single activity edit in CYC_2026 -> invalidates activity_ACT_1 and activities_cycle_CYC_2026 (NOT CYC_B or cycles_catalog)
  const eff1 = runInv([{ path: 'canonicalActivities/ACT_1', data: { ...h.docs['canonicalActivities/ACT_1'], title: 'Editada' } }], 'op01');
  const fences1 = eff1.find(e => e.path === 'commandProjectionInvalidations/op01')?.data?.fences || [];
  a(fences1.includes('activity_ACT_1'));
  a(fences1.includes('activities_cycle_CYC_2026'));
  a(!fences1.includes('activities_cycle_CYC_B'));
  a(!fences1.includes('cycles_catalog'));

  // 2. Cross-cycle move CYC_2026 -> CYC_B invalidates BOTH cycle fences
  const eff2 = runInv([{ path: 'canonicalActivities/ACT_1', data: { ...h.docs['canonicalActivities/ACT_1'], cycleRef: h.ref('cycle', 'CYC_B'), cycleId: 'CYC_B' } }], 'op02');
  const fences2 = eff2.find(e => e.path === 'commandProjectionInvalidations/op02')?.data?.fences || [];
  a(fences2.includes('activities_cycle_CYC_2026'));
  a(fences2.includes('activities_cycle_CYC_B'));

  // 3. Cycle metadata change invalidates cycles_catalog
  const eff3 = runInv([{ path: 'presentationCycles/CYC_B', data: { ...h.docs['presentationCycles/CYC_B'], status: 'OPEN' } }], 'op03');
  const fences3 = eff3.find(e => e.path === 'commandProjectionInvalidations/op03')?.data?.fences || [];
  a(fences3.includes('cycles_catalog'));
});

test('Presentations /v2/apresentacoes/pendencias supports cycle scope, cursor pagination, search and outrosCiclosPendentes awareness', () => {
  const h = createCycleHarness((docs, { futureDay, now, put, ref, basePortalModel }) => {
    put('presentationCycles', 'CYC_2025', {
      status: 'CLOSED', cycleLabel: 'Ciclo 2025', civilStart: '2025-01-01', civilEnd: '2025-12-31',
      currentConfigRef: ref('config', 'CFG_2025', 'CYC_2025')
    });
    docs['presentationCycles/CYC_2025/configRevisions/CFG_2025'] = clone(docs['presentationCycles/CYC_2026/configRevisions/CFG_2026']);
    docs['presentationCycles/CYC_2025/configRevisions/CFG_2025'].id = 'CFG_2025';
    for (let i = 1; i <= 18; i++) {
      const uidId = 'U26_' + String(i).padStart(2, '0');
      const aid = 'ACT_P_' + i;
      put('canonicalActivities', aid, {
        cycleRef: ref('cycle', 'CYC_2026'), cycleId: 'CYC_2026', academicSemesterId: 'SEM_2026_1',
        typeRef: ref('activityType', 'TYP_BASE'), typeRevision: 1,
        typeSnapshot: { name: 'Reuniao', portalModel: basePortalModel }, title: 'Sessao ' + i, civilDate: futureDay, status: 'SCHEDULED', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS'
      });
      put('presentationSessions', 'S_' + i, { activityRef: ref('activity', aid), cycleRef: ref('cycle', 'CYC_2026'), civilDate: futureDay, slots: [{ slotIndex: 0, unitRef: ref('unit', uidId) }] });
      put('calendarAssignments', 'ASG_' + i, { unitRef: ref('unit', uidId), sessionRef: ref('session', 'S_' + i), status: 'CONFIRMED' });
      put('presentationUnitHeads', uidId, { cycleRef: ref('cycle', 'CYC_2026'), personRef: ref('person', 'PES-000002'), assignmentRef: ref('assignment', 'ASG_' + i), thematicRequestRef: ref('thematic', 'TR_' + i) });
      put('presentationThematicRequests', 'TR_' + i, { cycleRef: ref('cycle', 'CYC_2026'), unitRef: ref('unit', uidId), workflowState: 'ANALYSIS', candidate: { titleOrObject: 'Tema ' + i, summary: 'Resumo', principalAxisRef: ref('policy', 'SYN_AXIS'), materiality: 'SUBSTANTIAL' }, submittedRevisionRef: ref('validation', 'TV_' + i, 'TR_' + i) });
    }
    put('presentationUnitHeads', 'U25_01', { cycleRef: ref('cycle', 'CYC_2025'), personRef: ref('person', 'PES-000002'), thematicRequestRef: ref('thematic', 'TR_25') });
    put('presentationThematicRequests', 'TR_25', { cycleRef: ref('cycle', 'CYC_2025'), unitRef: ref('unit', 'U25_01'), workflowState: 'ANALYSIS', candidate: { titleOrObject: 'Tema Pendente 2025', summary: 'Resumo', principalAxisRef: ref('policy', 'SYN_AXIS'), materiality: 'SUBSTANTIAL' }, submittedRevisionRef: ref('validation', 'TV_25', 'TR_25') });
  });

  // Configure ATIVIDADES_ITENS_POR_PAGINA=25 and APRESENTACOES_ITENS_POR_PAGINA=10 independently
  h.docs['institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA'] = {
    schemaVersion: 'institutional-operational-parameter-v1',
    id: 'ATIVIDADES_ITENS_POR_PAGINA',
    mode: 'DIRECT',
    value: 25,
    revision: 1
  };
  h.docs['institutionalOperationalParameters/APRESENTACOES_ITENS_POR_PAGINA'] = {
    schemaVersion: 'institutional-operational-parameter-v1',
    id: 'APRESENTACOES_ITENS_POR_PAGINA',
    mode: 'DIRECT',
    value: 10,
    revision: 1
  };

  const p1 = h.readPres('/v2/apresentacoes/pendencias', { scope: 'CYCLE' });
  a.equal(p1.result.data.cycleId, 'CYC_2026');
  a.equal(p1.result.data.pendencias.length, 10);
  a.equal(p1.result.data.pagination.pageSize, 10);
  a.equal(p1.result.data.pagination.hasMore, true);
  a(p1.result.data.outrosCiclosPendentes.some(c => c.id === 'CYC_2025'));

  const p2 = h.readPres('/v2/apresentacoes/pendencias', { scope: 'CYCLE', cycleId: 'CYC_2026', cursor: p1.result.data.pagination.nextCursor });
  a.equal(p2.result.data.pendencias.length, 8);
  a.equal(p2.result.data.pagination.hasMore, false);

  const searchPrior = h.readPres('/v2/apresentacoes/pendencias', { scope: 'CYCLE', incluirOutrosCiclos: true, search: 'Pendente 2025' });
  a.deepEqual(searchPrior.result.data.pendencias.map(x => x.idApresentacao), ['APU_U25_01']);

  // Missing APRESENTACOES_ITENS_POR_PAGINA falls back to 15; ATIVIDADES stays 25
  delete h.docs['institutionalOperationalParameters/APRESENTACOES_ITENS_POR_PAGINA'];
  const pFallback = h.readPres('/v2/apresentacoes/pendencias', { scope: 'CYCLE' });
  a.equal(pFallback.result.data.pendencias.length, 15);
  a.equal(pFallback.result.data.pagination.pageSize, 15);

  // /v2/minhas-apresentacoes honors APRESENTACOES_ITENS_POR_PAGINA=10 and rejects client pageSize
  h.docs['portalReaderResourceFences/activities'] = { revision: 1 };
  h.docs['memberAuthzPolicies/POL_SELF_PRES'] = {
    ...h.docs['memberAuthzPolicies/POL_SELF_ACT'],
    id: 'POL_SELF_PRES',
    capabilities: ['PRESENTATION_SELF_READ'],
    fieldMasks: { PRESENTATION_SELF_READ: [] },
    targets: { ...h.docs['memberAuthzPolicies/POL_SELF_ACT'].targets, resourceScope: { kind: 'OWN_PRESENTATIONS' } }
  };
  h.docs['institutionalOperationalParameters/APRESENTACOES_ITENS_POR_PAGINA'] = {
    schemaVersion: 'institutional-operational-parameter-v1',
    id: 'APRESENTACOES_ITENS_POR_PAGINA',
    mode: 'DIRECT',
    value: 10,
    revision: 2
  };
  const selfP1 = h.readPres('/v2/minhas-apresentacoes', {}, 'CF_DA');
  a.equal(selfP1.result.data.pagination.pageSize, 10);
  a.equal(selfP1.result.data.apresentacoes.length, 10);
  a.ok(selfP1.result.data.pagination.nextCursor);
  h.docs['portalReaderResourceFences/activities'] = { revision: 2 };
  a.throws(() => h.readPres('/v2/minhas-apresentacoes', { cursor: selfP1.result.data.pagination.nextCursor }, 'CF_DA'), /STALE_REVISION/);

  for (const bad of [10, 15, 25]) {
    a.throws(() => h.readPres('/v2/apresentacoes/pendencias', { scope: 'CYCLE', pageSize: bad }), /VALIDATION_ERROR/);
    a.throws(() => h.readPres('/v2/minhas-apresentacoes', { pageSize: bad }, 'CF_DA'), /VALIDATION_ERROR|SCHEMA_INVALID/);
  }
});

test('/act/context emits explicit specific impediment reasonCategory across all 6 canonical cases including SYN_CPI_BDS_ACT-like missing typeRef', () => {
  const h = createCycleHarness((docs, { futureDay, today, now, put, ref, basePortalModel }) => {
    put('presentationCycles', 'CYC_OTHER', { status: 'OPEN', cycleLabel: 'Outro Ciclo', civilStart: today, civilEnd: futureDay });
    // SYN_CPI_BDS_ACT equivalent: missing typeRef and attendance collection
    put('canonicalActivities', 'SYN_MISSING_DEPS', {
      cycleRef: ref('cycle', 'CYC_2026'), cycleId: 'CYC_2026', academicSemesterId: 'SEM_2026_1',
      title: 'Atividade sem tipo nem chamada', civilDate: futureDay, status: 'SCHEDULED', publicationStatus: 'RASCUNHO', publishedVisibility: 'BOARD'
    });
    // Out-of-scope cycle activity (future civilDate + OPEN cycle + startsAt/endsAt so state permits editing)
    put('canonicalActivities', 'OUT_SCOPE_ACT', {
      cycleRef: ref('cycle', 'CYC_OTHER'), cycleId: 'CYC_OTHER', typeRef: ref('activityType', 'TYP_BASE'), typeRevision: 1,
      typeSnapshot: { name: 'Reuniao', durationMinutes: 120, portalModel: basePortalModel }, title: 'Fora do escopo', location: 'Sala 1', format: 'PRESENCIAL',
      startsAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
      endsAt: decode({ timestampValue: new Date(now + 7200000).toISOString() }),
      civilDate: futureDay, status: 'SCHEDULED', publicationStatus: 'RASCUNHO', publishedVisibility: 'BOARD'
    });
  });
  // 1. Missing dependencies (typeRef) for authorized DA -> MISSING_DEPENDENCY
  const ctxMissing = h.read('/act/context', { idAtividade: 'SYN_MISSING_DEPS' }, 'CF_DA').result.data.actions;
  const editMissing = ctxMissing.find(x => x.id === 'edit');
  a.equal(editMissing.enabled, false);
  a.equal(editMissing.reasonCategory, 'MISSING_DEPENDENCY');
  a.match(editMissing.reason, /modelo operacional|tipo canônico/i);

  // 2. Incompatible state (DA trying to realize future activity) -> INCOMPATIBLE_STATE
  const realizeMissing = ctxMissing.find(x => x.id === 'realize');
  a.equal(realizeMissing.enabled, false);
  a.equal(realizeMissing.reasonCategory, 'INCOMPATIBLE_STATE');

  // 3. No institutional competence (DA lacks ATTENDANCE_FINALIZE institutional competence) -> NO_INSTITUTIONAL_COMPETENCE
  const attNoComp = ctxMissing.find(x => x.id === 'attendance');
  a.equal(attNoComp.enabled, false);
  a.equal(attNoComp.reasonCategory, 'NO_INSTITUTIONAL_COMPETENCE');

  // 4. Out of authorized scope (cycle scope excludes CYC_OTHER while board read policy stays open and manage policy is scoped to CYC_2026)
  h.docs['memberAuthzPolicies/POL_DA_READ'] = {
    ...h.docs['memberAuthzPolicies/POL_DA_ACT'],
    id: 'POL_DA_READ',
    capabilities: ['ACTIVITY_BOARD_READ'],
    fieldMasks: { ACTIVITY_BOARD_READ: [] },
    targets: { ...h.docs['memberAuthzPolicies/POL_DA_ACT'].targets, resourceScope: { kind: 'ACTIVITIES' } }
  };
  h.docs['memberAuthzPolicies/POL_DA_ACT'].targets.resourceScope = { kind: 'ACTIVITIES', cycleIds: ['CYC_2026'] };
  const ctxScope = h.read('/act/context', { idAtividade: 'OUT_SCOPE_ACT' }, 'CF_DA').result.data.actions;
  a.equal(ctxScope.find(x => x.id === 'edit').reasonCategory, 'OUT_OF_AUTHORIZED_SCOPE');

  // 5. Expired authorization -> AUTHORIZATION_EXPIRED
  h.docs['commandExecutorRoutes/ACT_FLOW_ACTIVITY_SAVE'] = { id: 'ACT_FLOW_ACTIVITY_SAVE', state: 'ACTIVE', startsAt: h.now - 5000, expiresAt: h.now - 1000, actorUids: ['CF_DA'] };
  const ctxExp = h.read('/act/context', { idAtividade: 'OUT_SCOPE_ACT' }, 'CF_DA').result.data.actions;
  a.equal(ctxExp.find(x => x.id === 'edit').reasonCategory, 'AUTHORIZATION_EXPIRED');

  // 6. Unavailable configuration -> CONFIG_UNAVAILABLE
  h.docs['commandExecutorRoutes/ACT_FLOW_ACTIVITY_SAVE'].state = 'CLOSED';
  h.docs['commandExecutorRoutes/ACT_FLOW_ACTIVITY_SAVE'].expiresAt = h.now + 3600000;
  const ctxCfg = h.read('/act/context', { idAtividade: 'OUT_SCOPE_ACT' }, 'CF_DA').result.data.actions;
  a.equal(ctxCfg.find(x => x.id === 'edit').reasonCategory, 'CONFIG_UNAVAILABLE');
});

test('Scalability benchmarks 1x / 2x / 5x / 10x across historical cycles and single-cycle growth remain O(pageSize) and << 200 KB', () => {
  const historyResults = [];
  for (const mult of [1, 2, 5, 10]) {
    const h = createCycleHarness((docs, { futureDay, pastDay, now, put, ref, basePortalModel }) => {
      for (let c = 1; c < mult; c++) {
        const cid = 'HIST_CYC_' + c;
        put('presentationCycles', cid, { status: 'CLOSED', cycleLabel: 'Historico ' + c, civilStart: '2020-01-01', civilEnd: '2020-12-31' });
        for (let i = 1; i <= 30; i++) {
          const aid = `H_${c}_${String(i).padStart(3, '0')}`;
          put('canonicalActivities', aid, {
            cycleRef: ref('cycle', cid), cycleId: cid, typeRef: ref('activityType', 'TYP_BASE'), typeRevision: 1,
            typeSnapshot: { name: 'Reuniao', portalModel: basePortalModel }, title: 'Hist ' + aid, civilDate: pastDay, status: 'OCCURRED', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS'
          });
        }
      }
      for (let i = 1; i <= 30; i++) {
        const aid = 'CUR_' + String(i).padStart(3, '0');
        put('canonicalActivities', aid, {
          cycleRef: ref('cycle', 'CYC_2026'), cycleId: 'CYC_2026', academicSemesterId: 'SEM_2026_1',
          typeRef: ref('activityType', 'TYP_BASE'), typeRevision: 1,
          typeSnapshot: { name: 'Reuniao', portalModel: basePortalModel }, title: 'Atual ' + aid, civilDate: futureDay, status: 'SCHEDULED', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS'
        });
      }
    });
    const proj = h.project(['activities_cycle_CYC_2026']);
    a(proj.encodedBytes < 200_000);
    a.equal(proj.view.data.admin.data.atividades.length, 15);
    historyResults.push({ scale: mult + 'x', totalActivities: mult * 30, page1Reads: proj.metrics.docReads, page1QueryDocs: proj.metrics.queryDocs, encodedBytes: proj.encodedBytes });
  }
  // Prove Page 1 cost is invariant across 1x..10x historical growth
  a.equal(historyResults[0].page1Reads, historyResults[3].page1Reads);
  a.equal(historyResults[0].page1QueryDocs, historyResults[3].page1QueryDocs);

  const singleCycleResults = [];
  for (const totalInCycle of [30, 60, 150, 300]) {
    const h = createCycleHarness((docs, { futureDay, put, ref, basePortalModel }) => {
      for (let i = 1; i <= totalInCycle; i++) {
        const aid = 'SC_' + String(i).padStart(4, '0');
        put('canonicalActivities', aid, {
          cycleRef: ref('cycle', 'CYC_2026'), cycleId: 'CYC_2026', academicSemesterId: 'SEM_2026_1',
          typeRef: ref('activityType', 'TYP_BASE'), typeRevision: 1,
          typeSnapshot: { name: 'Reuniao', portalModel: basePortalModel }, title: i === totalInCycle ? 'Alvo Final Ciclo ' + i : 'Item ' + i, civilDate: futureDay, status: 'SCHEDULED', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS'
        });
      }
    });
    const fast = h.project(['activities_cycle_CYC_2026']);
    a(fast.encodedBytes < 200_000);
    a.equal(fast.view.data.admin.data.atividades.length, 15);
    for (const sz of [10, 15, 20, 25, 30]) {
      h.docs['institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA'] = {
        schemaVersion: 'institutional-operational-parameter-v1',
        id: 'ATIVIDADES_ITENS_POR_PAGINA',
        mode: 'DIRECT',
        value: sz,
        revision: sz
      };
      const r = h.read('/admin/atividades', { scope: 'CYCLE', cycleId: 'CYC_2026' });
      a.equal(r.result.data.atividades.length, sz);
      a(r.bytes < 200_000);
    }
    h.docs['institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA'].value = 15;
    const foundLast = h.read('/admin/atividades', { scope: 'CYCLE', cycleId: 'CYC_2026', search: 'Alvo Final Ciclo ' + totalInCycle });
    a.deepEqual(foundLast.result.data.atividades.map(x => x.idAtividade), ['SC_' + String(totalInCycle).padStart(4, '0')]);
    singleCycleResults.push({ totalInCycle, fastPage1Reads: fast.metrics.docReads, fastPage1QueryDocs: fast.metrics.queryDocs, fastPage1Bytes: fast.encodedBytes, searchReads: foundLast.metrics.docReads, searchQueryDocs: foundLast.metrics.queryDocs, searchBytes: foundLast.bytes });
  }
  a.equal(singleCycleResults[0].fastPage1QueryDocs, singleCycleResults[3].fastPage1QueryDocs);
  console.log(JSON.stringify({ benchmark: 'activity-cycle-pagination', historyResults, singleCycleResults }));
});

test('Editable activity detail and /atividades/modelos tolerate > 80 cycles (115) and > 80 activity types (85) without SCOPE_TOO_LARGE', () => {
  const h = createCycleHarness((docs, { futureDay, now, put, ref, basePortalModel }) => {
    for (let i = 1; i <= 115; i++) {
      const cid = 'SCALE_CYC_' + String(i).padStart(3, '0');
      put('presentationCycles', cid, {
        status: i === 1 ? 'OPEN' : 'CLOSED',
        cycleLabel: 'Ciclo Escala ' + i,
        civilStart: '2026-01-01',
        civilEnd: '2026-12-31'
      });
    }
    for (let i = 1; i <= 85; i++) {
      const tid = 'SCALE_TYP_' + String(i).padStart(3, '0');
      put('activityTypes', tid, {
        name: 'Tipo Escala ' + i,
        countsAttendance: true,
        countsAbsence: true,
        allowsJustification: true,
        durationMinutes: 60,
        visibility: 'MEMBERS',
        status: i === 1 ? 'ACTIVE' : 'INACTIVE',
        attendancePolicyRef: ref('attendancePolicy', 'POL_ATT'),
        portalModel: basePortalModel
      });
    }
    put('canonicalActivities', 'ACT_EDIT_SCALE', {
      cycleRef: ref('cycle', 'CYC_2026'),
      cycleId: 'CYC_2026',
      academicSemesterId: 'SEM_2026_1',
      typeRef: ref('activityType', 'TYP_BASE'),
      typeRevision: 1,
      typeSnapshot: { name: 'Reuniao Tecnica', countsAttendance: true, durationMinutes: 120, portalModel: basePortalModel },
      title: 'Atividade Editavel > 80 Ciclos',
      location: 'Auditório',
      startsAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
      endsAt: decode({ timestampValue: new Date(now + 7200000).toISOString() }),
      civilDate: futureDay,
      format: 'PRESENCIAL',
      publicationStatus: 'RASCUNHO',
      publishedVisibility: 'BOARD',
      status: 'SCHEDULED'
    });
  });

  const proj = h.project(['activity_ACT_EDIT_SCALE'], 'CF_DA');
  const adminDetail = proj.view.data.admin;
  a.equal(adminDetail.ok, true);
  a.equal(adminDetail.data.atividade.idAtividade, 'ACT_EDIT_SCALE');
  a.equal(adminDetail.data.atividade.podeEditar, true);
  a(adminDetail.data.ciclosDisponiveis.some(c => c.id === 'SCALE_CYC_001'));
  a(adminDetail.data.modelosDisponiveis.some(m => m.idConfig === 'SCALE_TYP_001'));

  const modelsRes = h.read('/atividades/modelos', {}, 'CF_DA');
  a.equal(modelsRes.result.ok, true);
  a(modelsRes.result.data.modelos.some(m => m.idConfig === 'SCALE_TYP_001'));
});

test('cycles_catalog sorts equal (status, civilStart) cycles alphabetically by cycleLabel (pt-BR) before id', () => {
  const h = createCycleHarness((docs, { baseCycle }) => {
    const base = baseCycle ? baseCycle('CYC_2026', '2026-01-01', '2026-12-31') : docs['presentationCycles/CYC_2026'];
    docs['presentationCycles/029e_HEX_REMAIN'] = {
      ...base,
      id: '029e_HEX_REMAIN',
      cycleLabel: 'DEV REMAIN — Ciclo Posterior Alfabético',
      status: 'OPEN',
      civilStart: '2026-01-01',
      civilEnd: '2026-12-31'
    };
    docs['presentationCycles/SYN_ACT_RESTRUCT_CYCLE_20261204'] = {
      ...base,
      id: 'SYN_ACT_RESTRUCT_CYCLE_20261204',
      cycleLabel: 'Ciclo DEV 2026 — Gestão de Atividades',
      status: 'OPEN',
      civilStart: '2026-01-01',
      civilEnd: '2026-12-31'
    };
  });
  const cat = h.project(['cycles_catalog']).view.data;
  const labels = cat.cycles.map(c => c.id);
  const idxSyn = labels.indexOf('SYN_ACT_RESTRUCT_CYCLE_20261204');
  const idxHex = labels.indexOf('029e_HEX_REMAIN');
  a.ok(idxSyn >= 0 && idxHex >= 0, 'both test cycles must appear in catalog');
  a.ok(idxSyn < idxHex, 'SYN_ACT_RESTRUCT_CYCLE_20261204 ("Ciclo DEV 2026...") must sort before 029e_HEX_REMAIN ("DEV REMAIN...")');
});

test('Presentations /v2/apresentacoes/pendencias with incluirOutrosCiclos=true avoids SCOPE_TOO_LARGE across Page 4+ and full-cycle search with 85 units', () => {
  const h = createCycleHarness((docs, { futureDay, put, ref, basePortalModel }) => {
    for (let i = 1; i <= 85; i++) {
      const uidId = 'U_SCALE_' + String(i).padStart(3, '0');
      const aid = 'ACT_SCALE_' + i;
      put('canonicalActivities', aid, {
        cycleRef: ref('cycle', 'CYC_2026'), cycleId: 'CYC_2026', academicSemesterId: 'SEM_2026_1',
        typeRef: ref('activityType', 'TYP_BASE'), typeRevision: 1,
        typeSnapshot: { name: 'Reuniao', portalModel: basePortalModel }, title: 'Sessao Scale ' + i,
        civilDate: futureDay, status: 'SCHEDULED', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS'
      });
      put('presentationSessions', 'S_SC_' + i, { activityRef: ref('activity', aid), cycleRef: ref('cycle', 'CYC_2026'), civilDate: futureDay, slots: [{ slotIndex: 0, unitRef: ref('unit', uidId) }] });
      put('calendarAssignments', 'ASG_SC_' + i, { unitRef: ref('unit', uidId), sessionRef: ref('session', 'S_SC_' + i), status: 'CONFIRMED' });
      put('presentationUnitHeads', uidId, { cycleRef: ref('cycle', 'CYC_2026'), personRef: ref('person', 'PES-000002'), assignmentRef: ref('assignment', 'ASG_SC_' + i), thematicRequestRef: ref('thematic', 'TR_SC_' + i) });
      put('presentationThematicRequests', 'TR_SC_' + i, {
        cycleRef: ref('cycle', 'CYC_2026'), unitRef: ref('unit', uidId), workflowState: 'ANALYSIS',
        candidate: { titleOrObject: i === 85 ? 'Agricultura Marciana Unica' : ('Tema Scale ' + i), summary: 'Resumo', principalAxisRef: ref('policy', 'SYN_AXIS'), materiality: 'SUBSTANTIAL' },
        submittedRevisionRef: ref('validation', 'TV_SC_' + i, 'TR_SC_' + i)
      });
    }
  });

  // Page 1 -> Page 5 with incluirSemPendencias=true, incluirOutrosCiclos=true
  let res = h.readPres('/v2/apresentacoes/pendencias', { scope: 'CYCLE', incluirOutrosCiclos: true, incluirSemPendencias: true });
  a.equal(res.result.data.pendencias.length, 15);
  for (let p = 2; p <= 5; p++) {
    res = h.readPres('/v2/apresentacoes/pendencias', { scope: 'CYCLE', incluirOutrosCiclos: true, incluirSemPendencias: true, cursor: res.result.data.pagination.nextCursor });
    a.equal(res.result.data.pagination.page, p);
  }
  a.equal(res.result.data.pendencias.length, 15);

  // Server search on all cycles for item #85
  const searchRes = h.readPres('/v2/apresentacoes/pendencias', { scope: 'CYCLE', incluirOutrosCiclos: true, incluirSemPendencias: true, search: 'Agricultura Marciana Unica' });
  a.deepEqual(searchRes.result.data.pendencias.map(x => x.idApresentacao), ['APU_U_SCALE_085']);
});
