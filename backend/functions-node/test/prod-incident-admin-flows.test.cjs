'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const env = require('../src/environment.cjs');

const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const clone = v => (v === undefined ? undefined : decode(encode(v)));
const nodeConfig = {
  environment: 'DEV',
  projectId: env.PROJECT,
  database: '(default)',
  host: 'firestore.googleapis.com',
  port: 443
};
const stripRoot = p => (env.ROOT && p.startsWith(env.ROOT + '/')) ? p.slice(env.ROOT.length + 1) : p;

const COMMANDS = [
  'ACTIVITY_SAVE',
  'ACTIVITY_PUBLICATION_SET',
  'ACTIVITY_REALIZE',
  'ACTIVITY_REPLACE',
  'ACTIVITY_ADMIN_REVIEW',
  'THEME_REGULARIZE_ADMIN'
];

function buildIncidentHarness() {
  const f = seed();
  const now = f.now;
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  for (const p of Object.keys(docs)) {
    if (p.startsWith('coreDevAdmins/') || p.startsWith('presentationCycles/') || p.startsWith('canonicalActivities/')) {
      delete docs[p];
    }
  }

  const pastDay = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'America/Cuiaba',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit'
  }).format(new Date(now - 5 * 86400000));

  const put = (col, id, data) => {
    docs[col + '/' + id] = { id, revision: 1, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2', ...data };
  };

  // Diretor Administrativo actor with PRESENTATION_THEME_REVIEW & ACTIVITY_BOARD_READ
  docs['memberRoleCatalog/CARGO-001'] = {
    ...clone(docs['memberRoleCatalog/CARGO-001']),
    id: 'CARGO-001',
    roleKey: 'DIRETOR_ADMINISTRATIVO',
    group: 'DIRETORIA'
  };
  docs['memberFunctions/VIG-001'] = {
    ...clone(docs['memberFunctions/VIG-001']),
    id: 'VIG-001',
    idPessoa: 'PES-000001',
    idCargo: 'CARGO-001',
    scopeKey: 'ADMINISTRACAO'
  };

  // Speaker PES-000012 (historical presentation owner)
  docs['memberIdentities/PES-000012'] = {
    ...clone(docs['memberIdentities/PES-000001']),
    id: 'PES-000012',
    idPessoa: 'PES-000012',
    displayName: 'Palestrante Sintético',
    fullName: 'Palestrante Sintético'
  };
  docs['memberPortalProfiles/PES-000012'] = {
    ...clone(docs['memberPortalProfiles/PES-000001']),
    idPessoa: 'PES-000012',
    displayLabel: 'Palestrante Sintético'
  };

  docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'] = {
    ...clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']),
    id: 'CF_DEV_ACT_POLICY',
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: [
      'PRESENTATION_BOARD_READ',
      'PRESENTATION_THEME_REVIEW',
      'PRESENTATION_PLAN_MANAGE',
      'PRESENTATION_REALIZATION_RECOGNIZE'
    ],
    fieldMasks: {
      PRESENTATION_BOARD_READ: [],
      PRESENTATION_THEME_REVIEW: [],
      PRESENTATION_PLAN_MANAGE: [],
      PRESENTATION_REALIZATION_RECOGNIZE: []
    },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['PRESC_GEAPA_2026', 'PRESENTATIONS_PLAN'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: ['PES-000001', 'PES-000012'],
      allowedResources: [],
      resourceScope: { kind: 'PRESENTATIONS' }
    }
  };
  docs['memberAuthzPolicies/CF_DEV_ACT_BOARD_POLICY'] = {
    ...clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']),
    id: 'CF_DEV_ACT_BOARD_POLICY',
    capabilities: ['ACTIVITY_BOARD_READ'],
    fieldMasks: { ACTIVITY_BOARD_READ: [] },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['ACTIVITIES'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: ['PES-000001'],
      allowedResources: [],
      resourceScope: { kind: 'ACTIVITIES' }
    }
  };
  docs['memberAuthzPolicies/CF_DEV_SELF_POLICY'] = {
    ...clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']),
    id: 'CF_DEV_SELF_POLICY',
    proofKind: 'SELF',
    actorSelector: { kind: 'SELF' },
    capabilities: ['ACTIVITY_AGENDA_READ_SELF', 'PRESENTATION_SELF_READ'],
    fieldMasks: { ACTIVITY_AGENDA_READ_SELF: [], PRESENTATION_SELF_READ: [] },
    targets: {
      ownPerson: true,
      allowedTargetScopes: ['SELF'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [],
      allowedResources: [],
      resourceScope: { kind: 'OWN_ATTENDANCE' }
    }
  };
  const policyIds = ['CF_DEV_ACT_POLICY', 'CF_DEV_ACT_BOARD_POLICY', 'CF_DEV_SELF_POLICY'];

  docs['portalReaderControl/current'] = {
    ...(docs['portalReaderControl/current'] ? clone(docs['portalReaderControl/current']) : {}),
    schemaVersion: 'portal-reader-control-v1',
    enabled: true,
    operationalWrites: true,
    generation: docs['portalReaderControl/current']?.generation || 1,
    startsAt: decode({ timestampValue: new Date(now - 60000).toISOString() }),
    expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() })
  };

  // Cycle GEAPA_2026 + axes + historical policy references
  put('presentationCycles', 'GEAPA_2026', {
    status: 'OPEN',
    cycleLabel: 'Ciclo 2026',
    civilStart: '2026-01-01',
    civilEnd: '2026-12-31',
    academicSemesterRefs: [ref('academicSemester', 'SEM_2026_1')],
    currentConfigRef: ref('config', 'CFG_2026', 'GEAPA_2026')
  });
  docs['presentationCycles/GEAPA_2026/configRevisions/CFG_2026'] = {
    id: 'CFG_2026',
    revision: 1,
    approved: true,
    parameters: {
      planningMode: 'RECOGNIZED_PREAGENDA',
      timezone: 'America/Cuiaba',
      newDateMinimumDays: 30,
      thematicMinimumDays: 20,
      titleMinimumDays: 10,
      principalAxisRequired: true,
      secondaryAxisEnabled: true,
      quota: false,
      early: false,
      shared: false,
      dynamic: false,
      axisRefs: [ref('policy', 'AXIS_1'), ref('policy', 'AXIS_2')],
      ordinaryMaterialRequirementRef: ref('policy', 'MAT_REQ_2026')
    }
  };
  put('academicSemesters', 'SEM_2026_1', {
    label: '2026/1',
    semesterLabel: '2026/1',
    cycleId: 'GEAPA_2026',
    cycleRef: ref('cycle', 'GEAPA_2026'),
    civilStart: '2026-01-01',
    civilEnd: '2026-12-31',
    status: 'ACTIVE'
  });
  put('presentationPolicyReferences', 'AXIS_1', { approved: true, active: true, usage: 'THEMATIC_AXIS', label: 'Eixo 1' });
  put('presentationPolicyReferences', 'AXIS_2', { approved: true, active: true, usage: 'THEMATIC_AXIS', label: 'Eixo 2' });
  put('presentationPolicyReferences', 'MAT_REQ_2026', {
    approved: true,
    active: true,
    usage: 'MATERIAL_REQUIREMENT',
    cycleRef: ref('cycle', 'GEAPA_2026'),
    items: [{ itemId: 'SLIDES', label: 'Slides', required: true }]
  });
  put('presentationCapacityHeads', 'registry', { kind: 'DOMAIN_FENCE', membersEpoch: 1, cycleRegistryEpoch: 1 });
  put('presentationCapacityHeads', 'GEAPA_2026', {
    kind: 'CYCLE',
    cycleRef: ref('cycle', 'GEAPA_2026'),
    state: 'SEALED',
    capacityEpoch: 1,
    synchronizedMembersEpoch: 1,
    synchronizedCycleRegistryEpoch: 1,
    validUntil: decode({ timestampValue: new Date(now + 3600000).toISOString() })
  });
  put('activityAttendanceRegistry', 'current', { epoch: 1 });

  // Out-of-scope historical artifacts linked from activityRealizations (must NOT be fenced by THEME_REGULARIZE_ADMIN)
  docs['activityFrequencyPeriods/PER_2026_1'] = {
    id: 'PER_2026_1',
    revision: 1,
    recordMode: 'HISTORICAL_PARTIAL',
    approved: true,
    label: 'Periodo 2026/1',
    civilStart: '2026-01-01',
    civilEnd: '2026-06-30',
    unit: 'ACTIVITY'
  };
  docs['presentationPolicyReferences/SUM_ATV-2026-1-0005'] = {
    id: 'SUM_ATV-2026-1-0005',
    revision: 1,
    recordMode: 'HISTORICAL_PARTIAL',
    usage: 'HISTORICAL_SUMMARY'
  };
  docs['activityAttendanceCollections/ATV-2026-1-0005'] = {
    id: 'ATV-2026-1-0005',
    revision: 1,
    recordMode: 'NEW_V2',
    activityRef: ref('activity', 'ATV-2026-1-0005'),
    cycleRef: ref('cycle', 'GEAPA_2026'),
    state: 'CLOSED',
    frequencyBasis: { periodRef: ref('frequencyPeriod', 'PER_2026_1') }
  };

  put('activityRealizations', 'rec_b1610e027a0479464b8f521ac8c92e3d', {
    activityRef: ref('activity', 'ATV-2026-1-0005'),
    occurred: true,
    recognized: true,
    occurrenceTemporalObject: { precision: 'DAY', civilDate: pastDay },
    attendanceCollectionRef: ref('attendanceCollection', 'ATV-2026-1-0005'),
    policyRef: ref('policy', 'SUM_ATV-2026-1-0005')
  });

  const basePortalModel = {
    type: 'REUNIAO',
    subtype: 'ORDINARIA',
    group: 'Reuniões',
    description: 'Reunião semanal',
    principalRole: 'Palestrante',
    materialInstructions: 'PDF',
    generatesCertificate: true,
    requiresTitle: true,
    requiresAxis: true,
    allowsSecondaryAxis: true,
    requiresPrincipal: true,
    allowsExternalPrincipal: false,
    allowsMemberPrincipal: true,
    allowsProfessorPrincipal: false,
    requiresPrincipalEmail: false,
    requiresPrincipalInstitution: false,
    requiresMaterial: false,
    showCalendar: true,
    showUpcoming: true,
    reviewBeforePublish: false,
    memberPresentation: true,
    allowedPrincipalTypes: ['MEMBRO'],
    materialExtensions: ['pdf'],
    maxMaterialMb: 10,
    displayOrder: 1
  };
  put('activityTypes', 'TYP_APR', {
    name: 'Apresentação de Membro',
    countsAttendance: true,
    countsAbsence: true,
    allowsJustification: true,
    durationMinutes: 60,
    visibility: 'MEMBERS',
    status: 'ACTIVE',
    portalModel: basePortalModel
  });

  const startMs = Date.parse(pastDay + 'T17:00:00-04:00');
  put('canonicalActivities', 'ATV-2026-1-0001', {
    cycleRef: ref('cycle', 'GEAPA_2026'),
    cycleId: 'GEAPA_2026',
    academicSemesterId: 'SEM_2026_1',
    typeRef: ref('activityType', 'TYP_APR'),
    typeRevision: 1,
    typeSnapshot: { name: 'Apresentação de Membro', countsAttendance: true, durationMinutes: 60, visibility: 'MEMBERS', portalModel: basePortalModel },
    title: 'Apresentação Ciclo Inicial',
    location: 'Sala 1',
    startsAt: decode({ timestampValue: new Date(startMs).toISOString() }),
    endsAt: decode({ timestampValue: new Date(startMs + 3600000).toISOString() }),
    civilDate: pastDay,
    format: 'PRESENCIAL',
    publicationStatus: 'PUBLICADO',
    publishedVisibility: 'MEMBERS',
    status: 'SCHEDULED'
  });

  put('canonicalActivities', 'ATV-2026-1-0005', {
    cycleRef: ref('cycle', 'GEAPA_2026'),
    cycleId: 'GEAPA_2026',
    academicSemesterId: 'SEM_2026_1',
    typeRef: ref('activityType', 'TYP_APR'),
    typeRevision: 1,
    typeSnapshot: { name: 'Apresentação de Membro', countsAttendance: true, durationMinutes: 60, visibility: 'MEMBERS', portalModel: basePortalModel },
    title: 'Apresentação Realizada V2',
    location: 'Auditório',
    startsAt: decode({ timestampValue: new Date(startMs + 86400000).toISOString() }),
    endsAt: decode({ timestampValue: new Date(startMs + 90000000).toISOString() }),
    civilDate: pastDay,
    format: 'PRESENCIAL',
    publicationStatus: 'PUBLICADO',
    publishedVisibility: 'MEMBERS',
    status: 'OCCURRED',
    realizationRef: ref('activityRealization', 'rec_b1610e027a0479464b8f521ac8c92e3d'),
    historicalPresentationRefs: [ref('presentation', 'APR-2026-1-0005')]
  });

  // Historical partial activity without cycleId (unclassified) with hyphenated ID
  docs['canonicalActivities/ATV-0000-0-0002'] = {
    id: 'ATV-0000-0-0002',
    revision: 1,
    recordMode: 'HISTORICAL_PARTIAL',
    sourceSnapshotState: 'PRESENT',
    cycleRef: { resolution: 'NOT_RECONSTRUCTED', evidenceRef: ref('evidence', 'EV_HIST'), dependencies: [] },
    typeSnapshot: { name: 'Histórica', portalModel: { type: 'REUNIAO', subtype: 'HISTORICA' } },
    title: 'Atividade Histórica Sem Ciclo',
    civilDate: '2023-04-10',
    publicationStatus: 'PUBLICADO',
    publishedVisibility: 'MEMBERS',
    status: 'OCCURRED',
    legacyStatus: 'REALIZADA'
  };

  // Existing historical presentation referencing NEW_V2 activity ATV-2026-1-0005
  docs['migrationEvidence/SRC_APR_0005'] = {
    id: 'SRC_APR_0005',
    schemaVersion: 'act-migration-assertion-v1',
    literal: {
      ID_APRESENTACAO: 'APR-2026-1-0005',
      TITULO_APRESENTACAO: '',
      EIXO_TEMATICO_PRINCIPAL: '',
      EIXO_TEMATICO_SECUNDARIO: '',
      STATUS_TITULO_EIXO: 'PENDENTE',
      STATUS_ENVIO_MATERIAL: 'PENDENTE',
      LINK_MATERIAL_APRESENTACAO: ''
    }
  };
  docs['canonicalPresentations/APR-2026-1-0005'] = {
    id: 'APR-2026-1-0005',
    revision: 1,
    recordMode: 'HISTORICAL_PARTIAL',
    sourceSnapshotState: 'PRESENT',
    unitRef: null,
    assignmentRef: null,
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-2026-1-0005') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-000012') },
    cycleRef: { resolution: 'NOT_RECONSTRUCTED', id: null },
    realizationRef: { resolution: 'NOT_RECONSTRUCTED', reason: 'UNVERIFIED' },
    title: '',
    legacyStatus: 'REALIZADA',
    provenanceHead: ref('evidence', 'SRC_APR_0005'),
    evidenceScope: ['MIGRATION']
  };

  docs['commandExecutorRoutes/ACT_FLOW_THEME_REGULARIZE_ADMIN'] = {
    schemaVersion: 'geapa-act-flow-route-v1',
    projectId: env.PROJECT,
    syntheticOnly: true,
    routeId: 'ACT_FLOW_THEME_REGULARIZE_ADMIN',
    commandType: 'ACT.THEME_REGULARIZE_ADMIN',
    state: 'ACTIVE',
    executor: env.EXECUTOR,
    scopeId: 'SYN_SCOPE_PROD_INCIDENT',
    actorUids: ['CF_ADMIN'],
    epoch: 1,
    revision: 1,
    operationIds: [],
    availabilityMode: 'TIMEBOXED',
    maxOperations: 20,
    startsAt: now - 1000,
    expiresAt: now + 3600000
  };
  docs['actFlowExecutorScopes/SYN_SCOPE_PROD_INCIDENT'] = {
    id: 'SYN_SCOPE_PROD_INCIDENT',
    projectId: env.PROJECT,
    synthetic: true,
    revision: 1,
    resourcePaths: ['presentationPolicyReferences/AXIS_1', 'presentationPolicyReferences/AXIS_2'],
    operational: {
      schemaVersion: 'act-cycle-boundary-v1',
      cycleIds: ['GEAPA_2026'],
      readOnlyPaths: [
        'presentationCapacityHeads/registry',
        'activityAttendanceRegistry/current',
        'presentationPolicyReferences/MAT_REQ_2026'
      ],
      commands: ['ACT.THEME_REGULARIZE_ADMIN']
    }
  };

  const resolveField = (obj, path) => path.split('.').reduce((acc, k) => (acc == null ? undefined : acc[k]), obj);
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'query') {
      const col = stripRoot(x.plan.collection);
      const rows = Object.entries(docs)
        .filter(([p, v]) => p.split('/').length === 2 && p.startsWith(col + '/') &&
          (x.plan.filters || []).every(fl => require('node:util').isDeepStrictEqual(resolveField(v, fl.field), decode(fl.value))))
        .sort(([aPath], [bPath]) => aPath.localeCompare(bPath));
      return JSON.stringify(rows.slice(0, x.plan.limit).map(([path, data]) => ({ path, data: encode(data) })));
    }
    if (x.kind === 'get') {
      const p = stripRoot(x.path);
      return JSON.stringify(docs[p] ? encode(docs[p]) : null);
    }
    if (x.kind === 'getAll') {
      return JSON.stringify((x.paths || []).map(rp => {
        const p = stripRoot(rp);
        return docs[p] ? encode(docs[p]) : null;
      }));
    }
    if (x.kind === 'write') return JSON.stringify(null);
    if (x.kind === 'guard' || x.kind === 'inspect') {
      return JSON.stringify({ environment: 'SYNTHETIC_LOCAL', projectId: nodeConfig.projectId, database: '(default)', readSet: [] });
    }
    if (x.kind === 'auditClock' || x.kind === 'preparationClock') return JSON.stringify(now);
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: env.ROOT, executor: 'CANONICAL_READ_ONLY', settings: { commands: COMMANDS, policyIds } });
    throw Error('UNEXPECTED_IO_' + x.kind);
  });

  return { docs, now, domain, policyIds };
}

test('Problem A: flowPortalPrepare for THEME_REGULARIZE_ADMIN fences activityRealization without out-of-scope attendance/policy refs and applies documentaryTheme', () => {
  const h = buildIncidentHarness();
  const baseInput = {
    operationId: '1'.repeat(32),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: 1, thematicRevision: 0 },
    payload: {
      idApresentacao: 'APR-2026-1-0005',
      tituloApresentacao: 'Manejo Integrado em Produção Agropecuária',
      observacoes: 'Regularização documental administrativa com evidência',
      eixoTematicoPrincipal: 'AXIS_1',
      eixoTematicoSecundario: 'AXIS_2',
      confirmed: true,
      motivo: 'Registro administrativo após validação de histórico',
      institutionalEvidence: {
        reference: 'Ata de Reunião 2026-01',
        receivedAt: h.now - 3600000
      }
    }
  };

  const prepared = JSON.parse(h.domain.run(arg => {
    nodeIdentity({ uid: 'CF_ADMIN', expiresAt: arg.now + 120000 });
    return nodeFlowPrepare({ input: arg.input, portal: true });
  }, { input: baseInput, now: h.now }));

  const expectedPaths = prepared.target.expected.map(r => `${r.kind}:${r.id}`);
  a(expectedPaths.includes('activityRealization:rec_b1610e027a0479464b8f521ac8c92e3d'), 'must fence activityRealizations ref');
  a(!expectedPaths.some(p => p.startsWith('attendanceCollection:')), 'must not leak activityAttendanceCollections');
  a(!expectedPaths.some(p => p.startsWith('frequencyPeriod:')), 'must not leak activityFrequencyPeriods');
  a(!expectedPaths.some(p => p === 'policy:SUM_ATV-2026-1-0005'), 'must not leak SUM_ATV policy');

  // Executor scope validation must pass with zero SCOPE_INVALID failures
  h.domain.run(arg => {
    const docMap = Object.fromEntries(arg.docs.map(([p, d]) => [p, codec.decode(d)]));
    const routeDoc = docMap['commandExecutorRoutes/ACT_FLOW_THEME_REGULARIZE_ADMIN'];
    const flowReq = {
      ...arg.request,
      commandType: arg.request.commandType.startsWith('ACT.') ? arg.request.commandType : 'ACT.' + arg.request.commandType
    };
    return f4ActFlowExecutor_().fields(p => docMap[p] || null, flowReq, routeDoc);
  }, {
    docs: Object.entries(h.docs).map(([p, d]) => [p, encode(d)]),
    request: prepared
  });

  // Execute THEME_REGULARIZE_ADMIN and confirm canonical write + axis preservation
  const execOut = decode(JSON.parse(h.domain.run(arg => {
    const docMap = Object.fromEntries(arg.docs.map(([p, d]) => [p, codec.decode(d)]));
    const get = p => docMap[p];
    const M = f4ActivitiesModel_();
    const r = arg.request;
    const identity = { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 };
    const q = f4ActivitiesPipeline_().authorization(get, r, identity, arg.now, identity.expiresAt)[0];
    const access = f4SharedAuthz_().authorize(get, q, arg.now);
    const auth = {
      identity: () => ({
        b: access.binding,
        h: access.actor.h,
        s: get('memberCurrentStates/' + access.binding.idPessoa),
        actor: {
          uid: identity.uid,
          personId: access.binding.idPessoa,
          personRef: M.ref('person', access.binding.idPessoa),
          bindingVersion: access.binding.bindingVersion
        },
        authorityBasis: access.proof
      }),
      ordinary: (g, uid, scope, cap) => {
        f4SharedAuthz_().recheck(g, q, access.proof, arg.now);
        return { g: { entries: { [cap]: access.proof } } };
      }
    };
    const raw = { get: p => ({ data: () => get(p) }), getAll: ps => ps.map(p => ({ data: () => get(p) })) };
    return codec.encode(
      f4ActivitiesCreate_({
        config: nodeConfig,
        db: { transaction: () => { throw Error('NO_REMOTE'); } },
        clock: () => arg.now,
        authority: auth,
        principals: { resolve: () => ({ uid: identity.uid, kind: 'BOARD_ACTOR' }) },
        executionGate: () => {}
      }).plan(raw, {}, f4ActivitiesPipeline_().command(r))
    );
  }, {
    docs: Object.entries(h.docs).map(([p, d]) => [p, encode(d)]),
    request: prepared,
    now: h.now
  })));

  a.equal(execOut.response.businessState, 'COMMIT_APPLIED', JSON.stringify(execOut.response));
  const presWrite = execOut.writes.find(w => w.path === 'canonicalPresentations/APR-2026-1-0005');
  a(presWrite, 'must update canonicalPresentations/APR-2026-1-0005');
  a.equal(presWrite.data.documentaryTheme.titleOrObject, baseInput.payload.tituloApresentacao);
  a.equal(presWrite.data.documentaryTheme.principalAxisRef.id, 'AXIS_1');
  a.equal(presWrite.data.documentaryTheme.secondaryAxisRef.id, 'AXIS_2');
  a.equal(presWrite.data.lastThemeRegularizationRef.kind, 'flow');
  a.equal(presWrite.data.revision, 2);

  // Apply writes to in-memory store and verify stale replay / missing confirmation / revoked policy controls
  for (const w of execOut.writes) {
    if (w && w.path && w.data !== undefined) h.docs[w.path] = w.data;
  }

  // Unconfirmed payload rejects cleanly with 0 writes
  const unconfirmedPrepared = JSON.parse(h.domain.run(arg => {
    nodeIdentity({ uid: 'CF_ADMIN', expiresAt: arg.now + 120000 });
    return nodeFlowPrepare({ input: arg.input, portal: true });
  }, {
    input: {
      ...baseInput,
      operationId: '2'.repeat(32),
      basis: { unitRevision: 2, thematicRevision: 0 },
      payload: { ...baseInput.payload, confirmed: false }
    },
    now: h.now
  }));
  const rejectedOut = decode(JSON.parse(h.domain.run(arg => {
    const docMap = Object.fromEntries(arg.docs.map(([p, d]) => [p, codec.decode(d)]));
    const get = p => docMap[p];
    const M = f4ActivitiesModel_();
    const r = arg.request;
    const identity = { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 };
    const q = f4ActivitiesPipeline_().authorization(get, r, identity, arg.now, identity.expiresAt)[0];
    const access = f4SharedAuthz_().authorize(get, q, arg.now);
    const auth = {
      identity: () => ({ b: access.binding, h: access.actor.h, s: get('memberCurrentStates/' + access.binding.idPessoa), actor: { uid: identity.uid, personId: access.binding.idPessoa, personRef: M.ref('person', access.binding.idPessoa), bindingVersion: access.binding.bindingVersion }, authorityBasis: access.proof }),
      ordinary: (g, uid, scope, cap) => { f4SharedAuthz_().recheck(g, q, access.proof, arg.now); return { g: { entries: { [cap]: access.proof } } }; }
    };
    const raw = { get: p => ({ data: () => get(p) }), getAll: ps => ps.map(p => ({ data: () => get(p) })) };
    return codec.encode(f4ActivitiesCreate_({ config: nodeConfig, db: { transaction: () => { throw Error('NO_REMOTE'); } }, clock: () => arg.now, authority: auth, principals: { resolve: () => ({ uid: identity.uid, kind: 'BOARD_ACTOR' }) }, executionGate: () => {} }).plan(raw, {}, f4ActivitiesPipeline_().command(r)));
  }, { docs: Object.entries(h.docs).map(([p, d]) => [p, encode(d)]), request: unconfirmedPrepared, now: h.now })));
  a.equal(rejectedOut.response.businessState, 'REJECTED');
  a.equal(rejectedOut.writes.length, 0);

  // Revoked policy rejects at preparation with AUTHORIZATION_DENIED
  h.docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'].active = false;
  a.throws(() => {
    h.domain.run(arg => {
      nodeIdentity({ uid: 'CF_ADMIN', expiresAt: arg.now + 120000 });
      return nodeFlowPrepare({ input: arg.input, portal: true });
    }, { input: { ...baseInput, operationId: '3'.repeat(32), basis: { unitRevision: 2, thematicRevision: 0 } }, now: h.now });
  }, /AUTHORIZATION_DENIED/);
});

test('Problem B: cycle and unclassified projections omit detalhesPorId so hyphenated activity IDs pass f4Firestore_().encode without SCHEMA_INVALID while direct read preserves detalhesPorId', () => {
  const h = buildIncidentHarness();

  const rawProject = h.domain.run(arg => {
    nodeIdentity({ uid: 'CF_ADMIN', expiresAt: arg.now + 120000 });
    return nodeProject(['activities_cycle_GEAPA_2026', 'activities_unclassified', 'activities_cycle_select']);
  }, { now: h.now });
  const views = JSON.parse(rawProject);

  for (const viewId of ['activities_cycle_GEAPA_2026', 'activities_unclassified', 'activities_cycle_select']) {
    const viewKey = 'portalReaderViews/CF_ADMIN/items/' + viewId;
    const viewDoc = views[viewKey];
    a(viewDoc, `missing projected view ${viewId}`);
    a.equal(viewDoc.data.bundle.ok, true);
    a.equal('detalhesPorId' in viewDoc.data.bundle.data, false, `${viewId} bundle.data must omit detalhesPorId`);
    a(Array.isArray(viewDoc.data.bundle.data.calendario));
    a(viewDoc.data.bundle.data.pagination);
    a.equal(viewDoc.data.admin.ok, true);
    a(Array.isArray(viewDoc.data.admin.data.atividades));
    a(viewDoc.data.admin.data.opcoesFiltros);

    // Must encode cleanly under both Node firestore codec and canonical Core f4Firestore_().encode (strict field regex)
    a.doesNotThrow(() => encode(viewDoc), `Node encode failed for ${viewId}`);
    a.doesNotThrow(() => h.domain.run(v => f4Firestore_().encode(v), viewDoc), `Core f4Firestore_.encode threw SCHEMA_INVALID for ${viewId}`);
  }

  const cycleView = views['portalReaderViews/CF_ADMIN/items/activities_cycle_GEAPA_2026'];
  a(cycleView.data.bundle.data.calendario.some(item => item.idAtividade === 'ATV-2026-1-0005'));
  a(cycleView.data.bundle.data.calendario.some(item => item.idAtividade === 'ATV-2026-1-0001'));

  const unclassifiedView = views['portalReaderViews/CF_ADMIN/items/activities_unclassified'];
  a(unclassifiedView.data.bundle.data.calendario.some(item => item.idAtividade === 'ATV-0000-0-0002'));

  // Direct read (!projectionPair) must still include detalhesPorId for backward compatibility
  const directBundle = JSON.parse(h.domain.run(arg => {
    nodeIdentity({ uid: 'CF_ADMIN', expiresAt: arg.now + 120000 });
    return nodeActRead({ route: '/atividades/bundle', params: { cycleId: 'GEAPA_2026', page: 1 } });
  }, { now: h.now }));
  const directData = directBundle.data || directBundle;
  a(directData.detalhesPorId && typeof directData.detalhesPorId === 'object');
  a.equal(directData.detalhesPorId['ATV-2026-1-0005'].idAtividade, 'ATV-2026-1-0005');
});
