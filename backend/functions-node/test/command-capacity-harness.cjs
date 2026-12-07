'use strict';

// Diagnostic capacity harness for the 99 canonical commands (89 ACT + 10 Member).
// Uses deterministic in-memory dense synthetic fixtures with strict network isolation.
require('../src/local-network.cjs');
const fs = require('node:fs');
const path = require('node:path');
const { Timestamp } = require('firebase-admin/firestore');

// Block all outbound network traffic including HTTP/HTTPS requests in this harness.
const http = require('node:http');
const https = require('node:https');
const net = require('node:net');
const denyNetwork = () => {
  throw Object.assign(new Error('HARNESS_NETWORK_ISOLATION_VIOLATION'), { code: 'HARNESS_NETWORK_ISOLATION_VIOLATION' });
};
net.Socket.prototype.connect = denyNetwork;
http.request = denyNetwork;
http.get = denyNetwork;
https.request = denyNetwork;
https.get = denyNetwork;
globalThis.fetch = denyNetwork;

const { createDomain } = require('../src/domain.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const {
  ACT_COMMAND_TYPES,
  MEMBER_COMMAND_TYPES,
  COMMAND_TYPES
} = require('../src/canonical-catalogs.cjs');
const { seed } = require('./fixtures.cjs');

const ACT_DEPENDENCY_LIMIT = 48;
const ACT_TARGET_REFS_LIMIT = 32;
const STORE_DOC_CACHE_LIMIT = 720;
const STORE_WRITE_LIMIT = 400;

function makeOpId(index) {
  return String(index + 1).padStart(32, 'a');
}

function ref(kind, id, parent) {
  return { kind, id, ...(parent ? { parent } : {}) };
}

function buildDenseInstitutionalFixture(now = 1796700000000) {
  const f = seed();
  const baseDocs = Object.fromEntries(
    Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })])
  );
  // Adjust timestamps relative to deterministic `now`
  const docs = decode(encode(baseDocs));
  for (const k of Object.keys(docs)) {
    if (k.startsWith('coreDevAdmins/')) delete docs[k];
  }

  const cycleId = 'CYC_DENSE_2026';
  const draftCycleId = 'CYC_DRAFT_2027';
  const configId = 'CFG_DENSE_1';
  const draftConfigId = 'CFG_DRAFT_1';
  const semId = 'SEM_2026_1';
  const sem2Id = 'SEM_2026_2';
  const attPolId = 'POL_ATT_DENSE';
  const typeId = 'TYPE_DENSE_ORD';
  const presTypeId = 'TYPE_DENSE_PRES';
  const axisCodes = ['EIXO_SOLOS', 'EIXO_FITOTECNIA', 'EIXO_FITOPATOLOGIA', 'EIXO_ENTOMOLOGIA', 'EIXO_MAQUINAS', 'EIXO_IRRIGA', 'EIXO_ECONOMIA', 'EIXO_EXTENSAO'];

  // Authority & policies covering all ACT and Member capabilities
  const allActCaps = [
    'ACTIVITY_BOARD_READ', 'ACTIVITY_CONFIG_MANAGE', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE',
    'ACTIVITY_ATTENDANCE_MANAGE', 'ACTIVITY_ATTENDANCE_EXCEPTION_AUTHORIZE', 'ACTIVITY_RECTIFICATION_AUTHORIZE',
    'ACTIVITY_MODEL_AUTHOR', 'ACTIVITY_MODEL_APPROVE', 'ACTIVITY_MODEL_USAGE_MANAGE', 'CYCLE_FREQUENCY_PLAN_MANAGE',
    'PRESENTATION_PLAN_MANAGE', 'PRESENTATION_ACTIVITY_CREATE', 'PRESENTATION_COMPOSITION_MANAGE',
    'PRESENTATION_THEME_REVIEW', 'PRESENTATION_COMPATIBILITY_REVIEW', 'PRESENTATION_PUBLICATION_MANAGE',
    'PRESENTATION_REALIZATION_RECOGNIZE', 'PRESENTATION_DYNAMIC_DECIDE', 'PRESENTATION_MATERIAL_REVIEW',
    'PRESENTATION_MATERIAL_EXCEPTION', 'PRESENTATION_PHOTO_MANAGE', 'PRESENTATION_AXIS_VOTE',
    'PRESENTATION_BOARD_READ'
  ];
  const allSelfActCaps = [
    'ACTIVITY_ATTENDANCE_READ_SELF', 'ACTIVITY_AGENDA_READ_SELF', 'ACTIVITY_JUSTIFICATION_SELF',
    'PRESENTATION_SELF_READ', 'PRESENTATION_THEME_SELF', 'PRESENTATION_CALENDAR_SELF',
    'PRESENTATION_CONTENT_SELF', 'PRESENTATION_DYNAMIC_REQUEST_SELF', 'PRESENTATION_MATERIAL_SUBMIT_SELF',
    'PRESENTATION_PHOTO_SUBMIT_SELF'
  ];
  const allMemberCaps = [
    'MEMBERS_SELF_READ', 'MEMBERS_SELF_UPDATE', 'MEMBERS_PROFILE_CORRECT', 'MEMBERS_INGRESS_EXECUTE',
    'MEMBERS_DISCIPLINE_EXECUTE', 'MEMBERS_VOLUNTARY_REQUEST', 'MEMBERS_VOLUNTARY_EXIT_EXECUTE',
    'MEMBERS_VOLUNTARY_SUSPENSION_EXECUTE', 'MEMBERS_GOVERNANCE_EXECUTE', 'MEMBERS_BINDING_MANAGE'
  ];

  // Dense 45 members
  const memberIds = Array.from({ length: 45 }, (_, i) => 'PES-' + String(900001 + i));
  const actorPersonId = 'PES-000001';
  const partnerPersonId = memberIds[0];

  for (let i = 0; i < memberIds.length; i++) {
    const pid = memberIds[i];
    const linkId = 'VINC_DENSE_' + i;
    docs['memberIdentities/' + pid] = {
      schemaVersion: 'm1-memberIdentities-v1',
      id: pid,
      idPessoa: pid,
      revision: 1,
      origin: 'SYNTHETIC_M1',
      displayName: 'Membro Sintetico ' + i,
      technicalAccount: false,
      active: true
    };
    docs['memberLinks/' + linkId] = {
      schemaVersion: 'm1-memberLinks-v1',
      id: linkId,
      idPessoa: pid,
      revision: 1,
      origin: 'SYNTHETIC_M1',
      type: i < 40 ? 'MEMBRO_EFETIVO' : 'MEMBRO_INGRESSANTE',
      startDate: '2025-01-01',
      endDate: null,
      exitDate: null
    };
    docs['memberPrivateProfiles/' + pid] = {
      schemaVersion: 'm1-memberPrivateProfiles-v2',
      id: pid,
      idPessoa: pid,
      revision: 1,
      origin: 'SYNTHETIC_M1',
      contactEmail: `membro${i}@example.invalid`,
      academicReference: `2026${String(1000 + i)}`
    };
    docs['memberCurrentStates/' + pid] = {
      schemaVersion: 'member-state-v1',
      idPessoa: pid,
      state: i < 40 ? 'MEMBRO_EFETIVO' : 'MEMBRO_INGRESSANTE',
      blocked: false,
      stale: false,
      sourceRevision: 1,
      accessEpoch: 1,
      policyVersion: 1,
      asOf: Timestamp.fromMillis(now - 5000),
      startsAt: Timestamp.fromMillis(now - 86400000),
      validUntil: Timestamp.fromMillis(now + 86400000 * 30),
      egressEndsAtExclusive: null,
      technicalAccount: false
    };
    docs['memberPortalProfiles/' + pid] = {
      schemaVersion: 'member-portal-profile-v1',
      idPessoa: pid,
      revision: 1,
      displayLabel: 'Membro Sintetico ' + i
    };
    docs['memberAuthzSubjects/' + pid] = {
      schemaVersion: 'member-authz-subject-v13',
      idPessoa: pid,
      revision: 1,
      authzEpoch: 1,
      active: true,
      approvalRef: 'SYN_SUBJ',
      updatedAt: Timestamp.fromMillis(now - 5000)
    };
    docs['memberAggregateHeads/' + pid] = {
      schemaVersion: 'm11-head-v1',
      id: pid,
      kind: 'PERSON',
      revision: 1,
      paths: ['memberIdentities/' + pid, 'memberLinks/' + linkId, 'memberPrivateProfiles/' + pid]
    };
  }

  const domain = createDomain(() => 'null');
  const actHash = (v) => JSON.parse(domain.run('v=>f4ActivitiesModel_().hash(v)', v));
  const coreHash = (v) => JSON.parse(domain.run('v=>f4Core_().hash(v)', v));

  // Ensure PES-000001 has issuedAt/expiresAt in future, live DIRECTOR_ADMINISTRATIVO / PRESIDENTE / RH functions & valid policies
  const futureExp = Timestamp.fromMillis(now + 86400000 * 30);
  const pastIss = Timestamp.fromMillis(now - 86400000);
  docs['memberCurrentStates/' + actorPersonId].startsAt = pastIss;
  docs['memberCurrentStates/' + actorPersonId].validUntil = futureExp;
  docs['memberCurrentStates/' + actorPersonId].asOf = Timestamp.fromMillis(now - 1000);

  docs['memberRoleCatalog/CARGO-PRES'] = {
    schemaVersion: 'm1-memberRoleCatalog-v1',
    id: 'CARGO-PRES',
    revision: 1,
    origin: 'SYNTHETIC_M1',
    roleKey: 'PRESIDENTE',
    group: 'DIRETORIA',
    active: true
  };
  docs['memberRoleCatalog/CARGO-RH'] = {
    schemaVersion: 'm1-memberRoleCatalog-v1',
    id: 'CARGO-RH',
    revision: 1,
    origin: 'SYNTHETIC_M1',
    roleKey: 'DIRETOR_RECURSOS_HUMANOS',
    group: 'DIRETORIA',
    active: true
  };
  docs['memberFunctions/VIG-PRES'] = {
    schemaVersion: 'm1-memberFunctions-v1',
    id: 'VIG-PRES',
    revision: 1,
    origin: 'SYNTHETIC_M1',
    idPessoa: actorPersonId,
    idVinculo: 'VINC-001',
    idCargo: 'CARGO-PRES',
    scopeKey: 'PRESIDENCIA',
    idDiretoria: 'DIR-001',
    idTermo: 'TERM-001',
    startDate: '2026-01-01',
    endDatePlanned: '2026-12-31',
    endDateReal: null
  };
  docs['memberFunctions/VIG-RH'] = {
    schemaVersion: 'm1-memberFunctions-v1',
    id: 'VIG-RH',
    revision: 1,
    origin: 'SYNTHETIC_M1',
    idPessoa: actorPersonId,
    idVinculo: 'VINC-001',
    idCargo: 'CARGO-RH',
    scopeKey: 'RECURSOS_HUMANOS',
    idDiretoria: 'DIR-001',
    idTermo: 'TERM-001',
    startDate: '2026-01-01',
    endDatePlanned: '2026-12-31',
    endDateReal: null
  };
  docs['memberAggregateHeads/' + actorPersonId].paths.push('memberFunctions/VIG-PRES', 'memberFunctions/VIG-RH');

  const ownPol = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  ownPol.issuedAt = pastIss;
  ownPol.expiresAt = futureExp;

  const makeActPolicy = (id, roleKey, group, actorScope, caps, targets) => ({
    schemaVersion: 'act-authz-policy-v13',
    id,
    revision: 1,
    active: true,
    origin: 'ACT_CANONICAL_APPROVAL',
    approvalRef: 'SYN_' + id,
    issuedAt: pastIss,
    expiresAt: futureExp,
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey, group, actorScope },
    capabilities: caps,
    fieldMasks: Object.fromEntries(caps.map((c) => [c, []])),
    targets
  });
  const makeSelfActPolicy = (id, caps, kind) => ({
    schemaVersion: 'act-authz-policy-v13',
    id,
    revision: 1,
    active: true,
    origin: 'ACT_CANONICAL_APPROVAL',
    approvalRef: 'SYN_' + id,
    issuedAt: pastIss,
    expiresAt: futureExp,
    proofKind: 'SELF',
    actorSelector: { kind: 'SELF' },
    capabilities: caps,
    fieldMasks: Object.fromEntries(caps.map((c) => [c, []])),
    targets: {
      ownPerson: true,
      allowedTargetScopes: ['SELF'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [],
      allowedResources: [],
      resourceScope: { kind }
    }
  });

  const actPolicyIds = [
    'POL_ACT_ADMIN_ACT',
    'POL_ACT_PRES_ACT',
    'POL_ACT_ADMIN_PRES',
    'POL_ACT_PRES_PRES',
    'POL_ACT_ADMIN_ROOTED',
    'POL_ACT_ADMIN_PROMOTE',
    'POL_ACT_AXIS',
    'POL_ACT_SELF_ATT',
    'POL_ACT_SELF_PRES'
  ];
  const allBoardPersons = [actorPersonId, ...memberIds];

  docs['memberAuthzPolicies/POL_ACT_ADMIN_ACT'] = makeActPolicy(
    'POL_ACT_ADMIN_ACT',
    'DIRETOR_ADMINISTRATIVO',
    'DIRETORIA',
    'ADMINISTRACAO',
    [
      'ACTIVITY_BOARD_READ', 'ACTIVITY_CONFIG_MANAGE', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE',
      'ACTIVITY_ATTENDANCE_EXCEPTION_AUTHORIZE', 'ACTIVITY_MODEL_AUTHOR', 'ACTIVITY_MODEL_APPROVE',
      'ACTIVITY_MODEL_USAGE_MANAGE', 'CYCLE_FREQUENCY_PLAN_MANAGE'
    ],
    {
      ownPerson: false,
      allowedTargetScopes: ['ACTIVITIES'],
      allowedBoards: ['DIR-001'],
      allowedRoles: [],
      allowedPersons: allBoardPersons,
      allowedResources: ['presentationCycles/' + cycleId],
      resourceScope: { kind: 'ACTIVITIES' }
    }
  );
  docs['memberAuthzPolicies/POL_ACT_PRES_ACT'] = makeActPolicy(
    'POL_ACT_PRES_ACT',
    'PRESIDENTE',
    'DIRETORIA',
    'PRESIDENCIA',
    [
      'ACTIVITY_BOARD_READ', 'ACTIVITY_CONFIG_MANAGE', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE',
      'ACTIVITY_RECTIFICATION_AUTHORIZE', 'ACTIVITY_ATTENDANCE_MANAGE', 'ACTIVITY_MODEL_AUTHOR',
      'ACTIVITY_MODEL_APPROVE', 'ACTIVITY_MODEL_USAGE_MANAGE', 'CYCLE_FREQUENCY_PLAN_MANAGE'
    ],
    {
      ownPerson: false,
      allowedTargetScopes: ['ACTIVITIES'],
      allowedBoards: ['DIR-001'],
      allowedRoles: [],
      allowedPersons: allBoardPersons,
      allowedResources: [],
      resourceScope: { kind: 'ACTIVITIES' }
    }
  );
  docs['memberAuthzPolicies/POL_ACT_ADMIN_PRES'] = makeActPolicy(
    'POL_ACT_ADMIN_PRES',
    'DIRETOR_ADMINISTRATIVO',
    'DIRETORIA',
    'ADMINISTRACAO',
    [
      'PRESENTATION_BOARD_READ', 'PRESENTATION_PLAN_MANAGE', 'PRESENTATION_ACTIVITY_CREATE',
      'PRESENTATION_COMPOSITION_MANAGE', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_COMPATIBILITY_REVIEW',
      'PRESENTATION_DYNAMIC_DECIDE', 'PRESENTATION_REALIZATION_RECOGNIZE', 'PRESENTATION_MATERIAL_REVIEW',
      'CYCLE_FREQUENCY_PLAN_MANAGE', 'PRESENTATION_AXIS_VOTE'
    ],
    {
      ownPerson: false,
      allowedTargetScopes: ['PRESENTATIONS_PLAN', 'PRESC_' + cycleId, 'PRESC_' + draftCycleId],
      allowedBoards: ['DIR-001'],
      allowedRoles: [],
      allowedPersons: allBoardPersons,
      allowedResources: [],
      resourceScope: { kind: 'PRESENTATIONS', cycleAccess: 'ALL' }
    }
  );
  docs['memberAuthzPolicies/POL_ACT_PRES_PRES'] = makeActPolicy(
    'POL_ACT_PRES_PRES',
    'PRESIDENTE',
    'DIRETORIA',
    'PRESIDENCIA',
    [
      'PRESENTATION_BOARD_READ', 'PRESENTATION_PLAN_MANAGE', 'PRESENTATION_ACTIVITY_CREATE',
      'PRESENTATION_COMPOSITION_MANAGE', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_COMPATIBILITY_REVIEW',
      'PRESENTATION_DYNAMIC_DECIDE', 'PRESENTATION_REALIZATION_RECOGNIZE', 'PRESENTATION_MATERIAL_REVIEW',
      'PRESENTATION_PHOTO_MANAGE', 'PRESENTATION_PUBLICATION_MANAGE', 'PRESENTATION_OBLIGATION_EVALUATE',
      'PRESENTATION_MATERIAL_EXCEPTION', 'PRESENTATION_RECONSIDERATION_DECIDE',
      'CYCLE_FREQUENCY_PLAN_MANAGE', 'PRESENTATION_AXIS_VOTE'
    ],
    {
      ownPerson: false,
      allowedTargetScopes: ['PRESENTATIONS_PLAN', 'PRESC_' + cycleId, 'PRESC_' + draftCycleId],
      allowedBoards: ['DIR-001'],
      allowedRoles: [],
      allowedPersons: allBoardPersons,
      allowedResources: [],
      resourceScope: { kind: 'PRESENTATIONS', cycleAccess: 'ALL' }
    }
  );
  docs['memberAuthzPolicies/POL_ACT_ADMIN_ROOTED'] = makeActPolicy(
    'POL_ACT_ADMIN_ROOTED',
    'DIRETOR_ADMINISTRATIVO',
    'DIRETORIA',
    'ADMINISTRACAO',
    ['PRESENTATION_PLAN_MANAGE'],
    {
      ownPerson: false,
      allowedTargetScopes: ['PRESC_' + cycleId],
      allowedBoards: ['DIR-001'],
      allowedRoles: [],
      allowedPersons: allBoardPersons,
      allowedResources: [
        'canonicalActivities/ATV_DENSE_IMP',
        'canonicalPresentations/APR_HIST_1',
        'presentationUnitHeads/UNIT_DENSE_0',
        'presentationCycles/' + cycleId,
        'presentationCapacityHeads/' + cycleId,
        'presentationCapacityHeads/registry'
      ],
      resourceScope: { kind: 'PRESENTATIONS', rooted: true }
    }
  );
  docs['memberAuthzPolicies/POL_ACT_ADMIN_PROMOTE'] = makeActPolicy(
    'POL_ACT_ADMIN_PROMOTE',
    'DIRETOR_ADMINISTRATIVO',
    'DIRETORIA',
    'ADMINISTRACAO',
    ['ACTIVITY_MANAGE'],
    {
      ownPerson: false,
      allowedTargetScopes: ['ACTIVITIES', 'PRESC_' + cycleId],
      allowedBoards: ['DIR-001'],
      allowedRoles: [],
      allowedPersons: allBoardPersons,
      allowedResources: [
        'canonicalActivities/ATV_DENSE_IMP',
        'presentationCycles/' + cycleId,
        'activityTypes/' + typeId,
        'academicSemesters/' + semId
      ]
    }
  );
  docs['memberAuthzPolicies/POL_ACT_AXIS'] = makeActPolicy(
    'POL_ACT_AXIS',
    'PRESIDENTE',
    'DIRETORIA',
    'PRESIDENCIA',
    ['PRESENTATION_PLAN_MANAGE', 'PRESENTATION_AXIS_VOTE'],
    {
      ownPerson: false,
      allowedTargetScopes: ['PRESENTATIONS_PLAN'],
      allowedBoards: ['DIR-001'],
      allowedRoles: [],
      allowedPersons: allBoardPersons,
      allowedResources: ['canonicalEditorial/EIXOS_CURRENT']
    }
  );
  docs['memberAuthzPolicies/POL_ACT_SELF_ATT'] = makeSelfActPolicy(
    'POL_ACT_SELF_ATT',
    ['ACTIVITY_ATTENDANCE_READ_SELF', 'ACTIVITY_AGENDA_READ_SELF', 'ACTIVITY_JUSTIFICATION_SELF'],
    'OWN_ATTENDANCE'
  );
  docs['memberAuthzPolicies/POL_ACT_SELF_PRES'] = makeSelfActPolicy(
    'POL_ACT_SELF_PRES',
    [
      'PRESENTATION_SELF_READ', 'PRESENTATION_THEME_SELF', 'PRESENTATION_CALENDAR_SELF',
      'PRESENTATION_CONTENT_SELF', 'PRESENTATION_DYNAMIC_REQUEST_SELF',
      'PRESENTATION_MATERIAL_SUBMIT_SELF', 'PRESENTATION_PHOTO_SUBMIT_SELF', 'PRESENTATION_DRAFT_SELF'
    ],
    'OWN_PRESENTATIONS'
  );

  // Semesters, activity types, attendance policies
  docs['academicSemesters/' + semId] = {
    id: semId, revision: 1, recordMode: 'NEW_V2', label: '2026/1',
    civilStart: '2026-01-01', civilEnd: '2026-06-30', status: 'OPEN', cycleId
  };
  docs['academicSemesters/' + sem2Id] = {
    id: sem2Id, revision: 1, recordMode: 'NEW_V2', label: '2026/2',
    civilStart: '2026-07-01', civilEnd: '2026-12-31', status: 'OPEN'
  };

  docs['activityPolicies/' + attPolId] = {
    id: attPolId, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    approved: true, active: true, opensBeforeMinutes: 30, closesAfterMinutes: 60,
    previousJustificationDays: 2, justificationAfterDays: 5, acceptLateJustification: true,
    frequencyBasis: { periodRef: ref('frequencyPeriod', 'FP_2026_1') }
  };

  docs['activityTypes/' + typeId] = {
    id: typeId, revision: 1, recordMode: 'NEW_V2', name: 'Reuniao Ordinaria',
    countsAttendance: true, countsAbsence: true, durationMinutes: 60, visibility: 'MEMBERS',
    allowsJustification: true, status: 'ACTIVE', attendancePolicyRef: ref('attendancePolicy', attPolId)
  };
  docs['activityTypes/' + presTypeId] = {
    id: presTypeId, revision: 1, recordMode: 'NEW_V2', name: 'Apresentacao Semanal',
    countsAttendance: true, countsAbsence: true, durationMinutes: 60, visibility: 'MEMBERS',
    allowsJustification: true, status: 'ACTIVE', attendancePolicyRef: ref('attendancePolicy', attPolId),
    portalModel: { memberPresentation: true, tituloEixoPosterior: true }
  };

  // Axes & Editorial anchor
  const axisItems = axisCodes.map((code, idx) => ({
    code, label: 'Eixo ' + (idx + 1), description: 'Descricao ' + code, active: true
  }));
  docs['canonicalEditorial/EIXOS_CURRENT'] = {
    id: 'EIXOS_CURRENT', revision: 3, catalogContentId: 'EIXOS_3',
    items: axisItems, contentHash: 'a'.repeat(64)
  };
  docs['canonicalEditorial/EIXOS_DRAFT'] = {
    id: 'EIXOS_DRAFT', revision: 4, baseRevision: 3,
    items: axisItems, contentHash: 'b'.repeat(64), votes: []
  };
  for (const code of axisCodes) {
    docs['presentationPolicyReferences/' + code] = {
      id: code, revision: 1, usage: 'THEMATIC_AXIS', code, active: true, approved: true
    };
  }

  // Policy references & material requirements
  docs['presentationPolicyReferences/POL_CYCLE_DENSE'] = {
    id: 'POL_CYCLE_DENSE', revision: 1, approved: true, active: true, usage: 'CYCLE',
    incidenceRule: 'ORDINARY_FIRST_EFFECTIVATION', cycleRef: ref('cycle', cycleId)
  };
  docs['presentationPolicyReferences/POL_DISC_DENSE'] = {
    id: 'POL_DISC_DENSE', revision: 1, approved: true, active: true, usage: 'ATTENDANCE_DISCIPLINE',
    cycleRef: ref('cycle', cycleId),
    attendanceDiscipline: {
      schemaVersion: 'attendance-discipline-rules-v1',
      normativeReference: 'Art. 15 do Regimento Interno',
      informalBasisPoints: 1000,
      formalBasisPoints: 2000,
      limitBasisPoints: 3000,
      manifestationDays: 5
    }
  };
  docs['presentationPolicyReferences/POL_MAT_PROV'] = {
    id: 'POL_MAT_PROV', revision: 1, approved: true, active: true, usage: 'MATERIAL_PROVIDER',
    cycleRef: ref('cycle', cycleId), provider: 'GOOGLE_CLOUD_STORAGE'
  };
  docs['presentationPolicyReferences/POL_PHOTO_DENSE'] = {
    id: 'POL_PHOTO_DENSE', revision: 1, approved: true, active: true, usage: 'PRESENTATION_PHOTO',
    cycleRef: ref('cycle', cycleId)
  };
  docs['presentationPolicyReferences/POL_UPLOAD_DENSE'] = {
    id: 'POL_UPLOAD_DENSE', revision: 1, approved: true, active: true, usage: 'UPLOAD_MANIFEST',
    cycleRef: ref('cycle', cycleId)
  };
  docs['presentationPolicyReferences/POL_CLOCK_DENSE'] = {
    id: 'POL_CLOCK_DENSE', revision: 1, approved: true, active: true, usage: 'ANALYSIS_CLOCK',
    cycleRef: ref('cycle', cycleId), unit: 'DAYS', amount: 5
  };
  docs['presentationPolicyReferences/POL_RECOG_DENSE'] = {
    id: 'POL_RECOG_DENSE', revision: 1, approved: true, active: true, usage: 'IMPORT_RECOGNITION',
    cycleRef: ref('cycle', cycleId),
    intent: { operationId: 'f'.repeat(32), activityId: 'ATV_DENSE_IMP', variant: 'IMPORTED_ACTIVITY_AND_ATTENDANCE_RECOGNIZED' },
    intentHash: 'c'.repeat(64),
    normativePolicyRef: ref('policy', 'POL_CYCLE_DENSE'),
    sources: [{ ref: ref('policy', 'POL_CYCLE_DENSE') }]
  };

  // Cycle, Config, Capacity
  docs['presentationCapacityHeads/registry'] = {
    id: 'registry', kind: 'DOMAIN_FENCE', schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2',
    revision: 5, membersEpoch: 1, cycleRegistryEpoch: 2, activityEpoch: 3
  };
  docs['activityAttendanceRegistry/current'] = {
    id: 'current', schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2', revision: 5, epoch: 3
  };
  docs['presentationCapacityHeads/' + cycleId] = {
    id: cycleId, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    state: 'SEALED', capacityEpoch: 1, incidenceCoverageRef: ref('assessment', 'ASSESS_DENSE')
  };
  docs['presentationCapacityHeads/' + draftCycleId] = {
    id: draftCycleId, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', draftCycleId),
    state: 'INVALIDATED', capacityEpoch: 0, incidenceCoverageRef: ref('assessment', 'ASSESS_DRAFT')
  };

  docs['presentationCycles/' + cycleId] = {
    id: cycleId, revision: 2, recordMode: 'NEW_V2', status: 'OPEN',
    label: 'Ciclo Denso 2026', civilStart: '2026-01-01', civilEnd: '2026-12-31',
    currentConfigRef: ref('config', configId, cycleId),
    scheduledConfigRef: ref('config', configId, cycleId),
    policyVersionRef: ref('policy', 'POL_CYCLE_DENSE'),
    academicSemesterRefs: [ref('academicSemester', semId), ref('academicSemester', sem2Id)]
  };
  docs[`presentationCycles/${cycleId}/configRevisions/${configId}`] = {
    id: configId, revision: 2, approved: true, cycleRef: ref('cycle', cycleId),
    effectiveFrom: Timestamp.fromMillis(now - 86400000),
    parameters: {
      planningMode: 'INCIDENCE', calendarMode: 'BOARD_INITIAL', timezone: 'America/Cuiaba',
      shared: true, quota: true, dynamic: true, early: false,
      newDateMinimumDays: 7, thematicMinimumDays: 4, titleMinimumDays: 2,
      axisRefs: axisCodes.slice(0, 4).map((c) => ref('policy', c)),
      clockPolicyRef: ref('policy', 'POL_CLOCK_DENSE'),
      ordinaryMaterialRequirementRef: ref('policy', 'POL_MAT_PROV'),
      attendanceDisciplinePolicyRef: ref('policy', 'POL_DISC_DENSE')
    }
  };

  docs['presentationCycles/' + draftCycleId] = {
    id: draftCycleId, revision: 1, recordMode: 'NEW_V2', status: 'DRAFT',
    label: 'Ciclo Rascunho 2027', civilStart: '2027-01-01', civilEnd: '2027-12-31',
    currentConfigRef: ref('config', draftConfigId, draftCycleId),
    policyVersionRef: ref('policy', 'POL_CYCLE_DENSE'),
    academicSemesterRefs: [ref('academicSemester', sem2Id)]
  };
  docs[`presentationCycles/${draftCycleId}/configRevisions/${draftConfigId}`] = {
    id: draftConfigId, revision: 1, approved: true, cycleRef: ref('cycle', draftCycleId),
    effectiveFrom: Timestamp.fromMillis(now + 86400000 * 30),
    parameters: {
      planningMode: 'INCIDENCE', calendarMode: 'BOARD_INITIAL', timezone: 'America/Cuiaba',
      shared: false, quota: true, dynamic: false, early: false,
      newDateMinimumDays: 7, thematicMinimumDays: 4, titleMinimumDays: 2
    }
  };

  docs['presentationCapacityAssessments/ASSESS_DENSE'] = {
    id: 'ASSESS_DENSE', revision: 1, recordMode: 'NEW_V2', schemaVersion: 'act-incidence-coverage-v1',
    state: 'SEALED', complete: true, approved: true, cycleRef: ref('cycle', cycleId),
    configRef: ref('config', configId, cycleId), validUntil: now + 86400000
  };
  docs['presentationCapacityAssessments/ASSESS_DRAFT'] = {
    id: 'ASSESS_DRAFT', revision: 1, recordMode: 'NEW_V2', schemaVersion: 'act-incidence-coverage-v1',
    state: 'SEALED', complete: true, approved: true, cycleRef: ref('cycle', draftCycleId),
    configRef: ref('config', draftConfigId, draftCycleId), validUntil: now + 86400000
  };

  // Quota buckets (8 axes)
  for (const code of axisCodes) {
    const bId = actHash({ cycle: cycleId, axis: code }).slice(0, 32);
    docs['presentationQuotaBuckets/' + bId] = {
      id: bId, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      axisRef: ref('policy', code), limit: 6, occupiedCount: 1,
      heldCount: 1, confirmedCount: 1, realizedCount: 0, epoch: 1, pendingQueueEpoch: 1
    };
  }

  // 20 presentation sessions, 24 unit heads, 20 assignments, 20 presentations
  for (let i = 0; i < 20; i++) {
    const sessId = 'SESS_DENSE_' + i;
    const actId = 'ATV_PRES_DENSE_' + i;
    const unitId = 'UNIT_DENSE_' + i;
    const assignId = 'ASG_DENSE_' + i;
    const presId = 'APR_DENSE_' + i;
    const obId = 'OBL_DENSE_' + i;
    const pid = i === 0 ? actorPersonId : memberIds[i % memberIds.length];
    const axisCode = axisCodes[i % axisCodes.length];
    const civilDate = `2026-11-${String(10 + (i % 18)).padStart(2, '0')}`;

    docs['presentationSessions/' + sessId] = {
      id: sessId, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      activityRef: ref('activity', actId), civilDate,
      config: { capacity: 2, destination: 'ORDINARY' },
      slots: [{ unitRef: ref('unit', unitId), assignmentRef: ref('assignment', assignId) }]
    };
    docs['canonicalActivities/' + actId] = {
      id: actId, revision: 2, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      typeRef: ref('activityType', presTypeId), presentationSessionRef: ref('session', sessId),
      status: i < 5 ? 'OCCURRED' : 'SCHEDULED', civilDate,
      startsAt: now + (i + 1) * 86400000, endsAt: now + (i + 1) * 86400000 + 3600000,
      publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS',
      realizationRef: i < 5 ? ref('activityRealization', 'AREAL_' + i) : null
    };
    docs['activityAttendanceCollections/' + actId] = {
      id: actId, revision: 2, recordMode: 'NEW_V2', activityRef: ref('activity', actId),
      policyRef: ref('attendancePolicy', attPolId), state: 'OPEN', rosterCount: 45
    };
    docs['presentationObligations/' + obId] = {
      id: obId, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      personRef: ref('person', pid), unitRef: ref('unit', unitId), incidenceState: 'INCIDENT'
    };
    docs['presentationUnitHeads/' + unitId] = {
      id: unitId, revision: 2, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      personRef: ref('person', pid), obligationRef: ref('obligation', obId),
      assignmentRef: ref('assignment', assignId), presentationRef: ref('presentation', presId),
      thematicRequestRef: ref('thematic', 'THM_DENSE_' + i),
      dynamicOccupancyRef: ref('dynamic', 'DYN_DENSE_' + i),
      principalAxisRef: ref('policy', axisCode)
    };
    docs['calendarAssignments/' + assignId] = {
      id: assignId, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      unitRef: ref('unit', unitId), sessionRef: ref('session', sessId),
      personRef: ref('person', pid), status: 'CONFIRMED', createdAt: Timestamp.fromMillis(now - 50000 + i * 100)
    };
    docs['canonicalPresentations/' + presId] = {
      id: presId, revision: 2, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      unitRef: ref('unit', unitId), personRef: ref('person', pid),
      activityRef: { resolution: 'RESOLVED', ref: ref('activity', actId) },
      principalAxisRef: ref('policy', axisCode),
      materialRequirementRef: ref('requirement', 'REQ_DENSE_' + i),
      photoPolicyRef: ref('policy', 'POL_PHOTO_DENSE'),
      realizationRef: ref('realization', 'PREAL_DENSE_' + i)
    };
    docs['presentationThematicRequests/THM_DENSE_' + i] = {
      id: 'THM_DENSE_' + i, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      unitRef: ref('unit', unitId), personRef: ref('person', pid),
      principalAxisRef: ref('policy', axisCode), workflowState: 'WAITING',
      priorityBasis: { completeAt: now - 10000 + i * 100 }
    };
    docs['presentationDynamicOccupancies/DYN_DENSE_' + i] = {
      id: 'DYN_DENSE_' + i, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      unitRef: ref('unit', unitId), personRef: ref('person', pid), state: 'ACTIVE'
    };
    docs['presentationMaterialRequirements/REQ_DENSE_' + i] = {
      id: 'REQ_DENSE_' + i, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      presentationRef: ref('presentation', presId), uploadPolicyRef: ref('policy', 'POL_UPLOAD_DENSE'),
      currentSubmissionRef: ref('submission', 'SUB_DENSE_' + i),
      currentReviewRef: ref('review', 'REV_DENSE_' + i)
    };
    docs['presentationMaterialSubmissions/SUB_DENSE_' + i] = {
      id: 'SUB_DENSE_' + i, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      presentationRef: ref('presentation', presId), requirementRef: ref('requirement', 'REQ_DENSE_' + i),
      correctionOpportunityRef: ref('opportunity', 'OPP_DENSE_' + i)
    };
    docs['presentationMaterialReviews/REV_DENSE_' + i] = {
      id: 'REV_DENSE_' + i, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      presentationRef: ref('presentation', presId), submissionRef: ref('submission', 'SUB_DENSE_' + i)
    };
    docs['presentationCorrectionOpportunities/OPP_DENSE_' + i] = {
      id: 'OPP_DENSE_' + i, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      presentationRef: ref('presentation', presId), requirementRef: ref('requirement', 'REQ_DENSE_' + i),
      correctionRequestRef: ref('flow', 'CREQ_DENSE_' + i)
    };
    docs['publicPresentations/' + presId] = {
      publicId: presId, revision: 1, published: true, sanitized: true, cycleId
    };
    docs['presentationRealizations/PREAL_DENSE_' + i] = {
      id: 'PREAL_DENSE_' + i, revision: 1, recordMode: 'NEW_V2', presentationRef: ref('presentation', presId)
    };
    docs['activityRealizations/AREAL_' + i] = {
      id: 'AREAL_' + i, revision: 1, recordMode: 'NEW_V2', activityRef: ref('activity', actId), recognized: true
    };
  }

  // Extra 4 unassigned unit heads (20..23)
  for (let i = 20; i < 24; i++) {
    docs['presentationUnitHeads/UNIT_DENSE_' + i] = {
      id: 'UNIT_DENSE_' + i, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      personRef: ref('person', memberIds[i]), obligationRef: ref('obligation', 'OBL_DENSE_0')
    };
  }

  // Ordinary dense activity with 45 attendance rows & justification & rectification proposal & window
  const ordActId = 'ATV_ORD_DENSE_0';
  docs['canonicalActivities/' + ordActId] = {
    id: ordActId, revision: 2, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    typeRef: ref('activityType', typeId), status: 'SCHEDULED', civilDate: '2026-11-20',
    startsAt: now + 86400000, endsAt: now + 86400000 + 3600000,
    publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS'
  };
  docs['canonicalActivities/ATV_DENSE_IMP'] = {
    id: 'ATV_DENSE_IMP', revision: 1, recordMode: 'HISTORICAL_PARTIAL', cycleRef: ref('cycle', cycleId),
    typeRef: ref('activityType', typeId), status: 'OCCURRED', civilDate: '2026-05-10',
    provenanceHead: ref('evidence', 'EVID_IMP_1'),
    historicalPresentationRefs: [ref('presentation', 'APR_HIST_1')],
    administrativeReview: { cycleRef: ref('cycle', cycleId) }
  };
  docs['migrationEvidence/EVID_IMP_1'] = { id: 'EVID_IMP_1', revision: 1, sourceId: 'LEGACY_1' };
  docs['canonicalPresentations/APR_HIST_1'] = {
    id: 'APR_HIST_1', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
    cycleRef: ref('cycle', cycleId), personRef: { resolution: 'RESOLVED', ref: ref('person', actorPersonId) },
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV_DENSE_IMP') },
    provenanceHead: ref('evidence', 'EVID_IMP_1')
  };
  docs['activityAttendanceCollections/' + ordActId] = {
    id: ordActId, revision: 3, recordMode: 'NEW_V2', activityRef: ref('activity', ordActId),
    policyRef: ref('attendancePolicy', attPolId), state: 'OPEN', rosterCount: 45,
    exceptionalWindowRefs: [ref('exceptionalWindow', 'WIN_DENSE_0')]
  };
  const ownAttId = 'a_' + actHash({ activity: ordActId, person: actorPersonId }).slice(0, 32);
  docs['activityAttendance/' + ownAttId] = {
    id: ownAttId, revision: 1, recordMode: 'NEW_V2', activityRef: ref('activity', ordActId),
    personRef: ref('person', actorPersonId), ownerPersonRef: actorPersonId,
    membershipRef: ref('membership', 'VINC-001'), status: 'ABSENT'
  };
  docs['activityAttendance/ATT_DENSE_0'] = {
    id: 'ATT_DENSE_0', revision: 1, recordMode: 'NEW_V2', activityRef: ref('activity', ordActId),
    personRef: ref('person', actorPersonId), ownerPersonRef: actorPersonId,
    membershipRef: ref('membership', 'VINC-001'), status: 'ABSENT'
  };
  docs['activityJustifications/JUST_DENSE_0'] = {
    id: 'JUST_DENSE_0', revision: 1, recordMode: 'NEW_V2', state: 'PENDING',
    activityRef: ref('activity', ordActId), attendanceRef: ref('attendance', ownAttId),
    personRef: ref('person', actorPersonId)
  };
  docs['activityExceptionalJustificationWindows/WIN_DENSE_0'] = {
    id: 'WIN_DENSE_0', revision: 1, recordMode: 'NEW_V2', status: 'OPEN',
    activityRefs: [ref('activity', ordActId)], personRefs: [ref('person', actorPersonId)]
  };
  docs['activityRectificationProposals/RECT_DENSE_0'] = {
    id: 'RECT_DENSE_0', revision: 1, recordMode: 'NEW_V2', state: 'PENDING',
    activityRef: ref('activity', ordActId), cycleRef: ref('cycle', cycleId)
  };
  docs['activityAttendanceRosters/ROSTER_DENSE_0'] = {
    id: 'ROSTER_DENSE_0', revision: 1, recordMode: 'NEW_V2', activityRef: ref('activity', ordActId),
    state: 'SEALED', complete: true, memberIds
  };

  // Flow cases (multi-move calendar change & joint composition)
  const makeFlowMoves = (n) => Array.from({ length: n }, (_, i) => ({
    unitRef: ref('unit', 'UNIT_DENSE_' + i),
    fromSessionRef: ref('session', 'SESS_DENSE_' + i),
    toSessionRef: ref('session', 'SESS_DENSE_' + ((i + 1) % 20))
  }));
  docs['presentationFlowCases/FLOW_CHANGE_6'] = {
    id: 'FLOW_CHANGE_6', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    moves: makeFlowMoves(6)
  };
  docs['presentationFlowCases/FLOW_CHANGE_14'] = {
    id: 'FLOW_CHANGE_14', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    moves: makeFlowMoves(14)
  };
  docs['presentationFlowCases/FLOW_JOINT_0'] = {
    id: 'FLOW_JOINT_0', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    kind: 'JOINT_PROPOSAL',
    unitRefs: [ref('unit', 'UNIT_DENSE_0'), ref('unit', 'UNIT_DENSE_1')],
    sessionRef: ref('session', 'SESS_DENSE_0')
  };
  docs['presentationFlowCases/DYN_PROP_0'] = {
    id: 'DYN_PROP_0', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    kind: 'DYNAMIC_PROPOSAL', state: 'OPEN', unitRef: ref('unit', 'UNIT_DENSE_0')
  };
  docs['presentationFlowCases/CREQ_DENSE_0'] = {
    id: 'CREQ_DENSE_0', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    personRef: ref('person', actorPersonId), ownerPersonRef: actorPersonId,
    kind: 'MATERIAL_CORRECTION_REQUEST', state: 'OPEN', presentationRef: ref('presentation', 'APR_DENSE_0'),
    reviewRef: ref('review', 'REV_DENSE_0')
  };

  // Draft, Outbox, Artifacts, Receipts
  docs['presentationUserDrafts/DRAFT_DENSE_0'] = { id: 'DRAFT_DENSE_0', revision: 1, ownerUid: 'CF_ADMIN', ownerPersonRef: actorPersonId };
  docs['jobOutbox/OUTBOX_PHOTO_0'] = {
    id: 'OUTBOX_PHOTO_0', revision: 1, effectKind: 'FILE_CREATE', targetRef: ref('presentation', 'APR_DENSE_0'),
    state: 'PENDING', operation: 'FILE_UPLOAD_REQUEST', ownerPersonRef: actorPersonId
  };
  docs['presentationArtifacts/ART_DENSE_0'] = { id: 'ART_DENSE_0', revision: 1, presentationRef: ref('presentation', 'APR_DENSE_0') };
  docs['presentationMaterialReceipts/RCP_DENSE_0'] = { id: 'RCP_DENSE_0', revision: 1, presentationRef: ref('presentation', 'APR_DENSE_0') };

  // Dynamic policy references with many refs
  docs['presentationPolicyReferences/MANIFEST_DENSE'] = {
    id: 'MANIFEST_DENSE', revision: 1, cycleRef: ref('cycle', cycleId)
  };
  docs['presentationPolicyReferences/MANIFEST_CREQ'] = {
    id: 'MANIFEST_CREQ', revision: 1, presentationRef: ref('presentation', 'APR_DENSE_0')
  };

  // Member command supporting docs (attendance case, voluntary request, enrollment, approval, correction)
  const reqId = 'b'.repeat(32);
  const enrId = 'd'.repeat(32);
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1',
    enabled: true,
    approvalRef: 'APPR_PORTAL_DENSE',
    commands: [
      'members.attendance.record',
      'members.discipline.dismiss',
      'members.self.update',
      'members.profile.correct',
      'members.ingress.execute',
      'members.voluntary.submit',
      'members.voluntary.review',
      'members.membership.voluntaryExit'
    ],
    policyIds: ['SYN_POLICY', 'POL_MEMBER_ALL']
  };
  docs['memberAuthzPolicies/POL_MEMBER_ADMIN'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_MEMBER_ADMIN',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APPR_M_ADMIN',
    issuedAt: pastIss,
    expiresAt: futureExp,
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: ['MEMBERS_PROFILE_CORRECT', 'MEMBERS_INGRESS_EXECUTE'],
    fieldMasks: {
      MEMBERS_PROFILE_CORRECT: ['displayName', 'preferredName', 'contactEmail'],
      MEMBERS_INGRESS_EXECUTE: []
    },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['ADMINISTRACAO'],
      allowedBoards: ['DIR-001'],
      allowedRoles: [],
      allowedPersons: [actorPersonId, ...memberIds],
      allowedResources: [],
      commandScopes: ['PROFILE_CORRECTION', 'ADMINISTRATIVE_INGRESS']
    }
  };
  docs['memberAuthzPolicies/POL_MEMBER_RH_VOLUNTARY'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_MEMBER_RH_VOLUNTARY',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APPR_M_RH',
    issuedAt: pastIss,
    expiresAt: futureExp,
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
    capabilities: ['MEMBERS_VOLUNTARY_EXIT_EXECUTE', 'MEMBERS_VOLUNTARY_SUSPENSION_EXECUTE'],
    fieldMasks: {
      MEMBERS_VOLUNTARY_EXIT_EXECUTE: [],
      MEMBERS_VOLUNTARY_SUSPENSION_EXECUTE: []
    },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['RECURSOS_HUMANOS'],
      allowedBoards: ['DIR-001'],
      allowedRoles: [],
      allowedPersons: [actorPersonId, ...memberIds],
      allowedResources: [],
      commandScopes: ['VOLUNTARY_REVIEW']
    }
  };
  docs['memberAuthzPolicies/POL_MEMBER_SELF_UPDATE'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_MEMBER_SELF_UPDATE',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APPR_M_SELF',
    issuedAt: pastIss,
    expiresAt: futureExp,
    proofKind: 'SELF',
    actorSelector: { kind: 'SELF' },
    capabilities: ['MEMBERS_SELF_UPDATE', 'MEMBERS_VOLUNTARY_REQUEST'],
    fieldMasks: { MEMBERS_SELF_UPDATE: ['preferredName'], MEMBERS_VOLUNTARY_REQUEST: [] },
    targets: {
      ownPerson: true,
      allowedTargetScopes: [],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [],
      allowedResources: [],
      commandScopes: ['OWN_MEMBER_RESOURCES']
    }
  };
  docs['memberOperationalConfig/portal'].policyIds = ['POL_MEMBER_ADMIN', 'POL_MEMBER_RH_VOLUNTARY', 'POL_MEMBER_SELF_UPDATE'];

  const caseId = JSON.parse(domain.run((a) => f4MemberAttendanceCases_().caseId(a.pid, a.cid), { pid: partnerPersonId, cid: cycleId }));
  docs['memberExplicitGrants/GRANT_RH_DENSE'] = {
    schemaVersion: 'member-explicit-grant-v13',
    id: 'GRANT_RH_DENSE',
    revision: 1,
    active: true,
    uid: 'CF_ADMIN',
    idPessoa: actorPersonId,
    bindingVersion: 1,
    subjectEpoch: 1,
    origin: 'SYNTHETIC_TEST',
    environment: 'DEV',
    runId: 'RUN_DENSE',
    issuerRef: 'DIR-001',
    approvalRef: 'APPR_GRANT',
    issuedAt: pastIss,
    expiresAt: futureExp,
    actorScopes: ['RECURSOS_HUMANOS'],
    capabilities: ['MEMBERS_DISCIPLINE_EXECUTE'],
    fieldMasks: { MEMBERS_DISCIPLINE_EXECUTE: [] },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['RECURSOS_HUMANOS'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [partnerPersonId],
      allowedResources: [
        `memberAttendanceCases/${caseId}`,
        'memberLinks/VINC_DENSE_0',
        `memberEvents/EVT_${makeOpId(204)}`
      ],
      commandScopes: ['ATTENDANCE_RH']
    }
  };
  docs['memberExplicitGrants/GRANT_BIND_DENSE'] = {
    schemaVersion: 'member-explicit-grant-v13',
    id: 'GRANT_BIND_DENSE',
    revision: 1,
    active: true,
    uid: 'CF_ADMIN',
    idPessoa: actorPersonId,
    bindingVersion: 1,
    subjectEpoch: 1,
    origin: 'SYNTHETIC_TEST',
    environment: 'DEV',
    runId: 'RUN_DENSE',
    issuerRef: 'DIR-001',
    approvalRef: 'APPR_BIND',
    issuedAt: pastIss,
    expiresAt: futureExp,
    actorScopes: ['ADMINISTRACAO'],
    capabilities: ['MEMBERS_BINDING_MANAGE'],
    fieldMasks: { MEMBERS_BINDING_MANAGE: [] },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['ADMINISTRACAO'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [partnerPersonId],
      allowedResources: [
        'memberAuthBindings/UID_NEW_BIND',
        'portalUsers/UID_NEW_BIND',
        'portalAccessStatus/UID_NEW_BIND'
      ],
      commandScopes: ['ACCOUNT_BINDING']
    }
  };
  docs['memberBindingAdminControl/current'] = {
    schemaVersion: 'member-binding-admin-control-v1',
    enabled: true,
    projectId: 'geapa-convergencia-dev',
    revision: 1,
    grantIds: ['GRANT_BIND_DENSE']
  };
  docs['memberBindingVerifications/' + makeOpId(299)] = {
    schemaVersion: 'member-binding-verification-v1',
    operationId: makeOpId(299),
    ownerUid: 'CF_ADMIN',
    personId: partnerPersonId,
    personRevision: 1,
    projectId: 'geapa-convergencia-dev',
    expiresAt: Timestamp.fromMillis(now + 3600000),
    account: { uid: 'UID_NEW_BIND', email: 'novo.bind@example.invalid', emailVerified: true, disabled: false, providerIds: ['google.com'] }
  };
  docs['memberOperationalConfig/portal'].disciplineGrantIds = ['GRANT_RH_DENSE'];

  docs['memberAttendanceCases/' + caseId] = {
    schemaVersion: 'member-attendance-case-v1',
    id: caseId,
    personId: partnerPersonId,
    linkId: 'VINC_DENSE_0',
    cycleId,
    revision: 1,
    state: 'OPEN',
    disciplineSnapshot: {
      policyId: 'POL_DISC_DENSE',
      policyRevision: 1,
      configId,
      rules: docs['presentationPolicyReferences/POL_DISC_DENSE'].attendanceDiscipline
    },
    manifestationEndsAtExclusive: '2026-11-10T00:00:00.000Z',
    history: [
      {
        operationId: makeOpId(401),
        action: 'INFORMAL_WARNING',
        occurrenceDate: '2026-10-01',
        recordedAt: Timestamp.fromMillis(now - 86400000 * 30),
        actorUid: 'CF_ADMIN',
        reason: 'Aviso informal sintetico.',
        documentReference: '',
        decisionRef: 'DEC_INF_1',
        evidenceRefs: ['MVE_' + makeOpId(401)],
        policyId: 'POL_DISC_DENSE',
        policyRevision: 1,
        configId,
        normativeReference: 'Art. 15 do Regimento Interno'
      },
      {
        operationId: makeOpId(402),
        action: 'FORMAL_WARNING',
        occurrenceDate: '2026-10-15',
        recordedAt: Timestamp.fromMillis(now - 86400000 * 20),
        actorUid: 'CF_ADMIN',
        reason: 'Advertencia formal sintetica.',
        documentReference: 'DOC_F_1',
        decisionRef: 'DEC_FOR_1',
        evidenceRefs: ['MVE_' + makeOpId(402)],
        policyId: 'POL_DISC_DENSE',
        policyRevision: 1,
        configId,
        normativeReference: 'Art. 15 do Regimento Interno'
      },
      {
        operationId: makeOpId(403),
        action: 'COMMUNICATION',
        occurrenceDate: '2026-11-01',
        recordedAt: Timestamp.fromMillis(now - 86400000 * 10),
        actorUid: 'CF_ADMIN',
        reason: 'Comunicado formal sintetico.',
        documentReference: 'DOC_C_1',
        decisionRef: 'DEC_COM_1',
        evidenceRefs: ['MVE_' + makeOpId(403)],
        policyId: 'POL_DISC_DENSE',
        policyRevision: 1,
        configId,
        normativeReference: 'Art. 15 do Regimento Interno'
      }
    ]
  };
  docs['memberVoluntaryRequests/' + reqId] = {
    schemaVersion: 'member-voluntary-request-v1',
    id: reqId,
    revision: 2,
    personId: partnerPersonId,
    linkId: 'VINC_DENSE_0',
    modality: 'DESLIGAMENTO_APOS_HOMOLOGACAO',
    status: 'EM_ANALISE',
    reason: 'Solicitacao sintetica para ensaio de capacidade.',
    semesterId: null,
    semesterEndSnapshot: null,
    minutesSnapshot: {
      parametroId: 'DESLIGAMENTO_VOLUNTARIO_DECISAO_FINAL_EXIGE_ATA',
      valor: false, tipoValor: 'BOOLEANO', unidade: 'NAO_APLICAVEL',
      baseLegal: 'REGIMENTO_INTERNO', vigente: true, moduloSistema: 'MEMBROS'
    },
    policyRevision: 1,
    createdAt: Timestamp.fromMillis(now - 5000),
    updatedAt: Timestamp.fromMillis(now - 1000),
    createdByUid: 'CF_ADMIN',
    history: [{ action: 'SUBMIT', actorUid: 'CF_ADMIN', at: Timestamp.fromMillis(now - 5000), before: null, after: 'RECEBIDO', note: '' }],
    decision: null,
    submission: { reasonCategory: 'PESSOAL', documentReference: 'DOC-1', acknowledged: true, version: 'PORTAL_VINCULO_V2' }
  };
  docs['memberVoluntaryIndexes/' + partnerPersonId] = {
    schemaVersion: 'member-voluntary-index-v1',
    personId: partnerPersonId,
    revision: 1,
    activeRequestId: reqId,
    requestIds: [reqId]
  };
  docs['memberOperationalConfig/voluntaryExit'] = {
    schemaVersion: 'member-voluntary-policy-v1',
    revision: 1,
    enabled: true,
    minutes: docs['memberVoluntaryRequests/' + reqId].minutesSnapshot,
    presentationBlockDays: 0,
    approvalRef: 'APPR_VOL_EXIT',
    source: { document: 'regimento' }
  };
  docs['memberOperationalConfig/registration'] = {
    schemaVersion: 'member-registration-policy-v1',
    revision: 1,
    enabled: true,
    stagedEnrollment: true,
    exceptionalDirectAdmission: false,
    invitationLifetimeHours: 72,
    courseIds: ['AGRONOMIA_UFMT_SINOP'],
    semesterIds: [semId],
    interestAxisIds: axisCodes.slice(0, 3)
  };
  docs['memberCourseCatalog/AGRONOMIA_UFMT_SINOP'] = {
    schemaVersion: 'member-course-v1',
    id: 'AGRONOMIA_UFMT_SINOP',
    revision: 1,
    name: 'Agronomia - UFMT Sinop',
    active: true
  };
  docs['memberMunicipalityCatalog/5107909'] = {
    id: '5107909',
    active: true,
    countryCode: 'BR',
    stateCode: 'MT',
    name: 'Sinop'
  };
  const candEmail = 'candidato.denso@example.invalid';
  const candRga = '202699999';
  const candEmailClaimId = coreHash({ kind: 'EMAIL', value: candEmail });
  const candRgaClaimId = coreHash({ kind: 'RGA', value: candRga });
  const apprId = 'AP_' + coreHash({ email: candEmail, rga: candRga }).slice(0, 40);
  docs['memberIdentifiers/ID_CAND_EMAIL'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'ID_CAND_EMAIL',
    revision: 1,
    origin: 'SYNTHETIC_M1',
    idPessoa: 'P_' + enrId,
    kind: 'EMAIL',
    value: candEmail,
    active: true
  };
  docs['memberIdentifiers/ID_CAND_RGA'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'ID_CAND_RGA',
    revision: 1,
    origin: 'SYNTHETIC_M1',
    idPessoa: 'P_' + enrId,
    kind: 'RGA',
    value: candRga,
    active: true
  };
  docs['memberIdentifierClaims/' + candEmailClaimId] = {
    schemaVersion: 'member-identifier-claim-v1',
    id: candEmailClaimId,
    identifierId: 'ID_CAND_EMAIL',
    idPessoa: 'P_' + enrId,
    active: true
  };
  docs['memberIdentifierClaims/' + candRgaClaimId] = {
    schemaVersion: 'member-identifier-claim-v1',
    id: candRgaClaimId,
    identifierId: 'ID_CAND_RGA',
    idPessoa: 'P_' + enrId,
    active: true
  };
  docs['memberAdmissionApprovals/' + apprId] = {
    schemaVersion: 'member-admission-approval-v1',
    id: apprId,
    revision: 1,
    active: true,
    personId: 'P_' + enrId,
    enrollmentId: enrId,
    registrationDigest: coreHash({ email: candEmail, rga: candRga }),
    reference: 'APPR_ENR_1',
    approvedBy: actorPersonId,
    approvedOn: '2026-01-10',
    membershipType: 'MEMBRO_INGRESSANTE'
  };
  docs['memberAdmissionApprovalIndexes/' + apprId] = {
    schemaVersion: 'member-admission-approval-index-v1',
    id: apprId,
    revision: 1,
    registrationDigest: coreHash({ email: candEmail, rga: candRga }),
    approvalIds: [apprId]
  };
  docs['institutionalNormApprovals/NORM_APPR_DENSE'] = {
    schemaVersion: 'institutional-norm-approval-v1',
    id: 'NORM_APPR_DENSE',
    revision: 1,
    active: true,
    normId: 'REG_INTERNO',
    version: 'V1',
    approvedOn: '2026-01-01',
    effectiveFrom: '2026-01-01',
    immutableVersionRef: 'REG_INTERNO_V1_IMMUTABLE',
    formalReference: 'RESOLUCAO_01_2026'
  };
  docs['institutionalNormVersions/NORM_V1'] = {
    schemaVersion: 'institutional-norm-version-v1',
    id: 'REG_INTERNO',
    versionId: 'NORM_V1',
    version: 'V1',
    status: 'CURRENT',
    appliesToEnrollment: true,
    approvalRef: 'NORM_APPR_DENSE',
    approvedOn: '2026-01-01',
    effectiveFrom: '2026-01-01',
    immutableVersionRef: 'REG_INTERNO_V1_IMMUTABLE',
    pdfUrl: 'https://portal-geapa.web.app/normas/regimento-v1.pdf',
    contentHash: 'a'.repeat(64)
  };
  docs['memberOperationalConfig/enrollmentTerms'] = {
    schemaVersion: 'member-enrollment-terms-v1',
    enabled: true,
    revision: 1,
    normTermVersion: 'TERM_V1',
    normVersionIds: ['NORM_V1']
  };
  const normAck = JSON.parse(domain.run((arg) => {
    const E = f4MemberEnrollmentContract_();
    return E.normReceipt({
      personId: arg.personId,
      enrollmentId: arg.enrId,
      uid: 'UID_CANDIDATE',
      catalog: [arg.normDoc],
      accepted: true,
      now: arg.now - 5000,
      termVersion: 'TERM_V1'
    });
  }, { personId: 'P_' + enrId, enrId, normDoc: docs['institutionalNormVersions/NORM_V1'], now }));
  docs['memberEnrollments/' + enrId] = {
    schemaVersion: 'member-enrollment-v1',
    id: enrId,
    revision: 1,
    personId: 'P_' + enrId,
    uid: 'UID_CANDIDATE',
    approvalId: apprId,
    status: 'ACCEPTED',
    approval: { reference: 'APPR_ENR_1', approvedBy: actorPersonId, approvedOn: '2026-01-10', membershipType: 'MEMBRO_INGRESSANTE' },
    registration: {
      fullName: 'Candidato Denso',
      email: candEmail,
      rga: candRga,
      phone: '+5566999990000'
    },
    profile: {
      cpf: '11144477735',
      birthDate: '2003-04-15',
      countryCode: 'BR',
      stateCode: 'MT',
      city: 'Sinop',
      municipalityCode: '5107909',
      courseId: 'AGRONOMIA_UFMT_SINOP'
    },
    invitedAt: now - 30000,
    createdAt: now - 50000,
    updatedAt: now - 1000,
    expiresAt: now + 86400000,
    respondedAt: now - 10000,
    completedAt: null,
    createdBy: 'CF_ADMIN',
    normAcknowledgement: normAck,
    imageManifestation: null
  };
  docs['memberEnrollmentSessions/UID_CANDIDATE'] = {
    schemaVersion: 'member-enrollment-session-v1',
    uid: 'UID_CANDIDATE',
    personId: 'P_' + enrId,
    enrollmentId: enrId,
    revision: 1,
    emailClaimId: candEmailClaimId,
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    issuedAt: pastIss,
    expiresAt: Timestamp.fromMillis(now + 3600000)
  };
  docs['memberIdentities/P_' + enrId] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: 'P_' + enrId,
    idPessoa: 'P_' + enrId,
    revision: 1,
    origin: 'SYNTHETIC_M1',
    displayName: 'Candidato Denso',
    technicalAccount: false,
    active: true
  };
  docs['memberAggregateHeads/P_' + enrId] = {
    schemaVersion: 'm11-head-v1',
    id: 'P_' + enrId,
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/P_' + enrId, 'memberIdentifiers/ID_CAND_EMAIL', 'memberIdentifiers/ID_CAND_RGA']
  };
  docs['memberEnrollmentIndexes/P_' + enrId] = {
    schemaVersion: 'member-enrollment-index-v1',
    personId: 'P_' + enrId,
    revision: 1,
    activeEnrollmentId: enrId
  };

  return {
    docs,
    now,
    cycleId,
    draftCycleId,
    configId,
    draftConfigId,
    semId,
    sem2Id,
    typeId,
    presTypeId,
    attPolId,
    axisCodes,
    memberIds,
    actorPersonId,
    partnerPersonId,
    reqId,
    enrId,
    ownAttId,
    actPolicyIds
  };
}

function buildActPayloads(fx) {
  const { now, cycleId, draftCycleId, configId, draftConfigId, semId, typeId, presTypeId, attPolId, axisCodes, memberIds, ownAttId } = fx;
  const r = ref;
  const cycleRef = r('cycle', cycleId);
  const draftCycleRef = r('cycle', draftCycleId);
  const unit0 = r('unit', 'UNIT_DENSE_0');
  const unit1 = r('unit', 'UNIT_DENSE_1');
  const sess0 = r('session', 'SESS_DENSE_0');
  const pres0 = r('presentation', 'APR_DENSE_0');
  const actOrd = r('activity', 'ATV_ORD_DENSE_0');
  const actPres = r('activity', 'ATV_PRES_DENSE_0');
  const assess = r('assessment', 'ASSESS_DENSE');
  const req0 = r('requirement', 'REQ_DENSE_0');
  const sub0 = r('submission', 'SUB_DENSE_0');
  const rev0 = r('review', 'REV_DENSE_0');
  const opp0 = r('opportunity', 'OPP_DENSE_0');
  const axis0 = r('policy', axisCodes[0]);
  const axis1 = r('policy', axisCodes[1]);

  return {
    'ACT.THEME_EXTRAORDINARY_AUTHORIZE': { unitRef: unit0, reason: 'Autorizacao extraordinaria sintetica.', confirmed: true },
    'ACT.THEME_EXTRAORDINARY_REVOKE': { unitRef: unit0, confirmed: true },
    'ACT.THEME_REGULARIZE': { unitRef: unit0, titleOrObject: 'Manejo Integrado', summary: 'Resumo tecnico sintetico', principalAxisRef: axis0 },
    'ACT.THEME_REGULARIZE_ADMIN': { unitRef: unit0, presentationRef: pres0, titleOrObject: 'Titulo Admin', summary: 'Resumo Admin', principalAxisRef: axis0, confirmed: true, reason: 'Regularizacao administrativa' },
    'ACT.ACTIVITY_REPLACE': { activityRef: actOrd, replacementRef: actPres, decision: { reasonCode: 'REPLACE', reason: 'Substituicao sintetica' } },
    'ACT.ATTENDANCE_EXTRAORDINARY_AUTHORIZE': { activityRef: actOrd, collectionRevision: 3, reason: 'Autorizacao extraordinaria' },
    'ACT.ATTENDANCE_EXTRAORDINARY_REVOKE': { activityRef: actOrd, collectionRevision: 3, confirmed: true },
    'ACT.ACTIVITY_IMPORT_RECOGNIZE': { activityRef: r('activity', 'ATV_DENSE_IMP'), recognitionRef: r('policy', 'POL_RECOG_DENSE'), reason: 'Reconhecimento sintetico' },
    'ACT.CYCLE_OPEN': { cycleRef: draftCycleRef, approvedConfigRef: r('config', draftConfigId, draftCycleId), capacityAssessmentRef: r('assessment', 'ASSESS_DRAFT'), openingDecision: { reasonCode: 'OPEN', reason: 'Abertura sintetica' } },
    'ACT.CAPACITY_ASSESSMENT_SEAL': { cycleRef, sourceManifestRef: r('policy', 'MANIFEST_DENSE'), proposedChangeDigest: 'a'.repeat(64), evaluationRuleRef: r('policy', 'POL_CYCLE_DENSE') },
    'ACT.HISTORICAL_PREAGENDA_RECOGNIZE': { activityRef: r('activity', 'ATV_DENSE_IMP'), presentationRef: r('presentation', 'APR_HIST_1'), reason: 'Pre-agenda historica' },
    'ACT.PRESENTATION_CONTINUITY_CONNECT': { activityRef: r('activity', 'ATV_DENSE_IMP'), presentationRef: r('presentation', 'APR_HIST_1'), unitRef: unit0, reason: 'Continuidade historica' },
    'ACT.ACTIVITY_PROMOTE_OPERATIONAL': { activityRef: r('activity', 'ATV_DENSE_IMP'), cycleRef, typeRef: r('activityType', typeId), academicSemesterRef: r('academicSemester', semId), reason: 'Promocao sintetica' },
    'ACT.ACTIVITY_ADMIN_REVIEW': { activityRef: r('activity', 'ATV_DENSE_IMP'), action: 'APPROVE', patch: { title: 'Revisada' }, reason: 'Conferencia documental', confirmed: true },
    'ACT.ACTIVITY_SAVE': { activityRef: actOrd, typeRef: r('activityType', typeId), cycleRef, title: 'Reuniao Densa', startsAt: now + 86400000, endsAt: now + 90000000, location: 'Auditorio', status: 'SCHEDULED', decision: { reasonCode: 'PORTAL_ADMIN_EDIT', reason: 'Edicao densa' } },
    'ACT.ACTIVITY_RECTIFICATION_PROPOSE': { activityRef: actOrd, proposalRef: r('rectification', 'RECT_NEW_0'), baseActivityRevision: 2, proposedChanges: { title: 'Novo titulo' }, reason: 'Retificacao sintetica' },
    'ACT.ACTIVITY_RECTIFICATION_DECIDE': { proposalRef: r('rectification', 'RECT_DENSE_0'), decision: 'APPROVE', reason: 'Aprovacao sintetica' },
    'ACT.ACTIVITY_RECTIFICATION_REVOKE': { proposalRef: r('rectification', 'RECT_DENSE_0'), reason: 'Revogacao sintetica' },
    'ACT.ACTIVITY_PUBLICATION_SET': { activityRef: actOrd, action: 'PUBLISH', visibility: 'MEMBERS' },
    'ACT.ACTIVITY_REALIZE': { activityRef: actOrd, occurred: true, occurrenceTemporalObject: { precision: 'DAY', civilDate: '2026-11-20' }, basis: { reasonCode: 'PORTAL_REALIZATION_RECOGNITION', reason: 'Realizada' }, predecessorRef: { kind: 'NONE' }, finalizeAttendance: true, collectionRevision: 3, attendanceRecords: {} },
    'ACT.MEMBER_PRESENTATION_ACTIVITY_CREATE': { activityRef: r('activity', 'ATV_NEW_PRES'), typeRef: r('activityType', presTypeId), cycleRef, unitRef: r('unit', 'UNIT_DENSE_20'), sessionRef: sess0, assessmentRef: assess, startsAt: now + 86400000 * 5, endsAt: now + 86400000 * 5 + 3600000, location: 'Sala 1', details: { formato: 'PRESENCIAL' }, decision: { reasonCode: 'PORTAL_MODEL_CREATION', reason: 'Criacao' } },
    'ACT.SESSION_CONFIGURE': { sessionRef: sess0, cycleRef, civilDate: '2026-11-15', capacity1or2: 2, destination: 'ORDINARY', decision: { reasonCode: 'CONFIGURE', reason: 'Configuracao de sessao' }, assessmentRef: assess },
    'ACT.CALENDAR_RESERVE': { unitRef: r('unit', 'UNIT_DENSE_20'), sessionRef: sess0, mode: 'ORDINARY', assessmentRef: assess },
    'ACT.CALENDAR_RELEASE': { assignmentRef: r('assignment', 'ASG_DENSE_0'), reasonCode: 'MEMBER_RELEASE', reason: 'Liberacao sintetica' },
    'ACT.CALENDAR_CHANGE_PROPOSE': { cycleRef, moves: [{ unitRef: unit0, fromSessionRef: sess0, toSessionRef: r('session', 'SESS_DENSE_1') }], mode: 'BOARD_SWAP', deadline: now + 86400000, reason: 'Reorganizacao' },
    'ACT.CALENDAR_CHANGE_CONFIRM': { flowCaseRef: r('flow', 'FLOW_CHANGE_6'), assessmentRef: assess, reason: 'Confirmacao de mudanca' },
    'ACT.JOINT_PROPOSE': { unitRefs: [unit0, unit1], sessionRef: sess0, terms: { shared: true }, deadlineRef: r('policy', 'POL_CLOCK_DENSE') },
    'ACT.JOINT_CONSENT': { flowCaseRef: r('flow', 'FLOW_JOINT_0'), proposalRevisionRef: r('policy', 'MANIFEST_DENSE'), choice: 'ACCEPT' },
    'ACT.COMPOSITION_CONFIRM': { flowCaseRef: r('flow', 'FLOW_JOINT_0'), sealedChangeManifestRef: r('policy', 'MANIFEST_DENSE'), assessmentRef: assess },
    'ACT.THEME_SUBMIT': { unitRef: unit0, titleOrObject: 'Titulo Submetido', summary: 'Resumo submetido', principalAxisRef: axis0, submissionKind: 'INITIAL', secondaryAxisRef: axis1 },
    'ACT.THEME_COMPLEMENT': { requestRef: r('thematic', 'THM_DENSE_0'), requestRevisionRef: r('policy', 'MANIFEST_DENSE'), correctionCaseRef: r('flow', 'CREQ_DENSE_0'), contentVersion: 2 },
    'ACT.THEME_MATERIALITY_DECIDE': { requestRef: r('thematic', 'THM_DENSE_0'), submittedRevisionRef: r('policy', 'MANIFEST_DENSE'), materiality: 'SUBSTANTIVE', reason: 'Materialidade', decisionBasis: { kind: 'DIRECT' } },
    'ACT.THEME_VALIDATE': { requestRef: r('thematic', 'THM_DENSE_0'), submittedRevisionRef: r('policy', 'MANIFEST_DENSE'), decision: 'APPROVE', reason: 'Aprovado' },
    'ACT.THEME_WITHDRAW': { requestRef: r('thematic', 'THM_DENSE_0'), reason: 'Retirada sintetica' },
    'ACT.COMPATIBILITY_REQUEST': { unitRef: unit0, reason: 'Solicitacao compatibilidade' },
    'ACT.COMPATIBILITY_DECIDE': { sessionRef: sess0, twoUnitRefs: [unit0, unit1], thematicRevisionRefs: [r('thematic', 'THM_DENSE_0'), r('thematic', 'THM_DENSE_1')], outcome: 'COMPATIBLE', reason: 'Compatibilidade OK', basisDigest: 'd'.repeat(64) },
    'ACT.FINAL_TITLE_CONFIRM': { presentationRef: pres0, title: 'Titulo Final Confirmado', thematicRevisionRef: r('thematic', 'THM_DENSE_0') },
    'ACT.OPERATIONAL_CHECK': { presentationRef: pres0, basisRefs: [r('thematic', 'THM_DENSE_0'), r('assignment', 'ASG_DENSE_0')], checks: { ok: true } },
    'ACT.REALIZATION_RECOGNIZE': { presentationRef: pres0, occurrenceTemporalObject: { precision: 'DAY', civilDate: '2026-11-10' }, evidenceManifestRef: r('policy', 'MANIFEST_DENSE'), recognitionDecision: { decision: 'OCCURRED', reason: 'Confirmado' } },
    'ACT.ATTENDANCE_ROSTER_APPLY': { activityRef: actOrd, rosterRef: r('attendanceRoster', 'ROSTER_DENSE_0') },
    'ACT.ATTENDANCE_SAVE_DRAFT': { activityRef: actOrd, collectionRevision: 3, records: { [memberIds[0]]: 'PRESENT' } },
    'ACT.ATTENDANCE_FINALIZE': { activityRef: actOrd, collectionRevision: 3, records: { [memberIds[0]]: 'PRESENT' } },
    'ACT.ATTENDANCE_REOPEN': { activityRef: actOrd, collectionRevision: 3 },
    'ACT.ATTENDANCE_RECORD': { attendanceRef: r('attendance', 'ATT_DENSE_0'), status: 'PRESENT', reason: 'Registro individual' },
    'ACT.ATTENDANCE_CORRECT': { attendanceRef: r('attendance', 'ATT_DENSE_0'), status: 'ABSENT', reason: 'Correcao individual' },
    'ACT.ATTENDANCE_JUSTIFICATION_REQUEST': { attendanceRef: r('attendance', ownAttId), reason: 'Justificativa sintetica', activityRef: actOrd },
    'ACT.ATTENDANCE_JUSTIFICATION_DECIDE': { justificationRef: r('justification', 'JUST_DENSE_0'), decision: 'APPROVE', reason: 'Justificativa deferida' },
    'ACT.ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN': { activityRefs: [actOrd], personRefs: memberIds.slice(0, 5).map((id) => r('person', id)), newDeadline: now + 86400000, reasonCode: 'SYSTEM_FAILURE', reason: 'Abertura janela' },
    'ACT.ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE': { windowRef: r('exceptionalWindow', 'WIN_DENSE_0'), action: 'CLOSE', reason: 'Encerramento janela' },
    'ACT.CONFIG_DRAFT_SAVE': { cycleRef, parameters: { timezone: 'America/Cuiaba' }, effectiveFrom: now + 86400000, reason: 'Rascunho config' },
    'ACT.CONFIG_HISTORICAL_RECOGNIZE': { cycleRef, parameters: { timezone: 'America/Cuiaba' }, recognitionRef: r('policy', 'POL_CYCLE_DENSE'), reason: 'Reconhecimento historico' },
    'ACT.ACTIVITY_MODEL_USAGE_SET': { typeRef: r('activityType', typeId), cycleRef, enabled: true, definitionHash: 'e'.repeat(64), evidence: { reason: 'Uso' }, reason: 'Habilitacao' },
    'ACT.CYCLE_FREQUENCY_PLAN_RECOGNIZE': { cycleRef, plan: { periodId: 'FP_2026_1' }, recognitionRef: r('policy', 'POL_RECOG_DENSE'), reason: 'Reconhecimento frequencia' },
    'ACT.ACTIVITY_MODEL_DRAFT_SAVE': { typeRef: r('activityType', typeId), definition: { name: 'Modelo' }, reason: 'Rascunho modelo' },
    'ACT.ACTIVITY_MODEL_APPROVE': { typeRef: r('activityType', typeId), definitionHash: 'e'.repeat(64), evidence: { reason: 'Aprovado' }, reason: 'Aprovacao modelo' },
    'ACT.ACTIVITY_MODEL_AVAILABILITY_SET': { typeRef: r('activityType', typeId), status: 'ACTIVE', reason: 'Disponibilidade' },
    'ACT.CYCLE_FREQUENCY_PLAN_SAVE': { cycleRef, plan: { periodId: 'FP_2026_1' }, reason: 'Plano frequencia' },
    'ACT.CYCLE_FREQUENCY_PLAN_APPROVE': { cycleRef, periodId: 'FP_2026_1', definitionHash: 'e'.repeat(64), reason: 'Aprovacao plano' },
    'ACT.CYCLE_THEME_SETTINGS_RECORD': { cycleRef, axes: axisCodes, analysisClock: { amount: 5 }, compatibilityGuide: 'Guia', effectiveFrom: now + 86400000, reason: 'Regras tematicas' },
    'ACT.CYCLE_MATERIAL_SETTINGS_RECORD': { cycleRef, ordinaryItems: [], dynamicItems: [], operatingHours: 24, finalCivilDate: '2026-12-20', providerPolicyRef: r('policy', 'POL_MAT_PROV'), explicitPortalNotice: true, effectiveFrom: now + 86400000, reason: 'Regras materiais', photoPolicyRef: r('policy', 'POL_PHOTO_DENSE') },
    'ACT.ACTIVITY_TYPE_SAVE': { typeRef: r('activityType', typeId), name: 'Reuniao', countsAttendance: true, durationMinutes: 60, visibility: 'MEMBERS', allowsJustification: true, status: 'ACTIVE', decision: { reason: 'Modelo' }, attendancePolicyRef: r('attendancePolicy', attPolId) },
    'ACT.ACTIVITY_POLICY_SAVE': { attendancePolicyRef: r('attendancePolicy', attPolId), opensBeforeMinutes: 30, closesAfterMinutes: 60, previousJustificationDays: 2, justificationAfterDays: 5, acceptLateJustification: true, decision: { reason: 'Politica' }, cycleRef, frequencyBasis: { periodRef: r('frequencyPeriod', 'FP_2026_1') } },
    'ACT.ACTIVITY_SEMESTER_SAVE': { semesterRef: r('academicSemester', semId), label: '2026/1', civilStart: '2026-01-01', civilEnd: '2026-06-30', status: 'OPEN', reason: 'Semestre' },
    'ACT.CYCLE_CREATE': { cycleLabel: 'Ciclo 2028', civilStart: '2028-01-01', civilEnd: '2028-12-31', timezone: 'America/Cuiaba', policyRef: r('policy', 'POL_CYCLE_DENSE'), decisionBasis: { reason: 'Criacao' }, academicSemesterRefs: [r('academicSemester', fx.sem2Id)] },
    'ACT.CYCLE_GOVERNANCE_EDIT': { cycleRef, label: 'Ciclo Denso 2026', civilStart: '2026-01-01', civilEnd: '2026-12-31', academicSemesterRefs: [r('academicSemester', semId)], confirmAssociations: true, reason: 'Edicao governanca' },
    'ACT.CONFIG_RECORD': { cycleRef, parameters: { timezone: 'America/Cuiaba' }, parameterClasses: {}, effectiveFrom: now + 86400000, predecessorRef: r('config', configId, cycleId), approvalBasis: { reason: 'Aprovado' }, itemManifestRef: r('policy', 'MANIFEST_DENSE') },
    'ACT.CONFIG_ACTIVATE': { cycleRef, approvedConfigRef: r('config', configId, cycleId), impactAssessmentRef: assess },
    'ACT.DYNAMIC_SUBMIT': { unitRef: unit0, elements: [{ kind: 'SLIDES' }] },
    'ACT.DYNAMIC_DECIDE': { proposalRef: r('flow', 'DYN_PROP_0'), decision: 'APPROVE', reason: 'Dinamica deferida', assessmentRef: assess },
    'ACT.DYNAMIC_CANCEL': { occupancyRef: r('dynamic', 'DYN_DENSE_0'), cause: 'WITHDRAWAL', decisionBasis: { reason: 'Desistencia' } },
    'ACT.PUBLICATION_APPROVE': { presentationRefs: [pres0, r('presentation', 'APR_DENSE_1')], operationalCheckRef: r('policy', 'MANIFEST_DENSE'), approvedPublicScope: ['title'], publicFieldSelection: ['title'] },
    'ACT.PUBLICATION_WITHDRAW': { publicationRef: r('publication', 'APR_DENSE_0'), presentationRef: pres0, reason: 'Retirada publica', decisionBasis: { reason: 'Revisao' } },
    'ACT.ARTIFACT_UPLOAD_REQUEST': { presentationRef: pres0, requirementRevisionRef: req0, fileDescriptor: { name: 'slides.pdf', sizeBytes: 1024 } },
    'ACT.MATERIAL_SUBMIT': { presentationRef: pres0, requirementRevisionRef: req0, artifactLinkManifestRef: r('policy', 'MANIFEST_DENSE'), trustedUploadReceiptRef: r('receipt', 'RCP_DENSE_0') },
    'ACT.MATERIAL_CORRECTION_SUBMIT': { opportunityRef: opp0, presentationRef: pres0, requirementRevisionRef: req0, artifactManifestRef: r('policy', 'MANIFEST_DENSE'), trustedUploadReceiptRef: r('receipt', 'RCP_DENSE_0') },
    'ACT.MATERIAL_REVIEW': { submissionRef: sub0, requirementRevisionRef: req0, outcome: 'APPROVED', coveredItemsManifestRef: r('policy', 'MANIFEST_DENSE'), reason: 'Material aprovado' },
    'ACT.MATERIAL_RECEIVE': { submissionRef: sub0, validReviewRef: rev0, requirementRevisionRef: req0, coverageManifestRef: r('policy', 'MANIFEST_DENSE') },
    'ACT.MATERIAL_FINAL_EVALUATE': { presentationRef: pres0, requirementRevisionRef: req0, receiptCoverageManifestRef: r('policy', 'MANIFEST_DENSE'), cutoffRef: r('policy', 'POL_CLOCK_DENSE') },
    'ACT.MATERIAL_EXCEPTION': { presentationRef: pres0, requirementRevisionRef: req0, exceptionalDecision: 'ACCEPT', reason: 'Excecao material', evidenceManifestRef: r('policy', 'MANIFEST_DENSE') },
    'ACT.MATERIAL_CORRECTION_REQUEST': { reviewRef: rev0, correctableIssues: ['FORMATTING'], reason: 'Correcao material', suggestedCaseTerms: { days: 3 } },
    'ACT.CORRECTION_OPPORTUNITY_OPEN': { correctionRequestRef: r('flow', 'CREQ_DENSE_0'), originalSubmissionRef: sub0, sourceReviewRef: rev0, dueAt: now + 86400000, reason: 'Oportunidade', authorityDecision: { reason: 'Autorizado' } },
    'ACT.CORRECTION_TERMS_REVISE': { opportunityRef: opp0, basisRevision: 1, dueAt: now + 86400000 * 2, reason: 'Revisao prazo', authorityDecision: { reason: 'Autorizado' } },
    'ACT.PHOTO_UPLOAD_REQUEST': { presentationRef: pres0, fileDescriptor: { name: 'foto.jpg', sizeBytes: 1024 } },
    'ACT.PHOTO_SUBMIT': { presentationRef: pres0, notes: 'Foto enviada', effectRef: r('outbox', 'OUTBOX_PHOTO_0') },
    'ACT.PHOTO_REVIEW': { presentationRef: pres0, decision: 'APPROVE', reason: 'Foto aprovada', internalReason: 'OK' },
    'ACT.ATTENDANCE_PROOF_UPLOAD_REQUEST': { attendanceRef: r('attendance', ownAttId), activityRef: actOrd, fileDescriptor: { name: 'atestado.pdf', sizeBytes: 1024 }, lateAcknowledged: false },
    'ACT.AXIS_CONTENT_SAVE': { action: 'SAVE_DRAFT', items: axisCodes.map((c, idx) => ({ code: c, label: 'Eixo ' + (idx + 1), description: 'Desc ' + c, active: true })), expectedRevision: 3, expectedDraftRevision: 4 },
    'ACT.AXIS_CONTENT_PUBLISH': { action: 'PUBLISH', basis: 'Ata 01', minutesRef: 'ATA-01', materiality: 'EDITORIAL', expectedRevision: 3, expectedDraftRevision: 4, contentHash: 'b'.repeat(64) },
    'ACT.AXIS_CONTENT_VOTE': { action: 'VOTE', choice: 'APPROVE', contentHash: 'b'.repeat(64), expectedRevision: 3, expectedDraftRevision: 4 }
  };
}

function runActCommand(domain, fx, commandType, payload, opId) {
  const reads = { count: 0, getManyCalls: 0, paths: new Set() };
  const docs = Object.assign({}, fx.docs);
  // Use domain wrapper with instrumented I/O via createDomain per run so discovery counts are exact
  const vm = createDomain((raw) => {
    const req = JSON.parse(raw);
    if (req.kind === 'guard') {
      return 'null';
    }
    if (req.kind === 'get') {
      reads.count++;
      reads.paths.add(req.path);
      return JSON.stringify(docs[req.path] ? encode(docs[req.path]) : null);
    }
    if (req.kind === 'getAll') {
      // domain-port.js follows { kind: 'getAll', paths } with nodeRead(p) per path;
      // track discovery rounds here without double-counting document reads.
      reads.getManyCalls++;
      return 'null';
    }
    if (req.kind === 'getMany') {
      reads.getManyCalls++;
      reads.count += req.paths.length;
      for (const p of req.paths) reads.paths.add(p);
      return JSON.stringify(req.paths.map((p) => (docs[p] ? encode(docs[p]) : null)));
    }
    if (req.kind === 'inspect') {
      return JSON.stringify({ environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', readSet: [...reads.paths] });
    }
    if (req.kind === 'preparationClock') {
      return JSON.stringify(fx.now);
    }
    if (req.kind === 'write') {
      if (req.mode === 'delete') delete docs[req.path];
      else if (req.mode === 'update') docs[req.path] = { ...(docs[req.path] || {}), ...decode(req.data) };
      else docs[req.path] = decode(req.data);
      return 'null';
    }
    if (req.kind === 'query') {
      const col = req.plan.collection;
      let cursorPath = null;
      if (Array.isArray(req.plan.cursor) && req.plan.cursor[0]) {
        const rawRef = req.plan.cursor[0].referenceValue || '';
        const m = rawRef.match(/\/documents\/+(.*)$/);
        if (m) cursorPath = m[1];
      }
      const rows = Object.entries(docs)
        .filter(([p]) => p.split('/').length === 2 && p.startsWith(col + '/'))
        .filter(([, d]) => (req.plan.filters || []).every((flt) => {
          const v = decode(flt.value);
          const actual = flt.field.split('.').reduce((o, k) => o?.[k], d);
          return JSON.stringify(actual) === JSON.stringify(v);
        }))
        .sort(([a], [b]) => a.localeCompare(b))
        .filter(([p]) => !cursorPath || p.localeCompare(cursorPath) > 0)
        .slice(0, req.plan.limit || 20);
      reads.count += Math.max(1, rows.length);
      rows.forEach(([p]) => reads.paths.add(p));
      return JSON.stringify(rows.map(([p, d]) => ({ path: p, data: encode(d) })));
    }
    if (req.kind === 'pilotConfig') {
      return JSON.stringify({
        root: '',
        shared: true,
        executor: 'CF_GEN2_DEV_EDIT_V1',
        settings: {
          commands: [commandType.slice(4)],
          policyIds: fx.actPolicyIds,
          admissionsPerHour: 20,
          jobs: [],
          activityAgendaDirect: false
        }
      });
    }
    throw new Error('UNEXPECTED_HARNESS_IO_' + req.kind);
  });

  // Count direct refs in payload cleanly using domain's M.path
  const directCount = JSON.parse(vm.run((p) => {
    const M = f4ActivitiesModel_();
    const found = new Set();
    const walk = (v) => {
      if (!v || typeof v !== 'object') return;
      if (v.kind && v.id) { try { found.add(M.path(v)); } catch {} return; }
      for (const child of Object.values(v)) walk(child);
    };
    walk(p);
    return found.size;
  }, payload));

  try {
    const out = JSON.parse(vm.run((arg) => {
      const ports = f4ActivitiesFunctionalPorts_({
        config: { environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', host: 'firestore.googleapis.com', port: 443 },
        identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 3600000 },
        settings: {
          commands: [arg.commandType.slice(4)],
          policyIds: arg.policyIds
        },
        clock: () => arg.now
      });
      return ports.prepare({
        operationId: arg.opId,
        commandType: arg.commandType,
        payload: arg.payload
      });
    }, { commandType, payload, opId, now: fx.now, policyIds: fx.actPolicyIds }));

    const expectedRefsSize = out.target.expected.length;
    const primaryRootsCount = out.target.scope.targetRefs.length;
    return {
      commandType,
      architecture: 'ACT',
      status: 'EXERCISED_OK',
      expectedRefsSize,
      primaryRootsCount,
      directPayloadRefsCount: directCount,
      discoveredDependenciesCount: Math.max(0, expectedRefsSize - directCount),
      reads: reads.count,
      uniquePathsRead: reads.paths.size,
      discoveryRounds: reads.getManyCalls,
      scopeTooLargeOccurred: false,
      actDependencyLimit: ACT_DEPENDENCY_LIMIT,
      actTargetRefsLimit: ACT_TARGET_REFS_LIMIT,
      storeDocCacheLimit: STORE_DOC_CACHE_LIMIT,
      proximityToActLimit: Number((expectedRefsSize / ACT_DEPENDENCY_LIMIT).toFixed(4)),
      errorCode: null,
      reasonCode: null
    };
  } catch (err) {
    const isCapacity = err.code === 'SCOPE_TOO_LARGE';
    return {
      commandType,
      architecture: 'ACT',
      status: isCapacity ? 'EXERCISED_CAPACITY_LIMIT' : 'HARNESS_GATE_OR_ERROR',
      expectedRefsSize: err.reasonCode === 'PREPARATION_DEPENDENCIES' ? ACT_DEPENDENCY_LIMIT + 1 : null,
      primaryRootsCount: null,
      directPayloadRefsCount: directCount,
      discoveredDependenciesCount: null,
      reads: reads.count,
      uniquePathsRead: reads.paths.size,
      discoveryRounds: reads.getManyCalls,
      scopeTooLargeOccurred: isCapacity,
      actDependencyLimit: ACT_DEPENDENCY_LIMIT,
      actTargetRefsLimit: ACT_TARGET_REFS_LIMIT,
      storeDocCacheLimit: STORE_DOC_CACHE_LIMIT,
      proximityToActLimit: err.reasonCode === 'PREPARATION_DEPENDENCIES' ? Number(((ACT_DEPENDENCY_LIMIT + 1) / ACT_DEPENDENCY_LIMIT).toFixed(4)) : null,
      errorCode: err.code || 'ERROR',
      reasonCode: err.reasonCode || err.message || null
    };
  }
}

function runMemberCommands(fx) {
  const results = [];
  const baseDocs = fx.docs;
  const cfg = { environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', host: 'firestore.googleapis.com', port: 443 };

  const execPortalPrepare = (commandType, route, payload, opIdx, mutateDocs = null) => {
    const docs = decode(encode(baseDocs));
    if (mutateDocs) mutateDocs(docs);
    const reads = { count: 0, paths: new Set(), writes: 0, discoveryRounds: 0 };
    const vm = createDomain((raw) => {
      const req = JSON.parse(raw);
      if (req.kind === 'guard' || req.kind === 'write') {
        if (req.kind === 'write') {
          reads.writes++;
          if (req.mode === 'delete') delete docs[req.path];
          else if (req.mode === 'update') docs[req.path] = { ...(docs[req.path] || {}), ...decode(req.data) };
          else docs[req.path] = decode(req.data);
        }
        return 'null';
      }
      if (req.kind === 'get') {
        reads.count++;
        reads.paths.add(req.path);
        return JSON.stringify(docs[req.path] ? encode(docs[req.path]) : null);
      }
      if (req.kind === 'getAll') {
        reads.discoveryRounds++;
        return 'null';
      }
      if (req.kind === 'getMany') {
        reads.discoveryRounds++;
        reads.count += req.paths.length;
        req.paths.forEach((p) => reads.paths.add(p));
        return JSON.stringify(req.paths.map((p) => (docs[p] ? encode(docs[p]) : null)));
      }
      if (req.kind === 'inspect') {
        return JSON.stringify({ environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', readSet: [...reads.paths] });
      }
      if (req.kind === 'preparationClock') {
        return JSON.stringify(fx.now);
      }
      if (req.kind === 'pilotConfig') {
        return JSON.stringify({
          root: '',
          shared: true,
          executor: 'CF_GEN2_DEV_EDIT_V1',
          settings: { commands: [], policyIds: ['POL_ACT_BOARD_DENSE', 'POL_ACT_SELF_DENSE'], admissionsPerHour: 20, jobs: [] }
        });
      }
      if (req.kind === 'query') {
        reads.count++;
        const col = req.plan.collection;
        const rows = Object.entries(docs)
          .filter(([p]) => p.split('/').length === 2 && p.startsWith(col + '/'))
          .filter(([, d]) => (req.plan.filters || []).every((flt) => {
            const v = decode(flt.value);
            return JSON.stringify(d?.[flt.field]) === JSON.stringify(v);
          }))
          .slice(0, req.plan.limit || 20)
          .map(([p, d]) => ({ path: p, data: encode(d) }));
        return JSON.stringify(rows);
      }
      throw new Error('UNEXPECTED_MEMBER_IO_' + req.kind);
    });

    const opId = makeOpId(200 + opIdx);
    try {
      const prepared = JSON.parse(vm.run((arg) => (
        arg.enrollment
          ? f4MemberEnrollmentPortal_({ config: arg.cfg, identity: arg.identity, clock: () => arg.now }).prepare(arg.input)
          : f4MemberPortalPrepare_({ config: arg.cfg, identity: arg.identity, clock: () => arg.now }).prepare(arg.input)
      ), {
        cfg,
        now: fx.now,
        enrollment: commandType === 'members.onboarding.complete',
        identity: commandType === 'members.onboarding.complete'
          ? { uid: 'UID_CANDIDATE', expiresAt: fx.now + 3600000, email: 'candidato.denso@example.invalid', emailVerified: true }
          : { uid: 'CF_ADMIN', expiresAt: fx.now + 3600000 },
        input: commandType === 'members.onboarding.complete'
          ? { operationId: opId, revision: 1, action: 'COMPLETE', payload: {} }
          : { operationId: opId, route, payload }
      }));

      const targetPersonId = prepared.target?.personId;
      const aggregatePathsCount = targetPersonId ? (docs['memberAggregateHeads/' + targetPersonId]?.paths || []).length : 0;
      const protectedExpected = docs['devProtectedInputs/' + opId]?.expectedRevisions;
      results.push({
        commandType,
        architecture: 'MEMBER',
        status: 'EXERCISED_OK',
        expectedRevisionsCount: (prepared.expectedRevisions || protectedExpected || []).length,
        expectedRefsSize: null,
        primaryRootsCount: 1,
        aggregatePathsCount,
        reads: reads.count,
        uniquePathsRead: reads.paths.size,
        writes: reads.writes,
        discoveryRounds: Math.max(1, reads.discoveryRounds),
        scopeTooLargeOccurred: false,
        actDependencyLimit: null,
        storeDocCacheLimit: STORE_DOC_CACHE_LIMIT,
        storeWriteLimit: STORE_WRITE_LIMIT,
        proximityToStoreReadLimit: Number((reads.count / STORE_DOC_CACHE_LIMIT).toFixed(4)),
        proximityToActLimit: null,
        errorCode: null,
        reasonCode: null
      });
    } catch (err) {
      results.push({
        commandType,
        architecture: 'MEMBER',
        status: 'HARNESS_GATE_OR_ERROR',
        expectedRevisionsCount: null,
        expectedRefsSize: null,
        primaryRootsCount: 1,
        aggregatePathsCount: null,
        reads: reads.count,
        uniquePathsRead: reads.paths.size,
        writes: reads.writes,
        discoveryRounds: Math.max(1, reads.discoveryRounds),
        scopeTooLargeOccurred: err.code === 'SCOPE_TOO_LARGE',
        actDependencyLimit: null,
        storeDocCacheLimit: STORE_DOC_CACHE_LIMIT,
        storeWriteLimit: STORE_WRITE_LIMIT,
        proximityToStoreReadLimit: Number((reads.count / STORE_DOC_CACHE_LIMIT).toFixed(4)),
        proximityToActLimit: null,
        errorCode: err.code || 'ERROR',
        reasonCode: err.reasonCode || err.message || null
      });
    }
  };

  execPortalPrepare('members.self.update', '/meu-perfil/salvar', {
    patch: { preferredName: 'Nome Denso' }, profileRevision: 1, personRevision: 1
  }, 0);

  execPortalPrepare('members.profile.correct', '/admin/membros/corrigir-perfil', {
    personId: fx.partnerPersonId,
    patch: { preferredName: 'Corrigido Denso' },
    profileRevision: 1,
    personRevision: 1,
    justification: 'Correcao cadastral densa.',
    documentReference: 'DOC_CORR_1'
  }, 1);

  execPortalPrepare('members.ingress.execute', '/admin/ingressos-membros/cadastrar', {
    nomeCompleto: 'Novo Candidato Denso',
    emailPrincipal: 'novo.denso@example.invalid',
    rga: '202688888',
    telefone: '+5566988887777'
  }, 2);

  execPortalPrepare('members.attendance.record', '/admin/frequencia-rh/providencia', {
    personId: fx.partnerPersonId,
    linkId: 'VINC_DENSE_0',
    cycleId: fx.cycleId,
    personRevision: 1,
    caseRevision: 1,
    action: 'MANIFESTATION',
    occurrenceDate: '2026-11-20',
    reason: 'Manifestacao formal sintetica.',
    documentReference: 'DOC_RH_1',
    decisionReference: 'DEC_RH_1',
    confirmed: true
  }, 3);

  execPortalPrepare('members.discipline.dismiss', '/admin/frequencia-rh/providencia', {
    personId: fx.partnerPersonId,
    linkId: 'VINC_DENSE_0',
    cycleId: fx.cycleId,
    personRevision: 1,
    caseRevision: 1,
    action: 'DISMISS',
    occurrenceDate: '2026-11-20',
    reason: 'Desligamento disciplinar sintetico.',
    documentReference: 'DOC_RH_2',
    decisionReference: 'DEC_RH_2',
    confirmed: true
  }, 4);

  execPortalPrepare('members.voluntary.submit', '/meu-vinculo/solicitar-desligamento', {
    modality: 'DESLIGAMENTO_APOS_HOMOLOGACAO',
    reason: 'Solicitacao propria sintetica.',
    semesterId: null
  }, 5);

  execPortalPrepare('members.voluntary.review', '/admin/solicitacoes-vinculo/acao', {
    requestId: fx.reqId,
    revision: 2,
    action: 'DENY',
    reason: 'Indeferimento sintetico para avaliacao de capacidade.',
    minutesReference: '',
    confirmed: true
  }, 6);

  execPortalPrepare('members.membership.voluntaryExit', '/admin/solicitacoes-vinculo/acao', {
    requestId: fx.reqId,
    revision: 2,
    action: 'APPROVE',
    reason: 'Homologacao sintetica.',
    minutesReference: '',
    confirmed: true,
    externalReview: { presentations: 'REVIEWED', materials: 'REVIEWED', functions: 'REVIEWED', basis: 'Conferencia regular sem pendencias.' }
  }, 7);

  // members.onboarding.complete
  execPortalPrepare('members.onboarding.complete', '/ingresso', {}, 8);

  // members.binding.associate (administrative pipeline, non-browser route)
  {
    const docs = decode(encode(baseDocs));
    const reads = { count: 0, paths: new Set() };
    const opId = makeOpId(299);
    const r = {
      schemaVersion: 'geapa-members-command-v13',
      operationId: opId,
      ownerUid: 'CF_ADMIN',
      commandType: 'members.binding.associate',
      target: { personId: fx.partnerPersonId, uid: 'UID_NEW_BIND' },
      expectedRevisions: [
        { resourceType: 'memberAggregateHeads', id: fx.partnerPersonId, revision: 1 },
        { resourceType: 'memberAuthBindings', id: 'UID_NEW_BIND', revision: 0 },
        { resourceType: 'memberAuthzSubjects', id: fx.partnerPersonId, revision: 1 }
      ].sort((a, b) => `${a.resourceType}/${a.id}`.localeCompare(`${b.resourceType}/${b.id}`)),
      payload: {},
      evidenceRefs: ['MVE_' + opId],
      decisionRef: 'DEC_BIND_1'
    };
    const vm = createDomain((raw) => {
      const q = JSON.parse(raw);
      if (q.kind === 'guard') return 'null';
      if (q.kind === 'get') {
        reads.count++;
        reads.paths.add(q.path);
        return JSON.stringify(docs[q.path] ? encode(docs[q.path]) : null);
      }
      if (q.kind === 'query') {
        reads.count++;
        const col = q.plan.collection;
        const rows = Object.entries(docs)
          .filter(([p]) => p.split('/').length === 2 && p.startsWith(col + '/'))
          .filter(([, d]) => (q.plan.filters || []).every((flt) => {
            const v = decode(flt.value);
            return JSON.stringify(d?.[flt.field]) === JSON.stringify(v);
          }))
          .slice(0, q.plan.limit || 20)
          .map(([p, d]) => ({ path: p, data: encode(d) }));
        return JSON.stringify(rows);
      }
      throw new Error('UNEXPECTED_BINDING_IO_' + q.kind);
    });
    try {
      const out = JSON.parse(vm.run((arg) => {
        const get = (p) => nodeRead(p) ?? null;
        const C = f4Core_(), F = f4Firestore_(), K = f4MemberCommandCatalog_();
        const body = {
          schemaVersion: 'member-act-content-v13',
          commandType: arg.r.commandType,
          target: arg.r.target,
          payload: arg.r.payload,
          expectedRevisions: arg.r.expectedRevisions,
          evidenceRefs: arg.r.evidenceRefs,
          decisionRef: arg.r.decisionRef,
          facts: {
            schemaVersion: 'member-association-content-v13',
            uid: 'UID_NEW_BIND',
            idPessoa: arg.r.target.personId,
            projectId: arg.cfg.projectId,
            verifiedAt: arg.now - 1000,
            expiresAt: arg.now + 3600000,
            verificationRef: arg.opId
          }
        };
        const contentHash = C.hash(body);
        const q = {
          schemaVersion: 'member-authz-request-v13', uid: 'CF_ADMIN', kind: 'EXPLICIT', sourceId: 'GRANT_BIND_DENSE',
          functionId: null, actorScope: 'ADMINISTRACAO', capability: 'MEMBERS_BINDING_MANAGE',
          expected: { authorityEpoch: 1, policyEpoch: 1, readAuthzEpoch: 1, subjectEpoch: 1, bindingVersion: 1, personRevision: 1, authorizationRevision: 1 },
          tokenExpiresAt: F.Timestamp.fromMillis(arg.now + 3600000), admissionExpiresAt: F.Timestamp.fromMillis(arg.now + 3600000),
          target: { personId: arg.r.target.personId, scopeKey: 'ADMINISTRACAO', boardId: null, roleKey: null, resources: ['memberAuthBindings/UID_NEW_BIND', 'portalUsers/UID_NEW_BIND', 'portalAccessStatus/UID_NEW_BIND'], caseId: arg.opId, purpose: 'ACCOUNT_BINDING', fieldMask: [], linkId: null, effect: 'BINDING', effectiveDate: '2026-11-20' },
          evidenceRefs: []
        };
        const auth = f4MemberAuthz_().authorize(get, q, arg.now);
        const digest = K.digest(arg.cfg.projectId, arg.r);
        const savedReq = { ...arg.r, ticketId: 'T_' + arg.opId, digest, receivedAt: F.Timestamp.fromMillis(arg.now), state: 'RECEIVED' };
        const localGet = (p) => {
          if (p === 'commandRequests/' + arg.opId) return savedReq;
          if (p === 'memberEvidenceContents/' + contentHash) return body;
          if (p === 'memberEvidenceAttestations/MVE_' + arg.opId) return { schemaVersion: 'member-evidence-attestation-v13', id: 'MVE_' + arg.opId, revision: 1, active: true, kind: 'CADASTRAL_EVIDENCE', holderId: arg.r.target.personId, linkId: null, targetResourceIds: q.target.resources, effect: 'BINDING', effectiveDate: '2026-11-20', issuerRef: 'CF_ADMIN', approvalRef: arg.r.decisionRef, contentHash, verifiedAt: F.Timestamp.fromMillis(arg.now), expiresAt: F.Timestamp.fromMillis(arg.now + 3600000) };
          if (p === 'commandProvenance/' + arg.opId) return { operationId: arg.opId, ownerUid: 'CF_ADMIN', digest, authRequests: [q], ticketId: 'T_' + arg.opId };
          if (p === 'memberAdmissionTickets/T_' + arg.opId) return { ownerUid: 'CF_ADMIN', digest, requestEnvelope: K.template(savedReq), authProofs: [auth.proof] };
          return get(p);
        };
        const res = f4MemberBindingCommands_(arg.cfg).resolve(localGet, savedReq, arg.now);
        return { changeCount: res.changes.length };
      }, { cfg, r, opId, now: fx.now }));

      results.push({
        commandType: 'members.binding.associate',
        architecture: 'MEMBER',
        status: 'EXERCISED_OK',
        expectedRevisionsCount: r.expectedRevisions.length,
        expectedRefsSize: null,
        primaryRootsCount: 1,
        aggregatePathsCount: (baseDocs['memberAggregateHeads/' + fx.partnerPersonId]?.paths || []).length,
        reads: reads.count,
        uniquePathsRead: reads.paths.size,
        writes: out.changeCount,
        discoveryRounds: 1,
        scopeTooLargeOccurred: false,
        actDependencyLimit: null,
        storeDocCacheLimit: STORE_DOC_CACHE_LIMIT,
        storeWriteLimit: STORE_WRITE_LIMIT,
        proximityToStoreReadLimit: Number((reads.count / STORE_DOC_CACHE_LIMIT).toFixed(4)),
        proximityToActLimit: null,
        errorCode: null,
        reasonCode: null
      });
    } catch (err) {
      results.push({
        commandType: 'members.binding.associate',
        architecture: 'MEMBER',
        status: 'HARNESS_GATE_OR_ERROR',
        expectedRevisionsCount: r.expectedRevisions.length,
        expectedRefsSize: null,
        primaryRootsCount: 1,
        aggregatePathsCount: (baseDocs['memberAggregateHeads/' + fx.partnerPersonId]?.paths || []).length,
        reads: reads.count,
        uniquePathsRead: reads.paths.size,
        writes: 0,
        discoveryRounds: 1,
        scopeTooLargeOccurred: err.code === 'SCOPE_TOO_LARGE',
        actDependencyLimit: null,
        storeDocCacheLimit: STORE_DOC_CACHE_LIMIT,
        storeWriteLimit: STORE_WRITE_LIMIT,
        proximityToStoreReadLimit: Number((reads.count / STORE_DOC_CACHE_LIMIT).toFixed(4)),
        proximityToActLimit: null,
        errorCode: err.code || 'ERROR',
        reasonCode: err.reasonCode || err.message || null
      });
    }
  }

  return results;
}

function runHarness({ outDir = null } = {}) {
  const fx = buildDenseInstitutionalFixture();
  const actPayloads = buildActPayloads(fx);
  const vm = createDomain(() => 'null');
  const domainCatalog = JSON.parse(vm.run('() => f4ActivitiesContracts_()'));

  const actResults = [];
  const actList = [...ACT_COMMAND_TYPES];
  for (let i = 0; i < actList.length; i++) {
    const commandType = actList[i];
    const payload = actPayloads[commandType];
    if (!payload) {
      actResults.push({
        commandType,
        architecture: 'ACT',
        status: 'NOT_EXERCISED',
        justification: 'Missing payload template in harness',
        expectedRefsSize: null,
        primaryRootsCount: null,
        reads: 0,
        discoveryRounds: 0,
        scopeTooLargeOccurred: false,
        actDependencyLimit: ACT_DEPENDENCY_LIMIT
      });
      continue;
    }
    const res = runActCommand(null, fx, commandType, payload, makeOpId(i));
    actResults.push(res);
  }

  // High-density stress probes for key wave-4A candidates
  const stressScenarios = [
    {
      scenario: 'PUBLICATION_APPROVE_BATCH_12',
      commandType: 'ACT.PUBLICATION_APPROVE',
      payload: {
        presentationRefs: Array.from({ length: 12 }, (_, i) => ref('presentation', 'APR_DENSE_' + i)),
        operationalCheckRef: ref('policy', 'MANIFEST_DENSE'),
        approvedPublicScope: ['title'],
        publicFieldSelection: ['title']
      }
    },
    {
      scenario: 'CALENDAR_CHANGE_CONFIRM_14_MOVES',
      commandType: 'ACT.CALENDAR_CHANGE_CONFIRM',
      payload: {
        flowCaseRef: ref('flow', 'FLOW_CHANGE_14'),
        assessmentRef: ref('assessment', 'ASSESS_DENSE'),
        reason: 'Stress 14 moves'
      }
    },
    {
      scenario: 'ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN_20_PERSONS',
      commandType: 'ACT.ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN',
      payload: {
        activityRefs: [ref('activity', 'ATV_ORD_DENSE_0'), ref('activity', 'ATV_PRES_DENSE_0')],
        personRefs: fx.memberIds.slice(0, 20).map((id) => ref('person', id)),
        newDeadline: fx.now + 86400000,
        reasonCode: 'SYSTEM_FAILURE',
        reason: 'Stress 20 persons'
      }
    },
    {
      scenario: 'ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN_35_PERSONS_OVER_TARGET_CAP',
      commandType: 'ACT.ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN',
      payload: {
        activityRefs: [ref('activity', 'ATV_ORD_DENSE_0')],
        personRefs: fx.memberIds.slice(0, 35).map((id) => ref('person', id)),
        newDeadline: fx.now + 86400000,
        reasonCode: 'SYSTEM_FAILURE',
        reason: 'Stress 35 persons'
      }
    }
  ];
  const stressResults = stressScenarios.map((sc, idx) => ({
    scenario: sc.scenario,
    ...runActCommand(null, fx, sc.commandType, sc.payload, makeOpId(500 + idx))
  }));

  const memberResults = runMemberCommands(fx);

  const allCommands = [...actResults, ...memberResults];
  const actSorted = [...actResults]
    .filter((r) => typeof r.expectedRefsSize === 'number')
    .sort((a, b) => b.expectedRefsSize - a.expectedRefsSize || b.reads - a.reads || a.commandType.localeCompare(b.commandType));

  const priorityCandidatesOnda4A = [
    ...actSorted.slice(0, 15).map((r) => ({
      commandType: r.commandType,
      architecture: 'ACT',
      expectedRefsSize: r.expectedRefsSize,
      proximityToActLimit: r.proximityToActLimit,
      reads: r.reads,
      scopeTooLargeOccurred: r.scopeTooLargeOccurred,
      rationale: r.scopeTooLargeOccurred
        ? 'Excedeu teto canonico de dependencias ACT (48) em fixture densa'
        : r.proximityToActLimit >= 0.45
          ? 'Alta concentracao de dependencias em relacao ao teto de 48'
          : 'Candidato observado por volume de dependencias/leituras em ciclo denso'
    })),
    ...stressResults
      .filter((s) => s.scopeTooLargeOccurred || (s.proximityToActLimit || 0) >= 0.5)
      .map((s) => ({
        commandType: s.commandType,
        scenario: s.scenario,
        architecture: 'ACT',
        expectedRefsSize: s.expectedRefsSize,
        proximityToActLimit: s.proximityToActLimit,
        reads: s.reads,
        scopeTooLargeOccurred: s.scopeTooLargeOccurred,
        rationale: 'Cenario stress de alta densidade (' + s.scenario + ')'
      }))
  ];

  const report = {
    schemaVersion: 1,
    generatedAtUtc: new Date().toISOString(),
    diagnosticOnly: true,
    fixtureCharacteristics: {
      syntheticMembers: fx.memberIds.length,
      axes: fx.axisCodes.length,
      presentationSessions: 20,
      presentationUnitHeads: 24,
      calendarAssignments: 20,
      canonicalPresentations: 21,
      canonicalActivities: 22,
      actDependencyLimit: ACT_DEPENDENCY_LIMIT,
      actTargetRefsLimit: ACT_TARGET_REFS_LIMIT,
      storeDocCacheLimit: STORE_DOC_CACHE_LIMIT,
      storeWriteLimit: STORE_WRITE_LIMIT
    },
    catalogSummary: {
      totalCommands: COMMAND_TYPES.size,
      actCommands: ACT_COMMAND_TYPES.size,
      memberCommands: MEMBER_COMMAND_TYPES.size,
      domainContractsCount: Object.keys(domainCatalog).length,
      exercisedOk: allCommands.filter((c) => c.status === 'EXERCISED_OK').length,
      exercisedCapacityLimit: allCommands.filter((c) => c.status === 'EXERCISED_CAPACITY_LIMIT').length,
      harnessErrorsOrUnexercised: allCommands.filter((c) => !['EXERCISED_OK', 'EXERCISED_CAPACITY_LIMIT'].includes(c.status)).length
    },
    actCommands: actResults,
    memberCommands: memberResults,
    stressScenarios: stressResults,
    priorityCandidatesOnda4A
  };

  if (outDir) {
    fs.mkdirSync(outDir, { recursive: true });
    fs.writeFileSync(path.join(outDir, 'command-capacity-report.json'), JSON.stringify(report, null, 2) + '\n');
    const md = [
      '# Relatório Diagnóstico de Capacidade de Comandos (Onda 2R)',
      '',
      `- Total catalogado: **${report.catalogSummary.totalCommands}** (\`${report.catalogSummary.actCommands}\` ACT + \`${report.catalogSummary.memberCommands}\` Member)`,
      `- Exercitados OK: **${report.catalogSummary.exercisedOk}** | Limite de capacidade observado: **${report.catalogSummary.exercisedCapacityLimit}** | Não exercitados/erro de harness: **${report.catalogSummary.harnessErrorsOrUnexercised}**`,
      '',
      '## Top Candidatos ACT para Onda 4A (Fixture Densa)',
      '',
      '| Comando | `expectedRefs.size` | Proximidade (`x/48`) | Raízes primárias | Leituras | `SCOPE_TOO_LARGE` |',
      '|---|---|---|---|---|---|',
      ...actSorted.slice(0, 20).map((r) => `| \`${r.commandType}\` | ${r.expectedRefsSize} | ${(r.proximityToActLimit * 100).toFixed(1)}% | ${r.primaryRootsCount} | ${r.reads} | ${r.scopeTooLargeOccurred} |`),
      '',
      '## Cenários Stress de Alta Densidade',
      '',
      '| Cenário | Comando | Status | `expectedRefs.size` | Leituras | `SCOPE_TOO_LARGE` | Código |',
      '|---|---|---|---|---|---|---|',
      ...stressResults.map((s) => `| \`${s.scenario}\` | \`${s.commandType}\` | ${s.status} | ${s.expectedRefsSize ?? 'N/A'} | ${s.reads} | ${s.scopeTooLargeOccurred} | ${s.errorCode || 'OK'} |`),
      '',
      '## Comandos Member (Arquitetura Própria — Sem Teto ACT de 48)',
      '',
      '| Comando | Status | `expectedRevisions` | Paths Agregado | Leituras | Escritas | Proximidade Cache (`reads/720`) |',
      '|---|---|---|---|---|---|---|',
      ...memberResults.map((r) => `| \`${r.commandType}\` | ${r.status} | ${r.expectedRevisionsCount} | ${r.aggregatePathsCount} | ${r.reads} | ${r.writes} | ${(r.proximityToStoreReadLimit * 100).toFixed(1)}% |`)
    ].join('\n') + '\n';
    fs.writeFileSync(path.join(outDir, 'command-capacity-report.md'), md);
  }

  return report;
}

if (require.main === module) {
  let outDir = null;
  const idx = process.argv.indexOf('--out-dir');
  if (idx >= 0 && process.argv[idx + 1]) outDir = path.resolve(process.argv[idx + 1]);
  const rep = runHarness({ outDir });
  console.log(JSON.stringify({
    catalogSummary: rep.catalogSummary,
    topAct: rep.actCommands
      .filter((x) => typeof x.expectedRefsSize === 'number')
      .sort((a, b) => b.expectedRefsSize - a.expectedRefsSize)
      .slice(0, 10)
      .map((x) => ({ commandType: x.commandType, expectedRefsSize: x.expectedRefsSize, proximity: x.proximityToActLimit, reads: x.reads })),
    stress: rep.stressScenarios.map((s) => ({ scenario: s.scenario, status: s.status, expectedRefsSize: s.expectedRefsSize, errorCode: s.errorCode, reasonCode: s.reasonCode })),
    memberSummary: rep.memberCommands.map((m) => ({ commandType: m.commandType, status: m.status, expectedRevisionsCount: m.expectedRevisionsCount, reads: m.reads, writes: m.writes })),
    failures: [...rep.actCommands, ...rep.memberCommands].filter((x) => !['EXERCISED_OK', 'EXERCISED_CAPACITY_LIMIT'].includes(x.status))
  }, null, 2));
}

module.exports = {
  runHarness,
  ACT_DEPENDENCY_LIMIT,
  ACT_TARGET_REFS_LIMIT,
  STORE_DOC_CACHE_LIMIT,
  STORE_WRITE_LIMIT
};
