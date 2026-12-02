'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const { Timestamp } = require('@google-cloud/firestore');
const { encode, decode } = require('../src/firestore.cjs');
const { fixture: extraordinaryFixture } = require('./theme-extraordinary-pipeline.test.cjs');
const ref = (kind, id) => ({ kind, id });
const nodeConfig = { environment: 'DEV', projectId: 'demo-geapa-functions-local', database: '(default)', host: 'firestore.googleapis.com', port: 443 };
const { createContains } = require('../src/act-cycle-scope.cjs');
const { CATEGORIES, classifyPresentation, auditConfig } = require('../scripts/audit-cycle-presentations.cjs');

const clone = v => (v === undefined ? undefined : decode(encode(v)));

function buildCycleAuditFixture(opts = {}) {
  const s = extraordinaryFixture(false);
  const cycId = 'SYN_2026';
  const now = s.now;
  const env = JSON.parse(s.domain.run('() => f4ExecutionEnvironment_()', {}));
  const bucket = env.project + '.firebasestorage.app';
  const dayOffset = d => new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(now + d * 86400000));

  // Cycle SYN_2026 (mirroring PROD GEAPA_2026 structure)
  const cfgId = 'CFG_SYN_2026';
  s.docs['presentationCycles/' + cycId] = {
    id: cycId, revision: 2, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2',
    status: 'OPEN', cycleLabel: 'Ciclo Sintético 2026',
    civilStart: dayOffset(-240), civilEnd: dayOffset(10),
    currentConfigRef: { kind: 'config', id: cfgId, parent: cycId }
  };
  s.docs['presentationCycles/' + cycId + '/configRevisions/' + cfgId] = {
    id: cfgId, revision: 1, approved: true,
    parameters: {
      planningMode: 'RECOGNIZED_PREAGENDA',
      early: false,
      quota: false,
      shared: false,
      dynamic: false,
      timezone: 'America/Cuiaba',
      newDateMinimumDays: 30,
      thematicMinimumDays: 20,
      titleMinimumDays: 10,
      principalAxisRequired: true,
      secondaryAxisEnabled: true,
      axisRefs: [ref('policy', 'SYN_AXIS'), ref('policy', 'SYN_AXIS_2')],
      clockPolicyRef: ref('policy', 'SYN_CLOCK'),
      preAgendaPolicyRef: ref('policy', 'SYN_PREAGENDA'),
      ordinaryMaterialRequirementRef: ref('policy', 'SYN_MAT_TEMPLATE')
    }
  };
  s.docs['presentationPolicyReferences/SYN_AXIS'] = { id: 'SYN_AXIS', revision: 1, approved: true, active: true, usage: 'THEMATIC_AXIS', label: 'Eixo Sintético 1' };
  s.docs['presentationPolicyReferences/SYN_AXIS_2'] = { id: 'SYN_AXIS_2', revision: 1, approved: true, active: true, usage: 'THEMATIC_AXIS', label: 'Eixo Sintético 2' };
  s.docs['presentationPolicyReferences/SYN_CLOCK'] = { id: 'SYN_CLOCK', revision: 1, approved: true, active: true, usage: 'THEMATIC_CLOCK', unit: 'HOURS', amount: 48 };
  s.docs['presentationPolicyReferences/SYN_MAT_TEMPLATE'] = {
    id: 'SYN_MAT_TEMPLATE', revision: 1, approved: true, active: true, usage: 'MATERIAL_REQUIREMENT',
    cycleRef: ref('cycle', cycId),
    finalEndExclusive: Timestamp.fromMillis(now + 11 * 86400000),
    uploadPolicyRef: ref('policy', 'SYN_MAT_UPLOAD'),
    items: [{ itemId: 'SLIDES', label: 'Arquivo completo', required: true }]
  };
  s.docs['presentationPolicyReferences/SYN_MAT_UPLOAD'] = {
    id: 'SYN_MAT_UPLOAD', revision: 1, approved: true, active: true, usage: 'MATERIAL_UPLOAD',
    cycleRef: ref('cycle', cycId),
    photoPolicyRef: opts.noPhotoPolicy ? null : ref('policy', 'SYN_PHOTO_POL'),
    workspace: { enabled: true, provider: 'GOOGLE_CLOUD_STORAGE', projectId: env.project, bucket, prefix: env.prefix, maximumBytes: 15728640, mimeTypes: ['application/pdf', 'application/vnd.openxmlformats-officedocument.presentationml.presentation'] }
  };
  if (!opts.noPhotoPolicy) {
    s.docs['presentationPolicyReferences/SYN_PHOTO_POL'] = {
      id: 'SYN_PHOTO_POL', revision: 1, approved: true, active: true, usage: 'PRESENTATION_PHOTO',
      cycleRef: ref('cycle', cycId), allowBoardUpload: true, allowMemberUpload: false, allowBoardReview: true,
      required: opts.photoRequired === true,
      workspace: { enabled: true, provider: 'GOOGLE_CLOUD_STORAGE', projectId: env.project, bucket, prefix: env.prefix, maximumBytes: 10485760, mimeTypes: ['image/png', 'image/jpeg'] }
    };
  }

  // Expired capacity head (like PROD presentationCapacityHeads/GEAPA_2026)
  s.docs['presentationCapacityHeads/registry'] = { id: 'registry', kind: 'DOMAIN_FENCE', revision: 10, membersEpoch: 38, cycleRegistryEpoch: 2 };
  s.docs['presentationCapacityHeads/' + cycId] = {
    id: cycId, kind: 'CYCLE', revision: 5, state: 'SEALED',
    cycleRef: ref('cycle', cycId),
    synchronizedMembersEpoch: 1, synchronizedCycleRegistryEpoch: 2,
    validUntil: Timestamp.fromMillis(now - 35 * 86400000)
  };

  // Synthetic members (anonymous)
  for (const [pid, label] of [
    ['PES-900001', 'Apresentador Sintético A'],
    ['PES-900002', 'Apresentador Sintético B'],
    ['PES-900003', 'Apresentador Sintético C'],
    ['PES-900004', 'Apresentador Sintético D'],
    ['PES-900005', 'Apresentador Sintético E'],
    ['PES-900006', 'Apresentador Sintético F'],
    ['PES-900007', 'Apresentador Sintético G']
  ]) {
    s.docs['memberIdentities/' + pid] = { id: pid, idPessoa: pid, displayName: label };
    s.docs['memberAggregateHeads/' + pid] = { id: pid, revision: 1, paths: ['memberIdentities/' + pid] };
  }

  // Pre-agenda policy covering 0024 and 0025
  s.docs['presentationPolicyReferences/SYN_PREAGENDA'] = {
    id: 'SYN_PREAGENDA', revision: 1, approved: true, active: true, usage: 'HISTORICAL_PREAGENDA',
    cycleRef: ref('cycle', cycId),
    validFrom: Timestamp.fromMillis(now - 36 * 86400000),
    validUntil: Timestamp.fromMillis(now + 11 * 86400000),
    decisionBasis: { reason: 'Pre-agendas sintéticas', evidenceRef: 'EV_PREAGENDA' },
    items: [
      {
        activityRef: ref('activity', 'ATV-SYN-0025'),
        presentationRef: ref('presentation', 'APR-SYN-0025'),
        personRef: ref('person', 'PES-900001'),
        civilDate: dayOffset(-12),
        deadlineDecisions: [{ stage: 'CALENDAR', basis: 'PREEXISTING_SCHEDULE', reason: 'Agendamento pré-existente', evidenceRef: 'EV', until: now - 12 * 86400000 }]
      },
      {
        activityRef: ref('activity', 'ATV-SYN-0024'),
        presentationRef: ref('presentation', 'APR-SYN-0024'),
        personRef: ref('person', 'PES-900002'),
        civilDate: dayOffset(-19),
        deadlineDecisions: [{ stage: 'CALENDAR', basis: 'PREEXISTING_SCHEDULE', reason: 'Agendamento pré-existente', evidenceRef: 'EV', until: now - 19 * 86400000 }]
      }
    ]
  };

  // 1) Past SCHEDULED activity with closed attendance, unit, and HISTORICAL_PARTIAL APR (Case 0025)
  s.docs['canonicalActivities/ATV-SYN-0025'] = {
    id: 'ATV-SYN-0025', revision: 6, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2',
    status: 'SCHEDULED', legacyStatus: 'PLANEJADA', civilDate: dayOffset(-12),
    title: 'Apresentação de Membro', location: 'Sala A', format: 'PRESENCIAL',
    cycleId: cycId, cycleRef: ref('cycle', cycId),
    personRef: ref('person', 'PES-900001'),
    presentationSessionRef: ref('session', 'SES_SYN_0025'),
    historicalPresentationRefs: [ref('presentation', 'APR-SYN-0025')],
    provenanceHead: ref('evidence', 'SRC_ATV_0025'),
    typeSnapshot: { name: 'Apresentação de Membro', countsAttendance: true, countsAbsence: true, allowsJustification: true, portalModel: { memberPresentation: true } },
    promotion: { schemaVersion: 'activity-operational-promotion-v1', fromMode: 'HISTORICAL_PARTIAL', sourceRef: ref('evidence', 'SRC_ATV_0025') }
  };
  s.docs['activityAttendanceCollections/ATV-SYN-0025'] = {
    id: 'ATV-SYN-0025', revision: 3, state: 'CLOSED', activityRef: ref('activity', 'ATV-SYN-0025'),
    lastFinalizedAt: Timestamp.fromMillis(now - 12 * 86400000), recordedFactCount: 21
  };
  s.docs['presentationSessions/SES_SYN_0025'] = {
    id: 'SES_SYN_0025', revision: 2, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycId),
    activityRef: ref('activity', 'ATV-SYN-0025'), civilDate: dayOffset(-12),
    config: { capacity: 1, destination: 'ORDINARY' },
    slots: [{ unitRef: ref('unit', 'UNIT_SYN_0025'), assignmentRef: ref('assignment', 'ASG_SYN_0025') }]
  };
  s.docs['calendarAssignments/ASG_SYN_0025'] = {
    id: 'ASG_SYN_0025', revision: 1, recordMode: 'NEW_V2', status: 'CONFIRMED',
    cycleRef: ref('cycle', cycId), unitRef: ref('unit', 'UNIT_SYN_0025'), sessionRef: ref('session', 'SES_SYN_0025')
  };
  s.docs['presentationFlowCases/UNIT_SYN_0025'] = {
    id: 'UNIT_SYN_0025', revision: 1, recordMode: 'NEW_V2', kind: 'HISTORICAL_PREAGENDA', approved: true, active: true,
    cycleRef: ref('cycle', cycId), unitRef: ref('unit', 'UNIT_SYN_0025'), personRef: ref('person', 'PES-900001'),
    activityRef: ref('activity', 'ATV-SYN-0025'), presentationRef: ref('presentation', 'APR-SYN-0025'),
    policyRef: ref('policy', 'SYN_PREAGENDA')
  };
  s.docs['presentationUnitHeads/UNIT_SYN_0025'] = {
    id: 'UNIT_SYN_0025', revision: 2, recordMode: 'NEW_V2', originRef: { kind: 'CORE_COMMAND', operationId: 'a'.repeat(32) }, operationId: 'a'.repeat(32),
    cycleRef: ref('cycle', cycId), personRef: ref('person', 'PES-900001'),
    assignmentRef: ref('assignment', 'ASG_SYN_0025'), preAgendaBasisRef: ref('flow', 'UNIT_SYN_0025')
  };
  s.docs['canonicalPresentations/APR-SYN-0025'] = {
    id: 'APR-SYN-0025', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
    unitRef: null, assignmentRef: null,
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-SYN-0025') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-900001') },
    legacyStatus: 'PLANEJADA', title: 'Apresentação de Membro',
    provenanceHead: ref('evidence', 'SRC_APR_0025'), evidenceScope: ['MIGRATION']
  };
  s.docs['migrationEvidence/SRC_ATV_0025'] = { id: 'SRC_ATV_0025', schemaVersion: 'act-migration-assertion-v1', literal: { ID_ATIVIDADE: 'ATV-SYN-0025', CICLO: cycId } };
  s.docs['migrationEvidence/SRC_APR_0025'] = {
    id: 'SRC_APR_0025', schemaVersion: 'act-migration-assertion-v1',
    literal: { ID_APRESENTACAO: 'APR-SYN-0025', ID_ATIVIDADE: 'ATV-SYN-0025', TITULO_APRESENTACAO: '', EIXO_TEMATICO_PRINCIPAL: '', EIXO_TEMATICO_SECUNDARIO: '', STATUS_TITULO_EIXO: 'PENDENTE', STATUS_ENVIO_MATERIAL: 'PENDENTE' }
  };

  // 2) Past SCHEDULED activity WITH APPROVED thematic request on preAgendaUnit (Case 0024)
  s.docs['canonicalActivities/ATV-SYN-0024'] = {
    id: 'ATV-SYN-0024', revision: 6, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2',
    status: 'SCHEDULED', legacyStatus: 'PLANEJADA', civilDate: dayOffset(-19),
    title: 'Apresentação de Membro', location: 'Sala A', format: 'PRESENCIAL',
    cycleId: cycId, cycleRef: ref('cycle', cycId),
    personRef: ref('person', 'PES-900002'),
    presentationSessionRef: ref('session', 'SES_SYN_0024'),
    historicalPresentationRefs: [ref('presentation', 'APR-SYN-0024')],
    provenanceHead: ref('evidence', 'SRC_ATV_0024'),
    typeSnapshot: { name: 'Apresentação de Membro', countsAttendance: true, countsAbsence: true, allowsJustification: true, portalModel: { memberPresentation: true } },
    promotion: { schemaVersion: 'activity-operational-promotion-v1', fromMode: 'HISTORICAL_PARTIAL', sourceRef: ref('evidence', 'SRC_ATV_0024') }
  };
  s.docs['presentationSessions/SES_SYN_0024'] = {
    id: 'SES_SYN_0024', revision: 2, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycId),
    activityRef: ref('activity', 'ATV-SYN-0024'), civilDate: dayOffset(-19),
    config: { capacity: 1, destination: 'ORDINARY' },
    slots: [{ unitRef: ref('unit', 'UNIT_SYN_0024'), assignmentRef: ref('assignment', 'ASG_SYN_0024') }]
  };
  s.docs['calendarAssignments/ASG_SYN_0024'] = {
    id: 'ASG_SYN_0024', revision: 1, recordMode: 'NEW_V2', status: 'CONFIRMED',
    cycleRef: ref('cycle', cycId), unitRef: ref('unit', 'UNIT_SYN_0024'), sessionRef: ref('session', 'SES_SYN_0024')
  };
  s.docs['presentationFlowCases/UNIT_SYN_0024'] = {
    id: 'UNIT_SYN_0024', revision: 1, recordMode: 'NEW_V2', kind: 'HISTORICAL_PREAGENDA', approved: true, active: true,
    cycleRef: ref('cycle', cycId), unitRef: ref('unit', 'UNIT_SYN_0024'), personRef: ref('person', 'PES-900002'),
    activityRef: ref('activity', 'ATV-SYN-0024'), presentationRef: ref('presentation', 'APR-SYN-0024'),
    policyRef: ref('policy', 'SYN_PREAGENDA')
  };
  s.docs['presentationThematicRequests/TH_SYN_0024'] = {
    id: 'TH_SYN_0024', revision: 2, recordMode: 'NEW_V2', originRef: { kind: 'CORE_COMMAND', operationId: 'b'.repeat(32) }, operationId: 'b'.repeat(32),
    cycleRef: ref('cycle', cycId), unitRef: ref('unit', 'UNIT_SYN_0024'), personRef: ref('person', 'PES-900002'),
    workflowState: 'APPROVED',
    principalAxisRef: ref('policy', 'SYN_AXIS'), secondaryAxisRef: ref('policy', 'SYN_AXIS_2'),
    candidate: { titleOrObject: 'Tema Aprovado Sintético 0024', summary: 'Resumo aprovado sintético', principalAxisRef: ref('policy', 'SYN_AXIS'), secondaryAxisRef: ref('policy', 'SYN_AXIS_2') }
  };
  s.docs['presentationUnitHeads/UNIT_SYN_0024'] = {
    id: 'UNIT_SYN_0024', revision: 3, recordMode: 'NEW_V2', originRef: { kind: 'CORE_COMMAND', operationId: 'b'.repeat(32) }, operationId: 'b'.repeat(32),
    cycleRef: ref('cycle', cycId), personRef: ref('person', 'PES-900002'),
    assignmentRef: ref('assignment', 'ASG_SYN_0024'), preAgendaBasisRef: ref('flow', 'UNIT_SYN_0024'),
    thematicRequestRef: ref('thematic', 'TH_SYN_0024')
  };
  s.docs['canonicalPresentations/APR-SYN-0024'] = {
    id: 'APR-SYN-0024', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
    unitRef: null, assignmentRef: null,
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-SYN-0024') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-900002') },
    legacyStatus: 'PLANEJADA', title: 'Apresentação de Membro',
    provenanceHead: ref('evidence', 'SRC_APR_0024'), evidenceScope: ['MIGRATION']
  };
  s.docs['migrationEvidence/SRC_ATV_0024'] = { id: 'SRC_ATV_0024', schemaVersion: 'act-migration-assertion-v1', literal: { ID_ATIVIDADE: 'ATV-SYN-0024', CICLO: cycId } };
  s.docs['migrationEvidence/SRC_APR_0024'] = {
    id: 'SRC_APR_0024', schemaVersion: 'act-migration-assertion-v1',
    literal: { ID_APRESENTACAO: 'APR-SYN-0024', ID_ATIVIDADE: 'ATV-SYN-0024', TITULO_APRESENTACAO: '', STATUS_TITULO_EIXO: 'PENDENTE', STATUS_ENVIO_MATERIAL: 'PENDENTE' }
  };

  // 3) Realized OCCURRED activity with HISTORICAL_PARTIAL presentation (Case 0017)
  s.docs['canonicalActivities/ATV-SYN-0017'] = {
    id: 'ATV-SYN-0017', revision: 4, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2',
    status: 'OCCURRED', legacyStatus: 'REALIZADA', civilDate: dayOffset(-82),
    title: 'Estudo Sintético 0017', cycleId: cycId, cycleRef: ref('cycle', cycId),
    realizationRef: ref('activityRealization', 'RZ_SYN_0017'),
    historicalPresentationRefs: [ref('presentation', 'APR-SYN-0017')],
    provenanceHead: ref('evidence', 'SRC_ATV_0017'),
    importRecognition: { schemaVersion: 'act-import-recognition-v1', previousMode: 'HISTORICAL_PARTIAL' }
  };
  s.docs['activityRealizations/RZ_SYN_0017'] = {
    id: 'RZ_SYN_0017', revision: 1, recognized: true, occurred: true, activityRef: ref('activity', 'ATV-SYN-0017'),
    occurrenceTemporalObject: { precision: 'DAY', civilDate: dayOffset(-82) }
  };
  s.docs['canonicalPresentations/APR-SYN-0017'] = {
    id: 'APR-SYN-0017', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
    unitRef: null, assignmentRef: null,
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-SYN-0017') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-900003') },
    legacyStatus: 'REALIZADA', title: 'Estudo Sintético 0017',
    provenanceHead: ref('evidence', 'SRC_APR_0017'), evidenceScope: ['MIGRATION']
  };
  s.docs['migrationEvidence/SRC_ATV_0017'] = { id: 'SRC_ATV_0017', schemaVersion: 'act-migration-assertion-v1', literal: { ID_ATIVIDADE: 'ATV-SYN-0017', CICLO: cycId } };
  s.docs['migrationEvidence/SRC_APR_0017'] = {
    id: 'SRC_APR_0017', schemaVersion: 'act-migration-assertion-v1',
    literal: { ID_APRESENTACAO: 'APR-SYN-0017', ID_ATIVIDADE: 'ATV-SYN-0017', TITULO_APRESENTACAO: '', STATUS_TITULO_EIXO: 'PENDENTE', STATUS_ENVIO_MATERIAL: 'PENDENTE' }
  };

  // 4) Realized OCCURRED activity with placeholder title "Apresentação de Membro" (Case 0016)
  s.docs['canonicalActivities/ATV-SYN-0016'] = {
    id: 'ATV-SYN-0016', revision: 4, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2',
    status: 'OCCURRED', legacyStatus: 'REALIZADA', civilDate: dayOffset(-89),
    title: 'Apresentação de Membro', cycleId: cycId, cycleRef: ref('cycle', cycId),
    realizationRef: ref('activityRealization', 'RZ_SYN_0016'),
    historicalPresentationRefs: [ref('presentation', 'APR-SYN-0016')],
    provenanceHead: ref('evidence', 'SRC_ATV_0016'),
    importRecognition: { schemaVersion: 'act-import-recognition-v1', previousMode: 'HISTORICAL_PARTIAL' }
  };
  s.docs['activityRealizations/RZ_SYN_0016'] = { id: 'RZ_SYN_0016', revision: 1, recognized: true, occurred: true, activityRef: ref('activity', 'ATV-SYN-0016') };
  s.docs['canonicalPresentations/APR-SYN-0016'] = {
    id: 'APR-SYN-0016', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
    unitRef: null, assignmentRef: null,
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-SYN-0016') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-900004') },
    legacyStatus: 'REALIZADA', title: 'Apresentação de Membro',
    provenanceHead: ref('evidence', 'SRC_APR_0016'), evidenceScope: ['MIGRATION']
  };
  s.docs['migrationEvidence/SRC_ATV_0016'] = { id: 'SRC_ATV_0016', schemaVersion: 'act-migration-assertion-v1', literal: { ID_ATIVIDADE: 'ATV-SYN-0016', CICLO: cycId } };
  s.docs['migrationEvidence/SRC_APR_0016'] = {
    id: 'SRC_APR_0016', schemaVersion: 'act-migration-assertion-v1',
    literal: { ID_APRESENTACAO: 'APR-SYN-0016', ID_ATIVIDADE: 'ATV-SYN-0016', TITULO_APRESENTACAO: '', STATUS_TITULO_EIXO: 'PENDENTE', STATUS_ENVIO_MATERIAL: 'PENDENTE' }
  };

  // 5) Already regularized presentation (Case 0014 regularized)
  s.docs['canonicalActivities/ATV-SYN-0014'] = {
    id: 'ATV-SYN-0014', revision: 4, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2',
    status: 'OCCURRED', legacyStatus: 'REALIZADA', civilDate: dayOffset(-103),
    title: 'Apresentação Regularizada', cycleId: cycId, cycleRef: ref('cycle', cycId),
    realizationRef: ref('activityRealization', 'RZ_SYN_0014'),
    historicalPresentationRefs: [ref('presentation', 'APR-SYN-0014')],
    provenanceHead: ref('evidence', 'SRC_ATV_0014'),
    importRecognition: { schemaVersion: 'act-import-recognition-v1', previousMode: 'HISTORICAL_PARTIAL' }
  };
  s.docs['activityRealizations/RZ_SYN_0014'] = { id: 'RZ_SYN_0014', revision: 1, recognized: true, occurred: true, activityRef: ref('activity', 'ATV-SYN-0014') };
  s.docs['canonicalPresentations/APR-SYN-0014'] = {
    id: 'APR-SYN-0014', revision: 2, recordMode: 'HISTORICAL_PARTIAL',
    unitRef: null, assignmentRef: null,
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-SYN-0014') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-900005') },
    legacyStatus: 'REALIZADA', title: 'Apresentação Regularizada',
    documentaryTheme: { titleOrObject: 'Apresentação Regularizada', summary: 'Resumo completo', principalAxisRef: ref('policy', 'SYN_AXIS'), secondaryAxisRef: ref('policy', 'SYN_AXIS_2') },
    documentaryMaterial: { revision: 1, artifactRef: ref('artifact', 'ART_SYN_0014') },
    photo: { revision: 1, state: 'APPROVED', link: 'https://drive.google.com/file/d/abc123/view' },
    provenanceHead: ref('evidence', 'SRC_APR_0014'), evidenceScope: ['MIGRATION']
  };
  s.docs['migrationEvidence/SRC_ATV_0014'] = { id: 'SRC_ATV_0014', schemaVersion: 'act-migration-assertion-v1', literal: { ID_ATIVIDADE: 'ATV-SYN-0014', CICLO: cycId } };
  s.docs['migrationEvidence/SRC_APR_0014'] = {
    id: 'SRC_APR_0014', schemaVersion: 'act-migration-assertion-v1',
    literal: { ID_APRESENTACAO: 'APR-SYN-0014', ID_ATIVIDADE: 'ATV-SYN-0014', TITULO_APRESENTACAO: 'Apresentação Regularizada', EIXO_TEMATICO_PRINCIPAL: 'Eixo Sintético 1', EIXO_TEMATICO_SECUNDARIO: 'Eixo Sintético 2', STATUS_TITULO_EIXO: 'APROVADO', STATUS_ENVIO_MATERIAL: 'RECEBIDO', LINK_MATERIAL_APRESENTACAO: 'https://drive.google.com/file/d/slide14/view' }
  };

  // 6) Cancelled activity (Case 0019)
  s.docs['canonicalActivities/ATV-SYN-0019'] = {
    id: 'ATV-SYN-0019', revision: 2, schemaVersion: 'act-v2-candidate', recordMode: 'HISTORICAL_RECOGNIZED',
    status: 'CANCELLED', legacyStatus: 'CANCELADA', civilDate: dayOffset(-61),
    title: 'Apresentação Cancelada', cycleId: cycId, cycleRef: ref('cycle', cycId),
    historicalPresentationRefs: [ref('presentation', 'APR-SYN-0019')],
    provenanceHead: ref('evidence', 'SRC_ATV_0019'),
    historicalResolution: { schemaVersion: 'activity-historical-resolution-v1', kind: 'HISTORICAL_CANCELLED', state: 'FINAL' }
  };
  s.docs['canonicalPresentations/APR-SYN-0019'] = {
    id: 'APR-SYN-0019', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
    unitRef: null, assignmentRef: null,
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-SYN-0019') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-900006') },
    legacyStatus: 'CANCELADA', title: 'Apresentação de Membro',
    provenanceHead: ref('evidence', 'SRC_APR_0019'), evidenceScope: ['MIGRATION']
  };
  s.docs['migrationEvidence/SRC_ATV_0019'] = { id: 'SRC_ATV_0019', schemaVersion: 'act-migration-assertion-v1', literal: { ID_ATIVIDADE: 'ATV-SYN-0019', CICLO: cycId } };
  s.docs['migrationEvidence/SRC_APR_0019'] = { id: 'SRC_APR_0019', schemaVersion: 'act-migration-assertion-v1', literal: { ID_APRESENTACAO: 'APR-SYN-0019', ID_ATIVIDADE: 'ATV-SYN-0019', TITULO_APRESENTACAO: '' } };

  // 7) Past HISTORICAL_RESCHEDULE without session/realization (Case 0015)
  s.docs['canonicalActivities/ATV-SYN-0015'] = {
    id: 'ATV-SYN-0015', revision: 3, schemaVersion: 'act-v2-candidate', recordMode: 'HISTORICAL_RECOGNIZED',
    status: 'SCHEDULED', legacyStatus: 'PLANEJADA', civilDate: dayOffset(-5),
    title: 'Apresentação Reagendada', cycleId: cycId, cycleRef: ref('cycle', cycId),
    historicalPresentationRefs: [ref('presentation', 'APR-SYN-0015')],
    provenanceHead: ref('evidence', 'SRC_ATV_0015'),
    historicalResolution: { schemaVersion: 'activity-historical-resolution-v1', kind: 'HISTORICAL_RESCHEDULE', state: 'FINAL' }
  };
  s.docs['canonicalPresentations/APR-SYN-0015'] = {
    id: 'APR-SYN-0015', revision: 2, recordMode: 'HISTORICAL_PARTIAL',
    unitRef: null, assignmentRef: null,
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-SYN-0015') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-900007') },
    legacyStatus: 'PLANEJADA', title: 'Apresentação de Membro',
    provenanceHead: ref('evidence', 'SRC_APR_0015'), evidenceScope: ['MIGRATION']
  };
  s.docs['migrationEvidence/SRC_ATV_0015'] = { id: 'SRC_ATV_0015', schemaVersion: 'act-migration-assertion-v1', literal: { ID_ATIVIDADE: 'ATV-SYN-0015', CICLO: cycId } };
  s.docs['migrationEvidence/SRC_APR_0015'] = { id: 'SRC_APR_0015', schemaVersion: 'act-migration-assertion-v1', literal: { ID_APRESENTACAO: 'APR-SYN-0015', ID_ATIVIDADE: 'ATV-SYN-0015', TITULO_APRESENTACAO: '' } };

  // 8) Activity with multiple presentations (one eligible + one already regularized)
  s.docs['canonicalActivities/ATV-SYN-MULTI'] = {
    id: 'ATV-SYN-MULTI', revision: 2, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2',
    status: 'OCCURRED', legacyStatus: 'REALIZADA', civilDate: dayOffset(-75),
    title: 'Sessão Dupla Sintética', cycleId: cycId, cycleRef: ref('cycle', cycId),
    realizationRef: ref('activityRealization', 'RZ_SYN_MULTI'),
    historicalPresentationRefs: [ref('presentation', 'APR-SYN-M1'), ref('presentation', 'APR-SYN-M2')],
    provenanceHead: ref('evidence', 'SRC_ATV_MULTI'),
    importRecognition: { schemaVersion: 'act-import-recognition-v1', previousMode: 'HISTORICAL_PARTIAL' }
  };
  s.docs['activityRealizations/RZ_SYN_MULTI'] = { id: 'RZ_SYN_MULTI', revision: 1, recognized: true, occurred: true, activityRef: ref('activity', 'ATV-SYN-MULTI') };
  s.docs['canonicalPresentations/APR-SYN-M1'] = {
    id: 'APR-SYN-M1', revision: 1, recordMode: 'HISTORICAL_PARTIAL', unitRef: null,
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-SYN-MULTI') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-900003') },
    legacyStatus: 'REALIZADA', title: 'Bloco 1 Regularizado',
    documentaryTheme: { titleOrObject: 'Bloco 1 Regularizado', summary: 'Resumo 1', principalAxisRef: ref('policy', 'SYN_AXIS'), secondaryAxisRef: ref('policy', 'SYN_AXIS_2') },
    documentaryMaterial: { revision: 1, artifactRef: ref('artifact', 'ART_M1') },
    photo: { revision: 1, state: 'APPROVED', link: 'https://drive.google.com/file/d/m1/view' },
    provenanceHead: ref('evidence', 'SRC_APR_M1'), evidenceScope: ['MIGRATION']
  };
  s.docs['canonicalPresentations/APR-SYN-M2'] = {
    id: 'APR-SYN-M2', revision: 1, recordMode: 'HISTORICAL_PARTIAL', unitRef: null,
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-SYN-MULTI') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-900004') },
    legacyStatus: 'REALIZADA', title: 'Bloco 2 Pendente',
    provenanceHead: ref('evidence', 'SRC_APR_M2'), evidenceScope: ['MIGRATION']
  };
  s.docs['migrationEvidence/SRC_ATV_MULTI'] = { id: 'SRC_ATV_MULTI', schemaVersion: 'act-migration-assertion-v1', literal: { ID_ATIVIDADE: 'ATV-SYN-MULTI', CICLO: cycId } };
  s.docs['migrationEvidence/SRC_APR_M1'] = { id: 'SRC_APR_M1', schemaVersion: 'act-migration-assertion-v1', literal: { ID_APRESENTACAO: 'APR-SYN-M1', ID_ATIVIDADE: 'ATV-SYN-MULTI', TITULO_APRESENTACAO: 'Bloco 1 Regularizado' } };
  s.docs['migrationEvidence/SRC_APR_M2'] = { id: 'SRC_APR_M2', schemaVersion: 'act-migration-assertion-v1', literal: { ID_APRESENTACAO: 'APR-SYN-M2', ID_ATIVIDADE: 'ATV-SYN-MULTI', TITULO_APRESENTACAO: '' } };

  // 9) PROD-faithful cycleIds policies (NOT allowedResources list!)
  s.policy(true);
  const readOnlyPaths = [
    'presentationCapacityHeads/registry',
    'activityAttendanceRegistry/current',
    'presentationPolicyReferences/SYN_AXIS',
    'presentationPolicyReferences/SYN_AXIS_2',
    'presentationPolicyReferences/SYN_CLOCK',
    'presentationPolicyReferences/SYN_PREAGENDA',
    'presentationPolicyReferences/SYN_MAT_TEMPLATE',
    'presentationPolicyReferences/SYN_MAT_UPLOAD',
    ...(opts.noPhotoPolicy || opts.omitPhotoFromScope ? [] : ['presentationPolicyReferences/SYN_PHOTO_POL'])
  ];
  s.docs['activityAttendanceRegistry/current'] = s.docs['activityAttendanceRegistry/current'] || { id: 'current', epoch: 1 };
  const basePresPolicy = s.docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'];
  basePresPolicy.capabilities = ['PRESENTATION_BOARD_READ', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_PLAN_MANAGE', 'PRESENTATION_REALIZATION_RECOGNIZE'];
  basePresPolicy.fieldMasks = Object.fromEntries(basePresPolicy.capabilities.map(c => [c, []]));
  basePresPolicy.targets = {
    ownPerson: false,
    allowedTargetScopes: ['PRESC_' + cycId, 'PRESENTATIONS_PLAN'],
    allowedBoards: [],
    allowedRoles: [],
    allowedPersons: ['PES-000001'],
    allowedResources: readOnlyPaths,
    resourceScope: { kind: 'PRESENTATIONS', cycleIds: [cycId] }
  };
  s.docs['memberAuthzPolicies/CF_DEV_ACT_BOARD_POLICY'] = {
    ...clone(basePresPolicy),
    id: 'CF_DEV_ACT_BOARD_POLICY',
    capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE'],
    fieldMasks: { ACTIVITY_BOARD_READ: [], ACTIVITY_MANAGE: [], ACTIVITY_REALIZATION_MANAGE: [] },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['ACTIVITIES'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: ['PES-000001'],
      allowedResources: readOnlyPaths,
      resourceScope: { kind: 'ACTIVITIES', cycleIds: [cycId] }
    }
  };

  const settings = {
    commands: ['THEME_REGULARIZE_ADMIN', 'ACTIVITY_SAVE', 'ACTIVITY_REALIZE', 'PHOTO_UPLOAD_REQUEST', 'PHOTO_SUBMIT', 'PHOTO_REVIEW'],
    policyIds: ['CF_DEV_ACT_POLICY', 'CF_DEV_ACT_BOARD_POLICY']
  };
  const identity = { uid: 'CF_ADMIN', expiresAt: now + 120000 };
  const makeDbCode = 'const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));const db={get:p=>docs[p],getMany:ps=>ps.map(p=>docs[p]),query:q=>Object.keys(docs).filter(k=>k.startsWith(q.collection+"/")&&!k.slice(q.collection.length+1).includes("/")).sort().filter(k=>(q.filters||[]).every(f=>f.op==="EQUAL"?JSON.stringify(codec.encode(docs[k]?.[f.field]))===JSON.stringify(codec.encode(f.value)):true)).slice(0,q.limit||50).map(k=>({data:docs[k]}))};';
  const run = (fnStr, arg = {}) => JSON.parse(s.domain.run(fnStr, { ...arg, docs: Object.entries(s.docs).map(([p, d]) => [p, encode(d)]), settings, identity, now: s.now }));

  let serial = 100;
  const nextOp = () => (++serial).toString(16).padStart(32, '0');
  const readPendencias = (incluirSemPendencias = false) => run(`(x)=>{${makeDbCode}const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db});return f4ActivitiesPresentationCompat_(o).read('/v2/apresentacoes/pendencias',{incluirSemPendencias:x.incluirSemPendencias});}`, { incluirSemPendencias });
  const readDetail = id => run(`(x)=>{${makeDbCode}const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db});return f4ActivitiesActivityCompat_(o).read('/admin/atividades/detalhe',{idAtividade:x.id});}`, { id });
  const readRelations = id => run(`(x)=>{${makeDbCode}const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db});return f4ActivitiesPresentationCompat_(o).activityRelations(docs['canonicalActivities/'+x.id]);}`, { id });
  const readContext = id => run(`(x)=>{${makeDbCode}const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db});return f4ActivityContextActions_(o,x.id);}`, { id });
  const prepareReg = (idAp, payload, basis) => {
    const input = { operationId: nextOp(), route: '/v2/apresentacoes/titulo-eixo/registrar', basis, payload: { idApresentacao: idAp, ...payload } };
    return run(`(x)=>{${makeDbCode}const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db});return f4ActivitiesPresentationCompat_(o).prepare(x.input);}`, { input });
  };
  const applyReg = (idAp, payload, basis) => {
    const r = prepareReg(idAp, payload, basis);
    const out = s.plan(r, true);
    a.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
    return { r, out };
  };
  const operationalBoundary = {
    schemaVersion: 'act-cycle-boundary-v1',
    cycleIds: [cycId],
    readOnlyPaths,
    commands: ['ACT.THEME_REGULARIZE_ADMIN', 'ACT.ACTIVITY_REALIZE']
  };
  return { s, cycId, now, env, bucket, today: dayOffset(0), run, readPendencias, readDetail, readRelations, readContext, prepareReg, applyReg, operationalBoundary, nextOp };
}

test('Case 0025 & 0024: past SCHEDULED activity blocks extraordinary registration with Portuguese diagnostic and direct realize action, then unblocks after ACTIVITY_REALIZE preserving approved theme and avoiding duplicates', () => {
  const h = buildCycleAuditFixture();

  // 1. ATV-SYN-0025 appears in pendencias (even when incluirSemPendencias is false!) with realizacaoAtividadePendente
  const pend = h.readPendencias(false).data.pendencias;
  const row25 = pend.find(p => p.idAtividade === 'ATV-SYN-0025');
  a(row25, 'ATV-SYN-0025 must appear in pendencias');
  a.equal(row25.realizacaoAtividadePendente, true);
  a.equal(row25.acoesGestao.podeRegistrarRegularizacaoTema, false);
  a.equal(row25.diagnosticoRegularizacao.impedimentos[0].codigo, 'REALIZACAO_ATIVIDADE_PENDENTE');
  a.equal(row25.diagnosticoRegularizacao.impedimentos[0].acaoDireta, 'realize');

  // 2. Detail, relations, and /act/context agree cleanly and never emit raw "Blocked"
  const rel25 = h.readRelations('ATV-SYN-0025');
  const cont25 = rel25.pendencias.find(p => p.tipo === 'CONTINUIDADE');
  a.equal(cont25.status, 'BLOCKED');
  a.equal(cont25.statusRotulo, 'Continuidade pré-realização bloqueada');
  a(Array.isArray(cont25.motivosDescritos) && cont25.motivosDescritos.some(m => m.code === 'FUTURE_SCHEDULED_ACTIVITY_REQUIRED'));
  a.equal(rel25.apresentacoes[0].diagnosticoRegularizacao.impedimentos[0].codigo, 'REALIZACAO_ATIVIDADE_PENDENTE');

  const ctx25 = h.readContext('ATV-SYN-0025').data.actions;
  const regAct25 = ctx25.find(x => x.id === 'presentation-regularize');
  a(regAct25 && regAct25.enabled === false);
  a(regAct25.reason.includes('Registrar realização'), `Expected specific realize guidance, got: ${regAct25.reason}`);
  a(!regAct25.reason.includes('Nenhuma apresentação elegível com pendência documental'));

  // 3. Direct realization of ATV-SYN-0025 and ATV-SYN-0024 using ACTIVITY_REALIZE
  for (const id of ['ATV-SYN-0025', 'ATV-SYN-0024']) {
    const act = h.s.docs['canonicalActivities/' + id];
    const prep = h.run(`(x)=>{const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));const db={get:p=>docs[p],getMany:ps=>ps.map(p=>docs[p]),query:()=>[]};const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db});return f4ActivitiesActivityCompat_(o).prepare(x.input);}`, {
      input: { operationId: h.nextOp(), route: '/admin/atividades/realizacao', payload: { idAtividade: id, revision: act.revision, ocorreu: true, dataOcorrencia: act.civilDate, motivo: 'Realização confirmada sinteticamente' } }
    });
    const out = h.s.plan(prep, true);
    a.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
  }

  // 4. After ACTIVITY_REALIZE:
  // - pendencias has ONLY 1 row for ATV-SYN-0024 and 1 row for ATV-SYN-0025 (no duplicate APU_ + APR-!)
  const pendAfter = h.readPendencias(false).data.pendencias;
  a.equal(pendAfter.filter(p => p.idAtividade === 'ATV-SYN-0025').length, 1);
  a.equal(pendAfter.filter(p => p.idAtividade === 'ATV-SYN-0024').length, 1);
  const apr25 = pendAfter.find(p => p.idApresentacao === 'APR-SYN-0025');
  const apr24 = pendAfter.find(p => p.idApresentacao === 'APR-SYN-0024');
  a.equal(apr25.acoesGestao.podeRegistrarRegularizacaoTema, true);
  a.deepEqual(apr25.regularizacaoDocumental, { tema: true, material: true, foto: true });

  // - ATV-SYN-0024 preserves APPROVED theme from preAgendaUnit!
  a.equal(apr24.tema, 'Tema Aprovado Sintético 0024');
  a.equal(apr24.statusTituloEixo, 'APROVADO');
  a.deepEqual(apr24.regularizacaoDocumental, { tema: false, material: true, foto: true });
  a.equal(apr24.acoesGestao.podeRegistrarRegularizacaoTema, true);

  // - Attempting to overwrite theme on APR-SYN-0024 is rejected (approved theme preserved!)
  const denied24 = h.s.plan(h.prepareReg('APR-SYN-0024', {
    tituloApresentacao: 'Outro Título',
    motivo: 'Tentativa indevida',
    confirmed: true
  }, { unitRevision: h.s.docs['canonicalPresentations/APR-SYN-0024'].revision, thematicRevision: 0 }));
  a.equal(denied24.response.businessState, 'REJECTED');
  a.equal(denied24.writes.length, 0);
  a.equal(h.s.docs['presentationThematicRequests/TH_SYN_0024'].candidate.titleOrObject, 'Tema Aprovado Sintético 0024');
});

test('Case 0017 under PROD cycleIds scope: boundary, storage-scope, THEME_REGULARIZE_ADMIN writes and canonical file plan work end-to-end', () => {
  const h = buildCycleAuditFixture();

  // Read & context succeed with cycleIds policy
  const pend = h.readPendencias(false).data.pendencias;
  const apr17 = pend.find(p => p.idApresentacao === 'APR-SYN-0017');
  a(apr17 && apr17.acoesGestao.podeRegistrarRegularizacaoTema === true);
  a.equal(apr17.statusFotoReuniao, 'OPCIONAL');
  a.equal(apr17.fotoReuniaoObrigatoria, false);
  a.deepEqual(apr17.regularizacaoDocumental, { tema: true, material: true, foto: true });

  const ctx17 = h.readContext('ATV-SYN-0017').data.actions.find(x => x.id === 'presentation-regularize');
  a(ctx17 && ctx17.enabled === true);

  // Theme registration respects existing real title and records axes/summary
  a.throws(() => h.applyReg('APR-SYN-0017', {
    tituloApresentacao: 'Título Alterado',
    motivo: 'Tentativa de sobreescrever título real',
    confirmed: true
  }, { unitRevision: h.s.docs['canonicalPresentations/APR-SYN-0017'].revision, thematicRevision: 0 }), /EXISTING_THEME_REQUIRES_CHANGE_PROCEDURE|HUMAN_DECISION_REQUIRED/);

  h.applyReg('APR-SYN-0017', {
    observacoes: 'Resumo complementar 0017',
    eixoTematicoPrincipal: 'SYN_AXIS',
    eixoTematicoSecundario: 'SYN_AXIS_2',
    motivo: 'Complemento administrativo 0017',
    confirmed: true
  }, { unitRevision: h.s.docs['canonicalPresentations/APR-SYN-0017'].revision, thematicRevision: 0 });

  // Material 2-step upload + FlowStore boundary + act-cycle-scope + f4ActivityHistoricalFilePlan_
  const descMat = { name: 'slide-0017.pdf', mime: 'application/pdf', size: 2048, sha256: 'e'.repeat(64) };
  const matReq = h.applyReg('APR-SYN-0017', {
    section: 'MATERIAL', fileRevision: 0, fileDescriptor: descMat,
    motivo: 'Slide recebido via secretaria', confirmed: true,
    institutionalEvidence: { reference: 'Protocolo 0017', receivedAt: h.now - 3600000 }
  }, { unitRevision: h.s.docs['canonicalPresentations/APR-SYN-0017'].revision, thematicRevision: 0 });
  const effRef = matReq.out.response.result.effectRef;
  const outDoc = h.s.docs['jobOutbox/' + effRef.id];

  // act-cycle-scope.cjs accepts jobOutbox for historical presentation upload
  const contains = createContains();
  a.equal(contains(p => h.s.docs[p], { operational: h.operationalBoundary, resourcePaths: [] }, 'jobOutbox/' + effRef.id), true);

  // Flow executor boundary accepts canonicalPresentations, revisions, presentationFlowCases, jobOutbox, presentationArtifacts
  const flowChecks = JSON.parse(h.s.domain.run(x => {
    const d = Object.fromEntries(x.docs.map(([p, v]) => [p, codec.decode(v)]));
    const b = f4ActCycleBoundary_();
    return {
      pr: b.containsHistoricalPresentation(p => d[p], 'canonicalPresentations/APR-SYN-0017', x.boundary),
      outbox: b.containsHistoricalPresentation(p => d[p], 'jobOutbox/' + x.effId, x.boundary)
    };
  }, { docs: Object.entries(h.s.docs).map(([p, d]) => [p, encode(d)]), boundary: h.operationalBoundary, effId: effRef.id }));
  a.deepEqual(flowChecks, { pr: true, outbox: true });

  // Confirm material & verify f4ActivityHistoricalFilePlan_ resolves canonical GCS file
  const reservedObjectId = h.env.prefix + effRef.id;
  Object.assign(outDoc, {
    status: 'CONFIRMED', revision: 2,
    artifactRef: ref('artifact', 'ART_SYN_0017'),
    workspaceReservation: { provider: 'GOOGLE_CLOUD_STORAGE', bucket: h.bucket, fileId: reservedObjectId, descriptor: { ...descMat, md5: '11111111111111111111111111111111' } }
  });
  h.s.docs['presentationArtifacts/ART_SYN_0017'] = {
    id: 'ART_SYN_0017', revision: 1, recordMode: 'NEW_V2', provider: 'GOOGLE_CLOUD_STORAGE', accessClass: 'PRIVATE',
    presentationRef: outDoc.targetRef, bucket: h.bucket, objectId: reservedObjectId, targetKind: 'FILE', versionId: '42',
    sha256: descMat.sha256, md5: '11111111111111111111111111111111', size: descMat.size, mime: descMat.mime
  };
  h.applyReg('APR-SYN-0017', {
    section: 'MATERIAL', fileRevision: 0, effectRef: effRef,
    motivo: 'Slide recebido via secretaria', confirmed: true,
    institutionalEvidence: { reference: 'Protocolo 0017', receivedAt: h.now - 3600000 }
  }, { unitRevision: h.s.docs['canonicalPresentations/APR-SYN-0017'].revision, thematicRevision: 0 });

  const filePlan = h.run(`(x)=>{const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));const db={get:p=>docs[p],getMany:ps=>ps.map(p=>docs[p]),query:()=>[]};const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db});return f4ActivityHistoricalFilePlan_(o,{route:'/v2/apresentacoes/material/arquivo',params:{idApresentacao:'APR-SYN-0017'}});}`);
  a.equal(filePlan.historical, false);
  a.equal(filePlan.settings.provider, 'GOOGLE_CLOUD_STORAGE');
  a.equal(filePlan.request.fileId, reservedObjectId);
});

test('Case 0016 placeholder title, regularized, cancelled, rescheduled, multi-presentation, role authorization and preservation invariants', () => {
  const h = buildCycleAuditFixture();

  // Case 0016: placeholder title "Apresentação de Membro" allows setting real title
  const rel16 = h.readRelations('ATV-SYN-0016').apresentacoes[0];
  a.equal(rel16.tituloPlaceholder, true);
  a.equal(rel16.regularizacaoDocumental.tema, true);
  h.applyReg('APR-SYN-0016', {
    tituloApresentacao: 'Título Real 0016',
    observacoes: 'Resumo 0016',
    eixoTematicoPrincipal: 'SYN_AXIS',
    eixoTematicoSecundario: 'SYN_AXIS_2',
    motivo: 'Preenchimento de título ausente com marcador genérico',
    confirmed: true
  }, { unitRevision: h.s.docs['canonicalPresentations/APR-SYN-0016'].revision, thematicRevision: 0 });
  a.equal(h.s.docs['canonicalPresentations/APR-SYN-0016'].documentaryTheme.titleOrObject, 'Título Real 0016');

  // Case 0014: already regularized
  const rel14 = h.readRelations('ATV-SYN-0014').apresentacoes[0];
  a.equal(rel14.acoesGestao.podeRegistrarRegularizacaoTema, false);
  a.equal(rel14.diagnosticoRegularizacao.estadoDocumental, 'REGULARIZADA');

  // Case 0019: cancelled activity
  const rel19 = h.readRelations('ATV-SYN-0019').apresentacoes[0];
  a.equal(rel19.diagnosticoRegularizacao.estadoDocumental, 'ENCERRADA');
  a.equal(rel19.diagnosticoRegularizacao.impedimentos[0].codigo, 'ATIVIDADE_CANCELADA');

  // Case 0015: past HISTORICAL_RESCHEDULE without session/realization
  const rel15 = h.readRelations('ATV-SYN-0015').apresentacoes[0];
  a.equal(rel15.diagnosticoRegularizacao.estadoDocumental, 'BLOQUEADA');
  a.equal(rel15.diagnosticoRegularizacao.impedimentos[0].codigo, 'HISTORICO_REAGENDADO_SEM_OPERACAO');

  // Multi-presentation activity: one regularized (M1), one eligible (M2) -> /act/context is enabled!
  const relMulti = h.readRelations('ATV-SYN-MULTI');
  a.equal(relMulti.apresentacoes[0].acoesGestao.podeRegistrarRegularizacaoTema, false);
  a.equal(relMulti.apresentacoes[1].acoesGestao.podeRegistrarRegularizacaoTema, true);
  const ctxMulti = h.readContext('ATV-SYN-MULTI').data.actions.find(x => x.id === 'presentation-regularize');
  a(ctxMulti && ctxMulti.enabled === true);

  // Non-authorized role (PRESIDENTE) is denied from THEME_REGULARIZE_ADMIN and /act/context presentation-regularize
  h.s.docs['memberRoleCatalog/CARGO-001'].roleKey = 'PRESIDENTE';
  h.s.docs['memberFunctions/VIG-001'].scopeKey = 'PRESIDENCIA';
  h.s.docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'].actorSelector = { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' };
  h.s.docs['memberAuthzPolicies/CF_DEV_ACT_BOARD_POLICY'].actorSelector = { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' };
  const ctxPres = h.readContext('ATV-SYN-0017').data.actions;
  a(!ctxPres.some(x => x.id === 'presentation-regularize'));
  a.throws(() => h.prepareReg('APR-SYN-0017', { observacoes: 'X', motivo: 'Y', confirmed: true }, { unitRevision: 1, thematicRevision: 0 }), /AUTHORIZATION_DENIED/);

  // Audit script classification & config check
  const ctx = {
    targetCycle: h.cycId,
    today: h.today,
    now: h.now,
    cycles: { [h.cycId]: h.s.docs['presentationCycles/' + h.cycId] },
    activities: Object.fromEntries(Object.entries(h.s.docs).filter(([k]) => k.startsWith('canonicalActivities/')).map(([, v]) => [v.id, v])),
    evidence: Object.fromEntries(Object.entries(h.s.docs).filter(([k]) => k.startsWith('migrationEvidence/')).map(([, v]) => [v.id, v])),
    artifactsByPr: {},
    policies: Object.fromEntries(Object.entries(h.s.docs).filter(([k]) => k.startsWith('presentationPolicyReferences/')).map(([, v]) => [v.id, v])),
    configRevisions: { CFG_SYN_2026: h.s.docs['presentationCycles/' + h.cycId + '/configRevisions/CFG_SYN_2026'] },
    capacityHeads: { [h.cycId]: h.s.docs['presentationCapacityHeads/' + h.cycId], registry: h.s.docs['presentationCapacityHeads/registry'] },
    authzPolicies: { CF_DEV_ACT_POLICY: h.s.docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'] },
    scopes: {},
    controlPolicyIds: ['CF_DEV_ACT_POLICY']
  };
  a.equal(classifyPresentation(h.s.docs['canonicalPresentations/APR-SYN-0025'], ctx).category, CATEGORIES.DEPENDS_REALIZATION);
  a.equal(classifyPresentation(h.s.docs['canonicalPresentations/APR-SYN-0017'], ctx).category, CATEGORIES.OPERATIONAL_REGULARIZABLE);
  a.equal(classifyPresentation(h.s.docs['canonicalPresentations/APR-SYN-0019'], ctx).category, CATEGORIES.CANCELLED_TERMINAL);
  a.equal(classifyPresentation(h.s.docs['canonicalPresentations/APR-SYN-0015'], ctx).category, CATEGORIES.DIVERGENCE_HUMAN_REVIEW);
  a.equal(classifyPresentation(h.s.docs['canonicalPresentations/APR-SYN-0014'], ctx).category, CATEGORIES.REGULAR_OPERATIONAL);

  // Detect missing photo policy in cycleIds scope
  const hOmit = buildCycleAuditFixture({ omitPhotoFromScope: true });
  const cfgIssues = auditConfig({
    ...ctx,
    authzPolicies: { CF_DEV_ACT_POLICY: hOmit.s.docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'] }
  });
  a(cfgIssues.some(i => i.kind === 'AUTHZ_POLICY_MISSING_PHOTO_POLICY'));
  a(cfgIssues.some(i => i.kind === 'CAPACITY_HEAD_EXPIRED_OR_STALE'));
});

test('Optional PHOTO upload under cycleIds, complementary vs mandatory distinction, closed cycle protection, and invariant preservation', () => {
  const h = buildCycleAuditFixture();
  const descPhoto = { name: 'reuniao-0017.png', mime: 'image/png', size: 1024, sha256: 'f'.repeat(64) };

  // 1. Optional photo absent is never an irregularity or impediment even if allowBoardUpload is false
  const hNoBoardPhoto = buildCycleAuditFixture();
  hNoBoardPhoto.s.docs['presentationPolicyReferences/SYN_PHOTO_POL'].allowBoardUpload = false;
  const relNoBoard = hNoBoardPhoto.readRelations('ATV-SYN-0017').apresentacoes[0];
  a(!relNoBoard.diagnosticoRegularizacao.impedimentos.some(i => i.codigo === 'POLITICA_FOTO_INDISPONIVEL'));
  a(relNoBoard.diagnosticoRegularizacao.opcionais.some(t => t.includes('opcional')));

  // 2. Administrative PHOTO upload (2-step) + f4ActivityHistoricalFilePlan_ GCS resolution + negative rejection when omitted from scope
  const phReq = h.applyReg('APR-SYN-0017', {
    section: 'PHOTO', fileRevision: 0, fileDescriptor: descPhoto,
    motivo: 'Foto opcional enviada pela diretoria', confirmed: true,
    institutionalEvidence: { reference: 'Registro fotografico 0017', receivedAt: h.now - 3600000 }
  }, { unitRevision: h.s.docs['canonicalPresentations/APR-SYN-0017'].revision, thematicRevision: 0 });
  const effRef = phReq.out.response.result.effectRef;
  const outDoc = h.s.docs['jobOutbox/' + effRef.id];
  const reservedObjectId = h.env.prefix + effRef.id;
  Object.assign(outDoc, {
    status: 'CONFIRMED', revision: 2,
    artifactRef: ref('artifact', 'ART_PHOTO_0017'),
    workspaceReservation: { provider: 'GOOGLE_CLOUD_STORAGE', bucket: h.bucket, fileId: reservedObjectId, descriptor: { ...descPhoto, md5: '22222222222222222222222222222222' } }
  });
  h.s.docs['presentationArtifacts/ART_PHOTO_0017'] = {
    id: 'ART_PHOTO_0017', revision: 1, recordMode: 'NEW_V2', provider: 'GOOGLE_CLOUD_STORAGE', accessClass: 'PRIVATE',
    presentationRef: outDoc.targetRef, bucket: h.bucket, objectId: reservedObjectId, targetKind: 'FILE', versionId: '7',
    sha256: descPhoto.sha256, md5: '22222222222222222222222222222222', size: descPhoto.size, mime: descPhoto.mime
  };
  const beforePrRev = h.s.docs['canonicalPresentations/APR-SYN-0017'].revision;
  h.applyReg('APR-SYN-0017', {
    section: 'PHOTO', fileRevision: 0, effectRef: effRef,
    motivo: 'Foto opcional enviada pela diretoria', confirmed: true,
    institutionalEvidence: { reference: 'Registro fotografico 0017', receivedAt: h.now - 3600000 }
  }, { unitRevision: beforePrRev, thematicRevision: 0 });
  a.equal(h.s.docs['canonicalPresentations/APR-SYN-0017'].revision, beforePrRev + 1);
  a.equal(h.s.docs['canonicalPresentations/APR-SYN-0017'].photo.state, 'SUBMITTED');

  const photoPlan = h.run(`(x)=>{const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));const db={get:p=>docs[p],getMany:ps=>ps.map(p=>docs[p]),query:()=>[]};const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db});return f4ActivityHistoricalFilePlan_(o,{route:'/v2/apresentacoes/foto/arquivo',params:{idApresentacao:'APR-SYN-0017'}});}`);
  a.equal(photoPlan.historical, false);
  a.equal(photoPlan.request.fileId, reservedObjectId);

  // If POL_PHOTO is omitted from scope resourcePaths/readOnlyPaths, cycle boundary rejects reading SYN_PHOTO_POL
  const hOmit = buildCycleAuditFixture({ omitPhotoFromScope: true });
  const omitPrep = hOmit.prepareReg('APR-SYN-0017', {
    section: 'PHOTO', fileRevision: 0, fileDescriptor: descPhoto,
    motivo: 'Sem policy de foto no escopo', confirmed: true,
    institutionalEvidence: { reference: 'Ref 0017', receivedAt: hOmit.now - 1000 }
  }, { unitRevision: 1, thematicRevision: 0 });
  a(omitPrep.target.expected.some(e => e.kind === 'policy' && e.id === 'SYN_PHOTO_POL'));
  const boundaryPhotoCheck = JSON.parse(hOmit.s.domain.run(x => {
    const docs = Object.fromEntries(x.docs.map(([p, v]) => [p, codec.decode(v)]));
    const get = p => docs[p];
    return {
      withoutPhotoScope: f4ActCycleBoundary_().contains(get, 'presentationPolicyReferences/SYN_PHOTO_POL', x.withoutBoundary, true),
      withPhotoScope: f4ActCycleBoundary_().contains(get, 'presentationPolicyReferences/SYN_PHOTO_POL', x.withBoundary, true)
    };
  }, {
    docs: Object.entries(hOmit.s.docs).map(([p, d]) => [p, encode(d)]),
    withoutBoundary: hOmit.operationalBoundary,
    withBoundary: h.operationalBoundary
  }));
  a.deepEqual(boundaryPhotoCheck, { withoutPhotoScope: false, withPhotoScope: true });

  // 3. Documentary completeness vs eligibility: 0014 with title + axes + legacy slide, missing ONLY summary + optional photo
  h.s.docs['canonicalPresentations/APR-SYN-0014'].documentaryTheme = { titleOrObject: 'Apresentação Regularizada', principalAxisRef: ref('policy', 'SYN_AXIS'), secondaryAxisRef: ref('policy', 'SYN_AXIS_2') };
  delete h.s.docs['canonicalPresentations/APR-SYN-0014'].photo;
  const rel14Comp = h.readRelations('ATV-SYN-0014').apresentacoes[0];
  a.equal(rel14Comp.diagnosticoRegularizacao.pendencias.length, 0);
  a.equal(rel14Comp.diagnosticoRegularizacao.complementares.length, 1);
  a.equal(rel14Comp.diagnosticoRegularizacao.estadoDocumental, 'COMPLEMENTAR');
  a.equal(rel14Comp.diagnosticoRegularizacao.elegivel, true);

  // 4. Closed historical cycle (SYN_2024) is read-only (CICLO_HISTORICO_SOMENTE_LEITURA / ENCERRADA) and rejects writes
  h.s.docs['presentationCycles/SYN_2024'] = { id: 'SYN_2024', revision: 1, schemaVersion: 'act-v2-candidate', recordMode: 'HISTORICAL_PARTIAL', status: 'CLOSED', cycleLabel: 'Ciclo Histórico 2024' };
  h.s.docs['canonicalActivities/ATV-SYN-2024H'] = {
    id: 'ATV-SYN-2024H', revision: 1, schemaVersion: 'act-v2-candidate', recordMode: 'HISTORICAL_PARTIAL',
    status: 'OCCURRED', legacyStatus: 'REALIZADA', civilDate: '2024-08-10',
    title: 'Apresentação 2024', cycleId: 'SYN_2024', cycleRef: ref('cycle', 'SYN_2024'),
    historicalPresentationRefs: [ref('presentation', 'APR-SYN-2024H')], provenanceHead: ref('evidence', 'SRC_ATV_2024H')
  };
  h.s.docs['canonicalPresentations/APR-SYN-2024H'] = {
    id: 'APR-SYN-2024H', revision: 1, recordMode: 'HISTORICAL_PARTIAL', unitRef: null, assignmentRef: null,
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-SYN-2024H') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-900005') },
    legacyStatus: 'REALIZADA', title: 'Apresentação 2024', provenanceHead: ref('evidence', 'SRC_APR_2024H'), evidenceScope: ['MIGRATION']
  };
  h.s.docs['migrationEvidence/SRC_ATV_2024H'] = { id: 'SRC_ATV_2024H', schemaVersion: 'act-migration-assertion-v1', literal: { ID_ATIVIDADE: 'ATV-SYN-2024H', CICLO: 'SYN_2024' } };
  h.s.docs['migrationEvidence/SRC_APR_2024H'] = { id: 'SRC_APR_2024H', schemaVersion: 'act-migration-assertion-v1', literal: { ID_APRESENTACAO: 'APR-SYN-2024H', ID_ATIVIDADE: 'ATV-SYN-2024H', TITULO_APRESENTACAO: 'Apresentação 2024' } };
  a.throws(() => h.readRelations('ATV-SYN-2024H'), /AUTHORIZATION_DENIED/);
  delete h.s.docs['memberAuthzPolicies/CF_DEV_ACT_BOARD_POLICY'].targets.resourceScope;
  h.s.docs['memberAuthzPolicies/CF_DEV_ACT_BOARD_POLICY'].targets.allowedResources.push('canonicalActivities/ATV-SYN-2024H');
  const rel2024 = h.readRelations('ATV-SYN-2024H').apresentacoes[0];
  a.equal(rel2024.diagnosticoRegularizacao.estadoDocumental, 'ENCERRADA');
  a.equal(rel2024.diagnosticoRegularizacao.impedimentos[0].codigo, 'CICLO_HISTORICO_SOMENTE_LEITURA');
  a.equal(rel2024.diagnosticoRegularizacao.elegivel, false);
  a.throws(() => h.prepareReg('APR-SYN-2024H', { observacoes: 'Nao deve', motivo: 'Ciclo fechado', confirmed: true }, { unitRevision: 1, thematicRevision: 0 }), /AUTHORIZATION_DENIED|UNRESOLVED_DEPENDENCY/);
});

test('32. f4ActivityPortalDto_ normaliza status REALIZED/desconhecido sem SCHEMA_INVALID e listProjection evita fan-out preservando detalhe', () => {
  const h = buildCycleAuditFixture();
  h.s.docs['canonicalActivities/ATV-SYN-REALIZED'] = {
    ...clone(h.s.docs['canonicalActivities/SYN_THEME_ACTIVITY']),
    id: 'ATV-SYN-REALIZED',
    status: 'REALIZED',
    publicationStatus: 'PUBLICADO',
    publishedVisibility: 'PUBLIC'
  };
  h.s.docs['canonicalActivities/ATV-SYN-UNKNOWN'] = {
    ...clone(h.s.docs['canonicalActivities/SYN_THEME_ACTIVITY']),
    id: 'ATV-SYN-UNKNOWN',
    status: 'CUSTOM_LEGACY_STATUS',
    publicationStatus: 'PUBLICADO',
    publishedVisibility: 'PUBLIC'
  };
  const dtoOut = h.run(`(x)=>{
    const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));
    const get=p=>docs[p];
    const actR=docs['canonicalActivities/ATV-SYN-REALIZED'];
    const actU=docs['canonicalActivities/ATV-SYN-UNKNOWN'];
    const dtoR=f4ActivityPortalDto_(actR,undefined,false,()=>x.now,[],get);
    const dtoU=f4ActivityPortalDto_(actU,undefined,false,()=>x.now,[],get);
    return { statusR:dtoR.statusOperacional, statusU:dtoU.statusOperacional, encodedR:!!codec.encode(dtoR), encodedU:!!codec.encode(dtoU) };
  }`);
  a.deepEqual(dtoOut, { statusR: 'REALIZADA', statusU: 'NAO_INFORMADO', encodedR: true, encodedU: true });

  // Validate listProjection on pure presentationSessionRef activity returns lean pendencias + qtdApresentacoes while detail preserves full diagnosticoRegularizacao
  delete h.s.docs['canonicalActivities/ATV-SYN-0025'].historicalPresentationRefs;
  const listRel = h.run(`(x)=>{
    const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));
    const db={get:p=>docs[p],getMany:ps=>ps.map(p=>docs[p]),query:()=>[]};
    const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};
    o.ports=f4ActivitiesFunctionalPorts_({...o,db});
    const act=db.get('canonicalActivities/ATV-SYN-0025');
    return f4ActivitiesPresentationCompat_(o).activityRelations(act, { listProjection: true });
  }`);
  a.ok(Array.isArray(listRel.pendencias) && Array.isArray(listRel.apresentacoes));
  a.ok(listRel.qtdApresentacoes >= 1);
  a.equal(listRel.apresentacoes.length, 0);

  const detailRel = h.readDetail('ATV-SYN-0025');
  a.ok(detailRel?.data?.apresentacoes?.[0]?.diagnosticoRegularizacao, 'Detalhe deve preservar diagnóstico completo');
});

test('33. listProjection preserva pendência FOTO obrigatória com tema e material aprovados e omite quando opcional', () => {
  const h = buildCycleAuditFixture();
  delete h.s.docs['canonicalActivities/ATV-SYN-0025'].historicalPresentationRefs;
  h.s.docs['presentationThematicRequests/THM_SYN_0025_OK'] = {
    id: 'THM_SYN_0025_OK', revision: 1, recordMode: 'NEW_V2', workflowState: 'APPROVED',
    cycleRef: ref('cycle', 'SYN_2026'), unitRef: ref('unit', 'UNIT_SYN_0025')
  };
  h.s.docs['presentationMaterialRequirements/MRQ_SYN_0025_OK'] = {
    id: 'MRQ_SYN_0025_OK', revision: 1, recordMode: 'NEW_V2',
    cycleRef: ref('cycle', 'SYN_2026'), presentationRef: ref('presentation', 'PR_SYN_0025_OK'),
    currentRegularizationRef: ref('evidence', 'SRC_APR_0025'), openCorrectionCount: 0
  };
  h.s.docs['canonicalPresentations/PR_SYN_0025_OK'] = {
    id: 'PR_SYN_0025_OK', revision: 1, recordMode: 'NEW_V2',
    cycleRef: ref('cycle', 'SYN_2026'), unitRef: ref('unit', 'UNIT_SYN_0025'),
    materialRequirementRef: ref('requirement', 'MRQ_SYN_0025_OK')
  };
  h.s.docs['presentationUnitHeads/UNIT_SYN_0025'].thematicRequestRef = ref('thematic', 'THM_SYN_0025_OK');
  h.s.docs['presentationUnitHeads/UNIT_SYN_0025'].presentationRef = ref('presentation', 'PR_SYN_0025_OK');
  h.s.docs['presentationPolicyReferences/SYN_PHOTO_POL'].required = true;

  const runList = () => h.run(`(x)=>{
    const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));
    const db={get:p=>docs[p],getMany:ps=>ps.map(p=>docs[p]),query:()=>[]};
    const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};
    o.ports=f4ActivitiesFunctionalPorts_({...o,db});
    const act=db.get('canonicalActivities/ATV-SYN-0025');
    return f4ActivitiesPresentationCompat_(o).activityRelations(act, { listProjection: true });
  }`);

  const relReq = runList();
  a.deepEqual(relReq.pendencias, [{ idApresentacao: 'APU_UNIT_SYN_0025', tipo: 'FOTO', status: 'PENDENTE' }]);

  h.s.docs['presentationPolicyReferences/SYN_PHOTO_POL'].required = false;
  const relOpt = runList();
  a.deepEqual(relOpt.pendencias, []);
});

test('34. auditConfig detecta CAPACITY_HEAD_EXPIRED_OR_STALE com Firestore Timestamp expirado mesmo com epoch sincronizado', () => {
  const now = Date.parse('2026-12-02T18:00:00Z');
  const baseCtx = {
    targetCycle: 'SYN_2026',
    now,
    cycles: { SYN_2026: { currentConfigRef: { id: 'CFG_SYN_2026' } } },
    configRevisions: { CFG_SYN_2026: { parameters: {} } },
    policies: {},
    scopes: {},
    authzPolicies: {},
    controlPolicyIds: [],
    capacityHeads: {
      registry: { membersEpoch: 38 },
      SYN_2026: {
        state: 'SEALED',
        synchronizedMembersEpoch: 38,
        validUntil: Timestamp.fromMillis(now - 1000)
      }
    }
  };
  const expiredIssues = auditConfig(baseCtx);
  a.ok(expiredIssues.some(i => i.kind === 'CAPACITY_HEAD_EXPIRED_OR_STALE'));

  const validIssues = auditConfig({
    ...baseCtx,
    capacityHeads: {
      ...baseCtx.capacityHeads,
      SYN_2026: { ...baseCtx.capacityHeads.SYN_2026, validUntil: Timestamp.fromMillis(now + 60000) }
    }
  });
  a.equal(validIssues.some(i => i.kind === 'CAPACITY_HEAD_EXPIRED_OR_STALE'), false);
});
