'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { fixture: extraordinaryFixture } = require('./theme-extraordinary-pipeline.test.cjs');

function createProdDomain(io) {
  const prevTarget = process.env.GEAPA_TARGET_ENVIRONMENT;
  const rpPath = require.resolve('../src/runtime-profile.cjs');
  const domPath = require.resolve('../src/domain.cjs');
  delete require.cache[rpPath];
  delete require.cache[domPath];
  process.env.GEAPA_TARGET_ENVIRONMENT = 'PROD';
  try {
    const { createDomain } = require('../src/domain.cjs');
    return createDomain(io);
  } finally {
    if (prevTarget === undefined) delete process.env.GEAPA_TARGET_ENVIRONMENT;
    else process.env.GEAPA_TARGET_ENVIRONMENT = prevTarget;
    delete require.cache[rpPath];
    delete require.cache[domPath];
  }
}

const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const clone = v => (v === undefined ? undefined : decode(encode(v)));
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');
const md5Hex = buf => crypto.createHash('md5').update(buf).digest('hex');

const ALL_COMMANDS = [
  'ACTIVITY_SAVE',
  'ACTIVITY_PUBLICATION_SET',
  'ACTIVITY_REALIZE',
  'ACTIVITY_REPLACE',
  'ACTIVITY_RECTIFICATION_PROPOSE',
  'ACTIVITY_RECTIFICATION_DECIDE',
  'ACTIVITY_RECTIFICATION_REVOKE',
  'THEME_REGULARIZE_ADMIN',
  'ARTIFACT_UPLOAD_REQUEST',
  'MATERIAL_SUBMIT',
  'MATERIAL_CORRECTION_SUBMIT',
  'MATERIAL_REVIEW',
  'MATERIAL_RECEIVE',
  'MATERIAL_FINAL_EVALUATE',
  'MATERIAL_EXCEPTION',
  'MATERIAL_CORRECTION_REQUEST',
  'PHOTO_UPLOAD_REQUEST',
  'PHOTO_SUBMIT',
  'PHOTO_REVIEW',
  'OUTBOX_CLAIM',
  'OUTBOX_OBSERVE',
  'OUTBOX_RECONCILE'
];

function createProdModeHarness() {
  const f = seed();
  const now = f.now;
  const prodConfig = {
    environment: 'PROD',
    projectId: 'portal-geapa',
    database: '(default)',
    host: 'firestore.googleapis.com',
    port: 443
  };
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

  docs['memberRoleCatalog/CARGO-001'] = { ...clone(docs['memberRoleCatalog/CARGO-001']), id: 'CARGO-001', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA' };
  docs['memberFunctions/VIG-001'] = { ...clone(docs['memberFunctions/VIG-001']), id: 'VIG-001', idPessoa: 'PES-000001', idCargo: 'CARGO-001', scopeKey: 'ADMINISTRACAO' };
  docs['memberCurrentFunctions/PES-000001'] = {
    ...clone(docs['memberCurrentFunctions/PES-000001']),
    records: docs['memberCurrentFunctions/PES-000001'].records.map(r => ({ ...r, roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', scopeKey: 'ADMINISTRACAO' }))
  };
  docs['memberFunctionProofs/PES-000001/items/VIG-001'] = {
    ...clone(docs['memberFunctionProofs/PES-000001/items/VIG-001']),
    dto: { ...clone(docs['memberFunctionProofs/PES-000001/items/VIG-001'].dto), roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', scopeKey: 'ADMINISTRACAO' }
  };
  docs['memberCurrentFunctions/PES-000001/items/VIG-001'] = { ...clone(docs['memberCurrentFunctions/PES-000001/items/VIG-001']), roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', scopeKey: 'ADMINISTRACAO' };
  docs['memberCurrentDirectors/PES-000001/items/VIG-001'] = { ...clone(docs['memberCurrentDirectors/PES-000001/items/VIG-000001'] || docs['memberCurrentDirectors/PES-000001/items/VIG-001']), roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', scopeKey: 'ADMINISTRACAO' };

  // Communication director UID_COM (PES-000013) for operational PHOTO_REVIEW
  docs['memberRoleCatalog/CARGO-COM'] = { ...clone(docs['memberRoleCatalog/CARGO-001']), id: 'CARGO-COM', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA' };
  docs['memberIdentities/PES-000013'] = { ...clone(docs['memberIdentities/PES-000001']), id: 'PES-000013', idPessoa: 'PES-000013', displayName: 'Diretoria Comunicação' };
  docs['memberPrivateProfiles/PES-000013'] = { ...clone(docs['memberPrivateProfiles/PES-000001']), id: 'PES-000013', idPessoa: 'PES-000013' };
  docs['memberPortalProfiles/PES-000013'] = { ...clone(docs['memberPortalProfiles/PES-000001']), idPessoa: 'PES-000013', displayLabel: 'Diretoria Comunicação' };
  docs['memberLinks/LNK_COM'] = { ...clone(docs['memberLinks/VINC-001']), id: 'LNK_COM', idPessoa: 'PES-000013', type: 'MEMBRO_EFETIVO' };
  docs['memberFunctions/VIG-COM'] = { ...clone(docs['memberFunctions/VIG-001']), id: 'VIG-COM', idPessoa: 'PES-000013', idVinculo: 'LNK_COM', idCargo: 'CARGO-COM', scopeKey: 'COMUNICACAO' };
  docs['memberAggregateHeads/PES-000013'] = { ...clone(docs['memberAggregateHeads/PES-000001']), id: 'PES-000013', revision: 1, paths: ['memberIdentities/PES-000013', 'memberLinks/LNK_COM', 'memberFunctions/VIG-COM', 'memberPrivateProfiles/PES-000013'] };
  docs['memberAuthBindings/UID_COM'] = { ...clone(docs['memberAuthBindings/CF_ADMIN']), id: 'UID_COM', uid: 'UID_COM', idPessoa: 'PES-000013' };
  docs['memberCurrentStates/PES-000013'] = { ...clone(docs['memberCurrentStates/PES-000001']), idPessoa: 'PES-000013', state: 'MEMBRO_EFETIVO' };
  docs['memberAuthzSubjects/PES-000013'] = { ...clone(docs['memberAuthzSubjects/PES-000001']), idPessoa: 'PES-000013' };
  docs['portalUsers/UID_COM'] = { ...clone(docs['portalUsers/CF_ADMIN']), uid: 'UID_COM', idPessoa: 'PES-000013' };
  docs['memberCurrentFunctions/PES-000013'] = {
    ...clone(docs['memberCurrentFunctions/PES-000001']),
    idPessoa: 'PES-000013',
    records: docs['memberCurrentFunctions/PES-000001'].records.map(r => ({ ...r, idPessoa: 'PES-000013', idVigencia: 'VIG-COM', idVinculo: 'LNK_COM', idCargo: 'CARGO-COM', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', scopeKey: 'COMUNICACAO' })),
    fences: [{ path: 'memberBoardHeads/DIR-001', revision: 1 }, { path: 'memberGovernanceTerms/TERM-001', revision: 1 }, { path: 'memberRoleCatalog/CARGO-COM', revision: 1 }]
  };
  docs['memberCurrentFunctions/PES-000013/index/current'] = { ...clone(docs['memberCurrentFunctions/PES-000001/index/current']), idPessoa: 'PES-000013', ids: ['VIG-COM'] };
  docs['memberFunctionProofs/PES-000013/items/VIG-COM'] = {
    ...clone(docs['memberFunctionProofs/PES-000001/items/VIG-001']),
    roleId: 'CARGO-COM',
    dto: { ...clone(docs['memberFunctionProofs/PES-000001/items/VIG-001'].dto), idPessoa: 'PES-000013', idVigencia: 'VIG-COM', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', scopeKey: 'COMUNICACAO' }
  };
  docs['memberCurrentFunctions/PES-000013/items/VIG-COM'] = { ...clone(docs['memberCurrentFunctions/PES-000001/items/VIG-001']), idPessoa: 'PES-000013', idVigencia: 'VIG-COM', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', scopeKey: 'COMUNICACAO' };

  // President UID_PRES (PES-000014) for combined ACTIVITY_REALIZE + finalizeAttendance
  docs['memberRoleCatalog/CARGO-PRES'] = { ...clone(docs['memberRoleCatalog/CARGO-001']), id: 'CARGO-PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA' };
  docs['memberIdentities/PES-000014'] = { ...clone(docs['memberIdentities/PES-000001']), id: 'PES-000014', idPessoa: 'PES-000014', displayName: 'Presidência Sintética' };
  docs['memberPrivateProfiles/PES-000014'] = { ...clone(docs['memberPrivateProfiles/PES-000001']), id: 'PES-000014', idPessoa: 'PES-000014' };
  docs['memberPortalProfiles/PES-000014'] = { ...clone(docs['memberPortalProfiles/PES-000001']), idPessoa: 'PES-000014', displayLabel: 'Presidência Sintética' };
  docs['memberLinks/LNK_PRES'] = { ...clone(docs['memberLinks/VINC-001']), id: 'LNK_PRES', idPessoa: 'PES-000014', type: 'MEMBRO_EFETIVO' };
  docs['memberFunctions/VIG-PRES'] = { ...clone(docs['memberFunctions/VIG-001']), id: 'VIG-PRES', idPessoa: 'PES-000014', idVinculo: 'LNK_PRES', idCargo: 'CARGO-PRES', scopeKey: 'PRESIDENCIA' };
  docs['memberAggregateHeads/PES-000014'] = { ...clone(docs['memberAggregateHeads/PES-000001']), id: 'PES-000014', revision: 1, paths: ['memberIdentities/PES-000014', 'memberLinks/LNK_PRES', 'memberFunctions/VIG-PRES', 'memberPrivateProfiles/PES-000014'] };
  docs['memberAuthBindings/UID_PRES'] = { ...clone(docs['memberAuthBindings/CF_ADMIN']), id: 'UID_PRES', uid: 'UID_PRES', idPessoa: 'PES-000014' };
  docs['memberCurrentStates/PES-000014'] = { ...clone(docs['memberCurrentStates/PES-000001']), idPessoa: 'PES-000014', state: 'MEMBRO_EFETIVO' };
  docs['memberAuthzSubjects/PES-000014'] = { ...clone(docs['memberAuthzSubjects/PES-000001']), idPessoa: 'PES-000014' };
  docs['portalUsers/UID_PRES'] = { ...clone(docs['portalUsers/CF_ADMIN']), uid: 'UID_PRES', idPessoa: 'PES-000014' };
  docs['memberCurrentFunctions/PES-000014'] = {
    ...clone(docs['memberCurrentFunctions/PES-000001']),
    idPessoa: 'PES-000014',
    records: docs['memberCurrentFunctions/PES-000001'].records.map(r => ({ ...r, idPessoa: 'PES-000014', idVigencia: 'VIG-PRES', idVinculo: 'LNK_PRES', idCargo: 'CARGO-PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA', scopeKey: 'PRESIDENCIA' })),
    fences: [{ path: 'memberBoardHeads/DIR-001', revision: 1 }, { path: 'memberGovernanceTerms/TERM-001', revision: 1 }, { path: 'memberRoleCatalog/CARGO-PRES', revision: 1 }]
  };
  docs['memberCurrentFunctions/PES-000014/index/current'] = { ...clone(docs['memberCurrentFunctions/PES-000001/index/current']), idPessoa: 'PES-000014', ids: ['VIG-PRES'] };
  docs['memberFunctionProofs/PES-000014/items/VIG-PRES'] = {
    ...clone(docs['memberFunctionProofs/PES-000001/items/VIG-001']),
    roleId: 'CARGO-PRES',
    dto: { ...clone(docs['memberFunctionProofs/PES-000001/items/VIG-001'].dto), idPessoa: 'PES-000014', idVigencia: 'VIG-PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA', scopeKey: 'PRESIDENCIA' }
  };
  docs['memberCurrentFunctions/PES-000014/items/VIG-PRES'] = { ...clone(docs['memberCurrentFunctions/PES-000001/items/VIG-001']), idPessoa: 'PES-000014', idVigencia: 'VIG-PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA', scopeKey: 'PRESIDENCIA' };

  docs['memberIdentities/PES-000012'] = { ...clone(docs['memberIdentities/PES-000001']), id: 'PES-000012', idPessoa: 'PES-000012', displayName: 'Palestrante Histórico' };
  docs['memberPrivateProfiles/PES-000012'] = { ...clone(docs['memberPrivateProfiles/PES-000001']), id: 'PES-000012', idPessoa: 'PES-000012' };
  docs['memberPortalProfiles/PES-000012'] = { ...clone(docs['memberPortalProfiles/PES-000001']), idPessoa: 'PES-000012', displayLabel: 'Palestrante Histórico' };
  const speakerLinkPath = 'memberLinks/LNK_SPEAKER';
  docs[speakerLinkPath] = { ...clone(docs['memberLinks/VINC-001']), id: 'LNK_SPEAKER', idPessoa: 'PES-000012', type: 'MEMBRO_EFETIVO' };
  docs['memberAggregateHeads/PES-000012'] = { ...clone(docs['memberAggregateHeads/PES-000001']), id: 'PES-000012', revision: 1, paths: ['memberIdentities/PES-000012', speakerLinkPath, 'memberPrivateProfiles/PES-000012'] };
  docs['memberAuthBindings/UID_SPEAKER'] = { ...clone(docs['memberAuthBindings/CF_ADMIN']), id: 'UID_SPEAKER', uid: 'UID_SPEAKER', idPessoa: 'PES-000012' };
  docs['memberCurrentStates/PES-000012'] = { ...clone(docs['memberCurrentStates/PES-000001']), idPessoa: 'PES-000012', state: 'MEMBRO_EFETIVO' };
  docs['memberAuthzSubjects/PES-000012'] = { ...clone(docs['memberAuthzSubjects/PES-000001']), idPessoa: 'PES-000012' };
  docs['portalUsers/UID_SPEAKER'] = { ...clone(docs['portalUsers/CF_ADMIN']), uid: 'UID_SPEAKER', idPessoa: 'PES-000012' };

  docs['memberAuthzPolicies/CF_PROD_ACT_POLICY'] = {
    ...clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']),
    id: 'CF_PROD_ACT_POLICY',
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: [
      'PRESENTATION_BOARD_READ',
      'PRESENTATION_THEME_REVIEW',
      'PRESENTATION_PLAN_MANAGE',
      'PRESENTATION_REALIZATION_RECOGNIZE',
      'PRESENTATION_MATERIAL_REVIEW'
    ],
    fieldMasks: {
      PRESENTATION_BOARD_READ: [],
      PRESENTATION_THEME_REVIEW: [],
      PRESENTATION_PLAN_MANAGE: [],
      PRESENTATION_REALIZATION_RECOGNIZE: [],
      PRESENTATION_MATERIAL_REVIEW: []
    },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['PRESC_GEAPA_2026', 'PRESENTATIONS_PLAN'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: ['PES-000001', 'PES-000012', 'PES-000013'],
      allowedResources: [],
      resourceScope: { kind: 'PRESENTATIONS' }
    }
  };
  docs['memberAuthzPolicies/CF_PROD_COM_POLICY'] = {
    ...clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']),
    id: 'CF_PROD_COM_POLICY',
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', actorScope: 'COMUNICACAO' },
    capabilities: [
      'PRESENTATION_BOARD_READ',
      'PRESENTATION_PHOTO_MANAGE'
    ],
    fieldMasks: {
      PRESENTATION_BOARD_READ: [],
      PRESENTATION_PHOTO_MANAGE: []
    },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['PRESC_GEAPA_2026', 'PRESENTATIONS_PLAN'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: ['PES-000001', 'PES-000012', 'PES-000013'],
      allowedResources: [],
      resourceScope: { kind: 'PRESENTATIONS' }
    }
  };
  docs['memberAuthzPolicies/CF_PROD_ACT_BOARD_POLICY'] = {
    ...clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']),
    id: 'CF_PROD_ACT_BOARD_POLICY',
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: [
      'ACTIVITY_BOARD_READ',
      'ACTIVITY_REALIZATION_MANAGE',
      'ACTIVITY_MANAGE'
    ],
    fieldMasks: {
      ACTIVITY_BOARD_READ: [],
      ACTIVITY_REALIZATION_MANAGE: [],
      ACTIVITY_MANAGE: []
    },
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
  docs['memberAuthzPolicies/CF_PROD_SELF_POLICY'] = {
    ...clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']),
    id: 'CF_PROD_SELF_POLICY',
    proofKind: 'SELF',
    actorSelector: { kind: 'SELF' },
    capabilities: [
      'PRESENTATION_SELF_READ',
      'PRESENTATION_MATERIAL_READ_SELF',
      'PRESENTATION_MATERIAL_SUBMIT_SELF',
      'PRESENTATION_PHOTO_SUBMIT_SELF'
    ],
    fieldMasks: {
      PRESENTATION_SELF_READ: [],
      PRESENTATION_MATERIAL_READ_SELF: [],
      PRESENTATION_MATERIAL_SUBMIT_SELF: [],
      PRESENTATION_PHOTO_SUBMIT_SELF: []
    },
    targets: {
      ownPerson: true,
      allowedTargetScopes: ['SELF'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [],
      allowedResources: [],
      resourceScope: { kind: 'OWN_PRESENTATIONS' }
    }
  };
  docs['memberAuthzPolicies/CF_PROD_PRES_POLICY'] = {
    ...clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']),
    id: 'CF_PROD_PRES_POLICY',
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
    capabilities: [
      'ACTIVITY_BOARD_READ',
      'ACTIVITY_REALIZATION_MANAGE',
      'ACTIVITY_ATTENDANCE_MANAGE'
    ],
    fieldMasks: {
      ACTIVITY_BOARD_READ: [],
      ACTIVITY_REALIZATION_MANAGE: [],
      ACTIVITY_ATTENDANCE_MANAGE: []
    },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['ACTIVITIES'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: ['PES-000001', 'PES-000014'],
      allowedResources: [],
      resourceScope: { kind: 'ACTIVITIES' }
    }
  };
  const policyIds = ['CF_PROD_ACT_POLICY', 'CF_PROD_COM_POLICY', 'CF_PROD_ACT_BOARD_POLICY', 'CF_PROD_PRES_POLICY', 'CF_PROD_SELF_POLICY'];

  // Storage & material/photo policies configured strictly for PROD (portal-geapa / act-prod/)
  put('presentationPolicyReferences', 'MATERIAL_PROVIDER_GEAPA_2026_NOV', {
    approved: true,
    active: true,
    usage: 'EXECUTOR_RULE',
    cycleRef: ref('cycle', 'GEAPA_2026'),
    commands: ['ACT.OUTBOX_CLAIM', 'ACT.OUTBOX_OBSERVE', 'ACT.OUTBOX_RECONCILE']
  });
  put('presentationPolicyReferences', 'MAT_UPLOAD_POL', {
    approved: true,
    active: true,
    usage: 'MATERIAL_UPLOAD',
    cycleRef: ref('cycle', 'GEAPA_2026'),
    executorRuleRef: ref('policy', 'MATERIAL_PROVIDER_GEAPA_2026_NOV'),
    photoPolicyRef: ref('policy', 'POL_PHOTO_GEAPA_2026_ADMIN_V1'),
    portalReview: { approved: true, mode: 'COMPLETE_FILE_REVIEW', coveredItemIds: ['SLIDES'] },
    workspace: {
      enabled: true,
      provider: 'GOOGLE_CLOUD_STORAGE',
      projectId: 'portal-geapa',
      bucket: 'portal-geapa.firebasestorage.app',
      prefix: 'act-prod/',
      maximumBytes: 50 * 1024 * 1024,
      mimeTypes: [
        'application/pdf',
        'application/vnd.ms-powerpoint',
        'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        'application/vnd.oasis.opendocument.presentation'
      ]
    }
  });
  put('presentationPolicyReferences', 'POL_PHOTO_GEAPA_2026_ADMIN_V1', {
    approved: true,
    active: true,
    usage: 'PRESENTATION_PHOTO',
    cycleRef: ref('cycle', 'GEAPA_2026'),
    executorRuleRef: ref('policy', 'MATERIAL_PROVIDER_GEAPA_2026_NOV'),
    required: false,
    allowMemberUpload: true,
    allowBoardUpload: true,
    allowBoardReview: true,
    allowDriveLink: false,
    workspace: {
      enabled: true,
      provider: 'GOOGLE_CLOUD_STORAGE',
      projectId: 'portal-geapa',
      bucket: 'portal-geapa.firebasestorage.app',
      prefix: 'act-prod/',
      maximumBytes: 10 * 1024 * 1024,
      mimeTypes: ['image/jpeg', 'image/png', 'image/webp']
    }
  });
  put('presentationPolicyReferences', 'MAT_REQ_2026', {
    approved: true,
    active: true,
    usage: 'MATERIAL_REQUIREMENT',
    cycleRef: ref('cycle', 'GEAPA_2026'),
    uploadPolicyRef: ref('policy', 'MAT_UPLOAD_POL'),
    finalEndExclusive: decode({ timestampValue: new Date(now + 10 * 86400000).toISOString() }),
    items: [{ itemId: 'SLIDES', label: 'Arquivo completo', required: true }]
  });
  put('presentationPolicyReferences', 'AXIS_1', { approved: true, active: true, usage: 'THEMATIC_AXIS', label: 'Solos e Fitotecnia' });
  put('presentationPolicyReferences', 'AXIS_2', { approved: true, active: true, usage: 'THEMATIC_AXIS', label: 'Manejo Sustentável' });

  // Multi-axis cycle with > 55 transitive docs (reproducing PROD GEAPA_2026 graph density)
  const extraAxes = [];
  for (let i = 3; i <= 10; i++) {
    const axId = 'AXIS_' + i;
    extraAxes.push(ref('policy', axId));
    put('presentationPolicyReferences', axId, { approved: true, active: true, usage: 'THEMATIC_AXIS', label: 'Eixo Extra ' + i });
  }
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
      axisRefs: [ref('policy', 'AXIS_1'), ref('policy', 'AXIS_2'), ...extraAxes],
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
  put('presentationCapacityHeads', 'registry', { kind: 'DOMAIN_FENCE', membersEpoch: 1, cycleRegistryEpoch: 1 });
  put('presentationCapacityHeads', 'GEAPA_2026', {
    kind: 'CYCLE',
    cycleRef: ref('cycle', 'GEAPA_2026'),
    state: 'SEALED',
    capacityEpoch: 1,
    synchronizedMembersEpoch: 1,
    synchronizedCycleRegistryEpoch: 1,
    latestAssessmentRef: ref('assessment', 'ASM_01'),
    validUntil: decode({ timestampValue: new Date(now + 3600000).toISOString() })
  });
  // Unrelated cycle-level noise (> 48 docs total) that used to trigger SCOPE_TOO_LARGE
  for (let i = 1; i <= 15; i++) {
    const aid = 'ATV-2026-2-NOISE-' + String(i).padStart(2, '0');
    const sid = 'SES-NOISE-' + String(i).padStart(2, '0');
    const uid = 'UNIT-NOISE-' + String(i).padStart(2, '0');
    put('canonicalActivities', aid, { cycleRef: ref('cycle', 'GEAPA_2026'), cycleId: 'GEAPA_2026', status: 'SCHEDULED', civilDate: pastDay, presentationSessionRef: ref('session', sid) });
    put('presentationSessions', sid, { cycleRef: ref('cycle', 'GEAPA_2026'), activityRef: ref('activity', aid), civilDate: pastDay, slots: [{ slotIndex: 1, unitRef: ref('unit', uid) }] });
    put('presentationUnitHeads', uid, { cycleRef: ref('cycle', 'GEAPA_2026'), personRef: ref('person', 'PES-000012') });
    if (i <= 5) {
      put('presentationCapacityAssessments', 'ASM_0' + i, {
        cycleRef: ref('cycle', 'GEAPA_2026'),
        relatedActivities: [ref('activity', aid), ref('session', sid)]
      });
    }
  }
  put('activityAttendanceRegistry', 'current', { epoch: 1 });
  put('activityPolicies', 'OP_CALL_2026_2', {
    approved: true,
    active: true,
    cycleRef: ref('cycle', 'GEAPA_2026'),
    opensBeforeMinutes: 30,
    closesAfterMinutes: 60,
    previousJustificationDays: 1,
    justificationAfterDays: 7,
    acceptLateJustification: true,
    frequencyBasis: { unit: 'ACTIVITY', justifiedMode: 'COUNT_PRESENT', excusedMode: 'EXCLUDE', periodRef: ref('frequencyPeriod', 'PER_2026_2') }
  });
  put('activityFrequencyPeriods', 'PER_2026_2', { approved: true, cycleId: 'GEAPA_2026', civilStart: '2026-07-01', civilEnd: '2026-12-31', unit: 'ACTIVITY' });
  put('activityTypes', 'TYP_APR', {
    name: 'Apresentação de Membro',
    countsAttendance: true,
    countsAbsence: true,
    allowsJustification: true,
    attendancePolicyRef: ref('attendancePolicy', 'OP_CALL_2026_2'),
    durationMinutes: 60,
    visibility: 'MEMBERS',
    status: 'ACTIVE',
    portalModel: { type: 'REUNIAO', subtype: 'ORDINARIA', formato: 'PRESENCIAL' }
  });

  const startMs = Date.parse(pastDay + 'T17:00:00-04:00');
  // Target realized historical activity (APR-2026-2-0018 Beatriz / APR-2026-1-0013 photo / APR-2026-1-0005 import)
  put('activityRealizations', 'RZ_PAST', {
    activityRef: ref('activity', 'ATV-2026-2-0018'),
    occurred: true,
    recognized: true,
    occurrenceTemporalObject: { precision: 'DAY', civilDate: pastDay }
  });
  docs['migrationEvidence/SRC_ATV_0018'] = {
    id: 'SRC_ATV_0018',
    schemaVersion: 'act-migration-assertion-v1',
    literal: { ID_ATIVIDADE: 'ATV-2026-2-0018' }
  };
  put('canonicalActivities', 'ATV-2026-2-0018', {
    cycleRef: ref('cycle', 'GEAPA_2026'),
    cycleId: 'GEAPA_2026',
    academicSemesterId: 'SEM_2026_1',
    typeRef: ref('activityType', 'TYP_APR'),
    typeRevision: 1,
    typeSnapshot: { name: 'Apresentação de Membro', countsAttendance: true, countsAbsence: true, allowsJustification: true, durationMinutes: 60, visibility: 'MEMBERS', portalModel: { type: 'REUNIAO', subtype: 'ORDINARIA', formato: 'PRESENCIAL' } },
    title: 'Reunião Ordinária 0018',
    location: 'Sala 1',
    startsAt: decode({ timestampValue: new Date(startMs).toISOString() }),
    endsAt: decode({ timestampValue: new Date(startMs + 3600000).toISOString() }),
    civilDate: pastDay,
    format: 'PRESENCIAL',
    publicationStatus: 'PUBLICADO',
    publishedVisibility: 'MEMBERS',
    status: 'OCCURRED',
    realizationRef: ref('activityRealization', 'RZ_PAST'),
    provenanceHead: ref('evidence', 'SRC_ATV_0018'),
    importRecognition: { schemaVersion: 'act-import-recognition-v1', previousMode: 'HISTORICAL_PARTIAL' },
    historicalPresentationRefs: [ref('presentation', 'APR-2026-2-0018'), ref('presentation', 'APR-2026-1-0013'), ref('presentation', 'APR-2026-1-0005')]
  });
  // Unrealized scheduled activity linked to noisey cycle & session (ATV-2026-2-0025 equivalent)
  put('canonicalActivities', 'ATV-2026-2-0025', {
    cycleRef: ref('cycle', 'GEAPA_2026'),
    cycleId: 'GEAPA_2026',
    academicSemesterId: 'SEM_2026_1',
    typeRef: ref('activityType', 'TYP_APR'),
    typeRevision: 1,
    typeSnapshot: { name: 'Apresentação de Membro', countsAttendance: true, countsAbsence: true, allowsJustification: true, durationMinutes: 60, visibility: 'MEMBERS', portalModel: { type: 'REUNIAO', subtype: 'ORDINARIA', formato: 'PRESENCIAL' } },
    title: 'Reunião Semanal 19/11',
    location: 'Auditório Central',
    startsAt: decode({ timestampValue: new Date(startMs).toISOString() }),
    endsAt: decode({ timestampValue: new Date(startMs + 3600000).toISOString() }),
    civilDate: pastDay,
    format: 'PRESENCIAL',
    publicationStatus: 'PUBLICADO',
    publishedVisibility: 'MEMBERS',
    status: 'SCHEDULED'
  });
  put('activityAttendanceCollections', 'ATV-2026-2-0025', {
    activityRef: ref('activity', 'ATV-2026-2-0025'),
    cycleId: 'GEAPA_2026',
    academicSemesterId: 'SEM_2026_1',
    state: 'OPEN',
    roster: {},
    rosterCount: 0,
    unrecordedCount: 0,
    policyRef: ref('attendancePolicy', 'OP_CALL_2026_2'),
    policyRevision: 1,
    frequencyBasis: { unit: 'ACTIVITY', justifiedMode: 'COUNT_PRESENT', excusedMode: 'EXCLUDE', policyRevision: 1 },
    opensAt: decode({ timestampValue: new Date(startMs - 1800000).toISOString() }),
    closesAt: decode({ timestampValue: new Date(startMs + 7200000).toISOString() }),
    justificationOpensAt: decode({ timestampValue: new Date(startMs - 86400000).toISOString() }),
    justificationEndsAt: decode({ timestampValue: new Date(startMs + 7 * 86400000).toISOString() }),
    acceptLateJustification: true
  });

  // Historical presentations
  const addHistoricalPr = (id, literalPatch = {}) => {
    docs['migrationEvidence/SRC_' + id] = {
      id: 'SRC_' + id,
      schemaVersion: 'act-migration-assertion-v1',
      literal: {
        ID_APRESENTACAO: id,
        TITULO_APRESENTACAO: 'Tema ' + id,
        EIXO_TEMATICO_PRINCIPAL: 'AXIS_1',
        EIXO_TEMATICO_SECUNDARIO: 'AXIS_2',
        STATUS_TITULO_EIXO: 'RECEBIDO',
        STATUS_ENVIO_MATERIAL: 'PENDENTE',
        LINK_MATERIAL_APRESENTACAO: '',
        ...literalPatch
      }
    };
    docs['canonicalPresentations/' + id] = {
      id,
      revision: 2,
      recordMode: 'HISTORICAL_PARTIAL',
      sourceSnapshotState: 'PRESENT',
      unitRef: null,
      assignmentRef: null,
      activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-2026-2-0018') },
      personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-000012') },
      cycleRef: { resolution: 'NOT_RECONSTRUCTED', id: null },
      realizationRef: { resolution: 'NOT_RECONSTRUCTED', reason: 'UNVERIFIED' },
      title: 'Tema ' + id,
      legacyStatus: 'REALIZADA',
      provenanceHead: ref('evidence', 'SRC_' + id),
      evidenceScope: ['MIGRATION']
    };
  };
  addHistoricalPr('APR-2026-2-0018');
  addHistoricalPr('APR-2026-1-0013');
  addHistoricalPr('APR-2026-1-0005', {
    STATUS_ENVIO_MATERIAL: 'RECEBIDO',
    LINK_MATERIAL_APRESENTACAO: 'https://drive.google.com/file/d/histFile0005/view'
  });

  // Operational presentation unit (APU_OP_1) with material requirement & photo policy
  put('presentationUnits', 'OP_UNIT_1', { personRef: ref('person', 'PES-000012'), cycleRef: ref('cycle', 'GEAPA_2026') });
  put('presentationUnitHeads', 'OP_UNIT_1', {
    personRef: ref('person', 'PES-000012'),
    cycleRef: ref('cycle', 'GEAPA_2026'),
    assignmentRef: ref('assignment', 'OP_ASG_1'),
    presentationRef: ref('presentation', 'APR_OP_1'),
    thematicRequestRef: ref('thematic', 'THM_OP_1')
  });
  put('calendarAssignments', 'OP_ASG_1', { status: 'CONFIRMED', unitRef: ref('unit', 'OP_UNIT_1'), sessionRef: ref('session', 'SES-NOISE-01'), cycleRef: ref('cycle', 'GEAPA_2026') });
  put('presentationThematicRequests', 'THM_OP_1', { workflowState: 'APPROVED', principalAxisRef: ref('policy', 'AXIS_1'), secondaryAxisRef: ref('policy', 'AXIS_2'), candidate: { titleOrObject: 'Apresentação Operacional', summary: 'Resumo op', principalAxisRef: ref('policy', 'AXIS_1'), secondaryAxisRef: ref('policy', 'AXIS_2') } });
  put('presentationMaterialRequirements', 'APR_OP_1', {
    presentationRef: ref('presentation', 'APR_OP_1'),
    personRef: ref('person', 'PES-000012'),
    cycleRef: ref('cycle', 'GEAPA_2026'),
    uploadPolicyRef: ref('policy', 'MAT_UPLOAD_POL'),
    currentRevisionRef: { kind: 'requirementRevision', id: 'APR_OP_1', number: 1 },
    materialStateRevision: 1,
    items: [{ itemId: 'SLIDES', label: 'Slides', required: true }],
    finalEndExclusive: decode({ timestampValue: new Date(now + 10 * 86400000).toISOString() }),
    openCorrectionCount: 0,
    reviewEpoch: 0,
    opportunitiesEpoch: 0,
    receiptRefs: []
  });
  put('canonicalPresentations', 'APR_OP_1', {
    personRef: ref('person', 'PES-000012'),
    cycleRef: ref('cycle', 'GEAPA_2026'),
    unitRef: ref('unit', 'OP_UNIT_1'),
    assignmentRef: ref('assignment', 'OP_ASG_1'),
    sessionRef: ref('session', 'SES-NOISE-01'),
    activityRef: ref('activity', 'ATV-2026-2-NOISE-01'),
    thematicRequestRef: ref('thematic', 'THM_OP_1'),
    materialRequirementRef: ref('requirement', 'APR_OP_1'),
    configRef: ref('config', 'CFG_2026', 'GEAPA_2026'),
    title: 'Apresentação Operacional'
  });

  // Operational boundary & flow routes (strictly portal-geapa)
  const operational = {
    schemaVersion: 'act-cycle-boundary-v1',
    cycleIds: ['GEAPA_2026'],
    readOnlyPaths: [
      'presentationCapacityHeads/registry',
      'activityAttendanceRegistry/current',
      'presentationPolicyReferences/MAT_REQ_2026',
      'presentationPolicyReferences/MAT_UPLOAD_POL',
      'presentationPolicyReferences/POL_PHOTO_GEAPA_2026_ADMIN_V1',
      'presentationPolicyReferences/MATERIAL_PROVIDER_GEAPA_2026_NOV'
    ],
    commands: ALL_COMMANDS.map(c => 'ACT.' + c)
  };
  docs['actFlowExecutorScopes/PROD_SCOPE'] = { id: 'PROD_SCOPE', projectId: 'portal-geapa', synthetic: false, revision: 1, resourcePaths: ['presentationPolicyReferences/AXIS_1', 'presentationPolicyReferences/AXIS_2'], operational };
  for (const cmd of ALL_COMMANDS) {
    docs['commandExecutorRoutes/ACT_FLOW_' + cmd] = {
      schemaVersion: 'geapa-act-flow-route-v1',
      projectId: 'portal-geapa',
      syntheticOnly: false,
      routeId: 'ACT_FLOW_' + cmd,
      commandType: 'ACT.' + cmd,
      state: 'ACTIVE',
      executor: 'CF_GEN2_PROD_V1',
      scopeId: 'PROD_SCOPE',
      actorUids: ['CF_ADMIN', 'UID_SPEAKER'],
      epoch: 1,
      revision: 1,
      operationIds: [],
      availabilityMode: 'PERMANENT'
    };
  }
  docs['actStorageControl/current'] = {
    schemaVersion: 'act-storage-control-v1',
    projectId: 'portal-geapa',
    enabled: true,
    syntheticOnly: false,
    provider: 'GOOGLE_CLOUD_STORAGE',
    bucket: 'portal-geapa.firebasestorage.app',
    actorUids: ['CF_ADMIN', 'UID_SPEAKER'],
    effectIds: [],
    scopeIds: ['PROD_SCOPE'],
    noticeUnitIds: [],
    startsAt: now - 60000,
    expiresAt: null,
    availabilityMode: 'PERMANENT'
  };

  let curClock = now;
  const resolveField = (obj, path) => path.split('.').reduce((acc, k) => (acc == null ? undefined : acc[k]), obj);
  let txReadSet = new Map();
  const trackRead = p => {
    const rev = docs[p] && Number.isSafeInteger(docs[p].revision) ? docs[p].revision : null;
    txReadSet.set(p, { path: p, revision: rev });
  };
  const domain = createProdDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'query') {
      const col = x.plan.collection;
      const rows = Object.entries(docs)
        .filter(([p, v]) => p.split('/').length === 2 && p.startsWith(col + '/') &&
          (x.plan.filters || []).every(fl => require('node:util').isDeepStrictEqual(resolveField(v, fl.field), decode(fl.value))))
        .sort(([aPath], [bPath]) => aPath.localeCompare(bPath));
      return JSON.stringify(rows.slice(0, x.plan.limit).map(([path, data]) => ({ path, data: encode(data) })));
    }
    if (x.kind === 'get') { trackRead(x.path); return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null); }
    if (x.kind === 'getAll') { (x.paths || []).forEach(trackRead); return JSON.stringify((x.paths || []).map(p => (docs[p] ? encode(docs[p]) : null))); }
    if (x.kind === 'write') {
      if (x.mode === 'delete') delete docs[x.path];
      else if (x.mode === 'update') docs[x.path] = { ...(docs[x.path] || {}), ...decode(x.data) };
      else docs[x.path] = decode(x.data);
      return JSON.stringify(null);
    }
    if (x.kind === 'guard') {
      txReadSet = new Map();
      return JSON.stringify({ environment: 'PROD', projectId: 'portal-geapa', database: '(default)', readSet: [] });
    }
    if (x.kind === 'inspect') {
      return JSON.stringify({ environment: 'PROD', projectId: 'portal-geapa', database: '(default)', readSet: [...txReadSet.values()] });
    }
    if (x.kind === 'preview') {
      return JSON.stringify({ writes: (x.effects || []).map(e => ({ path: e.path, update: e.data })) });
    }
    if (x.kind === 'auditClock' || x.kind === 'preparationClock') return JSON.stringify(curClock);
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', executor: 'CF_GEN2_PROD_V1', settings: { commands: ALL_COMMANDS, policyIds } });
    throw Error('UNEXPECTED_IO_' + x.kind);
  });

  function applyCommand(uid, inputObj) {
    // Prepare via portal route or direct prepare
    const prepared = JSON.parse(domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 120000 });
      if (arg.input.route) return nodeFlowPrepare({ input: arg.input, portal: true });
      const ports = f4ActivitiesFunctionalPorts_({ config: nodeConfig, identity: nodeActor, settings: nodeSettings(), clock: () => arg.now });
      return ports.prepare({ operationId: arg.input.operationId, commandType: arg.input.commandType, payload: arg.input.payload });
    }, { uid, now: curClock, input: inputObj }));

    const out = decode(JSON.parse(domain.run(arg => {
      const docMap = Object.fromEntries(arg.docs.map(([p, d]) => [p, codec.decode(d)]));
      const get = p => docMap[p];
      const M = f4ActivitiesModel_();
      const identity = { uid: arg.uid, expiresAt: arg.now + 120000 };
      const r = arg.r;
      const q = f4ActivitiesPipeline_().authorization(get, r, identity, arg.now, identity.expiresAt)[0];
      const access = f4SharedAuthz_().authorize(get, q, arg.now);
      const auth = {
        identity: () => ({ b: access.binding, h: access.actor.h, s: get('memberCurrentStates/' + access.binding.idPessoa), actor: { uid: identity.uid, personId: access.binding.idPessoa, personRef: M.ref('person', access.binding.idPessoa), bindingVersion: access.binding.bindingVersion }, authorityBasis: access.proof }),
        ordinary: (g, u, scope, cap) => {
          if (cap === q.capability && scope === q.target.scopeKey) {
            f4SharedAuthz_().recheck(g, q, access.proof, arg.now);
            return { g: { entries: { [cap]: { ...access.proof, sourceId: q.sourceId } } } };
          }
          const q2 = { ...q, capability: cap, target: { ...q.target, scopeKey: scope } };
          const a2 = f4SharedAuthz_().authorize(g, q2, arg.now);
          return { g: { entries: { [cap]: { ...a2.proof, sourceId: q2.sourceId } } } };
        }
      };
      const raw = { get: p => ({ data: () => get(p) }), getAll: ps => ps.map(p => ({ data: () => get(p) })) };
      const pKind = r.target?.authorization?.kind === 'SELF' ? 'PORTAL_AUTHENTICATED_MEMBER' : 'BOARD_ACTOR';
      return codec.encode(f4ActivitiesCreate_({ config: nodeConfig, db: { transaction: () => { throw Error('NO_REMOTE'); } }, clock: () => arg.now, authority: auth, principals: { resolve: () => ({ uid: identity.uid, kind: pKind }) }, executionGate: () => {} }).plan(raw, {}, f4ActivitiesPipeline_().command(r)));
    }, {
      uid,
      now: curClock,
      r: prepared,
      docs: Object.entries(docs).map(([k, v]) => [k, encode(v)])
    })));

    if (out.response?.businessState === 'COMMIT_APPLIED') {
      for (const w of [...(out.writes || []), ...(out.technicalWrites || [])]) {
        if (w && w.path && w.data !== undefined) docs[w.path] = w.data;
        else if (w && w.path && w.mode === 'delete') delete docs[w.path];
      }
      const authRequests = JSON.parse(domain.run(arg => f4ActivitiesPipeline_().authorization(nodeRead, arg.r, { uid: arg.uid, expiresAt: arg.now + 120000 }, arg.now, arg.now + 120000), { r: prepared, uid, now: curClock }));
      const digest = 'a'.repeat(64);
      const ticketId = 'TICKET_' + prepared.operationId;
      docs['commandProvenance/' + prepared.operationId] = { operationId: prepared.operationId, ownerUid: uid, digest, ticketId, authRequests };
      docs['memberAdmissionTickets/' + ticketId] = { requestEnvelope: prepared };
      docs['commandRequests/' + prepared.operationId] = { ...prepared, ownerUid: uid, digest };
    }
    return { prepared, out, writes: [...(out.writes || []), ...(out.technicalWrites || [])] };
  }

  function runStorageUploadProd(uid, effectRef, fileBytes, externalId) {
    const acquireRes = decode(JSON.parse(domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 120000 });
      return nodeStoragePhase({ name: 'acquire', args: codec.encode([arg.effectRef, arg.reqId]) });
    }, { uid, now: curClock, effectRef, reqId: 'f'.repeat(32) })));

    a.equal(acquireRes.status, 'PENDING');
    a.equal(acquireRes.plan.objectName, 'act-prod/' + effectRef.id);

    // Claim outbox via systemPhases
    const claimPlan = decode(JSON.parse(domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 120000 });
      return nodeStoragePhase({ name: 'commandPlan', args: codec.encode([arg.effectRef, 'OUTBOX_CLAIM', { effectRef: arg.effectRef, expectedAttemptState: 'PENDING' }]) });
    }, { uid, now: curClock, effectRef })));
    runSystemPlan(uid, claimPlan);
    domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 120000 });
      return nodeStoragePhase({ name: 'attempt', args: codec.encode([arg.effectRef]) });
    }, { uid, now: curClock, effectRef });

    // Save session & release lease & digest (simulating resumable GCS upload)
    const sessionUri = 'https://storage.googleapis.com/upload/storage/v1/b/portal-geapa.firebasestorage.app/o?uploadType=resumable&upload_id=SYN_' + effectRef.id;
    domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 120000 });
      const updated = codec.decode(nodeStoragePhase({ name: 'saveSession', args: codec.encode([arg.effectRef, arg.lease, arg.sessionUri]) }));
      return codec.encode(updated);
    }, { uid, now: curClock, effectRef, lease: acquireRes.lease, sessionUri });
    // Persist workspaceReservation descriptor/generation (simulating finalized GCS resumable upload)
    docs['jobOutbox/' + effectRef.id] = {
      ...docs['jobOutbox/' + effectRef.id],
      workspaceReservation: { ...acquireRes.reservation, sessionUri, descriptor: { ...acquireRes.reservation.descriptor, md5: md5Hex(fileBytes) }, generation: externalId.generation }
    };
    const outDoc = docs['jobOutbox/' + effectRef.id];
    const evidenceRef = decode(JSON.parse(domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 120000 });
      return nodeStoragePhase({ name: 'evidence', args: codec.encode([arg.effectRef, arg.outDoc, arg.obs]) });
    }, {
      uid,
      now: curClock,
      effectRef,
      outDoc,
      obs: {
        outcome: 'CONFIRMED',
        provider: 'GOOGLE_CLOUD_STORAGE',
        bucket: 'portal-geapa.firebasestorage.app',
        externalId: 'act-prod/' + effectRef.id,
        versionId: externalId.generation,
        generation: externalId.generation,
        md5: md5Hex(fileBytes),
        sha256: sha256Hex(fileBytes),
        size: fileBytes.length,
        mime: outDoc.details.fileDescriptor.mime
      }
    })));
    const observePlan = decode(JSON.parse(domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 120000 });
      return nodeStoragePhase({
        name: 'commandPlan',
        args: codec.encode([arg.effectRef, 'OUTBOX_OBSERVE', {
          effectRef: arg.effectRef,
          attemptId: arg.outDoc.attemptId,
          leaseFence: arg.outDoc.leaseFence,
          outcome: 'CONFIRMED',
          evidenceRef: arg.evidenceRef,
          externalId: 'act-prod/' + arg.effectRef.id
        }])
      });
    }, { uid, now: curClock, effectRef, outDoc, evidenceRef })));
    runSystemPlan(uid, observePlan);
    a.equal(docs['jobOutbox/' + effectRef.id].status, 'CONFIRMED');
  }

  function runSystemPlan(uid, plan) {
    const res = JSON.parse(domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 120000 });
      nodeStorageSystem(arg.plan);
      const exists = nodeDb.transaction(tx => storageSystem.existing(tx));
      if (!exists) {
        const issued = nodeDb.transaction(tx => codec.encode(storageSystem.issue(tx)));
        nodeDb.transaction(tx => { storageSystem.reserve(tx, codec.decode(issued)); return true; });
      }
      const c = codec.decode(nodeDb.transaction(tx => codec.encode(storageSystem.claim(tx, 'CF_GEN2_DEV_STORAGE'))));
      let fin = null;
      if (c.state === 'CLAIMED') {
        fin = codec.decode(nodeDb.transaction(tx => codec.encode(storageSystem.finalize(tx, c.handle))));
      }
      return { claim: c, fin };
    }, { uid, now: curClock, plan }));
    a.equal(res.fin?.state || (['COMPLETED', 'RECOVERED'].includes(res.claim?.state) ? 'COMPLETED' : res.claim?.state), 'COMPLETED', JSON.stringify(res));
  }

  function readPortal(uid, route, params) {
    return JSON.parse(domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 120000 });
      const opts = { config: nodeConfig, identity: nodeActor, settings: nodeSettings(), clock: () => arg.now };
      opts.ports = f4ActivitiesFunctionalPorts_(opts);
      if (arg.route.startsWith('/v2/apresentacoes')) {
        return f4ActivitiesPresentationCompat_(opts).read(arg.route, arg.params);
      }
      return f4ActivitiesPortalReader_(opts).read({ route: arg.route, params: arg.params });
    }, { uid, now: curClock, route, params }));
  }

  return { docs, now, domain, prodConfig, applyCommand, runStorageUploadProd, readPortal, bumpClock: ms => { curClock += ms; } };
}

test('Frente A (Slide & Photo PROD mode): nodeStoragePhase, OUTBOX_CLAIM, OUTBOX_OBSERVE and historical file download succeed in PROD without DESTINATION_INVALID', () => {
  const h = createProdModeHarness();
  const pdfBytes = Buffer.from('%PDF-1.4\n%GEAPA-SYNTHETIC-SLIDE\n');
  const jpgBytes = Buffer.from([0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10, 0x4a, 0x46, 0x49, 0x46, 0x00, 0x01]);
  const pdfDesc = { name: 'apresentacao-beatriz.pdf', mime: 'application/pdf', size: pdfBytes.length, sha256: sha256Hex(pdfBytes) };
  const photoDesc = { name: 'foto-reuniao.jpg', mime: 'image/jpeg', size: jpgBytes.length, sha256: sha256Hex(jpgBytes) };

  // 1. Slide upload in PROD (APR-2026-2-0018) with DATE_ONLY evidence (Frente B)
  const evDateOnly = { reference: 'WhatsApp', receivedAtPrecision: 'DATE_ONLY', receivedDate: '2026-11-19' };
  const slideBegin = h.applyCommand('CF_ADMIN', {
    operationId: '1'.repeat(32),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: 2, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-2-0018', section: 'MATERIAL', fileRevision: 0, fileDescriptor: pdfDesc, motivo: 'Recebido via WhatsApp', confirmed: true, institutionalEvidence: evDateOnly }
  });
  const slideEffect = slideBegin.out.response.result.effectRef;
  a.equal(slideBegin.out.response.result.provider, 'GOOGLE_CLOUD_STORAGE');
  h.runStorageUploadProd('CF_ADMIN', slideEffect, pdfBytes, { generation: '1001' });
  const slideSubmit = h.applyCommand('CF_ADMIN', {
    operationId: '2'.repeat(32),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: 2, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-2-0018', section: 'MATERIAL', fileRevision: 0, effectRef: slideEffect, motivo: 'Recebido via WhatsApp', confirmed: true, institutionalEvidence: evDateOnly }
  });
  a.equal(slideSubmit.out.response.businessState, 'COMMIT_APPLIED');
  const prSlide = h.docs['canonicalPresentations/APR-2026-2-0018'];
  a.equal(prSlide.documentaryMaterial.state, 'RECORDED_NOT_APPROVED');
  a.equal(prSlide.documentaryMaterial.administrativeRegistration.institutionalEvidence.receivedAt, null);
  a.equal(prSlide.documentaryMaterial.administrativeRegistration.institutionalEvidence.receivedDate, '2026-11-19');
  a.equal(prSlide.documentaryMaterial.administrativeRegistration.institutionalEvidence.receivedAtPrecision, 'DATE_ONLY');

  // Re-submitting same effectRef is blocked cleanly without duplicate artifacts
  const slideDup = h.applyCommand('CF_ADMIN', {
    operationId: '3'.repeat(32),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: prSlide.revision, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-2-0018', section: 'MATERIAL', fileRevision: 1, effectRef: slideEffect, motivo: 'Dup', confirmed: true, institutionalEvidence: evDateOnly }
  });
  a.equal(slideDup.out.response.businessState, 'REJECTED');
  a.match(slideDup.out.response.error.code, /INVALID_STATE_TRANSITION|MATERIAL_REQUIRES_SEPARATE_PROCEDURE/);

  // Download plan resolves canonical GCS file in PROD
  const dlSlide = JSON.parse(h.domain.run(arg => {
    nodeIdentity({ uid: 'CF_ADMIN', expiresAt: arg.now + 120000 });
    const ports = f4ActivitiesFunctionalPorts_({ config: nodeConfig, identity: nodeActor, settings: nodeSettings(), clock: () => arg.now });
    return f4ActivityHistoricalFilePlan_({ config: nodeConfig, ports, clock: () => arg.now }, { route: '/v2/apresentacoes/material/arquivo', params: { idApresentacao: 'APR-2026-2-0018' } });
  }, { now: h.now }));
  a.equal(dlSlide.historical, false);
  a.equal(dlSlide.request.fileId, 'act-prod/' + slideEffect.id);

  // 2. Photo upload in PROD (APR-2026-1-0013) with UNKNOWN_HISTORICAL evidence (Frente B)
  const evUnknown = { reference: 'Acervo histórico do GEAPA', receivedAtPrecision: 'UNKNOWN_HISTORICAL' };
  const photoBegin = h.applyCommand('CF_ADMIN', {
    operationId: '4'.repeat(32),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: 2, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-1-0013', section: 'PHOTO', fileRevision: 0, fileDescriptor: photoDesc, motivo: 'Foto histórica da apresentação', confirmed: true, institutionalEvidence: evUnknown }
  });
  const photoEffect = photoBegin.out.response.result.effectRef;
  h.runStorageUploadProd('CF_ADMIN', photoEffect, jpgBytes, { generation: '2002' });
  const photoSubmit = h.applyCommand('CF_ADMIN', {
    operationId: '5'.repeat(32),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: 2, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-1-0013', section: 'PHOTO', fileRevision: 0, effectRef: photoEffect, motivo: 'Foto histórica da apresentação', confirmed: true, institutionalEvidence: evUnknown }
  });
  a.equal(photoSubmit.out.response.businessState, 'COMMIT_APPLIED');
  const prPhoto = h.docs['canonicalPresentations/APR-2026-1-0013'];
  a.equal(prPhoto.photo.state, 'SUBMITTED');
  a.equal(prPhoto.photo.administrativeRegistration.institutionalEvidence.receivedAt, null);
  a.equal(prPhoto.photo.administrativeRegistration.institutionalEvidence.receivedAtPrecision, 'UNKNOWN_HISTORICAL');

  const dlPhoto = JSON.parse(h.domain.run(arg => {
    nodeIdentity({ uid: 'CF_ADMIN', expiresAt: arg.now + 120000 });
    const ports = f4ActivitiesFunctionalPorts_({ config: nodeConfig, identity: nodeActor, settings: nodeSettings(), clock: () => arg.now });
    return f4ActivityHistoricalFilePlan_({ config: nodeConfig, ports, clock: () => arg.now }, { route: '/v2/apresentacoes/foto/arquivo', params: { idApresentacao: 'APR-2026-1-0013' } });
  }, { now: h.now }));
  a.equal(dlPhoto.historical, false);
  a.equal(dlPhoto.request.fileId, 'act-prod/' + photoEffect.id);

  // Invalid photo extension must fail validation cleanly
  const badPhoto = h.applyCommand('CF_ADMIN', {
    operationId: '6'.repeat(32),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: 2, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-1-0005', section: 'PHOTO', fileRevision: 0, fileDescriptor: { name: 'bad.gif', mime: 'image/gif', size: 100, sha256: 'a'.repeat(64) }, motivo: 'Inválida', confirmed: true, institutionalEvidence: evUnknown }
  });
  a.equal(badPhoto.out.response.businessState, 'REJECTED');
  a.match(badPhoto.out.response.error.code, /VALIDATION_ERROR/);
});

test('Frente A (Member & Operational Material/Photo on GEAPA_2026 55+ docs graph): bounded preparation (<=16 expected refs) in PROD mode', () => {
  const h = createProdModeHarness();
  const pdfBytes = Buffer.from('%PDF-1.4\n%MEMBER-SLIDE\n');
  const pngBytes = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d]);

  // Member initiates & submits slide on APR_OP_1 (APU_OP_UNIT_1)
  const matReq = h.applyCommand('UID_SPEAKER', {
    operationId: '7'.repeat(32),
    commandType: 'ACT.ARTIFACT_UPLOAD_REQUEST',
    payload: {
      presentationRef: ref('presentation', 'APR_OP_1'),
      requirementRevisionRef: { id: 'APR_OP_1', number: 1 },
      fileDescriptor: { name: 'meu-slide.pdf', mime: 'application/pdf', size: pdfBytes.length, sha256: sha256Hex(pdfBytes) }
    }
  });
  a(matReq.prepared.target.expected.length <= 16, 'Expected refs must be bounded for ARTIFACT_UPLOAD_REQUEST, got ' + matReq.prepared.target.expected.length);
  const matEffect = matReq.out.response.result.effectRef;
  h.runStorageUploadProd('UID_SPEAKER', matEffect, pdfBytes, { generation: '3001' });

  const manifestRef = ref('policy', 'MAN_MAT_1');
  const manifestItems = [{ ref: h.docs['jobOutbox/' + matEffect.id].artifactRef }];
  const manifestDigest = JSON.parse(h.domain.run(items => f4ActivitiesModel_().hash(items), manifestItems));
  h.docs['presentationPolicyReferences/MAN_MAT_1'] = { id: 'MAN_MAT_1', revision: 1, state: 'SEALED', complete: true, items: manifestItems, digest: manifestDigest };
  const matSub = h.applyCommand('UID_SPEAKER', {
    operationId: '8'.repeat(32),
    commandType: 'ACT.MATERIAL_SUBMIT',
    payload: {
      presentationRef: ref('presentation', 'APR_OP_1'),
      requirementRevisionRef: { id: 'APR_OP_1', number: 1 },
      artifactLinkManifestRef: manifestRef,
      trustedUploadReceiptRef: matEffect,
      notes: 'Envio pelo membro'
    }
  });
  a(matSub.prepared.target.expected.length <= 16);
  a.equal(matSub.out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(matSub.out.response));

  // Member initiates, uploads and submits photo on APR_OP_1
  const phoReq = h.applyCommand('UID_SPEAKER', {
    operationId: '9'.repeat(32),
    route: '/v2/apresentacoes/foto/iniciar',
    basis: { photoRevision: 0 },
    payload: { idApresentacao: 'APU_OP_UNIT_1', fileDescriptor: { name: 'foto.png', mime: 'image/png', size: pngBytes.length, sha256: sha256Hex(pngBytes) } }
  });
  a(phoReq.prepared.target.expected.length <= 16);
  const phoEffect = phoReq.out.response.result.effectRef;
  h.runStorageUploadProd('UID_SPEAKER', phoEffect, pngBytes, { generation: '4001' });

  const phoSub = h.applyCommand('UID_SPEAKER', {
    operationId: 'a'.repeat(32),
    route: '/v2/apresentacoes/foto/registrar',
    basis: { photoRevision: 0 },
    payload: { idApresentacao: 'APU_OP_UNIT_1', observacoes: 'Foto pelo membro', effectRef: phoEffect }
  });
  a(phoSub.prepared.target.expected.length <= 16);
  a.equal(phoSub.out.response.businessState, 'COMMIT_APPLIED');

  const opList = h.readPortal('CF_ADMIN', '/v2/apresentacoes/pendencias', { cycleId: 'GEAPA_2026', incluirSemPendencias: true });
  const opRow = opList.data.pendencias.find(x => x.idApresentacao === 'APU_OP_UNIT_1');
  a.equal(opRow.statusMaterial, 'RECEBIDO');
  a.equal(opRow.classificacaoMaterial, 'SUBMETIDO_MEMBRO_REVISAO');
  a.equal(opRow.acoesGestao.podeAprovarMaterial, true);
  a.equal(opRow.statusFotoReuniao, 'RECEBIDO');
  const opComList = h.readPortal('UID_COM', '/v2/apresentacoes/pendencias', { cycleId: 'GEAPA_2026', incluirSemPendencias: true });
  const opComRow = opComList.data.pendencias.find(x => x.idApresentacao === 'APU_OP_UNIT_1');
  a.equal(opComRow.acoesGestao.podeAprovarFotoReuniao, true);

  // Board approves operational photo via PHOTO_REVIEW
  const phoRev = h.applyCommand('UID_COM', {
    operationId: 'b'.repeat(32),
    route: '/v2/apresentacoes/foto/revisar',
    basis: { photoRevision: 1 },
    payload: { idApresentacao: 'APU_OP_UNIT_1', decisao: 'APROVAR', observacaoPublica: '', observacaoInterna: '' }
  });
  a(phoRev.prepared.target.expected.length <= 16);
  a.equal(h.docs['canonicalPresentations/APR_OP_1'].photo.state, 'APPROVED');
});

test('Frente B: legacy EXACT, DATE_ONLY, UNKNOWN_HISTORICAL accepted; future dates rejected', () => {
  const s = extraordinaryFixture();
  s.grant();
  // Legacy { reference, receivedAt } works identically
  const m1 = s.apply('registrar', { ...s.content, motivo: 'Registro legado', confirmed: true, institutionalEvidence: { reference: 'WhatsApp', receivedAt: s.now - 5000 } });
  a.equal(m1.out.response.businessState, 'COMMIT_APPLIED');
  // Future DATE_ONLY rejected on fresh fixture
  const s2 = extraordinaryFixture();
  s2.grant();
  const futureDay = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(s2.now + 2 * 86400000));
  a.throws(() => s2.apply('registrar', { ...s2.content, motivo: 'Futuro', confirmed: true, institutionalEvidence: { reference: 'WhatsApp', receivedAtPrecision: 'DATE_ONLY', receivedDate: futureDay } }), /VALIDATION_ERROR/);
});

test('Frente C: Documentary conference for historical slides (imported & regularized) and photos, all 6 categories, boundary compliance, and preserved optionality', () => {
  const h = createProdModeHarness();
  const pdfBytes = Buffer.from('%PDF-1.4\n%CONFERENCE\n');
  const pngBytes = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0e]);

  // Upload regularized slide & photo on APR-2026-2-0018 and photo on APR-2026-1-0013
  const sb = h.applyCommand('CF_ADMIN', {
    operationId: 'c1'.repeat(16),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: 2, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-2-0018', section: 'MATERIAL', fileRevision: 0, fileDescriptor: { name: 's.pdf', mime: 'application/pdf', size: pdfBytes.length, sha256: sha256Hex(pdfBytes) }, motivo: 'Admin slide', confirmed: true, institutionalEvidence: { reference: 'E-mail', receivedAtPrecision: 'UNKNOWN_HISTORICAL' } }
  });
  h.runStorageUploadProd('CF_ADMIN', sb.out.response.result.effectRef, pdfBytes, { generation: '501' });
  h.applyCommand('CF_ADMIN', {
    operationId: 'c2'.repeat(16),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: 2, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-2-0018', section: 'MATERIAL', fileRevision: 0, effectRef: sb.out.response.result.effectRef, motivo: 'Admin slide', confirmed: true, institutionalEvidence: { reference: 'E-mail', receivedAtPrecision: 'UNKNOWN_HISTORICAL' } }
  });

  const pb = h.applyCommand('CF_ADMIN', {
    operationId: 'c3'.repeat(16),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: 2, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-1-0013', section: 'PHOTO', fileRevision: 0, fileDescriptor: { name: 'p.png', mime: 'image/png', size: pngBytes.length, sha256: sha256Hex(pngBytes) }, motivo: 'Admin photo', confirmed: true, institutionalEvidence: { reference: 'WhatsApp', receivedAtPrecision: 'DATE_ONLY', receivedDate: '2026-11-18' } }
  });
  h.runStorageUploadProd('CF_ADMIN', pb.out.response.result.effectRef, pngBytes, { generation: '502' });
  h.applyCommand('CF_ADMIN', {
    operationId: 'c4'.repeat(16),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: 2, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-1-0013', section: 'PHOTO', fileRevision: 0, effectRef: pb.out.response.result.effectRef, motivo: 'Admin photo', confirmed: true, institutionalEvidence: { reference: 'WhatsApp', receivedAtPrecision: 'DATE_ONLY', receivedDate: '2026-11-18' } }
  });

  // Check list BEFORE conference:
  // - APR-2026-1-0005 (imported RECEBIDO + link) -> IMPORTADO_ACERVO_HISTORICO & podeConferirMaterialDocumental: true
  // - APR-2026-2-0018 (admin regularized) -> RECEBIDO_REGULARIZACAO_ADMIN & podeConferirMaterialDocumental: true; photo optional preserved (OPCIONAL)
  // - APR-2026-1-0013 (photo regularized, material missing) -> PENDENTE material & podeConferirFotoDocumental: true
  const beforeList = h.readPortal('CF_ADMIN', '/v2/apresentacoes/pendencias', { cycleId: 'GEAPA_2026', incluirSemPendencias: true });
  const r0005 = beforeList.data.pendencias.find(r => r.idApresentacao === 'APR-2026-1-0005');
  const r0018 = beforeList.data.pendencias.find(r => r.idApresentacao === 'APR-2026-2-0018');
  const r0013 = beforeList.data.pendencias.find(r => r.idApresentacao === 'APR-2026-1-0013');

  a.equal(r0005.statusMaterial, 'RECEBIDO');
  a.equal(r0005.classificacaoMaterial, 'IMPORTADO_ACERVO_HISTORICO');
  a.equal(r0005.acoesGestao.podeConferirMaterialDocumental, true);
  a.equal(r0005.acoesGestao.podeAprovarMaterial, undefined);

  a.equal(r0018.statusMaterial, 'RECEBIDO');
  a.equal(r0018.classificacaoMaterial, 'RECEBIDO_REGULARIZACAO_ADMIN');
  a.equal(r0018.acoesGestao.podeConferirMaterialDocumental, true);
  a.equal(r0018.statusFotoReuniao, 'OPCIONAL');
  a.equal(r0018.fotoReuniaoObrigatoria, false);

  a.equal(r0013.classificacaoMaterial, 'PENDENTE');
  a.equal(r0013.statusFotoReuniao, 'RECEBIDO');
  a.equal(r0013.acoesGestao.podeConferirFotoDocumental, true);

  // Confirm conference WITHOUT justification text (motivo omitted!) on imported 0005, regularized 0018, and photo 0013
  const conf0005 = h.applyCommand('CF_ADMIN', {
    operationId: 'c5'.repeat(16),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: r0005.canonicalBasis.unitRevision, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-1-0005', section: 'MATERIAL_CONFERENCE', fileRevision: 0, confirmed: true }
  });
  a.equal(conf0005.out.response.businessState, 'COMMIT_APPLIED');
  const flow0005 = conf0005.writes.find(w => w.path.startsWith('presentationFlowCases/'));
  a(flow0005, 'Must create immutable flow event');
  a.equal(flow0005.data.kind, 'DOCUMENTARY_MATERIAL_CONFERRED');

  // Verify containsHistoricalPresentation accepts both DOCUMENTARY_MATERIAL_CONFERRED and DOCUMENTARY_PHOTO_CONFERRED
  const conf0013 = h.applyCommand('CF_ADMIN', {
    operationId: 'c6'.repeat(16),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: r0013.canonicalBasis.unitRevision, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-1-0013', section: 'PHOTO_CONFERENCE', fileRevision: 1, confirmed: true }
  });
  a.equal(conf0013.out.response.businessState, 'COMMIT_APPLIED');
  const flow0013 = conf0013.writes.find(w => w.path.startsWith('presentationFlowCases/'));
  a.equal(flow0013.data.kind, 'DOCUMENTARY_PHOTO_CONFERRED');

  const boundaryCheck = JSON.parse(h.domain.run(arg => {
    const b = f4ActCycleBoundary_();
    const g = p => arg.docs[p] ? codec.decode(arg.docs[p]) : null;
    return {
      mat: b.containsHistoricalPresentation(g, arg.matFlow, arg.op),
      pho: b.containsHistoricalPresentation(g, arg.phoFlow, arg.op)
    };
  }, {
    docs: Object.fromEntries(Object.entries(h.docs).map(([k, v]) => [k, encode(v)])),
    matFlow: flow0005.path,
    phoFlow: flow0013.path,
    op: h.docs['actFlowExecutorScopes/PROD_SCOPE'].operational
  }));
  a.deepEqual(boundaryCheck, { mat: true, pho: true });

  // Double conference rejected; non-authorized speaker rejected
  const dupConf = h.applyCommand('CF_ADMIN', {
    operationId: 'c7'.repeat(16),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: h.docs['canonicalPresentations/APR-2026-1-0005'].revision, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-1-0005', section: 'MATERIAL_CONFERENCE', fileRevision: 0, confirmed: true }
  });
  a.equal(dupConf.out.response.businessState, 'REJECTED');
  a.match(dupConf.out.response.error.reasonCode || dupConf.out.response.error.code, /MATERIAL_ALREADY_CONFERRED|INVALID_STATE_TRANSITION/);

  a.throws(() => h.applyCommand('UID_SPEAKER', {
    operationId: 'c8'.repeat(16),
    route: '/v2/apresentacoes/titulo-eixo/registrar',
    basis: { unitRevision: h.docs['canonicalPresentations/APR-2026-2-0018'].revision, thematicRevision: 0 },
    payload: { idApresentacao: 'APR-2026-2-0018', section: 'MATERIAL_CONFERENCE', fileRevision: 1, confirmed: true }
  }), /AUTHORIZATION_DENIED|FORBIDDEN/);

  // 0005 preserves HISTORICAL_PARTIAL, transitions material to CONFERIDO, and leaves pendencias once no regularization sections remain
  a.equal(h.docs['canonicalPresentations/APR-2026-1-0005'].recordMode, 'HISTORICAL_PARTIAL');
  a.equal(h.docs['canonicalPresentations/APR-2026-1-0005'].documentaryMaterialConference.state, 'CONFERRED');
  const allRows = h.readPortal('CF_ADMIN', '/v2/apresentacoes/pendencias', { cycleId: 'GEAPA_2026', incluirSemPendencias: true });
  const r0005After = allRows.data.pendencias.find(r => r.idApresentacao === 'APR-2026-1-0005');
  a.equal(r0005After.statusMaterial, 'CONFERIDO');
  a.equal(r0005After.classificacaoMaterial, 'CONFERIDO_OU_APROVADO');
  a.equal(r0005After.acoesGestao.podeConferirMaterialDocumental, false);
  a.equal(r0005After.conferenciaDocumentalMaterial.origem, 'HISTORICAL_IMPORT');
  const r0013After = allRows.data.pendencias.find(r => r.idApresentacao === 'APR-2026-1-0013');
  a.equal(r0013After.statusFotoReuniao, 'CONFERIDO');
  a.equal(r0013After.acoesGestao.podeConferirFotoDocumental, false);
  a.equal(r0013After.conferenciaDocumentalFoto.origem, 'ADMIN_REGULARIZED');

  // Once 0005 also has documentaryTheme (with summary) and photo settled, it disappears from default pendencias
  h.docs['canonicalPresentations/APR-2026-1-0005'].documentaryTheme = {
    titleOrObject: 'Tema APR-2026-1-0005',
    summary: 'Resumo completo regularizado',
    principalAxisRef: ref('policy', 'AXIS_1'),
    secondaryAxisRef: ref('policy', 'AXIS_2')
  };
  h.docs['canonicalPresentations/APR-2026-1-0005'].photo = { state: 'DISPENSED', dispensedReason: 'Não aplicável' };
  const pendingOnly = h.readPortal('CF_ADMIN', '/v2/apresentacoes/pendencias', { cycleId: 'GEAPA_2026' });
  const stillPending0005 = pendingOnly.data.pendencias.find(r => r.idApresentacao === 'APR-2026-1-0005');
  a(!stillPending0005, stillPending0005 ? JSON.stringify({ stMat: stillPending0005.statusMaterial, stFoto: stillPending0005.statusFotoReuniao, stTit: stillPending0005.statusTituloEixo, acoes: stillPending0005.acoesGestao, diag: stillPending0005.diagnosticoRegularizacao, rzPend: stillPending0005.realizacaoAtividadePendente }) : '');
});

test('Frente D: ACT.ACTIVITY_REALIZE (isolated & finalizeAttendance) and sibling lifecycle commands succeed on 55+ transitive graph without SCOPE_TOO_LARGE', () => {
  const h = createProdModeHarness();
  const pastDay = h.docs['canonicalActivities/ATV-2026-2-0025'].civilDate;

  // 1. Sibling command: ACTIVITY_PUBLICATION_SET (HIDE then PUBLISH) without SCOPE_TOO_LARGE
  const hideRes = h.applyCommand('CF_ADMIN', {
    operationId: 'd1'.repeat(16),
    route: '/admin/atividades/ocultar',
    payload: { idAtividade: 'ATV-2026-2-0025', revision: 1 }
  });
  a(hideRes.prepared.target.expected.length <= 12);
  a.equal(h.docs['canonicalActivities/ATV-2026-2-0025'].publicationStatus, 'OCULTA');

  const pubRes = h.applyCommand('CF_ADMIN', {
    operationId: 'd2'.repeat(16),
    route: '/admin/atividades/publicar',
    payload: { idAtividade: 'ATV-2026-2-0025', revision: 2, visibility: 'MEMBERS' }
  });
  a(pubRes.prepared.target.expected.length <= 12);
  a.equal(h.docs['canonicalActivities/ATV-2026-2-0025'].publicationStatus, 'PUBLICADO');

  // 2. Sibling command: ACTIVITY_SAVE on PRE_REALIZATION via portal route without SCOPE_TOO_LARGE
  const saveRes = h.applyCommand('CF_ADMIN', {
    operationId: 'd3'.repeat(16),
    route: '/admin/atividades/salvar',
    payload: {
      idAtividade: 'ATV-2026-2-0025',
      revision: h.docs['canonicalActivities/ATV-2026-2-0025'].revision,
      campos: {
        tituloPublico: 'Reunião Semanal 19/11 Atualizada',
        local: 'Auditório Central'
      },
      motivo: 'Ajuste de título e local pré-realização'
    }
  });
  a(saveRes.prepared.target.expected.length <= 18, 'ACTIVITY_SAVE expected len=' + saveRes.prepared.target.expected.length);
  a.equal(saveRes.out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(saveRes.out.response));

  // 3. ACT.ACTIVITY_REALIZE isolated (blank motivo/observation, same scheduled date) -> passes with <= 8 refs!
  const realizeIsolated = h.applyCommand('CF_ADMIN', {
    operationId: 'd4'.repeat(16),
    route: '/admin/atividades/realizacao',
    payload: { idAtividade: 'ATV-2026-2-0025', revision: h.docs['canonicalActivities/ATV-2026-2-0025'].revision, ocorreu: true, dataOcorrencia: pastDay, motivo: '' }
  });
  a(realizeIsolated.prepared.target.expected.length <= 8, 'ACTIVITY_REALIZE isolated expected len=' + realizeIsolated.prepared.target.expected.length);
  a.equal(realizeIsolated.out.response.businessState, 'COMMIT_APPLIED');
  a.equal(h.docs['canonicalActivities/ATV-2026-2-0025'].status, 'OCCURRED');

  // 4. ACT.ACTIVITY_REALIZE combined with finalizeAttendance: true on a fresh scheduled activity
  h.docs['canonicalActivities/ATV-2026-2-0026'] = { ...clone(h.docs['canonicalActivities/ATV-2026-2-0025']), id: 'ATV-2026-2-0026', revision: 1, status: 'SCHEDULED', realizationRef: undefined };
  delete h.docs['canonicalActivities/ATV-2026-2-0026'].realizationRef;
  h.docs['activityAttendance/ATT_26_1'] = {
    id: 'ATT_26_1',
    revision: 1,
    schemaVersion: 'act-v2-candidate',
    recordMode: 'NEW_V2',
    activityRef: ref('activity', 'ATV-2026-2-0026'),
    personRef: ref('person', 'PES-000012'),
    ownerPersonRef: 'PES-000012',
    cycleId: 'GEAPA_2026',
    cycleRef: ref('cycle', 'GEAPA_2026'),
    membershipRef: ref('membership', 'LNK_SPEAKER'),
    status: 'UNRECORDED',
    applicableAtDate: true,
    countsAttendance: true,
    countsAbsence: false,
    durationMinutes: 60,
    frequencyBasis: h.docs['activityPolicies/OP_CALL_2026_2'].frequencyBasis
  };
  h.docs['activityAttendanceCollections/ATV-2026-2-0026'] = {
    ...clone(h.docs['activityAttendanceCollections/ATV-2026-2-0025']),
    id: 'ATV-2026-2-0026',
    revision: 1,
    activityRef: ref('activity', 'ATV-2026-2-0026'),
    roster: { ATT_26_1: ref('attendance', 'ATT_26_1') },
    rosterCount: 1,
    unrecordedCount: 1,
    rosterMembersEpoch: 1,
    rosterActivityRevision: 1,
    opensAt: decode({ timestampValue: new Date(h.now - 3600000).toISOString() }),
    closesAt: decode({ timestampValue: new Date(h.now + 3600000).toISOString() })
  };
  const realizeCombined = h.applyCommand('UID_PRES', {
    operationId: 'd5'.repeat(16),
    route: '/admin/atividades/realizacao',
    payload: { idAtividade: 'ATV-2026-2-0026', revision: 1, ocorreu: true, dataOcorrencia: pastDay, motivo: '', finalizarChamada: true, collectionRevision: 1 }
  });
  a(realizeCombined.prepared.target.expected.length <= 12, 'ACTIVITY_REALIZE combined expected len=' + realizeCombined.prepared.target.expected.length);
  a.equal(realizeCombined.out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(realizeCombined.out.response));
  a.equal(h.docs['canonicalActivities/ATV-2026-2-0026'].status, 'OCCURRED');
  a.equal(h.docs['activityAttendanceCollections/ATV-2026-2-0026'].state, 'CLOSED');
});
