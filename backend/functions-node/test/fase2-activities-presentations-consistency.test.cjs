'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const util = require('node:util');
const { Timestamp } = require('firebase-admin/firestore');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');

const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const clone = (v) => (v === undefined ? undefined : decode(encode(v)));

function makeDomainHarness(docs, now) {
  const resolveField = (obj, field) => String(field || '').split('.').reduce((cur, k) => (cur == null ? undefined : cur[k]), obj);
  const policyIds = Object.keys(docs).filter((k) => k.startsWith('memberAuthzPolicies/')).map((k) => k.split('/')[1]);
  const domain = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    if (x.kind === 'getAll') return JSON.stringify((x.paths || []).map((p) => (docs[p] ? encode(docs[p]) : null)));
    if (x.kind === 'query') {
      const plan = x.plan || x;
      const col = plan.collection;
      const filters = plan.filters || [];
      const prefix = col + '/';
      let rows = Object.entries(docs)
        .filter(([p, v]) => p.startsWith(prefix) && !p.slice(prefix.length).includes('/') &&
          filters.every((fl) => {
            const val = resolveField(v, fl.field);
            const expected = fl.value && typeof fl.value === 'object' && ('mapValue' in fl.value || 'stringValue' in fl.value || 'integerValue' in fl.value || 'booleanValue' in fl.value)
              ? decode(fl.value) : fl.value;
            return (fl.op === 'EQUAL' || fl.op === '==') && util.isDeepStrictEqual(val, expected);
          }))
        .sort(([p1], [p2]) => p1.localeCompare(p2));
      if (plan.limit) rows = rows.slice(0, plan.limit);
      return JSON.stringify(rows.map(([p, d]) => ({ id: p.slice(prefix.length), path: p, data: encode(d) })));
    }
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({
        root: '',
        settings: {
          commands: [
            'ACTIVITY_SAVE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE', 'ATTENDANCE_FINALIZE',
            'THEME_SUBMIT', 'THEME_VALIDATE', 'THEME_REGULARIZE', 'THEME_REGULARIZE_ADMIN',
            'THEME_EXTRAORDINARY_AUTHORIZE', 'THEME_EXTRAORDINARY_REVOKE', 'THEME_WITHDRAW', 'THEME_MATERIALITY_DECIDE',
            'MATERIAL_REVIEW', 'MATERIAL_EXCEPTION', 'PHOTO_SUBMIT', 'PHOTO_REVIEW', 'REALIZATION_RECOGNIZE'
          ],
          policyIds
        }
      });
    }
    return JSON.stringify(null);
  });

  const readFor = (uid, fnName, ...args) => JSON.parse(domain.run((arg) => {
    const settings = {
      commands: [
        'ACTIVITY_SAVE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE', 'ATTENDANCE_FINALIZE',
        'THEME_SUBMIT', 'THEME_VALIDATE', 'THEME_REGULARIZE', 'THEME_REGULARIZE_ADMIN',
        'THEME_EXTRAORDINARY_AUTHORIZE', 'THEME_EXTRAORDINARY_REVOKE', 'THEME_WITHDRAW', 'THEME_MATERIALITY_DECIDE',
        'MATERIAL_REVIEW', 'MATERIAL_EXCEPTION', 'PHOTO_SUBMIT', 'PHOTO_REVIEW', 'REALIZATION_RECOGNIZE'
      ],
      policyIds: arg.policyIds
    };
    const ports = f4ActivitiesFunctionalPorts_({
      config: f4ExecutionConfig_(),
      identity: { uid: arg.uid, expiresAt: arg.now + 120000 },
      settings,
      clock: () => arg.now
    });
    if (arg.fnName === 'activityDetail') {
      return f4ActivitiesActivityCompat_({ config: f4ExecutionConfig_(), ports, clock: () => arg.now }).read('/admin/atividades/detalhe', arg.args[0]);
    }
    return f4ActivitiesPresentationCompat_({ config: f4ExecutionConfig_(), ports, clock: () => arg.now }).read(arg.args[0], arg.args[1] || {});
  }, { uid, fnName, args, now, policyIds }));

  return { domain, readFor };
}

function buildConsistencyDocs() {
  const f = seed();
  const now = f.now;
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const baseAct = clone(docs['canonicalActivities/ACT-TEST-001'] || Object.values(docs).find((d) => d?.id && d.civilDate && d.typeSnapshot));

  const basePol = clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']);
  delete docs['coreDevAdmins/CF_ADMIN'];
  docs['activityAttendanceRegistry/current'] = { epoch: 1 };
  docs['portalReaderResourceFences/activities'] = { revision: 1 };
  docs['portalReaderControl/current'] = {
    schemaVersion: 'portal-reader-control-v1',
    enabled: true, operationalWrites: true, generation: 1,
    startsAt: Timestamp.fromMillis(now - 1000),
    expiresAt: Timestamp.fromMillis(now + 3600000)
  };
  docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'] = {
    ...clone(basePol),
    id: 'CF_DEV_ACT_POLICY',
    issuedAt: Timestamp.fromMillis(now - 10000), expiresAt: Timestamp.fromMillis(now + 3600000),
    capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE'],
    fieldMasks: { ACTIVITY_BOARD_READ: [], ACTIVITY_MANAGE: [], ACTIVITY_REALIZATION_MANAGE: [] },
    targets: { ...clone(basePol.targets), ownPerson: false, allowedTargetScopes: ['ACTIVITIES'], allowedPersons: ['PES-000001'], allowedResources: [] }
  };
  docs['memberAuthzPolicies/POL_PRES_BOARD'] = {
    ...clone(basePol),
    id: 'POL_PRES_BOARD',
    issuedAt: Timestamp.fromMillis(now - 10000), expiresAt: Timestamp.fromMillis(now + 3600000),
    capabilities: ['PRESENTATION_BOARD_READ', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_MATERIAL_REVIEW', 'PRESENTATION_REALIZATION_RECOGNIZE'],
    fieldMasks: { PRESENTATION_BOARD_READ: [], PRESENTATION_THEME_REVIEW: [], PRESENTATION_MATERIAL_REVIEW: [], PRESENTATION_REALIZATION_RECOGNIZE: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['PRESENTATIONS_PLAN', 'PRESC_CYC_OPT', 'PRESC_CYC_REQ'], allowedBoards: ['DIR-001'], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: [], resourceScope: { kind: 'PRESENTATIONS', cycleAccess: 'ALL' } }
  };
  docs['memberAuthzPolicies/POL_SELF_PRES'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'POL_SELF_PRES', revision: 1, active: true,
    origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL',
    issuedAt: Timestamp.fromMillis(now - 10000), expiresAt: Timestamp.fromMillis(now + 3600000),
    proofKind: 'SELF', actorSelector: { kind: 'SELF' },
    capabilities: ['ACTIVITY_AGENDA_READ_SELF', 'PRESENTATION_SELF_READ', 'PRESENTATION_MATERIAL_READ_SELF'],
    fieldMasks: { ACTIVITY_AGENDA_READ_SELF: [], PRESENTATION_SELF_READ: [], PRESENTATION_MATERIAL_READ_SELF: [] },
    targets: { ownPerson: true, allowedTargetScopes: ['SELF'], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], resourceScope: { kind: 'OWN_PRESENTATIONS' } }
  };

  docs['presentationPolicyReferences/POL_AX_01'] = { id: 'POL_AX_01', revision: 1, approved: true, active: true, usage: 'THEMATIC_AXIS', label: 'Eixo Sanidade' };
  docs['presentationPolicyReferences/POL_MAT_UP_OPT'] = { id: 'POL_MAT_UP_OPT', revision: 1, approved: true, active: true, usage: 'UPLOAD_POLICY', workspace: { enabled: true }, mimeTypes: ['application/pdf'], maximumBytes: 10485760, photoPolicyRef: ref('policy', 'POL_PHOTO_OPT') };
  docs['presentationPolicyReferences/POL_MAT_UP_REQ'] = { id: 'POL_MAT_UP_REQ', revision: 1, approved: true, active: true, usage: 'UPLOAD_POLICY', workspace: { enabled: true }, mimeTypes: ['application/pdf'], maximumBytes: 10485760, photoPolicyRef: ref('policy', 'POL_PHOTO_REQ') };
  docs['presentationPolicyReferences/POL_PHOTO_OPT'] = { id: 'POL_PHOTO_OPT', revision: 1, approved: true, active: true, usage: 'PRESENTATION_PHOTO', cycleRef: ref('cycle', 'CYC_OPT'), required: false, allowMemberUpload: true, allowBoardUpload: true, allowBoardReview: true, workspace: { enabled: true, mimeTypes: ['image/jpeg'], maximumBytes: 5242880 } };
  docs['presentationPolicyReferences/POL_PHOTO_REQ'] = { id: 'POL_PHOTO_REQ', revision: 1, approved: true, active: true, usage: 'PRESENTATION_PHOTO', cycleRef: ref('cycle', 'CYC_REQ'), required: true, allowMemberUpload: true, allowBoardUpload: true, allowBoardReview: true, workspace: { enabled: true, mimeTypes: ['image/jpeg'], maximumBytes: 5242880 } };
  docs['presentationPolicyReferences/POL_ORD_MAT_OPT'] = { id: 'POL_ORD_MAT_OPT', revision: 1, approved: true, active: true, uploadPolicyRef: ref('policy', 'POL_MAT_UP_OPT') };
  docs['presentationPolicyReferences/POL_ORD_MAT_REQ'] = { id: 'POL_ORD_MAT_REQ', revision: 1, approved: true, active: true, uploadPolicyRef: ref('policy', 'POL_MAT_UP_REQ') };

  for (const [cid, ordRef] of [['CYC_OPT', 'POL_ORD_MAT_OPT'], ['CYC_REQ', 'POL_ORD_MAT_REQ']]) {
    docs['presentationCycles/' + cid] = { id: cid, revision: 1, status: 'OPEN', recordMode: 'NEW_V2', cycleLabel: 'Ciclo ' + cid, currentConfigRef: ref('config', 'CFG_' + cid, cid), civilStart: '2026-01-01', civilEnd: '2026-12-31' };
    docs[`presentationCycles/${cid}/configRevisions/CFG_${cid}`] = {
      id: 'CFG_' + cid, revision: 1, approved: true,
      parameters: { principalAxisRequired: true, secondaryAxisEnabled: false, axisRefs: [ref('policy', 'POL_AX_01')], ordinaryMaterialRequirementRef: ref('policy', ordRef) }
    };
  }

  // Build 4 canonical activities+units covering scenarios 1-5 + 1 historical partial scenario (scenario 6)
  const makeUnitCase = ({ suffix, cycleId, themeState, materialMode, docTheme, photoState }) => {
    const actId = 'ACT_CONS_' + suffix, sessId = 'SES_CONS_' + suffix, unitId = 'UNIT_CONS_' + suffix, asgId = 'ASG_CONS_' + suffix, prId = 'APR_CONS_' + suffix, thId = 'THM_CONS_' + suffix, reqId = 'REQ_CONS_' + suffix, subId = 'SUB_CONS_' + suffix, regId = 'REG_CONS_' + suffix;
    docs['canonicalActivities/' + actId] = {
      ...clone(baseAct),
      id: actId, revision: 1, recordMode: 'NEW_V2', cycleId, cycleRef: ref('cycle', cycleId),
      status: 'OCCURRED', realizationRef: ref('activityRealization', 'RZ_' + suffix),
      presentationSessionRef: ref('session', sessId),
      civilDate: '2026-08-10',
      details: { descricaoPublica: 'Desc publico', descricaoInterna: 'PRIVATE_CONS_SENTINEL', formato: 'PRESENCIAL', responsavelInterno: 'Coord', responsavelEmail: 'coord@ufmt.br', publicoAlvo: 'Membros', observacoes: '' },
      publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS'
    };
    docs['activityRealizations/RZ_' + suffix] = { id: 'RZ_' + suffix, activityRef: ref('activity', actId), recognized: true, occurred: true, recognizedAt: Timestamp.fromMillis(now - 5000), occurrenceTemporalObject: { precision: 'DAY', civilDate: '2026-08-10' } };
    docs['presentationSessions/' + sessId] = { id: sessId, revision: 1, cycleRef: ref('cycle', cycleId), activityRef: ref('activity', actId), civilDate: '2026-08-10', slots: [{ unitRef: ref('unit', unitId), assignmentRef: ref('assignment', asgId) }] };
    docs['calendarAssignments/' + asgId] = { id: asgId, revision: 1, cycleRef: ref('cycle', cycleId), sessionRef: ref('session', sessId), personRef: ref('person', 'PES-000001'), status: 'CONFIRMED' };
    docs['presentationUnitHeads/' + unitId] = {
      id: unitId, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      personRef: ref('person', 'PES-000001'), assignmentRef: ref('assignment', asgId),
      thematicRequestRef: ref('thematic', thId), presentationRef: ref('presentation', prId),
      ...(docTheme ? { documentaryTheme: docTheme } : {})
    };
    docs['presentationThematicRequests/' + thId] = {
      id: thId, revision: 1, cycleRef: ref('cycle', cycleId), unitRef: ref('unit', unitId), personRef: ref('person', 'PES-000001'),
      workflowState: themeState,
      principalAxisRef: ref('policy', 'POL_AX_01'),
      candidate: { titleOrObject: 'Titulo Cenario ' + suffix, summary: 'Resumo Cenario ' + suffix, principalAxisRef: ref('policy', 'POL_AX_01'), materiality: 'EDITORIAL' }
    };
    docs['presentationMaterialRequirements/' + reqId] = {
      id: reqId, revision: 1, cycleRef: ref('cycle', cycleId), presentationRef: ref('presentation', prId),
      uploadPolicyRef: ref('policy', cycleId === 'CYC_REQ' ? 'POL_MAT_UP_REQ' : 'POL_MAT_UP_OPT'),
      items: [{ itemId: 'SLIDES', required: true }],
      ...(materialMode === 'RECEIVED' ? { currentSubmissionRef: ref('submission', subId) } : {}),
      ...(materialMode === 'REGULARIZED' ? { currentRegularizationRef: ref('regularization', regId), currentSubmissionRef: ref('submission', subId) } : {})
    };
    if (materialMode === 'RECEIVED' || materialMode === 'REGULARIZED') {
      docs['presentationMaterialSubmissions/' + subId] = { id: subId, requirementRef: ref('requirement', reqId), artifactRefs: [ref('artifact', 'ART_' + suffix)] };
    }
    if (materialMode === 'REGULARIZED') {
      docs['presentationMaterialRegularizations/' + regId] = { id: regId, requirementRef: ref('requirement', reqId), basisKind: 'REGULARIZATION' };
    }
    docs['canonicalPresentations/' + prId] = {
      id: prId, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
      personRef: ref('person', 'PES-000001'), sessionRef: ref('session', sessId),
      assignmentRef: ref('assignment', asgId), unitRef: ref('unit', unitId),
      realizationRef: ref('realization', 'PRZ_' + suffix),
      materialRequirementRef: ref('requirement', reqId),
      title: 'Titulo Cenario ' + suffix,
      ...(photoState ? { photo: { state: photoState, revision: 1, link: 'https://drive.google.com/file/d/SYN_PHOTO/view', reason: 'Foto registrada' } } : {})
    };
    docs['presentationRealizations/PRZ_' + suffix] = { id: 'PRZ_' + suffix, presentationRef: ref('presentation', prId), recognized: true, occurred: true };
  };

  // Scenario 1: Material initially received (theme ANALYSIS, material RECEIVED, optional photo)
  makeUnitCase({ suffix: '1_MAT_REC', cycleId: 'CYC_OPT', themeState: 'ANALYSIS', materialMode: 'RECEIVED', photoState: null });
  // Scenario 2: Subsequent admin regularization (material REGULARIZED, documentaryTheme present, theme NOT APPROVED)
  makeUnitCase({ suffix: '2_REG_ADMIN', cycleId: 'CYC_OPT', themeState: 'ANALYSIS', materialMode: 'REGULARIZED', docTheme: { titleOrObject: 'Titulo Regularizado', summary: 'Resumo Regularizado', principalAxisRef: ref('policy', 'POL_AX_01') }, photoState: null });
  // Scenario 4: Thematic approval existing (theme APPROVED) vs unapproved in Scenario 1/2
  makeUnitCase({ suffix: '4_THEME_APP', cycleId: 'CYC_OPT', themeState: 'APPROVED', materialMode: 'RECEIVED', photoState: null });
  // Scenario 5: Mandatory photo required cycle (CYC_REQ) with pending photo vs approved photo
  makeUnitCase({ suffix: '5_PHOTO_REQ_PEND', cycleId: 'CYC_REQ', themeState: 'APPROVED', materialMode: 'REGULARIZED', photoState: null });
  makeUnitCase({ suffix: '5_PHOTO_REQ_APP', cycleId: 'CYC_REQ', themeState: 'APPROVED', materialMode: 'REGULARIZED', photoState: 'APPROVED' });

  // Scenario 3 & 6: Historical Partial with Documentary Material Conference (WITHOUT thematic approval) + preserved historical artifact & events
  docs['canonicalActivities/ACT_HIST_CONS'] = {
    ...clone(baseAct),
    id: 'ACT_HIST_CONS', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
    cycleId: 'CYC_OPT', cycleRef: ref('cycle', 'CYC_OPT'),
    status: 'OCCURRED', realizationRef: ref('activityRealization', 'RZ_HIST_CONS'),
    presentationSessionRef: null,
    historicalPresentationRefs: [ref('presentation', 'APR_HIST_CONS')],
    provenanceHead: ref('evidence', 'EV_HIST_ACT'),
    legacyStatus: 'REALIZADA', publicationStatus: 'PUBLICADO', publishedVisibility: 'MEMBERS'
  };
  docs['activityRealizations/RZ_HIST_CONS'] = { id: 'RZ_HIST_CONS', activityRef: ref('activity', 'ACT_HIST_CONS'), recognized: true, occurred: true, recognizedAt: Timestamp.fromMillis(now - 50000), occurrenceTemporalObject: { precision: 'DAY', civilDate: '2025-11-10' } };
  docs['migrationEvidence/EV_HIST_ACT'] = { schemaVersion: 'act-migration-assertion-v1', literal: { ID_ATIVIDADE: 'ACT_HIST_CONS', TITULO: 'Atividade Historica Consistencia' } };
  docs['migrationEvidence/EV_HIST_PR'] = { schemaVersion: 'act-migration-assertion-v1', literal: { ID_APRESENTACAO: 'APR_HIST_CONS', TITULO_APRESENTACAO: 'Tema Historico Documental', EIXO_TEMATICO_PRINCIPAL: 'POL_AX_01', STATUS_TITULO_EIXO: 'PENDENTE', STATUS_ENVIO_MATERIAL: 'RECEBIDO' } };
  docs['migrationEvidence/EV_HIST_ART'] = { schemaVersion: 'act-migration-assertion-v1', literal: { TIPO_ARQUIVO_ATIVIDADE: 'SLIDE_APRESENTACAO' } };
  docs['canonicalPresentations/APR_HIST_CONS'] = {
    id: 'APR_HIST_CONS', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-000001') },
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ACT_HIST_CONS') },
    provenanceHead: ref('evidence', 'EV_HIST_PR'),
    documentaryMaterialConference: { state: 'CONFERRED', conferredBy: ref('person', 'PES-000001'), conferredAt: Timestamp.fromMillis(now - 2000), notes: 'Conferido administrativamente' }
  };
  docs['presentationArtifacts/ART_HIST_CONS'] = {
    id: 'ART_HIST_CONS', recordMode: 'HISTORICAL_PARTIAL',
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ACT_HIST_CONS') },
    presentationRef: { resolution: 'RESOLVED', ref: ref('presentation', 'APR_HIST_CONS') },
    provenanceHead: ref('evidence', 'EV_HIST_ART'),
    link: 'https://drive.google.com/file/d/SYN_HIST_SLIDE/view'
  };

  return { docs, now };
}

test('§10 consistency: canonical presentations stay 100% consistent across Atividades (admin) and Minhas Apresentacoes (self); historical gap accurately isolated', () => {
  const { docs, now } = buildConsistencyDocs();
  const snapshotBefore = JSON.stringify(docs);
  const { readFor } = makeDomainHarness(docs, now);

  const selfView = readFor('CF_ADMIN', 'presentation', '/v2/minhas-apresentacoes', {});
  a.equal(selfView.ok, true);
  const byUnit = Object.fromEntries(selfView.data.apresentacoes.map((r) => [r.idApresentacao, r]));

  const cases = [
    ['1_MAT_REC', 'RECEBIDO', 'ENVIADO', false, 'OPCIONAL'],
    ['2_REG_ADMIN', 'APROVADO', 'ENVIADO', false, 'OPCIONAL'],
    ['4_THEME_APP', 'RECEBIDO', 'APROVADO', false, 'OPCIONAL'],
    ['5_PHOTO_REQ_PEND', 'APROVADO', 'APROVADO', true, 'PENDENTE'],
    ['5_PHOTO_REQ_APP', 'APROVADO', 'APROVADO', true, 'APROVADO']
  ];

  for (const [suffix, expMat, expTema, expPhotoReq, expPhotoStatus] of cases) {
    const adminDetail = readFor('CF_ADMIN', 'activityDetail', { idAtividade: 'ACT_CONS_' + suffix });
    a.equal(adminDetail.ok, true);
    const adminRow = adminDetail.data.apresentacoes[0];
    const selfRow = byUnit['APU_UNIT_CONS_' + suffix];
    a.ok(adminRow, 'Admin detail must include presentation for ' + suffix);
    a.ok(selfRow, 'Minhas apresentacoes must include presentation for ' + suffix);

    a.equal(adminRow.statusMaterial, expMat, `Admin statusMaterial mismatch for ${suffix}`);
    a.equal(selfRow.statusMaterial, expMat, `Self statusMaterial mismatch for ${suffix}`);
    a.equal(adminRow.statusTituloEixo, expTema, `Admin statusTituloEixo mismatch for ${suffix}`);
    a.equal(selfRow.statusTituloEixo, expTema, `Self statusTituloEixo mismatch for ${suffix}`);
    a.equal(Boolean(adminRow.fotoReuniaoObrigatoria), expPhotoReq, `Admin photo required mismatch for ${suffix}`);
    a.equal(Boolean(selfRow.fotoReuniaoObrigatoria), expPhotoReq, `Self photo required mismatch for ${suffix}`);
    a.equal(adminRow.statusFotoReuniao, expPhotoStatus, `Admin photo status mismatch for ${suffix}`);
    a.equal(selfRow.statusFotoReuniao, expPhotoStatus, `Self photo status mismatch for ${suffix}`);

    // Private board notes must not leak into SELF view
    a.equal(selfRow.observacaoInterna, undefined);
    a.equal(selfRow.observacaoInternaMaterial, undefined);
  }

  // Scenarios 3 & 6: Historical Partial with Documentary Material Conference (WITHOUT thematic approval) + documentaryTheme + photo conference
  const histAdmin = readFor('CF_ADMIN', 'activityDetail', { idAtividade: 'ACT_HIST_CONS' });
  const histAdminRow = histAdmin.data.apresentacoes[0];
  const histSelfRow = byUnit['APR_HIST_CONS'];
  a.ok(histAdminRow && histSelfRow);
  // Documentary conference must NOT fabricate thematic approval!
  a.equal(histAdminRow.statusTituloEixo, 'PENDENTE');
  a.equal(histSelfRow.statusTituloEixo, 'PENDENTE');
  // Documentary conference on material is consistently reflected in BOTH Atividades (admin) and Minhas Apresentacoes (self)
  a.equal(histAdminRow.statusMaterial, 'CONFERIDO');
  a.equal(histSelfRow.statusMaterial, 'CONFERIDO');
  // Pre-existing boundary preserved: admin sees file link from presentationArtifacts, SELF passes files=[] per historical contract
  a.equal(histAdminRow.linkMaterial, 'https://drive.google.com/file/d/SYN_HIST_SLIDE/view');
  a.equal(histSelfRow.linkMaterial, '');

  // Additional consistency check: historical realized activity with documentaryTheme + documentaryMaterial + documentaryPhotoConference
  // matches across Gestao de Apresentacoes (/v2/apresentacoes/pendencias), Gestao de Atividades, and Minhas Apresentacoes.
  const docsWithHistRealized = clone(docs);
  docsWithHistRealized['canonicalActivities/ACT_HIST_REG'] = {
    ...clone(docs['canonicalActivities/ACT_CONS_1_MAT_REC']),
    id: 'ACT_HIST_REG', revision: 1, recordMode: 'NEW_V2',
    cycleId: 'CYC_OPT', cycleRef: ref('cycle', 'CYC_OPT'),
    status: 'OCCURRED', realizationRef: ref('activityRealization', 'RZ_HIST_REG'),
    presentationSessionRef: null,
    historicalPresentationRefs: [ref('presentation', 'APR_HIST_REG')],
    provenanceHead: ref('evidence', 'EV_HIST_ACT_REG'),
    promotion: { schemaVersion: 'activity-operational-promotion-v1', fromMode: 'HISTORICAL_PARTIAL', sourceRef: ref('evidence', 'EV_HIST_ACT_REG') },
    civilDate: '2026-08-11'
  };
  docsWithHistRealized['activityRealizations/RZ_HIST_REG'] = { id: 'RZ_HIST_REG', activityRef: ref('activity', 'ACT_HIST_REG'), recognized: true, occurred: true, recognizedAt: Timestamp.fromMillis(now - 50000), occurrenceTemporalObject: { precision: 'DAY', civilDate: '2026-08-11' } };
  docsWithHistRealized['migrationEvidence/EV_HIST_ACT_REG'] = { schemaVersion: 'act-migration-assertion-v1', literal: { ID_ATIVIDADE: 'ACT_HIST_REG', TITULO: 'Atividade Historica Regularizada' } };
  docsWithHistRealized['migrationEvidence/EV_HIST_PR_REG'] = { schemaVersion: 'act-migration-assertion-v1', literal: { ID_APRESENTACAO: 'APR_HIST_REG', TITULO_APRESENTACAO: '', STATUS_TITULO_EIXO: 'NAO_RECONSTRUIDO', STATUS_ENVIO_MATERIAL: 'NAO_RECONSTRUIDO' } };
  docsWithHistRealized['canonicalPresentations/APR_HIST_REG'] = {
    id: 'APR_HIST_REG', revision: 2, recordMode: 'HISTORICAL_PARTIAL',
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-000001') },
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ACT_HIST_REG') },
    provenanceHead: ref('evidence', 'EV_HIST_PR_REG'),
    documentaryTheme: { titleOrObject: 'Titulo Documental Posterior', summary: 'Resumo documental', principalAxisRef: ref('policy', 'POL_AX_01') },
    documentaryMaterial: { revision: 1, artifactRef: ref('artifact', 'ART_HIST_DOC_MAT') },
    photo: { state: 'SUBMITTED', revision: 1, artifactRef: ref('artifact', 'ART_HIST_DOC_PHOTO') },
    documentaryPhotoConference: { state: 'CONFERRED', conferredBy: ref('person', 'PES-000001'), conferredAt: Timestamp.fromMillis(now - 1000), notes: 'Foto conferida' }
  };
  docsWithHistRealized['presentationArtifacts/ART_HIST_DOC_MAT'] = {
    id: 'ART_HIST_DOC_MAT', targetKind: 'FILE', accessClass: 'PRIVATE', presentationRef: ref('presentation', 'APR_HIST_REG'),
    sha256: 'a'.repeat(64), md5: 'b'.repeat(32), size: 123, mime: 'application/pdf', objectId: 'obj/mat'
  };
  docsWithHistRealized['presentationArtifacts/ART_HIST_DOC_PHOTO'] = {
    id: 'ART_HIST_DOC_PHOTO', targetKind: 'FILE', accessClass: 'PRIVATE', presentationRef: ref('presentation', 'APR_HIST_REG'),
    sha256: 'c'.repeat(64), md5: 'd'.repeat(32), size: 456, mime: 'image/jpeg', objectId: 'obj/photo'
  };
  const h2Snapshot = JSON.stringify(docsWithHistRealized);
  const h2 = makeDomainHarness(docsWithHistRealized, now);
  const boardHist = h2.readFor('CF_ADMIN', 'presentation', '/v2/apresentacoes/pendencias', { cycleId: 'CYC_OPT', incluirSemPendencias: true });
  const actHist = h2.readFor('CF_ADMIN', 'activityDetail', { idAtividade: 'ACT_HIST_REG' });
  const selfHist = h2.readFor('CF_ADMIN', 'presentation', '/v2/minhas-apresentacoes', {});
  const rowBoard = boardHist.data.pendencias.find((r) => r.idApresentacao === 'APR_HIST_REG');
  const rowAct = actHist.data.apresentacoes.find((r) => r.idApresentacao === 'APR_HIST_REG');
  const rowSelf = selfHist.data.apresentacoes.find((r) => r.idApresentacao === 'APR_HIST_REG');
  a.ok(rowBoard && rowAct && rowSelf);
  for (const r of [rowBoard, rowAct, rowSelf]) {
    a.equal(r.tituloApresentacao, 'Titulo Documental Posterior');
    a.equal(r.eixoTematicoPrincipal, 'POL_AX_01');
    a.equal(r.eixoTematicoPrincipalRotulo, 'Eixo Sanidade');
    a.equal(r.statusTituloEixo, 'REGISTRO_DOCUMENTAL');
    a.equal(r.statusMaterial, 'RECEBIDO');
    a.equal(r.statusFotoReuniao, 'CONFERIDO');
  }
  a.equal(rowAct.acoesMembro.podeAbrirMaterial, true);
  a.equal(rowAct.acoesMembro.podeAbrirFotoReuniao, true);
  a.equal(rowSelf.canonicalMaterialFile, false);
  a.equal(JSON.stringify(docsWithHistRealized), h2Snapshot);

  // Also test NEW_V2 + HISTORICAL_PARTIAL activity with secondary-axis-only documentaryTheme
  const docsSecondaryAxis = clone(docsWithHistRealized);
  docsSecondaryAxis['canonicalPresentations/APR_HIST_REG'].documentaryTheme = {
    principalAxisRef: { kind: 'NONE', id: null },
    secondaryAxisRef: ref('policy', 'POL_AX_01')
  };
  const hSec = makeDomainHarness(docsSecondaryAxis, now);
  const bSec = hSec.readFor('CF_ADMIN', 'presentation', '/v2/apresentacoes/pendencias', { cycleId: 'CYC_OPT', incluirSemPendencias: true }).data.pendencias.find((r) => r.idApresentacao === 'APR_HIST_REG');
  const aSec = hSec.readFor('CF_ADMIN', 'activityDetail', { idAtividade: 'ACT_HIST_REG' }).data.apresentacoes.find((r) => r.idApresentacao === 'APR_HIST_REG');
  const sSec = hSec.readFor('CF_ADMIN', 'presentation', '/v2/minhas-apresentacoes', {}).data.apresentacoes.find((r) => r.idApresentacao === 'APR_HIST_REG');
  a.equal(bSec.statusTituloEixo, 'REGISTRO_DOCUMENTAL');
  a.equal(aSec.statusTituloEixo, 'REGISTRO_DOCUMENTAL');
  a.equal(sSec.statusTituloEixo, 'REGISTRO_DOCUMENTAL');

  const docsHistPartialBothFiles = clone(docsSecondaryAxis);
  docsHistPartialBothFiles['canonicalActivities/ACT_HIST_REG'].recordMode = 'HISTORICAL_PARTIAL';
  const h3 = makeDomainHarness(docsHistPartialBothFiles, now);
  const a3 = h3.readFor('CF_ADMIN', 'activityDetail', { idAtividade: 'ACT_HIST_REG' }).data.apresentacoes.find((r) => r.idApresentacao === 'APR_HIST_REG');
  const s3 = h3.readFor('CF_ADMIN', 'presentation', '/v2/minhas-apresentacoes', {}).data.apresentacoes.find((r) => r.idApresentacao === 'APR_HIST_REG');
  a.equal(a3.statusTituloEixo, 'REGISTRO_DOCUMENTAL');
  a.equal(s3.statusTituloEixo, 'REGISTRO_DOCUMENTAL');
  a.equal(a3.acoesMembro.podeAbrirMaterial, true);
  a.equal(a3.acoesMembro.podeAbrirFotoReuniao, true);

  // Read operations never mutate historical evidence or canonical state
  a.equal(JSON.stringify(docs), snapshotBefore);
});

test('§14 security & concurrency: revocation mid-recovery, stale generation/fence rejection, monotonic viewEpoch, and private-field isolation', async () => {
  const prevEnv = { ...process.env };
  Object.assign(process.env, {
    GEAPA_RUNTIME: 'EMULATOR', GCLOUD_PROJECT: 'demo-geapa-functions-local',
    FUNCTIONS_EMULATOR: 'true', FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187', FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197',
    GEAPA_PROJECTION_RECOVERY_ENABLED: 'true'
  });
  for (const m of ['../src/environment.cjs', '../src/projection-recovery.cjs']) delete require.cache[require.resolve(m)];
  const emuEnv = require('../src/environment.cjs');
  const { recoverProjection } = require('../src/projection-recovery.cjs');
  const { docs, now } = buildConsistencyDocs();
  delete docs['coreDevAdmins/CF_ADMIN'];
  const rootPrefix = emuEnv.ROOT ? emuEnv.ROOT + '/' : '';
  const strip = (p) => (typeof p === 'string' && rootPrefix && p.startsWith(rootPrefix) ? p.slice(rootPrefix.length) : (p || ''));
  const full = (rel) => rootPrefix + strip(rel);
  const upd = Timestamp.fromMillis(now);

  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1', projectId: emuEnv.PROJECT, namespace: emuEnv.ROOT,
    enabled: true, revision: 1, startsAt: now - 1000, expiresAt: now + 3600000,
    policyIds: ['CF_DEV_ACT_POLICY', 'POL_SELF_PRES'], readModelCommands: [], browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  let revoked = false;
  const mkSnap = (p) => { const rel = strip(p); return { exists: !!docs[rel], id: rel.split('/').pop(), ref: { path: full(rel) }, updateTime: upd, data: () => (docs[rel] ? clone(docs[rel]) : undefined) }; };
  const db = {
    projectId: emuEnv.DEMO,
    doc: (p) => ({ path: full(p), get: async () => mkSnap(p), set: (v) => { docs[strip(p)] = clone(v); } }),
    getAll: async (...refs) => refs.map((r) => mkSnap(r.path)),
    collection: (col) => {
      const filters = []; let lim = 20;
      const q = {
        where: (field, op, val) => { filters.push({ field, op, val }); return q; },
        orderBy: () => q, limit: (n) => { lim = n; return q; }, startAfter: () => q,
        get: async () => {
          const c = strip(col);
          const rows = Object.entries(docs).filter(([p, v]) => p.split('/').length === 2 && p.startsWith(c + '/') && filters.every((fl) => fl.op === '==' && util.isDeepStrictEqual(fl.field.split('.').reduce((ac, k) => (ac == null ? undefined : ac[k]), v), fl.val))).slice(0, lim);
          return { size: rows.length, empty: rows.length === 0, docs: rows.map(([p]) => mkSnap(p)) };
        }
      };
      return q;
    },
    runTransaction: async (fn) => fn({ get: async (r) => (r?.get && !r.path ? r.get() : mkSnap(r.path)), getAll: async (...refs) => refs.map((r) => mkSnap(r.path)), set: (r, v) => { docs[strip(r.path)] = clone(v); } })
  };
  const svc = {
    auth: { verifyIdToken: async () => { if (revoked) throw Object.assign(Error('revoked'), { code: 'auth/id-token-revoked' }); return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: emuEnv.DEMO, iss: 'https://securetoken.google.com/' + emuEnv.DEMO, exp: Math.floor(now / 1000) + 3600, iat: Math.floor(now / 1000) - 60, auth_time: Math.floor(now / 1000) - 60 }; } },
    token: 'tok', appCheck: { verifyToken: async () => ({ appId: 'SYN_APP' }) }, appCheckToken: 'ac', origin: 'https://geapa-convergencia-dev.web.app'
  };

  try {
    // 1a. Token revocation throws AUTH_BINDING_INVALID before claiming/writing
    revoked = true;
    await a.rejects(
      recoverProjection({ db, ...svc, body: { action: 'projectionRecover', request: { viewId: 'activities' } } }),
      /AUTH_BINDING_INVALID/
    );
    a.equal(docs['portalReaderViews/CF_ADMIN/items/activities'], undefined);
    revoked = false;

    // 1b. Policy revocation mid-recovery (afterClaim) aborts without writing view
    await a.rejects(
      recoverProjection({
        db,
        ...svc,
        body: { action: 'projectionRecover', request: { viewId: 'activities' } },
        hooks: {
          afterClaim: () => {
            for (const k of Object.keys(docs)) if (k.startsWith('memberAuthzPolicies/')) docs[k].active = false;
          }
        }
      }),
      /AUTHORIZATION_DENIED|ACCESS_REVOKED/
    );
    a.equal(docs['portalReaderViews/CF_ADMIN/items/activities'], undefined);
    for (const k of Object.keys(docs)) if (k.startsWith('memberAuthzPolicies/')) docs[k].active = true;

    // 2. Generation/fence tracking & private sentinel non-exposure
    revoked = false;
    delete docs[Object.keys(docs).find((k) => k.startsWith('projectionRecoveryLeases/'))];
    const r1 = await recoverProjection({ db, ...svc, body: { action: 'projectionRecover', request: { viewId: 'activities' } } });
    a.equal(r1.state, 'CURRENT');
    const v1 = docs['portalReaderViews/CF_ADMIN/items/activities'];
    a.equal(v1.basis.generation, 1);
    a.equal(v1.basis.dataFence.revision, 1);
    a.ok(!JSON.stringify(v1.data.bundle).includes('PRIVATE_CONS_SENTINEL'));

    // 3. Generation bump + fence increment invalidate old view until recovered cleanly
    docs['portalReaderControl/current'].generation = 2;
    docs['portalReaderResourceFences/activities'].revision = 2;
    const statusAfterBump = await recoverProjection({ db, ...svc, body: { action: 'projectionStatus', request: { viewId: 'activities' } } });
    a.equal(statusAfterBump.state, 'STALE');
    const r2 = await recoverProjection({ db, ...svc, body: { action: 'projectionRecover', request: { viewId: 'activities' } } });
    a.equal(r2.state, 'CURRENT');
    const v2 = docs['portalReaderViews/CF_ADMIN/items/activities'];
    a.equal(v2.basis.generation, 2);
    a.equal(v2.basis.dataFence.revision, 2);
    a.equal(docs[Object.keys(docs).find((k) => k.startsWith('projectionRecoveryLeases/'))].state, 'CURRENT');
  } finally {
    process.env = prevEnv;
    for (const m of ['../src/environment.cjs', '../src/projection-recovery.cjs']) delete require.cache[require.resolve(m)];
  }
});
