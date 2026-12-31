'use strict';
// Transactional emulator suite: director replacement in 2nd semester legacy v1,
// protected role refusal, revision conflict, preserved voluntary exit, and
// May 2027 transition v1 -> v3 anchor -> v4 exercise continuity & cutoff checks.
Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: process.env.FIRESTORE_EMULATOR_HOST || '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: process.env.FIREBASE_AUTH_EMULATOR_HOST || '127.0.0.1:9197'
});

const { test } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const vm = require('node:vm');
const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { editGovernance } = require('../src/institutional-governance.cjs');
const { PROJECT, DEMO, EXECUTOR, ROOT } = require('../src/environment.cjs');
const { fixture } = require('./institutional-fixture.cjs');

const ENABLED = process.env.GEAPA_INSTITUTIONAL_EMULATOR_TEST === '1';

test('Option A emulator: 2nd-semester v1 director replacement, protected roles, revision conflict & May 2027 continuity', { skip: !ENABLED, timeout: 180000 }, async (t) => {
  const instant = Date.parse('2026-12-30T12:00:00-04:00');
  t.mock.timers.enable({ apis: ['Date'], now: instant });
  const createContext = vm.createContext;
  t.mock.method(vm, 'createContext', function (sandbox, ...options) {
    const context = createContext(sandbox, ...options);
    if (sandbox && Object.hasOwn(sandbox, '__profileJson')) {
      vm.runInContext('Date.now = () => ' + Date.now(), context);
    }
    return context;
  });

  const db = new Firestore({ projectId: DEMO, databaseId: 'test-optA-' + crypto.randomUUID().slice(0, 8) });
  const ref = (p) => db.doc((ROOT ? ROOT + '/' : '') + p);
  const now = Date.now();
  const auth = {
    verifyIdToken: async (uid, check) => {
      a.equal(check, true);
      return { uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, exp: Math.floor(Date.now() / 1000) + 3600, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000) };
    }
  };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const callGov = (uid, phase, request) => editGovernance({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic',
    origin: 'https://geapa-convergencia-dev.web.app',
    body: { action: 'institutionalGovernance' + phase, request }
  });
  const prepare = async (uid, input) => (await callGov(uid, 'Preview', { operationId: crypto.randomBytes(16).toString('hex'), input })).result.request;
  const exec = (uid, input) => prepare(uid, input).then((req) => callGov(uid, 'Execute', req));
  const readGovState = async () => (await ref('institutionalGovernanceDrafts/current').get()).data() || { revision: 0, records: [] };

  const h = fixture('PRESIDENTE');
  h.now = now;
  const d = h.docs;
  const hash = (x) => JSON.parse(h.domain.run('(x)=>f4Core_().hash(f4Firestore_().encode(x))', x));
  const hashObj = (x) => JSON.parse(h.domain.run('(x)=>f4Core_().hash(x)', x));
  const validFrom = Timestamp.fromMillis(now - 86400000);
  const validUntil = Timestamp.fromMillis(now + 365 * 86400000);

  d['memberGovernanceBoards/DIR-001'].startDate = '2026-05-19';
  d['memberGovernanceBoards/DIR-001'].endDate = '2027-05-18';
  d['memberGovernanceTerms/SD_2026_1'] = { schemaVersion: 'm1-memberGovernanceTerms-v1', id: 'SD_2026_1', revision: 1, origin: 'SYN', name: 'SD_2026_1', startDate: '2026-05-19', endDate: '2026-11-18' };
  d['memberGovernanceTerms/SD_2026_2'] = { schemaVersion: 'm1-memberGovernanceTerms-v1', id: 'SD_2026_2', revision: 1, origin: 'SYN', name: 'SD_2026_2', startDate: '2026-11-19', endDate: '2027-05-18' };
  d['memberGovernanceBoardTerms/REL-001'] = { schemaVersion: 'm1-memberGovernanceBoardTerms-v1', id: 'REL-001', revision: 1, origin: 'SYN', idDiretoria: 'DIR-001', idTermo: 'SD_2026_1', startDate: '2026-05-19', endDate: '2026-11-18' };
  d['memberGovernanceBoardTerms/REL-002'] = { schemaVersion: 'm1-memberGovernanceBoardTerms-v1', id: 'REL-002', revision: 1, origin: 'SYN', idDiretoria: 'DIR-001', idTermo: 'SD_2026_2', startDate: '2026-11-19', endDate: '2027-05-18' };
  d['memberBoardHeads/DIR-001'].paths = ['memberGovernanceBoards/DIR-001', 'memberGovernanceBoardTerms/REL-001', 'memberGovernanceBoardTerms/REL-002'];
  delete d['memberGovernanceTerms/TERM-001'];

  // Roles
  d['memberRoleCatalog/CARGO-001'].roleKey = 'PRESIDENTE';
  d['memberRoleCatalog/CARGO_COM'] = { ...d['memberRoleCatalog/CARGO-001'], id: 'CARGO_COM', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', active: true };
  d['memberRoleCatalog/CARGO_VICE'] = { ...d['memberRoleCatalog/CARGO-001'], id: 'CARGO_VICE', roleKey: 'VICE_PRESIDENTE', group: 'DIRETORIA', active: true };

  // President PES-000001
  d['memberFunctions/VIG-001'].idTermo = 'SD_2026_2';
  d['memberFunctions/VIG-001'].startDate = '2026-11-19';
  d['memberFunctions/VIG-001'].endDatePlanned = '2027-05-18';
  d['memberFunctions/VIG-001'].scopeKey = 'PRESIDENCIA';

  // Target Director PES-000002 with LEGACY v1 PAIR (SD_2026_1 ended 18/11 + SD_2026_2 active!)
  d['memberLinks/VINC-002'].startDate = '2025-01-01';
  d['memberLinks/VINC-002'].endDate = null;
  delete d['memberFunctions/VIG-002'];
  d['memberFunctions/VIG-LEG-DIRETORIA-20_SD_2026_1'] = { schemaVersion: 'm1-memberFunctions-v1', id: 'VIG-LEG-DIRETORIA-20_SD_2026_1', revision: 1, origin: 'VIGENCIAS_FUNCOES', idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO_COM', scopeKey: 'COMUNICACAO', idDiretoria: 'DIR-001', idTermo: 'SD_2026_1', startDate: '2026-05-19', endDatePlanned: '2026-11-18', endDateReal: null };
  d['memberFunctions/VIG-LEG-DIRETORIA-20_SD_2026_2'] = { schemaVersion: 'm1-memberFunctions-v1', id: 'VIG-LEG-DIRETORIA-20_SD_2026_2', revision: 1, origin: 'VIGENCIAS_FUNCOES', idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO_COM', scopeKey: 'COMUNICACAO', idDiretoria: 'DIR-001', idTermo: 'SD_2026_2', startDate: '2026-11-19', endDatePlanned: '2027-05-18', endDateReal: null };
  d['memberAggregateHeads/PES-000002'].paths = [
    'memberIdentities/PES-000002', 'memberLinks/VINC-002',
    'memberFunctions/VIG-LEG-DIRETORIA-20_SD_2026_1', 'memberFunctions/VIG-LEG-DIRETORIA-20_SD_2026_2'
  ];
  d['memberCurrentStates/PES-000002'] = { ...d['memberCurrentStates/PES-000001'], idPessoa: 'PES-000002', asOf: validFrom, validUntil };

  // Successor PES-000003 with valid Agronomia enrollment attestation
  d['memberIdentities/PES-000003'] = { ...d['memberIdentities/PES-000002'], id: 'PES-000003', idPessoa: 'PES-000003', displayName: 'Sucessor Sintético' };
  d['memberLinks/VINC-003'] = { ...d['memberLinks/VINC-002'], id: 'VINC-003', idPessoa: 'PES-000003' };
  d['memberPrivateProfiles/PES-000003'] = { schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES-000003', revision: 1, origin: 'SYN', idPessoa: 'PES-000003', contactEmail: '', academicReference: '', courseId: 'AGRONOMIA_SYN' };
  d['memberAggregateHeads/PES-000003'] = { schemaVersion: 'm11-head-v1', id: 'PES-000003', kind: 'PERSON', revision: 1, paths: ['memberIdentities/PES-000003', 'memberLinks/VINC-003', 'memberPrivateProfiles/PES-000003'] };
  d['memberAuthzSubjects/PES-000003'] = { ...d['memberAuthzSubjects/PES-000001'], idPessoa: 'PES-000003' };
  d['memberCurrentStates/PES-000003'] = { ...d['memberCurrentStates/PES-000001'], idPessoa: 'PES-000003', asOf: validFrom, validUntil };
  d['memberCourseCatalog/AGRONOMIA_SYN'] = { schemaVersion: 'member-course-catalog-v1', id: 'AGRONOMIA_SYN', revision: 1, active: true, name: 'Agronomia' };

  const enrContent = { schemaVersion: 'member-evidence-content-v1', holderId: 'PES-000003', courseId: 'AGRONOMIA_SYN', status: 'REGULAR' };
  const enrHash = hashObj(enrContent);
  d['memberEvidenceContents/' + enrHash] = enrContent;
  d['memberEvidenceAttestations/ENR_P3'] = { schemaVersion: 'member-evidence-attestation-v13', id: 'ENR_P3', revision: 1, active: true, kind: 'BOARD_DECISION', holderId: 'PES-000003', linkId: null, targetResourceIds: ['memberIdentities/PES-000003', 'memberCourseCatalog/AGRONOMIA_SYN'], effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: '2026-11-26', issuerRef: 'DIR-001', approvalRef: 'APR', contentHash: enrHash, verifiedAt: validFrom, expiresAt: validUntil };

  // Protected Vice PES-000004
  d['memberIdentities/PES-000004'] = { ...d['memberIdentities/PES-000002'], id: 'PES-000004', idPessoa: 'PES-000004', displayName: 'Vice Sintético' };
  d['memberLinks/VINC-004'] = { ...d['memberLinks/VINC-002'], id: 'VINC-004', idPessoa: 'PES-000004' };
  d['memberFunctions/VIG-VICE'] = { schemaVersion: 'm1-memberFunctions-v1', id: 'VIG-VICE', revision: 1, origin: 'VIGENCIAS_FUNCOES', idPessoa: 'PES-000004', idVinculo: 'VINC-004', idCargo: 'CARGO_VICE', scopeKey: 'PRESIDENCIA', idDiretoria: 'DIR-001', idTermo: 'SD_2026_2', startDate: '2026-11-19', endDatePlanned: '2027-05-18', endDateReal: null };
  d['memberAggregateHeads/PES-000004'] = { schemaVersion: 'm11-head-v1', id: 'PES-000004', kind: 'PERSON', revision: 1, paths: ['memberIdentities/PES-000004', 'memberLinks/VINC-004', 'memberFunctions/VIG-VICE'] };
  d['memberAuthzSubjects/PES-000004'] = { ...d['memberAuthzSubjects/PES-000001'], idPessoa: 'PES-000004' };
  d['memberCurrentStates/PES-000004'] = { ...d['memberCurrentStates/PES-000001'], idPessoa: 'PES-000004', asOf: validFrom, validUntil };

  // Basis v4 + policies
  const norm = { schemaVersion: 'institutional-norm-version-v1', id: 'REG_SYN', revision: 1, status: 'CURRENT', effectiveFrom: '2026-11-26', approvalRef: 'APR_NORM', immutableVersionRef: 'IMM' };
  const normAppr = { schemaVersion: 'institutional-norm-approval-v1', id: 'APR_NORM', revision: 1, active: true, normId: 'REG_SYN', immutableVersionRef: 'IMM' };
  d['institutionalNormVersions/REG_SYN'] = norm;
  d['institutionalNormApprovals/APR_NORM'] = normAppr;
  const basisContent = {
    schemaVersion: 'member-board-effect-basis-v4', boardId: 'DIR-001',
    types: ['DIRECTOR_APPOINTMENT', 'ADMINISTRATIVE_DISMISSAL', 'VOLUNTARY_EXIT'],
    normativeReferences: [{ path: 'institutionalNormVersions/REG_SYN', sha256: hash(norm), approvalHash: hash(normAppr) }],
    termUnits: [{ termId: 'SD_2026_1', semesterUnits: 1 }, { termId: 'SD_2026_2', semesterUnits: 1 }],
    allowedRoleIds: ['CARGO_COM'], advisorRoleByScope: { COMUNICACAO: 'CARGO_COM' },
    electronicProcedureEnabled: false, exceptionProcedureHashes: [], communicationProcedureHashes: [],
    sourceHash: 'e'.repeat(64), procedureRequirements: {},
    defenseProcess: { allowProceedWithoutStatement: false, verifiedNoticeOperationIds: [], minimumDays: 7 },
    individualException: { articles: ['ART_25'], interpretationSourceHash: 'e'.repeat(64), automaticEffect: true, mode: 'EXPRESS_SEALED_DELIBERATION', approvalRule: 'ABSOLUTE_MAJORITY' },
    normativeRegime: 'REGIMENTO_2026_11_26', decoupledFromTerms: true, agronomyCourseIds: ['AGRONOMIA_SYN'],
    freeDesignationRoleKeys: ['DIRETOR_COMUNICACAO'],
    transitionalPolicy: { pauseOnSuspension: true, countTransitionalDaysInLimit: false }
  };
  const bHash = hashObj(basisContent);
  d['memberEvidenceContents/' + bHash] = basisContent;
  d['memberEvidenceAttestations/BASIS_SYN'] = { schemaVersion: 'member-evidence-attestation-v13', id: 'BASIS_SYN', revision: 1, active: true, kind: 'BOARD_DECISION', holderId: 'DIR-001', linkId: null, targetResourceIds: ['memberGovernanceBoards/DIR-001'], effect: 'BOARD_PROCEDURE_BASIS', effectiveDate: '2026-11-26', issuerRef: 'DIR-001', approvalRef: 'APR', contentHash: bHash, verifiedAt: validFrom, expiresAt: validUntil };

  d['institutionalGovernanceControl/current'] = {
    schemaVersion: 'institutional-governance-control-v1', projectId: PROJECT, executor: EXECUTOR, enabled: true,
    publicationEnabled: false, formalApprovalEnabled: false, browserEnabled: true, availabilityMode: 'TIMEBOXED',
    startsAt: now - 86400000, expiresAt: now + 3600000, revision: 1, epoch: 1, commandType: 'institutional.governance.draft.save',
    resource: 'institutionalGovernanceDrafts/current', appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    rateLimit: { windowMs: 3600000, maxAdmissions: 20 }, actorUids: ['CF_ADMIN'], policyIds: ['SYN_BP'],
    boardProcedures: {
      enabled: true, boardIds: ['DIR-001'], roleIds: ['CARGO_COM'], targetPersonIds: ['PES-000002', 'PES-000003', 'PES-000004'],
      dynamicTargetTypes: ['DIRECTOR_APPOINTMENT', 'ADMINISTRATIVE_DISMISSAL', 'VOLUNTARY_EXIT'],
      types: ['DIRECTOR_APPOINTMENT', 'ADMINISTRATIVE_DISMISSAL', 'VOLUNTARY_EXIT'],
      actions: ['BP_CREATE', 'BP_ENACT', 'BP_REPLACE_PRECHECK'],
      earlyCloseTypes: [],
      votingDaysByType: { DIRECTOR_APPOINTMENT: [7], ADMINISTRATIVE_DISMISSAL: [7], VOLUNTARY_EXIT: [7] },
      effectEvidenceByType: { DIRECTOR_APPOINTMENT: 'BASIS_SYN', ADMINISTRATIVE_DISMISSAL: 'BASIS_SYN', VOLUNTARY_EXIT: 'BASIS_SYN' }
    }
  };
  d['memberAuthzPolicies/SYN_BP'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'SYN_BP', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'APR',
    issuedAt: validFrom, expiresAt: validUntil, proofKind: 'ROLE',
    capabilities: ['INSTITUTIONAL_BOARD_PROPOSE', 'INSTITUTIONAL_BOARD_ENACT'],
    actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
    targets: { ownPerson: false, allowedTargetScopes: ['PRESIDENCIA'], allowedBoards: ['DIR-001'], allowedRoles: [], allowedPersons: ['PES-000001', 'PES-000002', 'PES-000003', 'PES-000004'], allowedResources: ['institutionalGovernanceDrafts/current'] },
    fieldMasks: { INSTITUTIONAL_BOARD_PROPOSE: ['procedures'], INSTITUTIONAL_BOARD_ENACT: ['procedures'] }
  };
  for (const k of Object.keys(d)) {
    if (k.startsWith('memberAuthzPolicies/')) { d[k].issuedAt = validFrom; d[k].expiresAt = validUntil; }
    if (k.startsWith('memberCurrentStates/')) { d[k].asOf = validFrom; d[k].validUntil = validUntil; }
  }
  const batch = db.batch();
  for (const [p, v] of Object.entries(d)) batch.set(ref(p), v);
  await batch.commit();

  // 1. Reproduce the bug: passing 1st semester legacy v1 ID fails with TARGET_FUNCTION_INVALID
  await a.rejects(callGov('CF_ADMIN', 'Preview', {
    operationId: crypto.randomBytes(16).toString('hex'),
    input: {
      action: 'BP_REPLACE_PRECHECK', boardId: 'DIR-001', mode: 'DIRECTOR_REPLACE',
      outgoing: { personId: 'PES-000002', functionId: 'VIG-LEG-DIRETORIA-20_SD_2026_1', endDate: '2026-12-30', reasonCode: 'REPLACEMENT', reason: 'Substituição coordenada.' },
      incoming: { personId: 'PES-000003', linkId: 'VINC-003', roleId: 'CARGO_COM', startDate: '2026-12-31', endDate: '2027-05-18' },
      reason: ''
    }
  }), /TARGET_FUNCTION_INVALID/);

  // 2. Protected elective role (VICE_PRESIDENTE) is refused for direct replacement
  await a.rejects(callGov('CF_ADMIN', 'Preview', {
    operationId: crypto.randomBytes(16).toString('hex'),
    input: {
      action: 'BP_REPLACE_PRECHECK', boardId: 'DIR-001', mode: 'DIRECTOR_REPLACE',
      outgoing: { personId: 'PES-000004', functionId: 'VIG-VICE', endDate: '2026-12-30', reasonCode: 'REPLACEMENT', reason: 'Tentativa inválida.' },
      incoming: { personId: 'PES-000003', linkId: 'VINC-003', roleId: 'CARGO_VICE', startDate: '2026-12-31', endDate: '2027-05-18' },
      reason: ''
    }
  }), /ELECTIVE_ROLE_PROTECTED/);

  // 3. Using the active 2nd-semester functionId succeeds end-to-end; 1st semester stays untouched!
  const gov0 = await readGovState();
  const dismRes = await exec('CF_ADMIN', {
    action: 'BP_CREATE', id: '', expectedRevision: gov0.revision, expectedRecordRevision: 0, reason: '',
    proposal: { type: 'ADMINISTRATIVE_DISMISSAL', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000002', functionId: 'VIG-LEG-DIRETORIA-20_SD_2026_2', endDate: '2026-12-30', reasonCode: 'REPLACEMENT', reason: 'Substituição na condução da área.' } }
  });
  const dismId = dismRes.result.recordId;
  // Simulate revision conflict between preview and execute
  const staleReq = await prepare('CF_ADMIN', { action: 'BP_ENACT', id: dismId, expectedRevision: dismRes.result.revision, expectedRecordRevision: dismRes.result.recordRevision, reason: '' });
  await ref('memberFunctions/VIG-LEG-DIRETORIA-20_SD_2026_2').update({ revision: 99 });
  await a.rejects(callGov('CF_ADMIN', 'Execute', staleReq), /REVISION_CONFLICT/);
  await ref('memberFunctions/VIG-LEG-DIRETORIA-20_SD_2026_2').update({ revision: 1 });

  const enactedDism = await exec('CF_ADMIN', { action: 'BP_ENACT', id: dismId, expectedRevision: dismRes.result.revision, expectedRecordRevision: dismRes.result.recordRevision, reason: '' });
  a.equal(enactedDism.result.state, 'COMPLETED');

  // Verify 1st semester untouched (rev 1, endDateReal null) and 2nd semester closed at 2026-12-30
  const sem1After = (await ref('memberFunctions/VIG-LEG-DIRETORIA-20_SD_2026_1').get()).data();
  const sem2After = (await ref('memberFunctions/VIG-LEG-DIRETORIA-20_SD_2026_2').get()).data();
  a.equal(sem1After.revision, 1);
  a.equal(sem1After.endDateReal, null);
  a.equal(sem2After.endDateReal, '2026-12-30');

  // Appoint successor starting next day (2026-12-31) without re-executing exit
  const gov1 = await readGovState();
  const appRes = await exec('CF_ADMIN', {
    action: 'BP_CREATE', id: '', expectedRevision: gov1.revision, expectedRecordRevision: 0, reason: '',
    proposal: { type: 'DIRECTOR_APPOINTMENT', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000003', linkId: 'VINC-003', roleId: 'CARGO_COM', startDate: '2026-12-31', endDate: '2027-05-18' } }
  });
  const enApp = await exec('CF_ADMIN', { action: 'BP_ENACT', id: appRes.result.recordId, expectedRevision: appRes.result.revision, expectedRecordRevision: appRes.result.recordRevision, reason: '' });
  a.equal(enApp.result.state, 'COMPLETED');
  const newFn = (await ref('memberFunctions/' + enApp.result.enactment.functionId).get()).data();
  a.equal(newFn.schemaVersion, 'm1-memberFunctions-v4');
  a.equal(newFn.startDate, '2026-12-31');
  a.equal(newFn.idTermo, null);
  await db.terminate();
});
