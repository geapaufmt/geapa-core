'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { pathToFileURL } = require('node:url');
const { fixture } = require('./institutional-fixture.cjs');
const { createDomain } = require('../src/domain.cjs');
const { encode, decode } = require('../src/firestore.cjs');

const root = path.resolve(__dirname, '../../..');

function makeQueryFixture() {
  const h = fixture('PRESIDENTE');
  h.domain = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(h.docs[x.path] ? encode(h.docs[x.path]) : null);
    if (x.kind === 'query') {
      const rows = Object.entries(h.docs)
        .filter(([p, v]) => p.split('/').length === 2 && p.startsWith(x.plan.collection + '/') && (x.plan.filters || []).every((f) => v && v[f.field] === decode(f.value)))
        .sort(([a1], [b1]) => a1.localeCompare(b1))
        .slice(0, x.plan.limit || 20)
        .map(([p, d]) => ({ path: p, data: encode(d) }));
      return JSON.stringify(rows);
    }
    if (['inspect', 'getAll', 'guard'].includes(x.kind)) return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', executor: 'CANONICAL_READ_ONLY', settings: { commands: [], policyIds: ['PEOPLE_POLICY'] } });
    throw Error('UNEXPECTED_IO_' + x.kind);
  });
  for (const file of ['members/66_member_contracts.gs', 'institutional/200_institutional_directory.gs']) {
    vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), h.domain.context);
  }
  return h;
}

function seedV4Basis(h, boardId, allowedRoleIds, now, opts = {}) {
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const norm = {
    schemaVersion: 'institutional-norm-version-v1', id: 'NORM_RI_2026', revision: 1, status: 'CURRENT',
    effectiveFrom: '2026-11-26', approvalRef: 'APV_RI_2026', immutableVersionRef: 'IMM_RI_2026', sourceSha256: 'c'.repeat(64)
  };
  const approval = {
    schemaVersion: 'institutional-norm-approval-v1', id: 'APV_RI_2026', revision: 1, active: true,
    normId: 'NORM_RI_2026', immutableVersionRef: 'IMM_RI_2026'
  };
  h.docs['institutionalNormVersions/NORM_RI_2026'] = norm;
  h.docs['institutionalNormApprovals/APV_RI_2026'] = approval;
  const hashes = JSON.parse(h.domain.run(
    '(x)=>({n:f4Core_().hash(f4Firestore_().encode(x.norm)),a:f4Core_().hash(f4Firestore_().encode(x.approval))})',
    { norm, approval }
  ));
  const basisBody = {
    schemaVersion: 'member-board-effect-basis-v4',
    boardId,
    types: ['DIRECTOR_APPOINTMENT', 'TEMPORARY_OFFICE', 'ORDINARY_EXTENSION', 'EXTRAORDINARY_EXTENSION', 'ADMINISTRATIVE_DISMISSAL'],
    normativeReferences: [{ path: 'institutionalNormVersions/NORM_RI_2026', sha256: hashes.n, approvalHash: hashes.a }],
    termUnits: [{ termId: 'TERM-001', semesterUnits: 2 }],
    allowedRoleIds,
    advisorRoleByScope: { ADMINISTRACAO: 'CARGO_ADV_ADM', TEMPORARY_SCOPE: 'EVENTOS' },
    electronicProcedureEnabled: true,
    exceptionProcedureHashes: [],
    communicationProcedureHashes: [],
    sourceHash: 'd'.repeat(64),
    procedureRequirements: {},
    defenseProcess: { allowProceedWithoutStatement: true, minimumDays: 7, verifiedNoticeOperationIds: [] },
    individualException: { mode: 'EXPRESS_SEALED_DELIBERATION' },
    normativeRegime: 'REGIMENTO_2026_11_26',
    decoupledFromTerms: true,
    agronomyCourseIds: ['AGRONOMIA'],
    freeDesignationRoleKeys: ['DIRETOR_ADMINISTRATIVO', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETOR_FINANCEIRO', 'TESOUREIRO', 'DIRETOR_COMUNICACAO'],
    transitionalPolicy: { pauseOnSuspension: opts.pauseOnSuspension !== false, countTransitionalDaysInLimit: false }
  };
  const contentHash = JSON.parse(h.domain.run('(x)=>f4Core_().hash(x.b)', { b: basisBody }));
  h.docs['memberEvidenceContents/' + contentHash] = basisBody;
  h.docs['memberEvidenceAttestations/EV_V4'] = {
    schemaVersion: 'member-evidence-attestation-v13', id: 'EV_V4', revision: 1, active: true,
    kind: 'BOARD_DECISION', holderId: boardId, linkId: null, targetResourceIds: ['memberGovernanceBoards/' + boardId],
    effect: 'BOARD_PROCEDURE_BASIS', effectiveDate: '2026-11-26', issuerRef: 'CF_ADMIN', approvalRef: 'APV_RI_2026',
    contentHash, verifiedAt: Ts.fromMillis(now - 86400000), expiresAt: Ts.fromMillis(now + 400 * 86400000)
  };
  return { normHashes: hashes, contentHash };
}

test('Lote B.3: m1-memberFunctions-v4 (idTermo: null) works across model, contracts, repository, portal views, authz, mutation plan, own reader, tenure presentation and occupations', () => {
  const h = makeQueryFixture();
  const now = Date.parse('2027-06-15T15:00:00Z');
  h.now = now;
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  h.docs['memberGovernanceBoards/DIR_2027_2028'] = {
    schemaVersion: 'm1-memberGovernanceBoards-v1', id: 'DIR_2027_2028', revision: 1, origin: 'REGIMENTO_TRANSICAO_2026_2027',
    name: 'Diretoria 2027-2028', startDate: '2027-06-01', endDate: '2028-05-31'
  };
  h.docs['memberBoardHeads/DIR_2027_2028'] = {
    schemaVersion: 'm11-head-v1', id: 'DIR_2027_2028', kind: 'BOARD', revision: 1, paths: ['memberGovernanceBoards/DIR_2027_2028']
  };
  h.docs['memberRoleCatalog/CARGO_V4_ADM'] = {
    schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_V4_ADM', revision: 1, origin: 'FIX',
    roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true
  };
  h.docs['memberLinks/VINC-002'].startDate = '2025-01-01';
  h.docs['memberLinks/VINC-002'].endDate = null;
  h.docs['memberLinks/VINC-002'].exitDate = null;
  h.docs['memberLinks/VINC-002'].type = 'MEMBRO_EFETIVO';
  // Historical v2 segment (2026-11-19..2027-05-18) + transitional v4 segment (2027-05-19..2027-05-31) + new board v4 segment (2027-06-01..2027-11-30)
  h.docs['memberGovernanceBoards/DIR-001'].startDate = '2026-05-19';
  h.docs['memberGovernanceBoards/DIR-001'].endDate = '2027-05-31';
  h.docs['memberGovernanceTerms/TERM-001'].startDate = '2026-05-19';
  h.docs['memberGovernanceTerms/TERM-001'].endDate = '2027-05-18';
  for (const k of Object.keys(h.docs)) {
    if (k.startsWith('memberGovernanceBoardTerms/')) {
      h.docs[k].startDate = '2026-05-19';
      h.docs[k].endDate = '2027-05-18';
    }
  }
  const fHist = {
    schemaVersion: 'm1-memberFunctions-v3', id: 'VIG_MIX_0', revision: 1, origin: 'FIX',
    occupationId: 'VIG_MIX_0', cancelled: false, idPessoa: 'PES-000002', idVinculo: 'VINC-002',
    idCargo: 'CARGO_V4_ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: 'TERM-001',
    startDate: '2026-11-19', endDatePlanned: '2027-05-18', endDateReal: null
  };
  const fTrans = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_MIX_1', revision: 1, origin: 'REGIMENTO_TRANSICAO_2026_2027',
    occupationId: 'VIG_MIX_0', cancelled: false, idPessoa: 'PES-000002', idVinculo: 'VINC-002',
    idCargo: 'CARGO_V4_ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: null,
    startDate: '2027-05-19', endDatePlanned: '2027-05-31', endDateReal: null
  };
  const fNew = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_NEW_V4', revision: 1, origin: 'BOARD_PROCEDURE',
    occupationId: 'VIG_NEW_V4', cancelled: false, idPessoa: 'PES-000002', idVinculo: 'VINC-002',
    idCargo: 'CARGO_V4_ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR_2027_2028', idTermo: null,
    startDate: '2027-06-01', endDatePlanned: '2027-11-30', endDateReal: null
  };
  h.docs['memberFunctions/VIG_MIX_0'] = fHist;
  h.docs['memberFunctions/VIG_MIX_1'] = fTrans;
  h.docs['memberFunctions/VIG_NEW_V4'] = fNew;
  h.docs['memberAggregateHeads/PES-000002'].paths = h.docs['memberAggregateHeads/PES-000002'].paths.filter((p) => !p.startsWith('memberFunctions/'));
  h.docs['memberAggregateHeads/PES-000002'].paths.push('memberFunctions/VIG_MIX_0', 'memberFunctions/VIG_MIX_1', 'memberFunctions/VIG_NEW_V4');
  h.docs['memberAuthzSubjects/PES-000002'] = {
    schemaVersion: 'member-authz-subject-v13', idPessoa: 'PES-000002', revision: 1, authzEpoch: 1, active: true, approvalRef: 'SYN', updatedAt: Ts.fromMillis(now)
  };
  h.docs['memberAuthBindings/UID_V4'] = {
    schemaVersion: 'binding-v1', id: 'UID_V4', revision: 1, origin: 'FIX', uid: 'UID_V4', idPessoa: 'PES-000002',
    active: true, bindingVersion: 1, policyVersion: 1, sourceRevision: 1, createdAt: now - 10000, updatedAt: now - 10000, domainVersion: 'm11'
  };
  h.docs['portalUsers/UID_V4'] = {
    schemaVersion: 'portal-binding-v11', uid: 'UID_V4', idPessoa: 'PES-000002', active: true, bindingVersion: 1, sourceRevision: 1, policyVersion: 1, technicalAccount: false
  };
  h.docs['memberAuthzPolicies/POL_V4_ROLE'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_V4_ROLE', revision: 1, active: true,
    origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN', issuedAt: Ts.fromMillis(now - 3600000), expiresAt: Ts.fromMillis(now + 86400000),
    proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    targets: { ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: ['DIR_2027_2028'], allowedRoles: [], allowedPersons: ['PES-000002'], allowedResources: ['memberIdentities/PES-000002'], commandScopes: [] },
    fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel'] }
  };

  // 1. Model load, derive, repository projections, and portal views emit safe-member-function-v14 with termId: null
  const projOut = JSON.parse(h.domain.run(
    '(x)=>{const A=f4MemberAuthority_().validate(nodeTx.get("memberAuthorityControl/MEMBERS").data());const L=f4MemberAuthz_().load(p=>nodeTx.get(p).data(),x.id,A);const R=f4MemberRepository_(A);const dep=R.planningHelpers().dependencies(L.d,p=>nodeTx.get(p).data());const proj=R.projections(L.d,x.id,L.h.revision,x.now,dep);const d=L.M.derive(L.d,x.id,L.h.revision,x.now);const pres=f4MemberTenurePresentation_(L.d,x.id,d,x.now);return {derived:d,dto:proj["memberCurrentFunctions/"+x.id+"/items/VIG_NEW_V4"],proof:proj["memberFunctionProofs/"+x.id+"/items/VIG_NEW_V4"],pres};}',
    { id: 'PES-000002', now }
  ));
  a.equal(projOut.derived.currentDirectors.length, 1);
  a.equal(projOut.derived.currentDirectors[0].idVigencia, 'VIG_NEW_V4');
  a.equal(projOut.derived.currentDirectors[0].idTermo, null);
  a.equal(projOut.dto.schemaVersion, 'safe-member-function-v14');
  a.equal(projOut.dto.idTermo, null);
  a.equal(projOut.proof.termId, null);
  a.equal(projOut.proof.termRevision, null);
  // Mixed v3 + v4 segments of the same occupation stay merged cleanly in tenure presentation
  const mixedTenure = projOut.pres.tenures.find((t) => t.id === 'VIG_MIX_0');
  a.ok(mixedTenure, 'mixed occupation should exist');
  a.equal(mixedTenure.segments.length, 2);
  a.equal(mixedTenure.segments[0].idTermo, 'TERM-001');
  a.equal(mixedTenure.segments[1].idTermo, null);
  a.equal(mixedTenure.endDate, '2027-05-31');

  // 2. Role authorization in 67_member_authz works on v4 segment with idTermo: null!
  const authOut = JSON.parse(h.domain.run(
    '(x)=>{const A=f4MemberAuthority_().validate(nodeTx.get("memberAuthorityControl/MEMBERS").data());const L=f4MemberAuthz_().load(p=>nodeTx.get(p).data(),x.id,A);const d=L.M.derive(L.d,x.id,L.h.revision,x.now);return {state:d.state,cur:d.currentDirectors};}',
    { id: 'PES-000002', now }
  ));
  a.equal(authOut.state.state, 'MEMBRO_EFETIVO');
  a.equal(authOut.cur[0].idTermo, null);

  // 3. ROLE policy verification via f4MemberAuthz_().authorize()
  h.docs['memberCurrentStates/PES-000002'] = {
    ...authOut.state, asOf: Ts.fromMillis(now), startsAt: Ts.fromMillis(now - 3600000), validUntil: Ts.fromMillis(now + 86400000), egressEndsAtExclusive: null, technicalAccount: false
  };
  const roleProof = JSON.parse(h.domain.run(
    '(x)=>{const A=f4MemberAuthz_(),get=p=>nodeTx.get(p).data(),Ts=f4Firestore_().Timestamp;const q={schemaVersion:"member-authz-request-v13",uid:"UID_V4",kind:"ROLE",capability:"PEOPLE_DIRECTORY_READ",sourceId:"POL_V4_ROLE",functionId:"VIG_NEW_V4",actorScope:"ADMINISTRACAO",expected:{authorityEpoch:1,policyEpoch:1,readAuthzEpoch:1,subjectEpoch:1,bindingVersion:1,personRevision:1,authorizationRevision:1},tokenExpiresAt:Ts.fromMillis(x.now+60000),admissionExpiresAt:Ts.fromMillis(x.now+60000),target:{personId:"PES-000002",scopeKey:"ADMINISTRACAO",boardId:"DIR_2027_2028",roleKey:null,resources:["memberIdentities/PES-000002"],caseId:"C1",purpose:"P1",fieldMask:["idPessoa","displayLabel"],linkId:null,effect:null,effectiveDate:null},evidenceRefs:[]};return A.authorize(get,q,x.now).proof;}',
    { now }
  ));
  a.equal(roleProof.functionId, 'VIG_NEW_V4');
  a.equal(roleProof.termId, null);
  a.equal(roleProof.termRevision, null);
  a.equal(roleProof.relationId, null);

  // 4. Occupation extension decoupled from terms creates/updates v4 without fictitious term!
  const extOut = JSON.parse(h.domain.run(
    '(x)=>{const O=f4MemberOccupations_();const get=p=>nodeTx.get(p).data();return O.extend(get,[x.fNew],x.fNew,"2028-02-29",{decoupledFromTerms:true});}',
    { fNew }
  ));
  a.equal(extOut.length, 1);
  a.equal(extOut[0].schemaVersion, 'm1-memberFunctions-v4');
  a.equal(extOut[0].idTermo, null);
  a.equal(extOut[0].endDatePlanned, '2028-02-29');
  a.equal(extOut[0].revision, 2);

  // 5. Legacy v2/v3 rejection of null idTermo preserved
  a.throws(() => h.domain.run(
    '(x)=>{const M=f4MemberModel_(true,nodeTx.get("memberAuthorityControl/MEMBERS").data());return M.validate("memberFunctions",{...x.fNew,schemaVersion:"m1-memberFunctions-v3"},nodeTx.get("memberRoleCatalog/CARGO_V4_ADM").data()?{"memberRoleCatalog/CARGO_V4_ADM":nodeTx.get("memberRoleCatalog/CARGO_V4_ADM").data()}:{});}',
    { fNew }
  ));

  // 6. Legacy non-M13 project() rejects v4
  a.throws(() => h.domain.run(
    '(x)=>f4MemberPortalViews_().project({"memberFunctions/VIG_NEW_V4":x.fNew},"PES-000002",1,x.now,{boards:{}},{})',
    { fNew, now }
  ), /M13_EXPLICIT_VIEW_REQUIRED/);
});

test('Lote B.3: resolve() under basis-v4 enforces calendar months, regular enrollment (no 1-7 sem limit for directors), and officeSummary() returns matching unit: MONTHS', async () => {
  const h = makeQueryFixture();
  const now = Date.parse('2027-06-01T15:00:00Z');
  h.now = now;
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const boardId = 'DIR_2027_2028';
  h.docs['memberGovernanceBoards/' + boardId] = {
    schemaVersion: 'm1-memberGovernanceBoards-v1', id: boardId, revision: 1, origin: 'REGIMENTO_TRANSICAO_2026_2027',
    name: 'Diretoria 2027-2028', startDate: '2027-06-01', endDate: '2028-05-31'
  };
  h.docs['memberBoardHeads/' + boardId] = {
    schemaVersion: 'm11-head-v1', id: boardId, kind: 'BOARD', revision: 1, paths: ['memberGovernanceBoards/' + boardId]
  };
  h.docs['memberGovernanceBoards/DIR-001'].startDate = '2026-05-19';
  h.docs['memberGovernanceBoards/DIR-001'].endDate = '2027-05-31';
  h.docs['memberFunctions/VIG-001'].startDate = '2027-06-01';
  h.docs['memberFunctions/VIG-001'].endDatePlanned = '2028-05-31';
  h.docs['memberFunctions/VIG-001'].idDiretoria = boardId;
  h.docs['memberFunctions/VIG-001'].schemaVersion = 'm1-memberFunctions-v4';
  h.docs['memberFunctions/VIG-001'].occupationId = 'VIG-001';
  h.docs['memberFunctions/VIG-001'].cancelled = false;
  h.docs['memberFunctions/VIG-001'].idTermo = null;
  h.docs['memberRoleCatalog/CARGO_DIR_ADM'] = {
    schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_DIR_ADM', revision: 1, origin: 'FIX',
    roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true
  };
  h.docs['memberLinks/VINC-002'].startDate = '2025-01-01';
  h.docs['memberLinks/VINC-002'].endDate = null;
  h.docs['memberLinks/VINC-002'].exitDate = null;
  h.docs['memberLinks/VINC-002'].type = 'MEMBRO_EFETIVO';
  h.docs['memberPrivateProfiles/PES-000002'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES-000002', revision: 1, origin: 'FIX',
    idPessoa: 'PES-000002', contactEmail: 'p2@example.invalid', academicReference: 'SYN',
    courseId: 'AGRONOMIA', entrySemester: '2023/1'
  };
  // Prior historical segment: 6m used (2026-11-19..2027-05-18) + 13 transitional days (2027-05-19..2027-05-31)
  h.docs['memberFunctions/VIG_P2_HIST'] = {
    schemaVersion: 'm1-memberFunctions-v3', id: 'VIG_P2_HIST', revision: 1, origin: 'FIX',
    occupationId: 'VIG_P2_HIST', cancelled: false, idPessoa: 'PES-000002', idVinculo: 'VINC-002',
    idCargo: 'CARGO_DIR_ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: 'TERM-001',
    startDate: '2026-11-19', endDatePlanned: '2027-05-18', endDateReal: null
  };
  h.docs['memberFunctions/VIG_P2_TR'] = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_P2_TR', revision: 1, origin: 'REGIMENTO_TRANSICAO_2026_2027',
    occupationId: 'VIG_P2_HIST', cancelled: false, idPessoa: 'PES-000002', idVinculo: 'VINC-002',
    idCargo: 'CARGO_DIR_ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: null,
    startDate: '2027-05-19', endDatePlanned: '2027-05-31', endDateReal: null
  };
  h.docs['memberAggregateHeads/PES-000002'].paths = h.docs['memberAggregateHeads/PES-000002'].paths.filter((p) => !p.startsWith('memberFunctions/'));
  h.docs['memberAggregateHeads/PES-000002'].paths.push('memberFunctions/VIG_P2_HIST', 'memberFunctions/VIG_P2_TR');
  h.docs['memberAuthzSubjects/PES-000002'] = { schemaVersion: 'member-authz-subject-v13', idPessoa: 'PES-000002', revision: 1, authzEpoch: 1, active: true, approvalRef: 'SYN', updatedAt: Ts.fromMillis(now) };
  h.docs['memberCurrentStates/PES-000002'] = { schemaVersion: 'member-state-v1', idPessoa: 'PES-000002', state: 'MEMBRO_EFETIVO', blocked: false, stale: false, sourceRevision: 1, accessEpoch: 1, policyVersion: 1, asOf: Ts.fromMillis(now), startsAt: Ts.fromMillis(now - 1000), validUntil: Ts.fromMillis(now + 86400000), egressEndsAtExclusive: null, technicalAccount: false };

  seedV4Basis(h, boardId, ['CARGO_DIR_ADM'], now);
  const enrP2Body = { schemaVersion: 'regular-enrollment-content-v1', holderId: 'PES-000002', courseId: 'AGRONOMIA', referencePeriod: '2027/1' };
  const enrP2Hash = JSON.parse(h.domain.run('(x)=>f4Core_().hash(x.b)', { b: enrP2Body }));
  h.docs['memberEvidenceContents/' + enrP2Hash] = enrP2Body;
  h.docs['memberEvidenceAttestations/EV_ENROLL_P2'] = {
    schemaVersion: 'member-evidence-attestation-v13', id: 'EV_ENROLL_P2', revision: 1, active: true,
    kind: 'CADASTRAL_EVIDENCE', holderId: 'PES-000002', linkId: null, targetResourceIds: ['memberIdentities/PES-000002'],
    effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: '2027-06-01', issuerRef: 'CF_ADMIN', approvalRef: 'ENR_APV',
    contentHash: enrP2Hash, verifiedAt: Ts.fromMillis(now - 3600000), expiresAt: Ts.fromMillis(now + 86400000)
  };
  h.docs['institutionalGovernanceControl/current'] = {
    schemaVersion: 'institutional-governance-control-v1', id: 'current', revision: 1, enabled: true,
    projectId: JSON.parse(h.domain.run('()=>nodeConfig.projectId')), executor: 'CF_GEN2_DEV_EDIT_V1',
    resource: 'institutionalGovernanceDrafts/current', commandType: 'institutional.governance.draft.save',
    epoch: 1, actorUids: ['CF_ADMIN'], policyIds: ['PEOPLE_POLICY'], publicationEnabled: false, formalApprovalEnabled: false,
    appCheck: { mode: 'REQUIRED' }, availabilityMode: 'TIMEBOXED', startsAt: now - 3600000, expiresAt: now + 86400000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 20 },
    boardProcedures: {
      enabled: true, actions: ['BP_CREATE', 'BP_ENACT'], boardIds: [boardId],
      targetPersonIds: ['PES-000002'], types: ['DIRECTOR_APPOINTMENT', 'ORDINARY_EXTENSION'],
      effectEvidenceByType: { DIRECTOR_APPOINTMENT: 'EV_V4', ORDINARY_EXTENSION: 'EV_V4' }
    }
  };
  const c = h.docs['institutionalGovernanceControl/current'];
  const auth = { actor: { actor: { h: { id: 'PES-000001' } }, derived: { currentDirectors: [{ idDiretoria: boardId, roleKey: 'PRESIDENTE' }] } }, validUntil: now + 60000 };
  const makeAppt = (endDate, enrollRef) => ({
    id: 'GOV_' + 'f'.repeat(32), kind: 'BOARD_PROCEDURE', revision: 1, title: 'Nomeação v4',
    procedure: {
      type: 'DIRECTOR_APPOINTMENT', rule: 'ADMINISTRATIVE', state: 'RECORDED', boardId,
      title: 'Nomeação v4', object: 'Nomeação em regime v4 por calendário.', basis: 'Art. 20', reason: 'Necessidade institucional sintética.',
      documents: [], contentVersion: 1, createdAt: now,
      target: { personId: 'PES-000002', linkId: 'VINC-002', roleId: 'CARGO_DIR_ADM', startDate: '2027-06-01', endDate, ...(enrollRef ? { enrollmentEvidenceRef: enrollRef } : {}) },
      targetSnapshot: { personId: 'PES-000002', personRevision: 1, functionRevision: null, boardRevision: 1 },
      enactment: { state: 'NOT_ENACTED' }
    }
  });
  const sign = (rec) => { rec.procedure.contentHash = JSON.parse(h.domain.run('(x)=>f4BoardProcedures_().hash(f4BoardProcedures_().content(x.p))', { p: rec.procedure })); return rec; };

  // Without ANY verified regular enrollment in Firestore -> AGRONOMY_COURSE_REQUIRED
  const savedEnroll = h.docs['memberEvidenceAttestations/EV_ENROLL_P2'];
  delete h.docs['memberEvidenceAttestations/EV_ENROLL_P2'];
  const recNoEnroll = sign(makeAppt('2027-12-31', null));
  a.throws(() => h.domain.run(
    '(x)=>f4MemberBoardEffects_().resolve(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:"1".repeat(32)},x.rec,x.auth,x.c)',
    { now, rec: recNoEnroll, auth, c }
  ), /AGRONOMY_COURSE_REQUIRED/);
  h.docs['memberEvidenceAttestations/EV_ENROLL_P2'] = savedEnroll;

  // With valid attestation in Firestore (NO explicitRef in target!) -> auto-resolves EV_ENROLL_P2!
  const recAutoEnroll = sign(makeAppt('2027-12-31', null));
  const resolvedAuto = JSON.parse(h.domain.run(
    '(x)=>f4MemberBoardEffects_().resolve(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:"4".repeat(32)},x.rec,x.auth,x.c)',
    { now, rec: recAutoEnroll, auth, c }
  ));
  a.equal(resolvedAuto.enrollmentEvidenceRef, 'EV_ENROLL_P2');

  // With verified regular enrollment (even 8th semester!) -> emits m1-memberFunctions-v4 with idTermo: null and calendar summary!
  const recOk = sign(makeAppt('2028-05-31', 'EV_ENROLL_P2'));
  const resolved = JSON.parse(h.domain.run(
    '(x)=>f4MemberBoardEffects_().resolve(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:"2".repeat(32)},x.rec,x.auth,x.c)',
    { now, rec: recOk, auth, c }
  ));
  const createdFn = resolved.changes.find((w) => w.path.startsWith('memberFunctions/')).data;
  a.equal(createdFn.schemaVersion, 'm1-memberFunctions-v4');
  a.equal(createdFn.idTermo, null);
  a.equal(resolved.summary.unit, 'MONTHS');
  a.equal(resolved.summary.transitional.countInFutureBalance, false);
  a.equal(resolved.summary.transitional.days, 13);
  a.equal(resolved.summary.months, 18); // 6m prior + 12m new = exactly 18m (13 transitional days NOT counted!)
  a.equal(resolved.summary.ordinaryRemaining.exactMonths, 0);

  // Exceeding 18m ordinary cap by 1 day -> TENURE_LIMIT_EXCEEDED
  h.docs['memberGovernanceBoards/' + boardId].endDate = '2028-06-30';
  const recOver = sign(makeAppt('2028-06-01', 'EV_ENROLL_P2'));
  a.throws(() => h.domain.run(
    '(x)=>f4MemberBoardEffects_().resolve(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:"3".repeat(32)},x.rec,x.auth,x.c)',
    { now, rec: recOver, auth, c }
  ), /TENURE_LIMIT_EXCEEDED/);

  // officeSummary() returns unit: 'MONTHS' matching calendarBalance (coherence with resolve()!)
  h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt = Ts.fromMillis(now - 3600000);
  h.docs['memberAuthzPolicies/PEOPLE_POLICY'].expiresAt = Ts.fromMillis(now + 86400000);
  h.docs['memberAuthzPolicies/PEOPLE_POLICY'].capabilities = ['INSTITUTIONAL_DIRECTORY_READ'];
  h.docs['memberAuthzPolicies/PEOPLE_POLICY'].fieldMasks = { INSTITUTIONAL_DIRECTORY_READ: ['summary', 'fields', 'provenance', 'issues', 'canonical'] };
  h.docs['memberAuthzPolicies/PEOPLE_POLICY'].targets.allowedResources = ['institutionalDirectory/governance'];
  h.docs['memberAuthzPolicies/PEOPLE_POLICY'].targets.allowedPersons = ['PES-000001'];
  h.docs['memberGovernanceBoards/' + boardId].endDate = '2028-05-31';
  h.docs['memberFunctions/VIG_P2_HIST'].idDiretoria = 'DIR-001';
  h.docs['memberFunctions/VIG_P2_TR'].idDiretoria = 'DIR-001';
  // Check officeSummary on DIR_2027_2028
  h.docs['memberFunctions/' + createdFn.id] = createdFn;
  h.docs['memberAggregateHeads/PES-000002'].paths.push('memberFunctions/' + createdFn.id);
  const summaryOut = JSON.parse(h.domain.run(
    '(x)=>{const B=f4BoardProcedures_(),get=p=>nodeTx.get(p).data();const fns=[get("memberFunctions/VIG_P2_HIST"),get("memberFunctions/VIG_P2_TR"),get("memberFunctions/"+x.fid)];return B.officeSummary(get,{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now},{idPessoa:"PES-000002",idDiretoria:x.boardId,idVigencia:x.fid},fns);}',
    { now, boardId, fid: createdFn.id }
  ));
  a.equal(summaryOut.balance.unit, 'MONTHS');
  a.equal(summaryOut.balance.state, 'CALCULATED');
  a.equal(summaryOut.balance.ordinaryRemaining.exactMonths, resolved.summary.ordinaryRemaining.exactMonths);
  a.equal(summaryOut.balance.extraordinaryRemaining.exactMonths, 6);
});

test('Lote B.2: evaluateRegularEnrollment auto-resolves valid attestation, rejects expired/inactive/wrong-holder/course-mismatch, and query whitelist stays strict', () => {
  const h = makeQueryFixture();
  const now = Date.parse('2027-06-01T15:00:00Z');
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const { queryPlan } = require('../src/query.cjs');
  const { readerQuery } = require('../src/reader-query.cjs');
  const fakeDb = { projectId: 'demo-geapa-functions-local', collection() { return { where() { return this; }, orderBy() { return this; }, limit() { return this; }, startAfter() { return this; } }; }, doc: (p) => p };

  // Query whitelist accepts only holderId (limit <= 20) and effect === REGULAR_ENROLLMENT_VERIFIED (limit <= 100)
  const okHolder = { collection: 'memberEvidenceAttestations', filters: [{ field: 'holderId', op: 'EQUAL', value: encode('PES-000002') }], limit: 20, order: [{ field: '__name__', direction: 'ASCENDING' }] };
  const okEffect = { collection: 'memberEvidenceAttestations', filters: [{ field: 'effect', op: 'EQUAL', value: encode('REGULAR_ENROLLMENT_VERIFIED') }], limit: 100, order: [{ field: '__name__', direction: 'ASCENDING' }] };
  a.ok(queryPlan(fakeDb, okHolder, decode));
  a.ok(readerQuery(fakeDb, okHolder, decode));
  a.ok(queryPlan(fakeDb, okEffect, decode));
  a.ok(readerQuery(fakeDb, okEffect, decode));
  for (const bad of [
    { ...okHolder, limit: 21 },
    { ...okHolder, filters: [] },
    { ...okEffect, filters: [{ field: 'effect', op: 'EQUAL', value: encode('OTHER_EFFECT') }] },
    { ...okEffect, filters: [{ field: 'approvalRef', op: 'EQUAL', value: encode('X') }] },
    { ...okEffect, limit: 101 }
  ]) {
    a.throws(() => queryPlan(fakeDb, bad, decode), /QUERY_NOT_IN_PILOT/);
    a.throws(() => readerQuery(fakeDb, bad, decode), /QUERY_NOT_IN_PILOT/);
  }

  const basis = {
    schemaVersion: 'member-board-effect-basis-v4',
    normativeRegime: 'REGIMENTO_2026_11_26',
    agronomyCourseIds: ['AGRONOMIA']
  };
  h.docs['memberPrivateProfiles/PES-000002'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES-000002', revision: 1, origin: 'FIX',
    idPessoa: 'PES-000002', contactEmail: 'p2@example.invalid', academicReference: 'SYN',
    courseId: 'AGRONOMIA', entrySemester: '2023/1'
  };
  const evalEnroll = (opts = {}) => JSON.parse(h.domain.run(
    '(x)=>f4MemberBoardEffects_().evaluateRegularEnrollment(p=>nodeTx.get(p).data(),nodeConfig,"PES-000002",x.basis,x.now,x.opts)',
    { basis, now, opts }
  ));

  // 1. Missing
  a.equal(evalEnroll().status, 'MISSING');

  // 2. Wrong holder ignored
  h.docs['memberEvidenceAttestations/EV_OTHER'] = {
    schemaVersion: 'member-evidence-attestation-v13', id: 'EV_OTHER', revision: 1, active: true,
    kind: 'CADASTRAL_EVIDENCE', holderId: 'PES-999999', linkId: null, targetResourceIds: ['memberIdentities/PES-999999'],
    effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: '2027-06-01', issuerRef: 'CF_ADMIN', approvalRef: 'APV',
    contentHash: 'e'.repeat(64), verifiedAt: Ts.fromMillis(now - 3600000), expiresAt: Ts.fromMillis(now + 86400000)
  };
  a.equal(evalEnroll().status, 'MISSING');

  // 3. Expired
  h.docs['memberEvidenceAttestations/EV_EXP'] = {
    schemaVersion: 'member-evidence-attestation-v13', id: 'EV_EXP', revision: 1, active: true,
    kind: 'CADASTRAL_EVIDENCE', holderId: 'PES-000002', linkId: null, targetResourceIds: ['memberIdentities/PES-000002'],
    effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: '2027-01-01', issuerRef: 'CF_ADMIN', approvalRef: 'APV',
    contentHash: 'e'.repeat(64), verifiedAt: Ts.fromMillis(now - 86400000 * 10), expiresAt: Ts.fromMillis(now - 1000)
  };
  a.equal(evalEnroll().status, 'EXPIRED');

  // 4. Valid attestation with coherent content auto-resolved (no explicitRef needed!)
  const okBody = { schemaVersion: 'regular-enrollment-content-v1', holderId: 'PES-000002', courseId: 'AGRONOMIA', referencePeriod: '2027/1' };
  const okHash = JSON.parse(h.domain.run('(x)=>f4Core_().hash(x.b)', { b: okBody }));
  h.docs['memberEvidenceContents/' + okHash] = okBody;
  h.docs['memberEvidenceAttestations/EV_OK'] = {
    schemaVersion: 'member-evidence-attestation-v13', id: 'EV_OK', revision: 1, active: true,
    kind: 'CADASTRAL_EVIDENCE', holderId: 'PES-000002', linkId: null, targetResourceIds: ['memberIdentities/PES-000002'],
    effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: '2027-06-01', issuerRef: 'CF_ADMIN', approvalRef: 'APV',
    contentHash: okHash, verifiedAt: Ts.fromMillis(now - 3600000), expiresAt: Ts.fromMillis(now + 86400000)
  };
  const ok = evalEnroll();
  a.equal(ok.status, 'VALID');
  a.equal(ok.evidenceRef, 'EV_OK');

  // 5. Explicit expired ref must NOT fall back to EV_OK!
  a.equal(evalEnroll({ explicitRef: 'EV_EXP' }).status, 'EXPIRED');
  a.equal(evalEnroll({ explicitRef: 'EV_OTHER' }).status, 'MISSING');

  // 6. Content course mismatch (with matching digest) -> NEEDS_REVIEW
  const mismatchBody = { schemaVersion: 'regular-enrollment-content-v1', holderId: 'PES-000002', courseId: 'ZOOTECNIA', referencePeriod: '2027/1' };
  const mismatchHash = JSON.parse(h.domain.run('(x)=>f4Core_().hash(x.b)', { b: mismatchBody }));
  h.docs['memberEvidenceContents/' + mismatchHash] = mismatchBody;
  h.docs['memberEvidenceAttestations/EV_OK'].contentHash = mismatchHash;
  a.equal(evalEnroll().status, 'NEEDS_REVIEW');
  h.docs['memberEvidenceAttestations/EV_OK'].contentHash = okHash;

  // 7. Missing content without explicit legacy rule -> NEEDS_REVIEW (never silently accepted!)
  delete h.docs['memberEvidenceContents/' + okHash];
  a.equal(evalEnroll().status, 'NEEDS_REVIEW');
  h.docs['memberEvidenceContents/' + okHash] = okBody;

  // 8. Inactive -> NEEDS_REVIEW
  h.docs['memberEvidenceAttestations/EV_OK'].active = false;
  a.equal(evalEnroll().status, 'NEEDS_REVIEW');

  // 9. Legacy non-v4 basis -> NOT_REQUIRED
  a.equal(JSON.parse(h.domain.run(
    '(x)=>f4MemberBoardEffects_().evaluateRegularEnrollment(p=>nodeTx.get(p).data(),nodeConfig,"PES-000002",{schemaVersion:"member-board-effect-basis-v3"},x.now,{})',
    { now }
  )).status, 'NOT_REQUIRED');
});
