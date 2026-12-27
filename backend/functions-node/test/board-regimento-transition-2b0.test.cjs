'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { fixture } = require('./institutional-fixture.cjs');
const { renderBoardProcedurePdf, VERSION: PDF_VERSION } = require('../src/board-procedure-pdf.cjs');
const { COMMAND_TYPES, READER_ROUTES } = require('../src/canonical-catalogs.cjs');

function addVerifiedNorm(h, id = 'NORM_RI_2026_11_26') {
  const norm = {
    schemaVersion: 'institutional-norm-version-v1',
    id,
    revision: 1,
    status: 'CURRENT',
    effectiveFrom: '2026-11-26',
    approvalRef: 'APV_' + id,
    immutableVersionRef: 'IMM_' + id
  };
  const approval = {
    schemaVersion: 'institutional-norm-approval-v1',
    id: 'APV_' + id,
    revision: 1,
    active: true,
    normId: id,
    immutableVersionRef: 'IMM_' + id
  };
  h.docs['institutionalNormVersions/' + id] = norm;
  h.docs['institutionalNormApprovals/APV_' + id] = approval;
  const hashes = JSON.parse(h.domain.run(
    '(x)=>({normHash:f4Core_().hash(f4Firestore_().encode(x.norm)),approvalHash:f4Core_().hash(f4Firestore_().encode(x.approval))})',
    { norm, approval }
  ));
  return {
    normPath: 'institutionalNormVersions/' + id,
    normHash: hashes.normHash,
    approvalHash: hashes.approvalHash
  };
}

function setupTransitionBoard(h) {
  const now = Date.parse('2026-12-26T15:00:00Z');
  h.now = now;
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  h.docs['memberGovernanceBoards/DIR_2026_2027'] = {
    schemaVersion: 'm1-memberGovernanceBoards-v1',
    id: 'DIR_2026_2027',
    revision: 1,
    origin: 'FIX',
    name: 'Diretoria Sintética 2026-2027',
    startDate: '2026-05-19',
    endDate: '2027-05-18'
  };
  h.docs['memberGovernanceTerms/TERM-001'] = {
    schemaVersion: 'm1-memberGovernanceTerms-v1',
    id: 'TERM-001',
    revision: 1,
    origin: 'FIX',
    name: 'Termo Sintético 2026-2027',
    startDate: '2026-05-19',
    endDate: '2027-05-18'
  };
  h.docs['memberGovernanceBoardTerms/BTERM_2026_01'] = {
    schemaVersion: 'm1-memberGovernanceBoardTerms-v1',
    id: 'BTERM_2026_01',
    revision: 1,
    origin: 'FIX',
    idDiretoria: 'DIR_2026_2027',
    idTermo: 'TERM-001',
    startDate: '2026-05-19',
    endDate: '2027-05-18'
  };
  h.docs['memberBoardHeads/DIR_2026_2027'] = {
    schemaVersion: 'm11-head-v1',
    id: 'DIR_2026_2027',
    kind: 'BOARD',
    revision: 1,
    paths: ['memberGovernanceBoards/DIR_2026_2027', 'memberGovernanceBoardTerms/BTERM_2026_01']
  };
  h.docs['memberRoleCatalog/CARGO_DIR_ADM'] = {
    schemaVersion: 'm1-memberRoleCatalog-v1',
    id: 'CARGO_DIR_ADM',
    revision: 1,
    origin: 'FIX',
    roleKey: 'DIRETOR_ADMINISTRATIVO',
    group: 'DIRETORIA',
    active: true
  };
  h.docs['memberRoleCatalog/CARGO_DIR_TMP'] = {
    schemaVersion: 'm1-memberRoleCatalog-v2',
    id: 'CARGO_DIR_TMP',
    revision: 1,
    origin: 'BOARD_PROCEDURE',
    roleKey: 'DIRETOR_TEMPORARIO',
    group: 'DIRETORIA',
    active: true,
    boardId: 'DIR_2026_2027',
    scopeKey: 'ADMINISTRACAO',
    procedureId: 'GOV_' + 'a'.repeat(32),
    name: 'Diretor de Projeto Sintético',
    startDate: '2026-10-01',
    endDate: '2027-05-18',
    advisoryAllowed: false
  };

  // Person 1: active DIRETOR_ADMINISTRATIVO ending 2027-05-18 (eligible for Art. 43)
  h.docs['memberFunctions/VIG_T1'] = {
    schemaVersion: 'm1-memberFunctions-v2',
    id: 'VIG_T1',
    revision: 1,
    origin: 'FIX',
    idPessoa: 'PES-000001',
    idVinculo: 'VINC-001',
    idCargo: 'CARGO_DIR_ADM',
    scopeKey: 'ADMINISTRACAO',
    idDiretoria: 'DIR_2026_2027',
    idTermo: 'TERM-001',
    startDate: '2026-05-19',
    endDatePlanned: '2027-05-18',
    endDateReal: null
  };
  h.docs['memberAggregateHeads/PES-000001'].paths = h.docs['memberAggregateHeads/PES-000001'].paths.filter((p) => !p.startsWith('memberFunctions/'));
  h.docs['memberAggregateHeads/PES-000001'].paths.push('memberFunctions/VIG_T1');

  // Person 2: ended before 2027-05-18 (must NEVER be resurrected by Art. 43)
  h.docs['memberFunctions/VIG_T2'] = {
    schemaVersion: 'm1-memberFunctions-v2',
    id: 'VIG_T2',
    revision: 1,
    origin: 'FIX',
    idPessoa: 'PES-000002',
    idVinculo: 'VINC-002',
    idCargo: 'CARGO_DIR_ADM',
    scopeKey: 'ADMINISTRACAO',
    idDiretoria: 'DIR_2026_2027',
    idTermo: 'TERM-001',
    startDate: '2026-05-19',
    endDatePlanned: '2027-05-18',
    endDateReal: '2027-03-01'
  };
  h.docs['memberAggregateHeads/PES-000002'].paths = h.docs['memberAggregateHeads/PES-000002'].paths.filter((p) => !p.startsWith('memberFunctions/'));
  h.docs['memberAggregateHeads/PES-000002'].paths.push('memberFunctions/VIG_T2');

  // Person 3: temporary office DIRETOR_TEMPORARIO ending 2027-05-18 (M6 scenario)
  h.docs['memberIdentities/PES-000003'] = { ...h.docs['memberIdentities/PES-000002'], id: 'PES-000003', idPessoa: 'PES-000003', displayName: 'Pessoa Sintética 3' };
  h.docs['memberLinks/VINC-003'] = { ...h.docs['memberLinks/VINC-002'], id: 'VINC-003', idPessoa: 'PES-000003', startDate: '2025-01-01', endDate: null };
  h.docs['memberPrivateProfiles/PES-000003'] = { ...h.docs['memberPrivateProfiles/PES-000002'], id: 'PES-000003', idPessoa: 'PES-000003' };
  h.docs['memberCurrentStates/PES-000003'] = { ...h.docs['memberCurrentStates/PES-000002'], idPessoa: 'PES-000003' };
  h.docs['memberPortalProfiles/PES-000003'] = { ...h.docs['memberPortalProfiles/PES-000002'], idPessoa: 'PES-000003' };
  h.docs['memberAuthzSubjects/PES-000003'] = { ...h.docs['memberAuthzSubjects/PES-000002'], idPessoa: 'PES-000003' };
  h.docs['memberFunctions/VIG_T3'] = {
    schemaVersion: 'm1-memberFunctions-v2',
    id: 'VIG_T3',
    revision: 1,
    origin: 'BOARD_PROCEDURE',
    idPessoa: 'PES-000003',
    idVinculo: 'VINC-003',
    idCargo: 'CARGO_DIR_TMP',
    scopeKey: 'ADMINISTRACAO',
    idDiretoria: 'DIR_2026_2027',
    idTermo: 'TERM-001',
    startDate: '2026-10-01',
    endDatePlanned: '2027-05-18',
    endDateReal: null
  };
  h.docs['memberAggregateHeads/PES-000003'] = {
    schemaVersion: 'm11-head-v1',
    id: 'PES-000003',
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/PES-000003', 'memberLinks/VINC-003', 'memberPrivateProfiles/PES-000003', 'memberFunctions/VIG_T3']
  };

  // Unresolved prior extraordinary extension (M7 scenario)
  h.docs['institutionalGovernanceDrafts/current'] = {
    revision: 1,
    records: [{
      id: 'GOV_PRIOR_UNRESOLVED',
      kind: 'BOARD_PROCEDURE',
      procedure: {
        type: 'EXTRAORDINARY_EXTENSION',
        boardId: 'DIR-001',
        target: { personId: 'PES-000001', functionId: 'VIG_T1', endDate: '2026-05-18' },
        enactment: { state: 'ENACTED', at: Date.parse('2026-01-01T12:00:00Z') }
      }
    }]
  };

  // Expiring policy for PES-000001 on 2027-05-19T04:00:00Z
  h.docs['memberAuthzPolicies/POL_DIR_ADM_SYN'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_DIR_ADM_SYN',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_APP',
    issuedAt: Ts.fromMillis(Date.parse('2026-05-19T04:00:00Z')),
    expiresAt: Ts.fromMillis(Date.parse('2027-05-19T04:00:00Z')),
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    fieldMasks: { PEOPLE_DIRECTORY_READ: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: ['DIR_2026_2027'], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: [], commandScopes: [] }
  };

  return addVerifiedNorm(h);
}

test('2B.0: verifyTransitionNorm enforces CURRENT status, SHA-256 hashes, active approval, and date', () => {
  const h = fixture('PRESIDENTE');
  const normRef = setupTransitionBoard(h);

  const ok = JSON.parse(h.domain.run(
    '(x)=>f4BoardTransition2026_().verifyTransitionNorm(p=>nodeTx.get(p).data(),x.m,x.now)',
    { m: { boardId: 'DIR_2026_2027', ...normRef }, now: h.now }
  ));
  a.equal(ok.norm.status, 'CURRENT');

  a.throws(() => h.domain.run(
    '(x)=>f4BoardTransition2026_().verifyTransitionNorm(p=>nodeTx.get(p).data(),x.m,x.now)',
    { m: { boardId: 'DIR_2026_2027', ...normRef, normHash: '0'.repeat(64) }, now: h.now }
  ), /TRANSITION_NORM_NOT_VERIFIED/);

  a.throws(() => h.domain.run(
    '(x)=>f4BoardTransition2026_().verifyTransitionNorm(p=>nodeTx.get(p).data(),x.m,x.now)',
    { m: { boardId: 'DIR_2026_2027', ...normRef }, now: Date.parse('2026-11-25T12:00:00Z') }
  ), /TRANSITION_NORM_NOT_VERIFIED/);

  h.docs['institutionalNormApprovals/APV_NORM_RI_2026_11_26'].active = false;
  a.throws(() => h.domain.run(
    '(x)=>f4BoardTransition2026_().verifyTransitionNorm(p=>nodeTx.get(p).data(),x.m,x.now)',
    { m: { boardId: 'DIR_2026_2027', ...normRef }, now: h.now }
  ), /TRANSITION_NORM_NOT_VERIFIED/);
});

test('2B.0: validateBoardCalendar and planNextBoard enforce 01/06-31/05 and stay planningOnly', () => {
  const h = fixture('PRESIDENTE');
  const normRef = setupTransitionBoard(h);
  const before = JSON.stringify(h.docs);

  const plan = JSON.parse(h.domain.run(
    '(x)=>f4BoardTransition2026_().planNextBoard(nodeTx,{clock:()=>x.now},x.m)',
    {
      now: h.now,
      m: {
        ...normRef,
        boardId: 'DIR_2027_2028',
        name: 'Diretoria Sintética 2027-2028',
        startDate: '2027-06-01',
        endDate: '2028-05-31',
        existingBoardIds: ['DIR_2026_2027']
      }
    }
  ));
  a.equal(plan.planningOnly, true);
  a.equal(plan.decoupledFromTerms, true);
  a.equal(plan.writes.length, 2);
  a.equal(JSON.stringify(h.docs), before);

  // Invalid calendar window (not 01/06-31/05)
  a.throws(() => h.domain.run(
    '(x)=>f4BoardTransition2026_().validateBoardCalendar(p=>nodeTx.get(p).data(),x.spec)',
    { spec: { boardId: 'BAD_1', name: 'Bad', startDate: '2027-05-19', endDate: '2028-05-18', existingBoardIds: [] } }
  ), /TERM_OUTSIDE_BOARD/);

  // Overlap with existing board extending into June 2027
  h.docs['memberGovernanceBoards/DIR_OVERLAP'] = {
    schemaVersion: 'm1-memberGovernanceBoards-v1',
    id: 'DIR_OVERLAP',
    revision: 1,
    origin: 'FIX',
    name: 'Diretoria Sobreposta',
    startDate: '2026-06-01',
    endDate: '2027-06-15'
  };
  a.throws(() => h.domain.run(
    '(x)=>f4BoardTransition2026_().validateBoardCalendar(p=>nodeTx.get(p).data(),x.spec)',
    { spec: { boardId: 'BAD_2', name: 'Bad', startDate: '2027-06-01', endDate: '2028-05-31', existingBoardIds: ['DIR_OVERLAP'] } }
  ), /FUNCTION_EXCLUSIVITY_CONFLICT/);
});

test('2B.0: simulateTransition and planTransition2026_2027 stay read-only and isolate M3/M6/M7', () => {
  const h = fixture('PRESIDENTE');
  const normRef = setupTransitionBoard(h);
  const before = JSON.stringify(h.docs);

  const sim = JSON.parse(h.domain.run(
    '(x)=>f4BoardTransition2026_().simulateTransition(p=>nodeTx.get(p).data(),x.opts)',
    {
      opts: {
        boardId: 'DIR_2026_2027',
        personIds: ['PES-000001', 'PES-000002', 'PES-000003'],
        policyIds: ['POL_DIR_ADM_SYN'],
        now: h.now
      }
    }
  ));
  a.equal(sim.planningOnly, true);
  a.equal(sim.boardTransition.transitionalDays, 13);

  const p1 = sim.people.find((x) => x.personId === 'PES-000001');
  const p2 = sim.people.find((x) => x.personId === 'PES-000002');
  const p3 = sim.people.find((x) => x.personId === 'PES-000003');

  // Art. 43 eligibility + M3 two scenarios + NOT an extraordinary extension
  a.equal(p1.eligibleForExtension, true);
  a.equal(p1.transitionalContinuity.countsAsExtraordinaryExtension, false);
  a.equal(p1.transitionalContinuity.legalBasis, 'ART_43_TRANSITORIA');
  a(p1.afterTransitionCountingMonths > p1.afterTransitionNotCountingMonths);
  a.equal(p1.policyRenewalRequired, true);
  a.deepEqual(p1.expiringPolicyIds, ['POL_DIR_ADM_SYN']);
  // M7 unresolved prior extraordinary grant
  a.equal(p1.priorExtensionsSummary.accountingState, 'RECONCILIATION_REQUIRED');
  a.equal(p1.priorExtensionsSummary.noArtificialBalanceReset, false);

  // Art. 43 NEVER resurrects an already ended function
  a.equal(p2.eligibleForExtension, false);
  a.equal(p2.extensionBlocker, 'NO_ACTIVE_FUNCTION_ENDING_2027_05_18');

  // M6 temporary office flagged explicitly
  a.equal(p3.temporaryOfficeFlag, true);
  a.equal(p3.temporaryOffice.requiresRoleCatalogExtension, true);

  // Plan without extendTemporaryRoleIds skips temporary office (M6 fail-closed)
  const planNoTmp = JSON.parse(h.domain.run(
    '(x)=>f4BoardTransition2026_().planTransition2026_2027(nodeTx,{clock:()=>x.now},x.m)',
    {
      now: h.now,
      m: {
        ...normRef,
        boardId: 'DIR_2026_2027',
        personIds: ['PES-000001', 'PES-000002', 'PES-000003'],
        operationIdPrefix: 'OP_2B0_PLAN',
        asOf: '2027-05-18',
        countTransitionalDaysInLimit: false
      }
    }
  ));
  a.equal(planNoTmp.planningOnly, true);
  a.equal(planNoTmp.v4ActivationDeferredTo2B1, false);
  a.equal(planNoTmp.requiresEligibilityRecheckOn, '2027-05-18');
  a.equal(planNoTmp.memberPlans.length, 1);
  a.equal(planNoTmp.memberPlans[0].personId, 'PES-000001');
  a.equal(planNoTmp.memberPlans[0].requiresV4Contract, true);
  a.equal(planNoTmp.roleWrites.length, 0);
  a.deepEqual(
    planNoTmp.skipped.map((s) => s.reason).sort(),
    ['NO_ACTIVE_OCCUPATION_ENDING_2027_05_18', 'TEMPORARY_ROLE_TERM_NOT_EXTENDED_IN_MANIFEST']
  );

  // Plan WITH extendTemporaryRoleIds includes planned roleWrite
  const planWithTmp = JSON.parse(h.domain.run(
    '(x)=>f4BoardTransition2026_().planTransition2026_2027(nodeTx,{clock:()=>x.now},x.m)',
    {
      now: h.now,
      m: {
        ...normRef,
        boardId: 'DIR_2026_2027',
        personIds: ['PES-000001', 'PES-000002', 'PES-000003'],
        operationIdPrefix: 'OP_2B0_PLAN2',
        asOf: '2027-05-18',
        countTransitionalDaysInLimit: true,
        extendTemporaryRoleIds: ['CARGO_DIR_TMP']
      }
    }
  ));
  a.equal(planWithTmp.memberPlans.length, 2);
  a.equal(planWithTmp.roleWrites.length, 1);
  a.equal(planWithTmp.roleWrites[0].data.endDate, '2027-05-31');

  // Strict zero-write guarantee
  a.equal(JSON.stringify(h.docs), before);
});

test('2B.0: M4 and M5 diagnostic evaluators stay planningOnly without inferring RGA or sliding deadlines', () => {
  const h = fixture('PRESIDENTE');
  setupTransitionBoard(h);

  const elig = JSON.parse(h.domain.run(
    '(x)=>f4BoardEligibility_().evaluateElectoralEligibility(p=>nodeTx.get(p).data(),x.inp)',
    {
      inp: {
        personId: 'PES-000002',
        roleKey: 'VICE_PRESIDENTE',
        boardId: 'NEXT_2027',
        cutoffDate: '2026-11-27',
        posseDate: '2027-06-01',
        now: h.now,
        basis: { agronomyCourseIds: ['AGRONOMIA'] }
      }
    }
  ));
  a.equal(elig.planningOnly, true);
  a.equal(elig.eligible, false);
  a(elig.reasons.some((r) => r.code === 'AGRONOMY_COURSE_REQUIRED'));
  a(elig.reasons.some((r) => r.code === 'ACADEMIC_SEMESTER_EVIDENCE_REQUIRED'));
  a(elig.ambiguityNotices.includes('ACADEMIC_SEMESTER_NOT_INFERRED_FROM_RGA'));

  const vacNoDate = JSON.parse(h.domain.run(
    '()=>f4BoardEligibility_().evaluateVacancy(p=>nodeTx.get(p).data(),"DIR_2026_2027","2026-12-26",[],null)'
  ));
  a.equal(vacNoDate.planningOnly, true);
  a.equal(vacNoDate.complementaryElectionRequired, true);
  a.equal(vacNoDate.complementaryElectionDeadline, null);
  a(vacNoDate.ambiguityNotices.includes('SENIORITY_CRITERION_AMBIGUOUS'));

  const vacWithDate = JSON.parse(h.domain.run(
    '()=>f4BoardEligibility_().evaluateVacancy(p=>nodeTx.get(p).data(),"DIR_2026_2027","2026-12-26",[],"2026-12-01")'
  ));
  a.equal(vacWithDate.complementaryElectionDeadline, '2026-12-31');
});

test('2B.0: invariance proof — zero authz/command/role/v4/PDF changes and Portal v14 key parity', async () => {
  const h = fixture('PRESIDENTE');
  a.equal(PDF_VERSION, 'GEAPA_BOARD_PROCEDURE_PDF_3');

  // No new commands or routes registered
  const allCmds = [...COMMAND_TYPES];
  const allRoutes = [...READER_ROUTES];
  a(!allCmds.some((c) => /transition|regimento|substitut/i.test(c)));
  a(!allRoutes.some((r) => /transition|regimento|substitut/i.test(r)));

  const roles = JSON.parse(h.domain.run('()=>f4MemberContracts_().roles'));
  a.equal(roles.DIRETOR_FINANCEIRO[0], 'DIRETORIA');
  a.equal(roles.DIRETOR_FINANCEIRO[1], 'FINANCAS');
  a.equal(roles.TESOUREIRO[0], 'DIRETORIA');
  a.equal(roles.TESOUREIRO[1], 'FINANCAS');

  const memberCmds = Object.keys(JSON.parse(h.domain.run('()=>f4MemberCommandCatalog_().types')));
  a(!memberCmds.some((c) => /transition|regimento|substitut/i.test(c)));

  // Onda 2B.2: m1-memberFunctions-v4 is now active strictly with idTermo === null
  a.doesNotThrow(() => h.domain.run(`()=>{
    const M=f4MemberModel_(true,nodeTx.get('memberAuthorityControl/MEMBERS').data());
    const v4={...nodeTx.get('memberFunctions/VIG-001').data(),schemaVersion:'m1-memberFunctions-v4',idTermo:null,occupationId:'VIG-001',cancelled:false};
    M.validate('memberFunctions',v4,{'memberRoleCatalog/CARGO-001':nodeTx.get('memberRoleCatalog/CARGO-001').data()});
  }`));
  // Non-null idTermo is rejected on m1-memberFunctions-v4
  a.throws(() => h.domain.run(`()=>{
    const M=f4MemberModel_(true,nodeTx.get('memberAuthorityControl/MEMBERS').data());
    const bad={...nodeTx.get('memberFunctions/VIG-001').data(),schemaVersion:'m1-memberFunctions-v4',idTermo:'TERM-001',occupationId:'VIG-001',cancelled:false};
    M.validate('memberFunctions',bad,{'memberRoleCatalog/CARGO-001':nodeTx.get('memberRoleCatalog/CARGO-001').data()});
  }`));

  // Contract key parity: always verify Core's frozen v14 contract keys;
  // also verify cross-repo Portal decoder when a v14 Portal build is available.
  const expectedFnKeys = ['endDatePlanned', 'endDateReal', 'group', 'idDiretoria', 'idPessoa', 'idTermo', 'idVigencia', 'roleKey', 'scopeKey', 'startDate'];
  const coreFnKeys = JSON.parse(h.domain.run('()=>f4MemberContracts_().dtoFields')).sort();
  a.deepEqual(coreFnKeys, expectedFnKeys);

  const envPortalPath = process.env.GEAPA_PORTAL_M12_DTOS;
  const candidates = envPortalPath
    ? (envPortalPath === '__NONE__' ? [] : [envPortalPath])
    : [
        path.resolve(__dirname, '../../../../geapa-portal-pr-onda-2b1/dist/dev/assets/act-command/m12-dtos.mjs'),
        path.resolve(__dirname, '../../../../geapa-portal/dist/dev/assets/act-command/m12-dtos.mjs')
      ];
  const portalM12Path = candidates.find((p) => fs.existsSync(p));
  if (portalM12Path) {
    const portalM12 = await import(pathToFileURL(portalM12Path).href);
    const v14Model = portalM12.models?.['safe-member-function-v14'];
    if (v14Model) {
      const portalV14Keys = Object.keys(v14Model).sort();
      a.deepEqual(portalV14Keys, coreFnKeys);
    }
  }
});
