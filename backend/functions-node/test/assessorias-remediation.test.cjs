'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const root = path.resolve(__dirname, '../../..');

function harness(fixedNow = Date.parse('2026-11-18T12:00:00-04:00')) {
  const h = require('./institutional-fixture.cjs').fixture('PRESIDENTE');
  h.now = fixedNow;
  for (const file of [
    'shared/core/10_shared_core.gs',
    'institutional/211_board_procedures.gs',
    'institutional/206_institutional_governance.gs',
    'members/108_member_board_effects.gs',
    'members/122_member_grant_delegation_interface.gs'
  ]) {
    vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), h.domain.context);
  }
  const c = {
    boardProcedures: {
      enabled: true,
      actions: ['BP_CREATE', 'BP_ENACT', 'BP_ADVISOR_UPDATE', 'BP_CANCEL'],
      boardIds: ['DIR-001'],
      targetPersonIds: ['PES-000001', 'PES-000002', 'PES-000003', 'PES-000004', 'PES-000005'],
      types: ['ADVISOR_APPOINTMENT', 'ADVISOR_END'],
      earlyCloseTypes: [],
      effectEvidenceByType: { ADVISOR_APPOINTMENT: 'SYN_BASIS', ADVISOR_END: 'SYN_BASIS' }
    }
  };
  const run = (code, x = {}) => JSON.parse(h.domain.run(code, { ...x, c, now: h.now }));
  const makeAuth = (personId, dirs) => ({ actor: { actor: { h: { id: personId } }, derived: { currentDirectors: dirs } } });
  const makeCaller = (personId, dirs) => ({ actor: { h: { id: personId } }, derived: { currentDirectors: dirs }, control: h.docs['memberAuthorityControl/MEMBERS'] });

  // Seed ADM director (PES-000002), COM director (PES-000003), active advisor (PES-000004), historical advisor (PES-000005)
  const baseRole = h.docs['memberRoleCatalog/CARGO-001'];
  const baseId = h.docs['memberIdentities/PES-000001'];
  const baseLink = h.docs['memberLinks/VINC-001'];
  const baseFn = h.docs['memberFunctions/VIG-001'];
  h.docs['memberRoleCatalog/CARGO-ADM'] = { ...baseRole, id: 'CARGO-ADM', revision: 1, roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
  h.docs['memberRoleCatalog/CARGO-COM'] = { ...baseRole, id: 'CARGO-COM', revision: 1, roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', active: true };
  h.docs['memberRoleCatalog/CARGO-ADV-ADM'] = { ...baseRole, id: 'CARGO-ADV-ADM', revision: 1, roleKey: 'ASSESSOR_ADMINISTRATIVO', group: 'ASSESSORIA', active: true };
  h.docs['memberRoleCatalog/CARGO-VP'] = { ...baseRole, id: 'CARGO-VP', revision: 1, roleKey: 'VICE_PRESIDENTE', group: 'DIRETORIA', active: true };

  h.docs['memberGovernanceBoards/DIR-001'].endDate = '2027-06-30';
  h.docs['memberLinks/VINC-002'].endDate = '2027-06-30';

  const seedPerson = (id, name, state, linkId, fnDoc) => {
    h.docs['memberIdentities/' + id] = { ...baseId, id, idPessoa: id, revision: 1, displayName: name, active: true, technicalAccount: false };
    h.docs['memberLinks/' + linkId] = { ...baseLink, id: linkId, idPessoa: id, revision: 1, type: state, startDate: '2026-01-01', endDate: '2027-06-30' };
    h.docs['memberCurrentStates/' + id] = { id, state, blocked: false };
    h.docs['memberAuthzSubjects/' + id] = { id, revision: 1, active: true, authzEpoch: 1 };
    const paths = ['memberIdentities/' + id, 'memberLinks/' + linkId];
    if (fnDoc) {
      h.docs['memberFunctions/' + fnDoc.id] = fnDoc;
      paths.push('memberFunctions/' + fnDoc.id);
    }
    h.docs['memberAggregateHeads/' + id] = { schemaVersion: 'm11-head-v1', id, kind: 'PERSON', revision: 1, paths };
  };

  seedPerson('PES-000002', 'Diretor ADM Sintético', 'MEMBRO_EFETIVO', 'VINC-002', {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG-ADM', revision: 1, origin: 'BOARD_PROCEDURE', occupationId: 'VIG-ADM', cancelled: false,
    idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO-ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: null,
    startDate: '2026-07-01', endDatePlanned: '2027-06-30', endDateReal: null
  });
  seedPerson('PES-000003', 'Diretor COM Sintético', 'MEMBRO_EFETIVO', 'VINC-003', {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG-COM', revision: 1, origin: 'BOARD_PROCEDURE', occupationId: 'VIG-COM', cancelled: false,
    idPessoa: 'PES-000003', idVinculo: 'VINC-003', idCargo: 'CARGO-COM', scopeKey: 'COMUNICACAO', idDiretoria: 'DIR-001', idTermo: null,
    startDate: '2026-07-01', endDatePlanned: '2027-06-30', endDateReal: null
  });
  seedPerson('PES-000004', 'Assessor Atual Sintético', 'MEMBRO_EFETIVO', 'VINC-004', {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG-ADV-CUR', revision: 1, origin: 'BOARD_PROCEDURE', occupationId: 'VIG-ADV-CUR', cancelled: false,
    idPessoa: 'PES-000004', idVinculo: 'VINC-004', idCargo: 'CARGO-ADV-ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: null,
    startDate: '2026-11-01', endDatePlanned: '2027-06-30', endDateReal: null
  });
  seedPerson('PES-000005', 'Assessor Histórico Sintético', 'MEMBRO_EFETIVO', 'VINC-005', {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG-ADV-HIST', revision: 1, origin: 'BOARD_PROCEDURE', occupationId: 'VIG-ADV-HIST', cancelled: false,
    idPessoa: 'PES-000005', idVinculo: 'VINC-005', idCargo: 'CARGO-ADV-ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: null,
    startDate: '2026-08-01', endDatePlanned: '2027-06-30', endDateReal: null
  });

  // Historical ended ADM director (ex-director) & future ADM director
  h.docs['memberFunctions/VIG-ADM-OLD'] = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG-ADM-OLD', revision: 1, origin: 'BOARD_PROCEDURE', occupationId: 'VIG-ADM-OLD', cancelled: false,
    idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO-ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: null,
    startDate: '2026-01-01', endDatePlanned: '2026-06-30', endDateReal: '2026-06-30'
  };
  h.docs['memberFunctions/VIG-ADM-FUT'] = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG-ADM-FUT', revision: 1, origin: 'BOARD_PROCEDURE', occupationId: 'VIG-ADM-FUT', cancelled: false,
    idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO-ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: null,
    startDate: '2027-01-10', endDatePlanned: '2027-06-30', endDateReal: null
  };

  h.docs['institutionalGovernanceDrafts/current'] = {
    schemaVersion: 'institutional-governance-drafts-v1',
    revision: 1,
    records: [
      {
        id: 'GOV_' + '1'.repeat(32),
        kind: 'BOARD_PROCEDURE',
        revision: 1,
        title: 'Nomeação de assessor Administrativa · Assessor Atual Sintético',
        procedure: {
          type: 'ADVISOR_APPOINTMENT',
          boardId: 'DIR-001',
          state: 'RECORDED',
          target: {
            personId: 'PES-000004',
            responsibleFunctionId: 'VIG-ADM',
            attributions: ['ADM_MINUTES_DRAFT', 'ADM_DOCUMENTS'],
            purpose: 'Apoiar atividades administrativas da área.',
            duties: 'Apoio à redação de minutas de atas; Organização de documentos institucionais'
          },
          enactment: { state: 'ENACTED', functionId: 'VIG-ADV-CUR', at: h.now - 10000 }
        }
      }
    ]
  };

  return { ...h, c, run, makeAuth, makeCaller };
}

test('resolveAdvisorResponsibility distinguishes active, unlinked, ambiguous, ended, future, and area mismatch', () => {
  const h = harness();
  const resolve = (fn, records = h.docs['institutionalGovernanceDrafts/current'].records) =>
    h.run('(x)=>f4BoardProcedures_().resolveAdvisorResponsibility(p=>nodeTx.get(p).data(),x.records,x.fn,"DIR-001",x.now)', { fn, records });

  // Active appointed advisor
  const rActive = resolve({ id: 'VIG-ADV-CUR', scopeKey: 'ADMINISTRACAO' });
  a.equal(rActive.status, 'LINKED_ACTIVE');
  a.equal(rActive.responsibleFunctionId, 'VIG-ADM');
  a.equal(rActive.responsiblePersonId, 'PES-000002');

  // Historical unlinked advisor (same area alone does NOT authorize!)
  const rHist = resolve({ id: 'VIG-ADV-HIST', scopeKey: 'ADMINISTRACAO' });
  a.equal(rHist.status, 'UNLINKED_HISTORICAL');
  a.equal(rHist.reasonCode, 'ADVISOR_APPOINTMENT_RECORD_MISSING');
  a.equal(rHist.responsibleFunctionId, null);

  // Ambiguous: conflicting record vs memberFunctions.responsibleFunctionId
  h.docs['memberFunctions/VIG-ADV-CUR'].responsibleFunctionId = 'VIG-COM';
  const rAmb = resolve({ id: 'VIG-ADV-CUR', scopeKey: 'ADMINISTRACAO' });
  a.equal(rAmb.status, 'AMBIGUOUS');
  a.equal(rAmb.reasonCode, 'ADVISOR_RESPONSIBILITY_AMBIGUOUS');
  delete h.docs['memberFunctions/VIG-ADV-CUR'].responsibleFunctionId;

  // Area mismatch on non-president
  const rMismatch = resolve({ id: 'VIG-ADV-CUR', scopeKey: 'ADMINISTRACAO' }, [
    { id: 'GOV_M', procedure: { type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', target: { responsibleFunctionId: 'VIG-COM' }, enactment: { state: 'ENACTED', functionId: 'VIG-ADV-CUR' } } }
  ]);
  a.equal(rMismatch.status, 'AMBIGUOUS');
  a.equal(rMismatch.reasonCode, 'RESPONSIBLE_AREA_MISMATCH');

  // Ex-director (ended responsible function)
  const rEnded = resolve({ id: 'VIG-ADV-HIST', scopeKey: 'ADMINISTRACAO' }, [
    { id: 'GOV_E', procedure: { type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', target: { responsibleFunctionId: 'VIG-ADM-OLD' }, enactment: { state: 'ENACTED', functionId: 'VIG-ADV-HIST' } } }
  ]);
  a.equal(rEnded.status, 'RESPONSIBLE_ENDED');
  a.equal(rEnded.reasonCode, 'RESPONSIBLE_FUNCTION_ENDED');

  // Future holder
  const rFut = resolve({ id: 'VIG-ADV-HIST', scopeKey: 'ADMINISTRACAO' }, [
    { id: 'GOV_F', procedure: { type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', target: { responsibleFunctionId: 'VIG-ADM-FUT' }, enactment: { state: 'ENACTED', functionId: 'VIG-ADV-HIST' } } }
  ]);
  a.equal(rFut.status, 'RESPONSIBLE_NOT_YET_ACTIVE');
  a.equal(rFut.reasonCode, 'RESPONSIBLE_FUNCTION_FUTURE');

  // Missing responsible function
  const rMiss = resolve({ id: 'VIG-ADV-HIST', scopeKey: 'ADMINISTRACAO' }, [
    { id: 'GOV_X', procedure: { type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', target: { responsibleFunctionId: 'VIG-DOES-NOT-EXIST' }, enactment: { state: 'ENACTED', functionId: 'VIG-ADV-HIST' } } }
  ]);
  a.equal(rMiss.status, 'RESPONSIBLE_FUNCTION_MISSING');
});

test('BP_ADVISOR_UPDATE and BP_CREATE(ADVISOR_END) prevent orphan acts and respect roles', () => {
  const h = harness();
  const v = h.docs['institutionalGovernanceDrafts/current'];
  const admAuth = h.makeAuth('PES-000002', [{ idDiretoria: 'DIR-001', idVigencia: 'VIG-ADM', roleKey: 'DIRETOR_ADMINISTRATIVO', scopeKey: 'ADMINISTRACAO' }]);
  const comAuth = h.makeAuth('PES-000003', [{ idDiretoria: 'DIR-001', idVigencia: 'VIG-COM', roleKey: 'DIRETOR_COMUNICACAO', scopeKey: 'COMUNICACAO' }]);
  const presAuth = h.makeAuth('PES-000001', [{ idDiretoria: 'DIR-001', idVigencia: 'VIG-001', roleKey: 'PRESIDENTE', scopeKey: 'PRESIDENCIA' }]);

  const callTrans = (input, auth) =>
    h.run('(x)=>f4BoardProcedures_().transition(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"U",expiresAt:x.now+60000},clock:()=>x.now,operationId:"b".repeat(32)},x.input,x.v,x.auth,x.c)', { input, v, auth });

  // ADM director cannot update or create ADVISOR_END for historical unlinked advisor -> ADVISOR_RESPONSIBILITY_UNRESOLVED (NO orphan!)
  a.throws(() => callTrans({
    action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: '',
    update: { boardId: 'DIR-001', personId: 'PES-000005', functionId: 'VIG-ADV-HIST', attributions: ['ADM_DOCUMENTS'] }
  }, admAuth), /ADVISOR_RESPONSIBILITY_UNRESOLVED/);

  a.throws(() => callTrans({
    action: 'BP_CREATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: '',
    proposal: { type: 'ADVISOR_END', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000005', functionId: 'VIG-ADV-HIST', endDate: '2026-11-18', reason: 'TEAM_REORGANIZATION' } }
  }, admAuth), /ADVISOR_RESPONSIBILITY_UNRESOLVED/);

  // COM director (other area) denied on linked ADM advisor
  a.throws(() => callTrans({
    action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: '',
    update: { boardId: 'DIR-001', personId: 'PES-000004', functionId: 'VIG-ADV-CUR', attributions: ['ADM_DOCUMENTS'] }
  }, comAuth), /AUTHORIZATION_DENIED/);

  // Own ADM director can update linked advisor
  const updOk = callTrans({
    action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: '',
    update: { boardId: 'DIR-001', personId: 'PES-000004', functionId: 'VIG-ADV-CUR', attributions: ['ADM_DOCUMENTS'] }
  }, admAuth);
  a.equal(updOk.next.procedure.type, 'ADVISOR_UPDATE');

  // President cannot intervene without reason >= 10 chars, CAN intervene WITH justification
  a.throws(() => callTrans({
    action: 'BP_CREATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: '',
    proposal: { type: 'ADVISOR_END', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000005', functionId: 'VIG-ADV-HIST', endDate: '2026-11-18', reason: 'TEAM_REORGANIZATION' } }
  }, presAuth), /COMMAND_PAYLOAD_INVALID/);

  const presEnd = callTrans({
    action: 'BP_CREATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: 'Intervenção presidencial para regularizar assessoria histórica.',
    proposal: { type: 'ADVISOR_END', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000005', functionId: 'VIG-ADV-HIST', endDate: '2026-11-18', reason: 'TEAM_REORGANIZATION' } }
  }, presAuth);
  a.equal(presEnd.next.procedure.type, 'ADVISOR_END');
  a.equal(presEnd.next.procedure.presidentialIntervention.actorPersonId, 'PES-000001');
});

test('advisorsView returns human labels, effective grantSummary, and hides details from non-responsible directors', () => {
  const h = harness();
  // Seed 4 grants on PES-000004/VIG-ADV-CUR: 1 effective v14, 1 suspended, 1 expired, 1 revoked
  h.docs['memberExplicitGrantIndexes/PES-000004'] = { grantIds: ['G_EFF', 'G_SUSP', 'G_EXP', 'G_REV'] };
  h.docs['memberAuthBindings/UID_ADV'] = { uid: 'UID_ADV', idPessoa: 'PES-000004', active: true, bindingVersion: 1, revision: 1, sourceRevision: 1 };
  h.docs['memberExplicitGrants/G_EFF'] = {
    schemaVersion: 'member-explicit-grant-v14', id: 'G_EFF', revision: 1, active: true,
    grantKind: 'ADVISOR_DELEGATION', origin: 'PORTAL_DELEGATION', approvalRef: 'APR_SYN_1',
    grantorPersonId: 'PES-000002', grantorFunctionId: 'VIG-ADM', grantorRoleKey: 'DIRETOR_ADMINISTRATIVO', boardId: 'DIR-001',
    granteeUid: 'UID_ADV', granteePersonId: 'PES-000004', granteeFunctionId: 'VIG-ADV-CUR', granteeBindingVersion: 1, granteeSubjectEpoch: 1,
    eligibleMemberStates: ['MEMBRO_EFETIVO'], scopeKeys: ['ADMINISTRACAO'], capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'],
    grantScopeMode: 'DOCUMENT', targetAreaScopeKey: 'ADMINISTRACAO',
    targets: { allowedResources: ['institutionalGovernanceMinutes/GOV_' + 'a'.repeat(32)], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['ADMINISTRACAO'] },
    subdelegable: false, sourceGrantId: null, issuedAt: h.now - 1000, expiresAt: h.now + 86400000 * 30,
    revokedAt: null, revokedReason: null, advisorConfirmationState: null
  };
  h.docs['memberExplicitGrants/G_SUSP'] = { id: 'G_SUSP', schemaVersion: 'member-explicit-grant-v14', revision: 1, active: true, suspended: true, revokedAt: null, granteePersonId: 'PES-000004', granteeFunctionId: 'VIG-ADV-CUR', capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], expiresAt: h.now + 86400000 * 30 };
  h.docs['memberExplicitGrants/G_EXP'] = { id: 'G_EXP', schemaVersion: 'member-explicit-grant-v14', revision: 1, active: true, suspended: false, revokedAt: null, granteePersonId: 'PES-000004', granteeFunctionId: 'VIG-ADV-CUR', capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], expiresAt: h.now - 1000 };
  h.docs['memberExplicitGrants/G_REV'] = { id: 'G_REV', schemaVersion: 'member-explicit-grant-v14', revision: 1, active: false, suspended: false, revokedAt: h.now - 1000, granteePersonId: 'PES-000004', granteeFunctionId: 'VIG-ADV-CUR', capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], expiresAt: h.now + 86400000 * 30 };

  const admView = h.run('(x)=>f4BoardProcedures_().advisorsView(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"U",expiresAt:x.now+60000},clock:()=>x.now},["DIR-001"],["PES-000004","PES-000005"],x.caller)', {
    caller: h.makeCaller('PES-000002', [{ idDiretoria: 'DIR-001', idVigencia: 'VIG-ADM', roleKey: 'DIRETOR_ADMINISTRATIVO', scopeKey: 'ADMINISTRACAO' }])
  });

  const cur = admView.find((x) => x.functionId === 'VIG-ADV-CUR');
  const hist = admView.find((x) => x.functionId === 'VIG-ADV-HIST');
  a.equal(cur.roleLabel, 'Assessor Administrativo');
  a.deepEqual(cur.attributionLabels, ['Apoio à redação de minutas de atas', 'Organização de documentos institucionais']);
  a.equal(cur.attributionsSpecified, true);
  a.equal(cur.isHistoricalRecord, false);
  a.equal(cur.grantSummary.status, 'OK');
  a.deepEqual(cur.grantSummary, { status: 'OK', totalRegistered: 4, effectiveAuthorized: 1, suspended: 1, expired: 1, revoked: 1 });
  a.equal(cur.activeGrantsCount, 1);
  a.equal(cur.contextualActions.includes('ADVISOR_UPDATE'), true);

  a.equal(hist.attributionsSpecified, false);
  a.equal(hist.isHistoricalRecord, true);
  a.equal(hist.responsibilityStatus, 'UNLINKED_HISTORICAL');
  a.equal(hist.grantSummary.status, 'RESTRICTED');
  a.equal(hist.activeGrantsCount, null);
  a.equal(hist.activeGrants.length, 0);
  a.equal(hist.contextualActions.length, 0);

  // Non-responsible COM director sees RESTRICTED and null count (NEVER 0!)
  const comView = h.run('(x)=>f4BoardProcedures_().advisorsView(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"U",expiresAt:x.now+60000},clock:()=>x.now},["DIR-001"],["PES-000004"],x.caller)', {
    caller: h.makeCaller('PES-000003', [{ idDiretoria: 'DIR-001', idVigencia: 'VIG-COM', roleKey: 'DIRETOR_COMUNICACAO', scopeKey: 'COMUNICACAO' }])
  });
  a.equal(comView[0].grantSummary.status, 'RESTRICTED');
  a.equal(comView[0].activeGrantsCount, null);
  a.deepEqual(comView[0].activeGrants, []);
  a.deepEqual(comView[0].contextualActions, []);

  // Malformed grant evaluation yields UNAVAILABLE and null count (NEVER 0!)
  h.docs['memberExplicitGrants/G_BAD'] = { id: 'G_BAD', schemaVersion: 'member-explicit-grant-v14', active: true, suspended: false, revokedAt: null, granteePersonId: 'PES-000004', granteeFunctionId: 'VIG-ADV-CUR', expiresAt: h.now + 86400000 };
  h.docs['memberExplicitGrantIndexes/PES-000004'] = { grantIds: ['G_BAD'] };
  const badView = h.run('(x)=>f4BoardProcedures_().advisorsView(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"U",expiresAt:x.now+60000},clock:()=>x.now},["DIR-001"],["PES-000004"],x.caller)', {
    caller: h.makeCaller('PES-000002', [{ idDiretoria: 'DIR-001', idVigencia: 'VIG-ADM', roleKey: 'DIRETOR_ADMINISTRATIVO', scopeKey: 'ADMINISTRACAO' }])
  });
  a.equal(badView[0].grantSummary.status, 'UNAVAILABLE');
  a.equal(badView[0].activeGrantsCount, null);
});

test('collectAdvisorDependentGrants handles attribution removal, tenure shortening, and preserves independent grants', () => {
  const h = harness();
  // Dependent grant revocation & clamping while preserving independent grants
  h.docs['memberExplicitGrantIndexes/PES-000004'] = { grantIds: ['GR_DEP_ATTR', 'GR_DEP_TIME', 'GR_IND'] };
  h.docs['memberExplicitGrants/GR_DEP_ATTR'] = { id: 'GR_DEP_ATTR', active: true, granteePersonId: 'PES-000004', granteeFunctionId: 'VIG-ADV-CUR', capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], expiresAt: Date.parse('2027-06-30T23:59:59Z') };
  h.docs['memberExplicitGrants/GR_DEP_TIME'] = { id: 'GR_DEP_TIME', active: true, granteePersonId: 'PES-000004', granteeFunctionId: 'VIG-ADV-CUR', capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], expiresAt: Date.parse('2027-06-30T23:59:59Z') };
  h.docs['memberExplicitGrants/GR_IND'] = { id: 'GR_IND', active: true, granteePersonId: 'PES-000004', granteeFunctionId: 'OTHER_FN', capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], expiresAt: Date.parse('2027-06-30T23:59:59Z') };

  const affectedRemove = h.run('(x)=>f4BoardProcedures_().collectAdvisorDependentGrants(p=>nodeTx.get(p).data(),"PES-000004","VIG-ADV-CUR",{endDate:"2027-06-30",attributions:["ADM_DOCUMENTS"]},x.now,{endDate:"2027-06-30",attributions:["ADM_MINUTES_DRAFT","ADM_DOCUMENTS"]})');
  a.equal(affectedRemove.length, 2);
  a.ok(affectedRemove.every((g) => g.updateAction === 'REVOKE_ATTR_REMOVED'));
  a.ok(!affectedRemove.some((g) => g.id === 'GR_IND'));

  const affectedClamp = h.run('(x)=>f4BoardProcedures_().collectAdvisorDependentGrants(p=>nodeTx.get(p).data(),"PES-000004","VIG-ADV-CUR",{endDate:"2027-02-28",attributions:["ADM_MINUTES_DRAFT"]},x.now,{endDate:"2027-06-30",attributions:["ADM_MINUTES_DRAFT"]})');
  a.equal(affectedClamp.length, 2);
  a.ok(affectedClamp.every((g) => g.updateAction === 'CLAMP_EXPIRY'));

  // Human role & attribution label helpers (no raw enum tokens)
  const roleLabel = h.run('()=>f4BoardProcedures_().advisorRoleLabel("ADMINISTRACAO")');
  const attrLabel = h.run('()=>f4BoardProcedures_().advisorAttributionLabel("ADMINISTRACAO","ADM_MINUTES_DRAFT")');
  a.equal(roleLabel, 'Assessor Administrativo');
  a.equal(attrLabel, 'Apoio à redação de minutas de atas');
});

test('attaching valid responsibleFunctionId resolves historical advisor consistently without altering dates or fabricating appointment', () => {
  const h = harness();
  const v = h.docs['institutionalGovernanceDrafts/current'];
  const admAuth = h.makeAuth('PES-000002', [{ idDiretoria: 'DIR-001', idVigencia: 'VIG-ADM', roleKey: 'DIRETOR_ADMINISTRATIVO', scopeKey: 'ADMINISTRACAO' }]);
  const comAuth = h.makeAuth('PES-000003', [{ idDiretoria: 'DIR-001', idVigencia: 'VIG-COM', roleKey: 'DIRETOR_COMUNICACAO', scopeKey: 'COMUNICACAO' }]);
  const admCaller = h.makeCaller('PES-000002', [{ idDiretoria: 'DIR-001', idVigencia: 'VIG-ADM', roleKey: 'DIRETOR_ADMINISTRATIVO', scopeKey: 'ADMINISTRACAO' }]);
  const comCaller = h.makeCaller('PES-000003', [{ idDiretoria: 'DIR-001', idVigencia: 'VIG-COM', roleKey: 'DIRETOR_COMUNICACAO', scopeKey: 'COMUNICACAO' }]);

  const resolveHist = () => h.run('(x)=>f4BoardProcedures_().resolveAdvisorResponsibility(p=>nodeTx.get(p).data(),x.records,x.fn,"DIR-001",x.now)', {
    fn: h.docs['memberFunctions/VIG-ADV-HIST'], records: v.records
  });
  const callTrans = (input, auth) =>
    h.run('(x)=>f4BoardProcedures_().transition(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"U",expiresAt:x.now+60000},clock:()=>x.now,operationId:"c".repeat(32)},x.input,x.v,x.auth,x.c)', { input, v, auth });
  const viewHist = (caller) => h.run('(x)=>f4BoardProcedures_().advisorsView(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"U",expiresAt:x.now+60000},clock:()=>x.now},["DIR-001"],["PES-000005"],x.caller)', { caller })[0];

  // Before remediation evidence: UNLINKED_HISTORICAL and blocked on update/end
  a.equal(resolveHist().status, 'UNLINKED_HISTORICAL');
  a.throws(() => callTrans({
    action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: '',
    update: { boardId: 'DIR-001', personId: 'PES-000005', functionId: 'VIG-ADV-HIST', attributions: ['ADM_DOCUMENTS'] }
  }, admAuth), /ADVISOR_RESPONSIBILITY_UNRESOLVED/);
  a.throws(() => callTrans({
    action: 'BP_CREATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: '',
    proposal: { type: 'ADVISOR_END', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000005', functionId: 'VIG-ADV-HIST', endDate: '2026-11-18', reason: 'TEAM_REORGANIZATION' } }
  }, admAuth), /ADVISOR_RESPONSIBILITY_UNRESOLVED/);

  // Attach valid evidence via an ENACTED ADVISOR_APPOINTMENT record OR verify schema rejection on raw memberFunctions-v4
  const origStart = h.docs['memberFunctions/VIG-ADV-HIST'].startDate;
  const origEnd = h.docs['memberFunctions/VIG-ADV-HIST'].endDatePlanned;
  // First prove raw field responsibleFunctionId on m1-memberFunctions-v4 violates exact member contracts (so offline remediation MUST NOT write that field!)
  h.docs['memberFunctions/VIG-ADV-HIST'].responsibleFunctionId = 'VIG-ADM';
  a.throws(() => viewHist(admCaller), /SCHEMA_INVALID/, 'Raw responsibleFunctionId on m1-memberFunctions-v4 must fail strict schema');
  delete h.docs['memberFunctions/VIG-ADV-HIST'].responsibleFunctionId;

  // Now attach valid canonical evidence record in institutionalGovernanceDrafts/current preserving exact original dates
  v.records.push({
    id: 'GOV_' + '9'.repeat(32),
    kind: 'BOARD_PROCEDURE',
    revision: 1,
    title: 'Vínculo documental sintético de assessoria histórica',
    procedure: {
      type: 'ADVISOR_APPOINTMENT',
      boardId: 'DIR-001',
      state: 'RECORDED',
      target: {
        personId: 'PES-000005',
        responsibleFunctionId: 'VIG-ADM',
        attributions: ['ADM_DOCUMENTS'],
        purpose: 'Evidência documental sintética para regularização de responsabilidade.',
        duties: 'Organização de documentos institucionais'
      },
      enactment: { state: 'ENACTED', functionId: 'VIG-ADV-HIST', at: h.now - 5000 }
    }
  });
  a.equal(h.docs['memberFunctions/VIG-ADV-HIST'].startDate, origStart);
  a.equal(h.docs['memberFunctions/VIG-ADV-HIST'].endDatePlanned, origEnd);

  // Resolver, advisorsView, BP_ADVISOR_UPDATE and BP_CREATE(ADVISOR_END) all consistently allow PES-000002 and deny PES-000003
  const after = resolveHist();
  a.equal(after.status, 'LINKED_ACTIVE');
  a.equal(after.responsibleFunctionId, 'VIG-ADM');
  a.equal(after.responsiblePersonId, 'PES-000002');
  a.equal(viewHist(admCaller).responsibilityStatus, 'LINKED_ACTIVE');
  a.ok(viewHist(admCaller).contextualActions.includes('ADVISOR_UPDATE'));
  a.equal(viewHist(comCaller).grantSummary.status, 'RESTRICTED');
  a.deepEqual(viewHist(comCaller).contextualActions, []);

  a.equal(callTrans({
    action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: '',
    update: { boardId: 'DIR-001', personId: 'PES-000005', functionId: 'VIG-ADV-HIST', attributions: ['ADM_DOCUMENTS'] }
  }, admAuth).next.procedure.type, 'ADVISOR_UPDATE');
  a.throws(() => callTrans({
    action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: '',
    update: { boardId: 'DIR-001', personId: 'PES-000005', functionId: 'VIG-ADV-HIST', attributions: ['ADM_DOCUMENTS'] }
  }, comAuth), /AUTHORIZATION_DENIED/);
  a.equal(callTrans({
    action: 'BP_CREATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: '',
    proposal: { type: 'ADVISOR_END', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000005', functionId: 'VIG-ADV-HIST', endDate: '2026-11-18', reason: 'TEAM_REORGANIZATION' } }
  }, admAuth).next.procedure.type, 'ADVISOR_END');
  a.throws(() => callTrans({
    action: 'BP_CREATE', id: '', expectedRevision: v.revision, expectedRecordRevision: 0, reason: '',
    proposal: { type: 'ADVISOR_END', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000005', functionId: 'VIG-ADV-HIST', endDate: '2026-11-18', reason: 'TEAM_REORGANIZATION' } }
  }, comAuth), /AUTHORIZATION_DENIED/);
});
