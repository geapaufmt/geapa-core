'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { fixture } = require('./institutional-fixture.cjs');
const { createDomain } = require('../src/domain.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { renderBoardProcedurePdf } = require('../src/board-procedure-pdf.cjs');

const root = path.resolve(__dirname, '../../..');

function makeHarness(roleKey = 'PRESIDENTE', fixedNow = Date.parse('2026-12-29T12:00:00-04:00')) {
  const h = fixture(roleKey);
  h.now = fixedNow;
  h.docs['memberGovernanceBoards/DIR-001'].startDate = '2026-06-01';
  h.docs['memberGovernanceBoards/DIR-001'].endDate = '2027-05-31';
  h.docs['memberRoleCatalog/CARGO-001'].roleKey = roleKey;
  h.docs['memberRoleCatalog/CARGO-001'].group = 'DIRETORIA';
  h.docs['memberFunctions/VIG-001'].endDatePlanned = '2027-05-31';
  h.docs['memberFunctions/VIG-001'].scopeKey = roleKey === 'DIRETOR_ADMINISTRATIVO' ? 'ADMINISTRACAO' : 'PRESIDENCIA';
  h.docs['memberLinks/VINC-002'].endDate = '2027-12-31';

  // Add an ingressante member for advisor eligibility checks
  h.docs['memberIdentities/PES-ING'] = { schemaVersion: 'm1-memberIdentities-v1', id: 'PES-ING', idPessoa: 'PES-ING', revision: 1, origin: 'FIX', displayName: 'Ingressante Sintético', active: true, technicalAccount: false };
  h.docs['memberLinks/L_ING'] = { schemaVersion: 'm1-memberLinks-v1', id: 'L_ING', idPessoa: 'PES-ING', revision: 1, origin: 'FIX', type: 'MEMBRO_INGRESSANTE', startDate: '2026-11-01', endDate: '2027-03-15', exitDate: null };
  h.docs['memberAggregateHeads/PES-ING'] = { schemaVersion: 'm11-head-v1', id: 'PES-ING', kind: 'PERSON', revision: 1, paths: ['memberIdentities/PES-ING', 'memberLinks/L_ING'] };
  h.docs['memberCurrentStates/PES-ING'] = { ...h.docs['memberCurrentStates/PES-000001'], idPessoa: 'PES-ING', state: 'MEMBRO_INGRESSANTE', blocked: false };

  h.docs['memberRoleCatalog/CARGO_ADV_ADM'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_ADV_ADM', revision: 1, origin: 'FIX', roleKey: 'ASSESSOR_ADMINISTRATIVO', group: 'ASSESSORIA', active: true };
  h.docs['memberRoleCatalog/CARGO_DIR_COM'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_DIR_COM', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', active: true };

  // Also add an advisor already holding a function and dependent grants
  h.docs['memberFunctions/VIG_ADV_1'] = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_ADV_1', revision: 1, origin: 'BOARD_PROCEDURE',
    occupationId: 'VIG_ADV_1', cancelled: false,
    idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO_ADV_ADM', scopeKey: 'ADMINISTRACAO',
    idDiretoria: 'DIR-001', idTermo: null, startDate: '2026-12-01', endDatePlanned: '2027-05-31', endDateReal: null
  };
  h.docs['memberAggregateHeads/PES-000002'].paths = [...new Set([...h.docs['memberAggregateHeads/PES-000002'].paths, 'memberFunctions/VIG_ADV_1'])];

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

  for (const file of ['shared/core/10_shared_core.gs', 'institutional/208_institutional_documentary_links.gs', 'institutional/211_board_procedures.gs', 'institutional/213_board_extraordinary.gs']) {
    vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), h.domain.context);
  }

  const auth = {
    actor: { actor: { h: { id: 'PES-000001' } }, derived: { currentDirectors: [{ idDiretoria: 'DIR-001', roleKey, idVigencia: 'VIG-001', scopeKey: roleKey === 'DIRETOR_ADMINISTRATIVO' ? 'ADMINISTRACAO' : 'PRESIDENCIA' }] } }
  };
  const c = {
    boardProcedures: {
      enabled: true,
      actions: ['BP_ACCESS', 'BP_ACK', 'BP_NOTICE', 'BP_CREATE', 'BP_OPEN', 'BP_VOTE', 'BP_CLOSE', 'BP_CONSENT', 'BP_DEFEND', 'BP_CLEARANCE', 'BP_CANCEL', 'BP_ENACT', 'BP_ADVISOR_UPDATE'],
      boardIds: ['DIR-001'],
      roleIds: ['CARGO_DIR_COM'],
      targetPersonIds: ['PES-000001', 'PES-000002', 'PES-ING'],
      types: ['TEMPORARY_OFFICE', 'DIRECTOR_APPOINTMENT', 'ADVISOR_APPOINTMENT', 'ORDINARY_EXTENSION', 'EXTRAORDINARY_EXTENSION', 'VOLUNTARY_EXIT', 'ADMINISTRATIVE_DISMISSAL', 'DIRECTOR_WARNING', 'DIRECTOR_SUSPENSION', 'DIRECTOR_DISMISSAL', 'ADVISOR_END'],
      votingDaysByType: { TEMPORARY_OFFICE: [5, 7], EXTRAORDINARY_EXTENSION: [5, 7], DIRECTOR_WARNING: [7], DIRECTOR_SUSPENSION: [7], DIRECTOR_DISMISSAL: [7] }
    }
  };
  const run = (code, arg) => JSON.parse(h.domain.run(code, arg));
  const transition = (input, v = { revision: 0, records: [] }, actor = auth, clock = h.now) =>
    run('(x)=>f4BoardProcedures_().transition(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:"b".repeat(32)},x.input,x.v,x.auth,x.c)', { input, v, auth: actor, c, now: clock });

  return { h, auth, c, run, transition };
}

test('Art. 25 declaration accepts REGIMENTO_2026_11_26 and preserves legacy Arts. 33 §5º / 47 compatibility', () => {
  const { run } = makeHarness();
  const grounds = 'Justificativa individual sintética detalhada para a prorrogação excepcional.';
  a.doesNotThrow(() => run('(x)=>f4BoardExtraordinary_().declaration({kind:"INDIVIDUAL_TENURE_EXCEPTION",articles:["ART_25"],individualGrounds:x.g},{regime:"REGIMENTO_2026_11_26"})', { g: grounds }));
  a.throws(() => run('(x)=>f4BoardExtraordinary_().declaration({kind:"INDIVIDUAL_TENURE_EXCEPTION",articles:["ART_33_PAR_5","ART_47"],individualGrounds:x.g},{regime:"REGIMENTO_2026_11_26"})', { g: grounds }), /ART33_SPECIFIC_EXCEPTION_REQUIRED/);
  a.doesNotThrow(() => run('(x)=>f4BoardExtraordinary_().declaration({kind:"INDIVIDUAL_TENURE_EXCEPTION",articles:["ART_33_PAR_5","ART_47"],individualGrounds:x.g})', { g: grounds }));
});

test('non-voting acts omit days (stored as null) while voting acts strictly require allowed days', () => {
  const { transition } = makeHarness('DIRETOR_ADMINISTRATIVO');
  const out = transition({
    action: 'BP_CREATE', id: '', expectedRevision: 0, expectedRecordRevision: 0, reason: '',
    proposal: {
      type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', documents: [],
      target: { personId: 'PES-ING', linkId: 'L_ING', responsibleFunctionId: 'VIG-001', startDate: '2026-12-29', endDate: '2027-03-15', attributions: ['ADM_DOCUMENTS'] }
    }
  });
  a.equal(out.next.procedure.days, null);
  a.equal(out.next.procedure.reason, '');
  a.match(out.next.procedure.title, /Administrativa/);
  a.match(out.next.procedure.basis, /26\/11\/2026/);

  // Exceeding ingressante link endDate fails closed
  a.throws(() => transition({
    action: 'BP_CREATE', id: '', expectedRevision: 0, expectedRecordRevision: 0, reason: '',
    proposal: {
      type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', documents: [],
      target: { personId: 'PES-ING', linkId: 'L_ING', responsibleFunctionId: 'VIG-001', startDate: '2026-12-29', endDate: '2027-05-31', attributions: ['ADM_DOCUMENTS'] }
    }
  }), /TERM_OUTSIDE_BOARD/);

  // Voting type without days fails closed
  const pres = makeHarness('PRESIDENTE');
  a.throws(() => pres.transition({
    action: 'BP_CREATE', id: '', expectedRevision: 0, expectedRecordRevision: 0, reason: '',
    proposal: {
      type: 'TEMPORARY_OFFICE', boardId: 'DIR-001', documents: [],
      target: { roleName: 'Coordenação de Projetos', purpose: 'Apoiar projetos de extensão temporários', duties: 'Organizar cronogramas e entregas', startDate: '2026-12-29', endDate: '2027-05-31', advisoryAllowed: true, freeDismissalAllowed: true }
    }
  }), /COMMAND_PAYLOAD_INVALID/);
});

test('autonomous vacant TEMPORARY_OFFICE creates no fictional person and accepts unanimity days', () => {
  const { transition } = makeHarness('PRESIDENTE');
  const out = transition({
    action: 'BP_CREATE', id: '', expectedRevision: 0, expectedRecordRevision: 0, reason: '',
    proposal: {
      type: 'TEMPORARY_OFFICE', boardId: 'DIR-001', documents: [], days: 5,
      target: { roleName: 'Diretoria Temporária de Evento', purpose: 'Coordenar o evento anual do GEAPA', duties: 'Planejar cronograma, infraestrutura e relatórios', startDate: '2026-12-29', endDate: '2027-05-31', advisoryAllowed: true, freeDismissalAllowed: true }
    }
  });
  a.equal(out.next.procedure.state, 'DRAFT');
  a.equal(out.next.procedure.rule, 'UNANIMITY');
  a.equal(out.next.procedure.targetSnapshot.vacantRoleOnly, true);
  a.equal(out.next.procedure.targetSnapshot.personId, null);
  a.equal(out.next.procedure.target.personId, undefined);
});

test('Presidential intervention on another director area requires explicit justification', () => {
  const { h, transition } = makeHarness('PRESIDENTE');
  h.docs['memberRoleCatalog/CARGO_DIR_ADM'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_DIR_ADM', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
  h.docs['memberFunctions/VIG_ADM'] = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_ADM', revision: 1, origin: 'FIX', occupationId: 'VIG_ADM', cancelled: false,
    idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO_DIR_ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31', endDateReal: null
  };
  h.docs['memberAggregateHeads/PES-000002'].paths = [...new Set([...h.docs['memberAggregateHeads/PES-000002'].paths, 'memberFunctions/VIG_ADM'])];

  a.throws(() => transition({
    action: 'BP_CREATE', id: '', expectedRevision: 0, expectedRecordRevision: 0, reason: '',
    proposal: {
      type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', documents: [],
      target: { personId: 'PES-ING', linkId: 'L_ING', responsibleFunctionId: 'VIG_ADM', startDate: '2026-12-29', endDate: '2027-03-15' }
    }
  }), /COMMAND_PAYLOAD_INVALID/);

  const ok = transition({
    action: 'BP_CREATE', id: '', expectedRevision: 0, expectedRecordRevision: 0, reason: 'Intervenção excepcional pela vacância temporária do titular.',
    proposal: {
      type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', documents: [],
      target: { personId: 'PES-ING', linkId: 'L_ING', responsibleFunctionId: 'VIG_ADM', startDate: '2026-12-29', endDate: '2027-03-15' }
    }
  });
  a.equal(ok.next.procedure.presidentialIntervention.responsiblePersonId, 'PES-000002');
});

test('ADVISOR_END expands reason enum and requires reasonNote when OTHER', () => {
  const { transition } = makeHarness('PRESIDENTE');
  a.throws(() => transition({
    action: 'BP_CREATE', id: '', expectedRevision: 0, expectedRecordRevision: 0, reason: '',
    proposal: { type: 'ADVISOR_END', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000002', functionId: 'VIG_ADV_1', endDate: '2026-12-29', reason: 'OTHER' } }
  }), /COMMAND_PAYLOAD_INVALID/);

  const ok = transition({
    action: 'BP_CREATE', id: '', expectedRevision: 0, expectedRecordRevision: 0, reason: 'Intervenção presidencial justificada para reorganizar assessoria.',
    proposal: { type: 'ADVISOR_END', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000002', functionId: 'VIG_ADV_1', endDate: '2026-12-29', reason: 'TEAM_REORGANIZATION' } }
  });
  a.equal(ok.next.procedure.state, 'RECORDED');
  a.equal(ok.next.procedure.days, null);
});

test('VOLUNTARY_EXIT defaults endDate to today in Cuiaba and accepts empty reason', () => {
  const { transition } = makeHarness('DIRETOR_ADMINISTRATIVO');
  const out = transition({
    action: 'BP_CREATE', id: '', expectedRevision: 0, expectedRecordRevision: 0, reason: '',
    proposal: { type: 'VOLUNTARY_EXIT', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000001', functionId: 'VIG-001', endDate: '', pendingDuties: 'Pasta de atas atualizada.' } }
  });
  a.equal(out.next.procedure.target.endDate, '2026-12-29');
  a.equal(out.next.procedure.clearance.pendingDuties, 'Pasta de atas atualizada.');
  a.equal(out.next.procedure.reason, '');
});

test('BP_ADVISOR_UPDATE revokes removed-attribution grants and clamps shortened expiry without extending', () => {
  const { h, transition } = makeHarness('PRESIDENTE');
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const sourceRec = {
    id: 'GOV_' + '1'.repeat(32), revision: 1, kind: 'BOARD_PROCEDURE',
    procedure: {
      type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001',
      target: { responsibleFunctionId: 'VIG-001', attributions: ['ADM_MINUTES_DRAFT', 'ADM_DOCUMENTS'], purpose: 'Apoiar a área administrativa', duties: 'Minutas e documentos' },
      enactment: { state: 'ENACTED', functionId: 'VIG_ADV_1' }
    }
  };
  h.docs['memberExplicitGrantIndexes/PES-000002'] = { grantIds: ['GR_MIN', 'GR_OTHER'] };
  h.docs['memberExplicitGrants/GR_MIN'] = {
    id: 'GR_MIN', revision: 1, active: true, granteePersonId: 'PES-000002', granteeFunctionId: 'VIG_ADV_1',
    capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], expiresAt: Ts.fromMillis(Date.parse('2027-05-31T23:59:59Z'))
  };
  h.docs['memberExplicitGrants/GR_OTHER'] = {
    id: 'GR_OTHER', revision: 1, active: true, granteePersonId: 'PES-000002', granteeFunctionId: 'OTHER_FN',
    capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], expiresAt: Ts.fromMillis(Date.parse('2027-05-31T23:59:59Z'))
  };

  const out = transition({
    action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: 1, expectedRecordRevision: 0, reason: '',
    update: { boardId: 'DIR-001', personId: 'PES-000002', functionId: 'VIG_ADV_1', attributions: ['ADM_DOCUMENTS'], endDate: '2027-03-01' }
  }, { revision: 1, records: [sourceRec] });
  a.equal(out.advisorUpdate.endDateChanged, true);
  a.equal(out.advisorUpdate.affectedGrants.length, 1);
  a.equal(out.advisorUpdate.affectedGrants[0].id, 'GR_MIN');
  a.equal(out.advisorUpdate.affectedGrants[0].updateAction, 'REVOKE_ATTR_REMOVED');
});

test('history bucket and personQuery/roleKey filters work in documentary links page()', () => {
  const { run } = makeHarness();
  const records = [
    { id: 'P1', kind: 'BOARD_PROCEDURE', title: 'Nomeação', presentation: { personName: 'Ana Sintética', roleName: 'Assessor' }, procedure: { type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', state: 'RECORDED', createdAt: Date.parse('2026-12-20T12:00:00Z'), target: { personId: 'PES-A' }, documents: [], enactment: { state: 'ENACTED' } } },
    { id: 'P2', kind: 'BOARD_PROCEDURE', title: 'Em aberto', presentation: { personName: 'Bruno Sintético', roleName: 'Diretor' }, procedure: { type: 'DIRECTOR_APPOINTMENT', boardId: 'DIR-001', state: 'DRAFT', createdAt: Date.parse('2026-12-21T12:00:00Z'), target: { personId: 'PES-B' }, documents: [], enactment: { state: 'NOT_ENACTED' } } }
  ];
  const res = run('(x)=>f4InstitutionalDocumentaryLinks_().page(x.records,x.q)', {
    records,
    q: { section: 'procedures', bucket: 'history', query: '', personQuery: 'ana', roleKey: 'assessor', meetingType: '', boardId: 'DIR-001', state: '', from: '', to: '', normVersionId: '', page: 1 }
  });
  a.equal(res.pagination.total, 1);
  a.equal(res.records[0].id, 'P1');
});

test('PDF_4 renders Art. 25 and vacant temporary office cleanly without altering legacy renderers', () => {
  const rec = {
    id: 'GOV_' + 'a'.repeat(32), revision: 2, kind: 'BOARD_PROCEDURE',
    title: 'Criação de cargo temporário · Evento', updatedAt: Date.parse('2026-12-29T15:00:00Z'),
    procedure: {
      type: 'TEMPORARY_OFFICE', boardId: 'DIR-001', proposer: 'PES-000001',
      object: 'Instituir cargo temporário vago para evento anual.', basis: 'Regimento Interno (26/11/2026), art. 21.',
      reason: '', rule: 'UNANIMITY', state: 'APPROVED', createdAt: Date.parse('2026-12-29T14:00:00Z'),
      openedAt: Date.parse('2026-12-29T14:05:00Z'), closedAt: Date.parse('2026-12-29T14:55:00Z'),
      target: { roleName: 'Coordenação de Evento', purpose: 'Evento', duties: 'Organizar', startDate: '2026-12-29', endDate: '2027-05-31', advisoryAllowed: true, freeDismissalAllowed: true },
      electorate: { people: [{ personId: 'PES-000001', name: 'Presidente', functions: [] }] },
      votes: [{ personId: 'PES-000001', choice: 'YES', at: Date.parse('2026-12-29T14:10:00Z') }],
      enactment: { state: 'ENACTED', vacantRoleOnly: true, roleId: 'CARGO_' + 'a'.repeat(32), at: Date.parse('2026-12-29T15:00:00Z'), actorPersonId: 'PES-000001', operationId: 'c'.repeat(32) }
    }
  };
  const pdf = renderBoardProcedurePdf(rec, 'GEAPA_BOARD_PROCEDURE_PDF_4');
  a.equal(pdf.renderer, 'GEAPA_BOARD_PROCEDURE_PDF_4');
  a.ok(pdf.bytes.length > 500);
});

test('options() separates callerOwnResponsibleFunctions from Presidential otherResponsibleFunctions and excludes VICE_PRESIDENTE', () => {
  const { h, auth, c, run } = makeHarness('PRESIDENTE');
  h.docs['memberRoleCatalog/CARGO_VP'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_VP', revision: 1, origin: 'FIX', roleKey: 'VICE_PRESIDENTE', group: 'DIRETORIA', active: true };
  h.docs['memberRoleCatalog/CARGO_DIR_ADM'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_DIR_ADM', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
  h.docs['memberFunctions/VIG_VP'] = { schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_VP', revision: 1, origin: 'FIX', occupationId: 'VIG_VP', cancelled: false, idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO_VP', scopeKey: 'VICE_PRESIDENCIA', idDiretoria: 'DIR-001', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31', endDateReal: null };
  h.docs['memberFunctions/VIG_ADM'] = { schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_ADM', revision: 1, origin: 'FIX', occupationId: 'VIG_ADM', cancelled: false, idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO_DIR_ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31', endDateReal: null };
  h.docs['memberAggregateHeads/PES-000002'].paths = [...new Set([...h.docs['memberAggregateHeads/PES-000002'].paths, 'memberFunctions/VIG_VP', 'memberFunctions/VIG_ADM'])];
  // Stub f4InstitutionalMinutes_().composition so options() runs deterministically in unit harness
  vm.runInContext(`
    function f4InstitutionalMinutes_(){
      return { composition: () => ({ people: [
        { personId: 'PES-000001', name: 'Presidente', functions: [{ id: 'VIG-001', roleKey: 'PRESIDENTE', scopeKey: 'PRESIDENCIA', endDate: '2027-05-31' }] },
        { personId: 'PES-000002', name: 'Diretor', functions: [
          { id: 'VIG_VP', roleKey: 'VICE_PRESIDENTE', scopeKey: 'VICE_PRESIDENCIA', endDate: '2027-05-31' },
          { id: 'VIG_ADM', roleKey: 'DIRETOR_ADMINISTRATIVO', scopeKey: 'ADMINISTRACAO', endDate: '2027-05-31' }
        ] }
      ] }) };
    }
  `, h.domain.context);
  const opts = run('(x)=>f4BoardProcedures_().options(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now},x.auth,x.c)', { auth, c, now: h.now });
  a.equal(opts.callerOwnResponsibleFunctions.length, 1);
  a.equal(opts.callerOwnResponsibleFunctions[0].id, 'VIG-001');
  a.equal(opts.otherResponsibleFunctions.length, 1);
  a.equal(opts.otherResponsibleFunctions[0].id, 'VIG_ADM');
  a.equal(opts.responsibleFunctions.some((r) => r.roleKey === 'VICE_PRESIDENTE'), false);
  a.equal(opts.boardsMeta[0].endDate, '2027-05-31');
});

test('advisorsView() returns maxEndDate and activeGrants summaries for dependent revocation preview', () => {
  const { h, auth, run } = makeHarness('PRESIDENTE');
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const expMs = Date.parse('2027-05-31T23:59:59Z');
  h.docs['memberExplicitGrantIndexes/PES-000002'] = { grantIds: ['GR_ADV_1'] };
  h.docs['memberExplicitGrants/GR_ADV_1'] = {
    schemaVersion: 'member-explicit-grant-v14', id: 'GR_ADV_1', revision: 1, active: true,
    grantKind: 'ADVISOR_DELEGATION', origin: 'PORTAL_DELEGATION', approvalRef: 'APR_SYN_1',
    grantorPersonId: 'PES-000001', grantorFunctionId: 'VIG-001', grantorRoleKey: 'PRESIDENTE', boardId: 'DIR-001',
    granteeUid: 'UID_ADV_1', granteePersonId: 'PES-000002', granteeFunctionId: 'VIG_ADV_1', granteeBindingVersion: 1, granteeSubjectEpoch: 1,
    eligibleMemberStates: ['MEMBRO_EFETIVO'], scopeKeys: ['ADMINISTRACAO'], capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'],
    grantScopeMode: 'DOCUMENT', targetAreaScopeKey: 'ADMINISTRACAO',
    targets: { allowedResources: ['institutionalGovernanceMinutes/GOV_' + 'a'.repeat(32)], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['ADMINISTRACAO'] },
    subdelegable: false, sourceGrantId: null, issuedAt: Ts.fromMillis(Date.parse('2026-12-28T00:00:00Z')), expiresAt: Ts.fromMillis(expMs),
    revokedAt: null, revokedReason: null, advisorConfirmationState: null,
    presidentialIntervention: { justification: 'Intervenção presidencial sintética de teste.', areaScopeKey: 'ADMINISTRACAO', basis: 'Art. 22' }
  };
  h.docs['memberCurrentStates/PES-000001'] = { id: 'PES-000001', state: 'MEMBRO_EFETIVO', blocked: false };
  h.docs['memberCurrentStates/PES-000002'] = { id: 'PES-000002', state: 'MEMBRO_EFETIVO', blocked: false };
  h.docs['memberAuthBindings/UID_ADV_1'] = { uid: 'UID_ADV_1', idPessoa: 'PES-000002', active: true, bindingVersion: 1, revision: 1, sourceRevision: 1 };
  h.docs['memberAuthzSubjects/PES-000002'] = { id: 'PES-000002', revision: 1, active: true, authzEpoch: 1 };
  h.docs['institutionalGovernanceDrafts/current'] = {
    schemaVersion: 'institutional-governance-drafts-v1', revision: 1,
    records: [{
      id: 'GOV_' + '2'.repeat(32), revision: 1, kind: 'BOARD_PROCEDURE',
      procedure: {
        type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001',
        target: { responsibleFunctionId: 'VIG-001', attributions: ['ADM_MINUTES_DRAFT'], purpose: 'Apoiar', duties: 'Atas' },
        enactment: { state: 'ENACTED', functionId: 'VIG_ADV_1' }
      }
    }]
  };
  const caller = { actor: auth.actor.actor, derived: auth.actor.derived };
  const list = run('(x)=>f4BoardProcedures_().advisorsView(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now},["DIR-001"],["PES-000002"],x.caller)', { caller, now: h.now });
  a.equal(list.length, 1);
  a.equal(list[0].maxEndDate, '2027-05-31');
  a.equal(list[0].activeGrantsCount, 1);
  a.equal(list[0].activeGrants[0].id, 'GR_ADV_1');
  a.equal(list[0].activeGrants[0].expiresAt, expMs);
  a.deepEqual(list[0].activeGrants[0].capabilities, ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED']);
});

test('classifyExtension distinguishes ORDINARY_EXTENSION, EXTRAORDINARY_EXTENSION, and BLOCKED under v4 basis', () => {
  const { h, c, run } = makeHarness('PRESIDENTE', Date.parse('2026-12-29T12:00:00-04:00'));
  // Load member board effects + institutional norm management so classifyExtension exercises real calendarBalance
  for (const file of ['members/108_member_board_effects.gs']) {
    vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), h.domain.context);
  }
  h.docs['memberGovernanceBoards/DIR-001'].startDate = '2025-07-01';
  h.docs['memberGovernanceBoards/DIR-001'].endDate = '2027-12-31';
  h.docs['memberLinks/VINC-002'].startDate = '2025-01-01';
  h.docs['memberGovernanceTerms/TERM-001'].startDate = '2025-07-01';
  h.docs['memberGovernanceTerms/TERM-001'].endDate = '2027-12-31';
  if (h.docs['memberGovernanceBoardTerms/BT-001']) {
    h.docs['memberGovernanceBoardTerms/BT-001'].startDate = '2025-07-01';
    h.docs['memberGovernanceBoardTerms/BT-001'].endDate = '2027-12-31';
  }
  h.docs['memberFunctions/VIG_EXT'] = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_EXT', revision: 1, origin: 'FIX',
    occupationId: 'VIG_EXT', cancelled: false,
    idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO_DIR_COM', scopeKey: 'COMUNICACAO',
    idDiretoria: 'DIR-001', idTermo: null, startDate: '2025-07-01', endDatePlanned: '2026-12-31', endDateReal: null
  };
  h.docs['memberAggregateHeads/PES-000002'].paths = [...new Set([...h.docs['memberAggregateHeads/PES-000002'].paths, 'memberFunctions/VIG_EXT'])];
  // 2025-07-01 -> 2026-12-31 is exactly 18 calendar months. Let's move startDate to 2025-09-01 (16m used, 2m ordinary left -> ordinaryCeiling ~2027-02-28)
  h.docs['memberFunctions/VIG_EXT'].startDate = '2025-09-01';
  const norm = { schemaVersion: 'institutional-norm-version-v1', id: 'SYN_NORM', status: 'CURRENT', effectiveFrom: '2026-11-26', approvalRef: 'SYN_APV', immutableVersionRef: 'IMM_1' };
  const approval = { active: true, normId: 'SYN_NORM', immutableVersionRef: 'IMM_1' };
  const hash = (x) => JSON.parse(h.domain.run('(x)=>f4Core_().hash(f4Firestore_().encode(x))', x));
  const basis = {
    schemaVersion: 'member-board-effect-basis-v4', boardId: 'DIR-001',
    types: ['ORDINARY_EXTENSION', 'EXTRAORDINARY_EXTENSION'],
    normativeReferences: [{ path: 'institutionalNormVersions/SYN_NORM', sha256: hash(norm), approvalHash: hash(approval) }],
    termUnits: [], allowedRoleIds: ['CARGO_DIR_COM'], advisorRoleByScope: {},
    electronicProcedureEnabled: true, exceptionProcedureHashes: [], communicationProcedureHashes: [], sourceHash: 'a'.repeat(64),
    procedureRequirements: {}, defenseProcess: { allowProceedWithoutStatement: false, minimumDays: 7, verifiedNoticeOperationIds: [] },
    individualException: { mode: 'EXPRESS_SEALED_DELIBERATION', articles: ['ART_25'], approvalRule: 'ABSOLUTE_MAJORITY', automaticEffect: true, interpretationSourceHash: 'b'.repeat(64) },
    normativeRegime: 'REGIMENTO_2026_11_26', decoupledFromTerms: true, agronomyCourseIds: ['AGRO'],
    freeDesignationRoleKeys: ['DIRETOR_COMUNICACAO'], transitionalPolicy: { pauseOnSuspension: true, countTransitionalDaysInLimit: false }
  };
  const basisHash = JSON.parse(h.domain.run('(x)=>f4Core_().hash(x)', basis));
  h.docs['institutionalNormVersions/SYN_NORM'] = norm;
  h.docs['institutionalNormApprovals/SYN_APV'] = approval;
  h.docs['memberEvidenceContents/' + basisHash] = basis;
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  h.docs['memberEvidenceAttestations/EV_V4'] = {
    schemaVersion: 'member-evidence-attestation-v13', id: 'EV_V4', revision: 1, active: true,
    kind: 'BOARD_DECISION', holderId: 'DIR-001', linkId: null, targetResourceIds: ['memberGovernanceBoards/DIR-001'],
    effect: 'BOARD_PROCEDURE_BASIS', effectiveDate: '2026-11-26', issuerRef: 'SYN', approvalRef: 'SYN_APV',
    contentHash: basisHash, verifiedAt: Ts.fromMillis(h.now - 86400000), expiresAt: Ts.fromMillis(h.now + 86400000)
  };
  c.boardProcedures.effectEvidenceByType = { ORDINARY_EXTENSION: 'EV_V4', EXTRAORDINARY_EXTENSION: 'EV_V4' };
  const classify = (endDate) => run('(x)=>f4BoardProcedures_().classifyExtension(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now},x.c,nodeTx.get("memberFunctions/VIG_EXT").data(),x.endDate)', { c, now: h.now, endDate });
  a.equal(classify('2027-02-28').modality, 'ORDINARY_EXTENSION');
  a.equal(classify('2027-03-15').modality, 'EXTRAORDINARY_EXTENSION');
  a.equal(classify('2027-09-15').modality, 'BLOCKED');
  a.equal(classify('2027-09-15').code, 'TENURE_LIMIT_EXCEEDED');
  a.equal(classify('2026-12-30').code, 'EXTENSION_INVALID');
  a.equal(classify('2028-01-01').code, 'TERM_OUTSIDE_BOARD');
});

test('ADVISOR_UPDATE renders cleanly in view() without throwing on missing types entry', () => {
  const { h, auth, c, transition, run } = makeHarness('PRESIDENTE');
  const sourceRec = {
    id: 'GOV_' + '1'.repeat(32), revision: 1, kind: 'BOARD_PROCEDURE',
    procedure: {
      type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001',
      target: { responsibleFunctionId: 'VIG-001', attributions: ['ADM_DOCUMENTS'], purpose: 'Apoiar a área administrativa', duties: 'Documentos gerais' },
      enactment: { state: 'ENACTED', functionId: 'VIG_ADV_1' }
    }
  };
  const upd = transition({
    action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: 1, expectedRecordRevision: 0, reason: '',
    update: { boardId: 'DIR-001', personId: 'PES-000002', functionId: 'VIG_ADV_1', attributions: ['ADM_DOCUMENTS', 'ADM_MINUTES_DRAFT'] }
  }, { revision: 1, records: [sourceRec] });
  const rec = { ...upd.next, id: 'GOV_' + '9'.repeat(32), revision: 2 };
  const viewed = run('(x)=>f4BoardProcedures_().view(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now},x.rec,x.auth,x.c)', { rec, auth, c, now: h.now });
  a.equal(viewed.presentation.typeLabel, 'Atualização de assessoria');
  a.equal(viewed.procedure.enactment.state, 'ENACTED');
  a.deepEqual(viewed.actions, []);
});

test('subsequent BP_ADVISOR_UPDATE uses latest enacted ADVISOR_UPDATE as before and revokes newly-removed grants', () => {
  const { h, transition } = makeHarness('PRESIDENTE');
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const sourceRec = {
    id: 'GOV_' + '1'.repeat(32), revision: 1, kind: 'BOARD_PROCEDURE',
    procedure: {
      type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001',
      target: { responsibleFunctionId: 'VIG-001', attributions: ['ADM_DOCUMENTS'], purpose: 'Finalidade inicial válida', duties: 'Deveres iniciais válidos' },
      enactment: { state: 'ENACTED', functionId: 'VIG_ADV_1' }
    }
  };
  const firstUpd = transition({
    action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: 1, expectedRecordRevision: 0, reason: '',
    update: { boardId: 'DIR-001', personId: 'PES-000002', functionId: 'VIG_ADV_1', attributions: ['ADM_DOCUMENTS', 'ADM_MINUTES_DRAFT'], purpose: 'Finalidade atualizada válida' }
  }, { revision: 1, records: [sourceRec] });
  const firstRec = { ...firstUpd.next, id: 'GOV_' + '2'.repeat(32), revision: 2 };
  h.docs['memberExplicitGrantIndexes/PES-000002'] = { grantIds: ['GR_MIN_2'] };
  h.docs['memberExplicitGrants/GR_MIN_2'] = {
    id: 'GR_MIN_2', revision: 1, active: true, granteePersonId: 'PES-000002', granteeFunctionId: 'VIG_ADV_1',
    capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], expiresAt: Ts.fromMillis(Date.parse('2027-05-31T23:59:59Z'))
  };
  // Second update removes ADM_MINUTES_DRAFT and omits purpose -> must keep updated purpose AND revoke GR_MIN_2
  const secondUpd = transition({
    action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: 2, expectedRecordRevision: 0, reason: '',
    update: { boardId: 'DIR-001', personId: 'PES-000002', functionId: 'VIG_ADV_1', attributions: ['ADM_DOCUMENTS'] }
  }, { revision: 2, records: [sourceRec, firstRec] });
  a.deepEqual(secondUpd.next.procedure.before.attributions, ['ADM_DOCUMENTS', 'ADM_MINUTES_DRAFT']);
  a.equal(secondUpd.next.procedure.after.purpose, 'Finalidade atualizada válida');
  a.equal(secondUpd.advisorUpdate.affectedGrants.length, 1);
  a.equal(secondUpd.advisorUpdate.affectedGrants[0].id, 'GR_MIN_2');
  a.equal(secondUpd.advisorUpdate.affectedGrants[0].updateAction, 'REVOKE_ATTR_REMOVED');
});

test('BP_ADVISOR_UPDATE rejects reactivating a naturally expired advisor function', () => {
  const { h, transition } = makeHarness('PRESIDENTE');
  h.docs['memberFunctions/VIG_ADV_1'].endDatePlanned = '2026-12-15';
  const sourceRec = {
    id: 'GOV_' + '1'.repeat(32), revision: 1, kind: 'BOARD_PROCEDURE',
    procedure: {
      type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001',
      target: { responsibleFunctionId: 'VIG-001', attributions: ['ADM_DOCUMENTS'], purpose: 'Apoiar a área administrativa', duties: 'Documentos gerais' },
      enactment: { state: 'ENACTED', functionId: 'VIG_ADV_1' }
    }
  };
  a.throws(() => transition({
    action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: 1, expectedRecordRevision: 0, reason: '',
    update: { boardId: 'DIR-001', personId: 'PES-000002', functionId: 'VIG_ADV_1', endDate: '2027-05-31' }
  }, { revision: 1, records: [sourceRec] }), /TARGET_FUNCTION_INVALID/);
});
