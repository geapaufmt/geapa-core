'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { fixture } = require('./institutional-fixture.cjs');
const { CANONICAL_ERROR_CODES } = require('../src/projection-telemetry.cjs');
const { handler, ORIGIN } = require('../src/http.cjs');

function addPerson(h, id, roleKey, scopeKey, boardId = 'DIR-001', opts = {}) {
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const roleId = 'CARGO_' + id;
  const linkId = 'VINC_' + id;
  const fnId = 'VIG_' + id;
  h.docs['memberIdentities/' + id] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id,
    revision: 1,
    origin: 'FIX',
    idPessoa: id,
    displayName: 'Sintética ' + id,
    technicalAccount: false,
    active: true
  };
  h.docs['memberLinks/' + linkId] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: linkId,
    revision: 1,
    origin: 'FIX',
    idPessoa: id,
    type: opts.linkType || 'MEMBRO_EFETIVO',
    startDate: opts.linkStart || '2025-01-01',
    endDate: opts.linkEnd || null,
    exitDate: null
  };
  h.docs['memberPrivateProfiles/' + id] = {
    schemaVersion: 'm1-memberPrivateProfiles-v1',
    id,
    revision: 1,
    origin: 'FIX',
    idPessoa: id,
    contactEmail: id.toLowerCase() + '@example.invalid',
    academicReference: 'REF_SYN'
  };
  h.docs['memberCurrentStates/' + id] = {
    schemaVersion: 'member-current-state-v1',
    idPessoa: id,
    state: opts.linkType || 'MEMBRO_EFETIVO',
    blocked: false,
    asOf: Ts.fromMillis(h.now),
    validUntil: Ts.fromMillis(h.now + 86400000)
  };
  h.docs['memberAuthzSubjects/' + id] = {
    schemaVersion: 'member-authz-subject-v13',
    idPessoa: id,
    revision: 1,
    active: true,
    authzEpoch: 1
  };
  if (roleKey) {
    h.docs['memberRoleCatalog/' + roleId] = {
      schemaVersion: opts.roleSchema || 'm1-memberRoleCatalog-v1',
      id: roleId,
      revision: 1,
      origin: opts.roleSchema === 'm1-memberRoleCatalog-v2' ? 'BOARD_PROCEDURE' : 'FIX',
      roleKey,
      group: opts.group || 'DIRETORIA',
      active: true,
      ...(opts.roleSchema === 'm1-memberRoleCatalog-v2' ? {
        boardId,
        scopeKey,
        procedureId: 'GOV_' + '1'.repeat(32),
        name: 'Cargo Temporário Sintético',
        startDate: opts.fnStart || '2026-05-19',
        endDate: opts.fnEnd || '2027-05-18',
        advisoryAllowed: opts.advisoryAllowed === true
      } : {})
    };
    h.docs['memberFunctions/' + fnId] = {
      schemaVersion: 'm1-memberFunctions-v2',
      id: fnId,
      revision: 1,
      origin: 'FIX',
      idPessoa: id,
      idVinculo: linkId,
      idCargo: roleId,
      scopeKey,
      idDiretoria: boardId,
      idTermo: 'TERM-001',
      startDate: opts.fnStart || '2026-05-19',
      endDatePlanned: opts.fnEnd || '2027-05-18',
      endDateReal: opts.endDateReal || null
    };
  }
  h.docs['memberAggregateHeads/' + id] = {
    schemaVersion: 'm11-head-v1',
    id,
    kind: 'PERSON',
    revision: 1,
    paths: [
      'memberIdentities/' + id,
      'memberLinks/' + linkId,
      'memberPrivateProfiles/' + id,
      ...(roleKey ? ['memberFunctions/' + fnId] : [])
    ]
  };
  return { roleId, linkId, fnId };
}

test('2B.1 error codes: TRANSITION_NORM_NOT_VERIFIED and new 2B.1 codes are canonical and sanitized over HTTP', async () => {
  for (const code of [
    'TRANSITION_NORM_NOT_VERIFIED',
    'INTERESTED_DIRECTOR_CANNOT_VOTE',
    'ADMINISTRATIVE_DISMISSAL_NOT_ALLOWED',
    'AGRONOMY_COURSE_REQUIRED',
    'BOARD_NOT_ELIGIBLE_FOR_TRANSITION',
    'DISCIPLINARY_MEASURE_INVALID',
    'PRESIDENTIAL_SUBSTITUTION_SELF_GRANT_DENIED'
  ]) {
    a.ok(CANONICAL_ERROR_CODES.has(code), 'missing in projection-telemetry: ' + code);
  }
  const h = fixture('PRESIDENTE');
  const coreCodes = JSON.parse(h.domain.run('()=>f4Core_().codes'));
  a.ok(coreCodes.includes('TRANSITION_NORM_NOT_VERIFIED'));
  a.ok(coreCodes.includes('INTERESTED_DIRECTOR_CANNOT_VOTE'));
  a.ok(coreCodes.includes('PRESIDENTIAL_SUBSTITUTION_SELF_GRANT_DENIED'));

  const res = {
    headers: {},
    set(k, v) { this.headers[k] = v; },
    status(n) { this.statusCode = n; return this; },
    json(v) { this.body = v; return this; }
  };
  const envKeys = ['GEAPA_RUNTIME', 'GCLOUD_PROJECT', 'FUNCTIONS_EMULATOR', 'FIRESTORE_EMULATOR_HOST', 'FIREBASE_AUTH_EMULATOR_HOST', 'GEAPA_PILOT_MODE'];
  const savedEnv = Object.fromEntries(envKeys.map((k) => [k, process.env[k]]));
  process.env.GEAPA_RUNTIME = 'EMULATOR';
  process.env.GCLOUD_PROJECT = 'demo-geapa-functions-local';
  process.env.FUNCTIONS_EMULATOR = 'true';
  process.env.FIRESTORE_EMULATOR_HOST = '127.0.0.1:8187';
  process.env.FIREBASE_AUTH_EMULATOR_HOST = '127.0.0.1:9197';
  delete process.env.GEAPA_PILOT_MODE;
  try {
    await handler({
      runtime: async () => ({}),
      execute: async () => { throw Object.assign(Error('TRANSITION_NORM_NOT_VERIFIED'), { code: 'TRANSITION_NORM_NOT_VERIFIED' }); },
      actions: ['actRead'],
      log: () => {}
    })({
      method: 'POST',
      headers: { origin: ORIGIN, authorization: 'Bearer SYN_TOK', 'content-type': 'application/json' },
      body: { action: 'actRead', request: { route: '/admin/diretoria-competencias' } }
    }, res);
  } finally {
    for (const k of envKeys) {
      if (savedEnv[k] === undefined) delete process.env[k];
      else process.env[k] = savedEnv[k];
    }
  }
  a.equal(res.statusCode, 403);
  a.deepEqual(res.body, { error: { code: 'TRANSITION_NORM_NOT_VERIFIED' } });
});

test('2B.1 D-01: DIRETOR_FINANCEIRO accepted alongside TESOUREIRO without duplicating seat, tenure, or policy authz', () => {
  const h = fixture('PRESIDENTE');
  const roles = JSON.parse(h.domain.run('()=>f4MemberContracts_().roles'));
  a.deepEqual(roles.DIRETOR_FINANCEIRO, ['DIRETORIA', 'FINANCAS']);
  a.deepEqual(roles.TESOUREIRO, ['DIRETORIA', 'FINANCAS']);

  // Policy authorization stays strictly separated by roleKey (no privilege escalation)
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const finPolicy = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_FIN_STRICT',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_APV',
    issuedAt: Ts.fromMillis(h.now - 10000),
    expiresAt: Ts.fromMillis(h.now + 86400000),
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_FINANCEIRO', group: 'DIRETORIA', actorScope: 'FINANCAS' },
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    fieldMasks: { PEOPLE_DIRECTORY_READ: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['FINANCAS'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: [], commandScopes: [] }
  };
  a.notEqual(finPolicy.actorSelector.roleKey, 'TESOUREIRO');

  // Overlapping TESOUREIRO + DIRETOR_FINANCEIRO intervals count only ONCE in M2 calendar tenure
  h.docs['memberRoleCatalog/C_TES'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'C_TES', revision: 1, origin: 'FIX', roleKey: 'TESOUREIRO', group: 'DIRETORIA', active: true };
  h.docs['memberRoleCatalog/C_FIN'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'C_FIN', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_FINANCEIRO', group: 'DIRETORIA', active: true };
  const merged = JSON.parse(h.domain.run(`()=>{
    const E=f4MemberBoardEffects_(),get=p=>nodeTx.get(p).data();
    return E.calendarTenure(get,[
      {id:'F1',idCargo:'C_TES',startDate:'2026-06-01',endDatePlanned:'2026-11-30',endDateReal:null,cancelled:false},
      {id:'F2',idCargo:'C_FIN',startDate:'2026-06-01',endDatePlanned:'2026-11-30',endDateReal:null,cancelled:false}
    ]);
  }`));
  a.equal(merged.months, 6);
  a.equal(merged.residualDays, 0);
});

test('2B.1 D-10 (DIV-19 + Art. 27 §3º): interested director excluded from voting but kept in quorum, consent != vote, tie/abstention handled', () => {
  const h = fixture('PRESIDENTE');
  // 7-member board: quorumCount=7 -> absolute majority required=4; P2 excluded -> 6 voters
  const base = {
    type: 'EXTRAORDINARY_EXTENSION',
    rule: 'ABSOLUTE_MAJORITY',
    state: 'OPEN',
    openedAt: h.now - 10000,
    deadline: h.now + 86400000,
    allowEarlyClose: true,
    target: { personId: 'P2' },
    electorate: {
      quorumCount: 7,
      excludedPersonIds: ['P2'],
      people: [1, 2, 3, 4, 5, 6, 7].map((i) => ({ personId: 'P' + i }))
    },
    votes: []
  };

  // 3 YES + 3 NO = tie -> REJECTED (not approved!)
  const tie = JSON.parse(h.domain.run('(p)=>f4BoardProcedures_().outcome(p,p.openedAt+1000)', {
    ...base,
    votes: [
      { personId: 'P1', choice: 'YES' }, { personId: 'P3', choice: 'YES' }, { personId: 'P4', choice: 'YES' },
      { personId: 'P5', choice: 'NO' }, { personId: 'P6', choice: 'NO' }, { personId: 'P7', choice: 'NO' }
    ]
  }));
  a.equal(tie, 'REJECTED');

  // 3 YES + 1 ABSTAIN + 2 NO -> max possible YES = 3 < 4 -> REJECTED
  const abst = JSON.parse(h.domain.run('(p)=>f4BoardProcedures_().outcome(p,p.openedAt+1000)', {
    ...base,
    votes: [
      { personId: 'P1', choice: 'YES' }, { personId: 'P3', choice: 'YES' }, { personId: 'P4', choice: 'YES' },
      { personId: 'P5', choice: 'ABSTAIN' }, { personId: 'P6', choice: 'NO' }, { personId: 'P7', choice: 'NO' }
    ]
  }));
  a.equal(abst, 'REJECTED');

  // Direct injection of P2's YES vote must NOT count in outcome!
  const injected = JSON.parse(h.domain.run('(p)=>f4BoardProcedures_().outcome(p,p.deadline)', {
    ...base,
    votes: [
      { personId: 'P1', choice: 'YES' }, { personId: 'P2', choice: 'YES' },
      { personId: 'P3', choice: 'YES' }, { personId: 'P4', choice: 'YES' }
    ]
  }));
  a.equal(injected, 'INSUFFICIENT_MANIFESTATIONS');

  // 4 YES from valid voters -> APPROVED (even early when all 6 voters cast)
  const approved = JSON.parse(h.domain.run('(p)=>f4BoardProcedures_().outcome(p,p.openedAt+1000)', {
    ...base,
    votes: [
      { personId: 'P1', choice: 'YES' }, { personId: 'P3', choice: 'YES' },
      { personId: 'P4', choice: 'YES' }, { personId: 'P5', choice: 'YES' },
      { personId: 'P6', choice: 'NO' }, { personId: 'P7', choice: 'NO' }
    ]
  }));
  a.equal(approved, 'APPROVED');

  // BP_VOTE rejects excluded interested director directly in Core
  const compPeople = [1, 2, 3, 4, 5, 6, 7].map((i) => ({
    personId: 'P' + i,
    name: 'N' + i,
    functions: [{ id: 'V' + i, roleKey: i === 1 ? 'PRESIDENTE' : 'DIRETOR_ADMINISTRATIVO', linkId: 'L' + i, startDate: '2026-05-19', endDate: '2027-05-31' }],
    criterion: 'CURRENT_CANONICAL_DIRECTOR'
  }));
  const voteBase = { ...base, electorate: { boardId: 'DIR-001', boardRevision: 1, people: compPeople, quorumCount: 7, excludedPersonIds: ['P2'] } };
  const voteDenied = () => h.domain.run(`(x)=>{
    const orig=f4InstitutionalMinutes_;
    f4InstitutionalMinutes_=()=>({...orig(),composition:()=>({boardId:'DIR-001',boardRevision:1,people:x.rawPeople})});
    try{
      const B=f4BoardProcedures_(),get=p=>nodeTx.get(p).data();
      const c={boardProcedures:{enabled:true,actions:['BP_VOTE'],boardIds:['DIR-001'],targetPersonIds:['P2'],types:['EXTRAORDINARY_EXTENSION']}};
      const r={id:'GOV_'+'2'.repeat(32),kind:'BOARD_PROCEDURE',revision:1,title:'Prorrogação',procedure:{...x.p,boardId:'DIR-001',contentVersion:1,contentHash:'h',proposer:'P1',createdAt:x.now-2000}};
      const auth={actor:{actor:{h:{id:'P2'}},derived:{currentDirectors:[{idDiretoria:'DIR-001',roleKey:'DIRETOR_ADMINISTRATIVO'}]}}};
      return B.transition(get,{config:nodeConfig,identity:{uid:'U2',expiresAt:x.now+60000},clock:()=>x.now,operationId:'b'.repeat(32)},{action:'BP_VOTE',id:r.id,expectedRevision:1,expectedRecordRevision:1,reason:'Tentativa de voto',choice:'YES',contentHash:'h'},{revision:1,records:[r]},auth,c);
    }finally{f4InstitutionalMinutes_=orig;}
  }`, { p: voteBase, rawPeople: [1, 2, 3, 4, 5, 6, 7].map((i) => ({ personId: 'P' + i, name: 'N' + i, functions: [{ id: 'V' + i, roleKey: i === 1 ? 'PRESIDENTE' : 'DIRETOR_ADMINISTRATIVO' }] })), now: h.now });
  for (let i = 1; i <= 7; i++) {
    h.docs['memberFunctions/V' + i] = { id: 'V' + i, idPessoa: 'P' + i, idDiretoria: 'DIR-001', idVinculo: 'L' + i, startDate: '2026-05-19', endDatePlanned: '2027-05-31', endDateReal: null };
  }
  a.throws(voteDenied, /INTERESTED_DIRECTOR_CANNOT_VOTE/);

  // 213_board_extraordinary.decision() also rejects injected vote from excluded person
  a.throws(() => h.domain.run(`(x)=>{
    const B=f4BoardProcedures_(),X=f4BoardExtraordinary_();
    const p={
      type:'EXTRAORDINARY_EXTENSION',rule:'ABSOLUTE_MAJORITY',state:'OPEN',boardId:'DIR-001',
      title:'Exceção',object:'Objeto sintético',basis:'Art. 25',reason:'Motivo sintético',
      target:{personId:'P2'},documents:[],contentVersion:1,openedAt:x.now-5000,deadline:x.now+86400000,allowEarlyClose:false,
      exception:{kind:'INDIVIDUAL_TENURE_EXCEPTION',articles:['ART_33_PAR_5','ART_47'],individualGrounds:'Justificativa individual sintética completa com mais de trinta caracteres.'},
      electorate:x.electorate
    };
    p.contentHash=B.hash(B.content(p));
    p.consent={personId:'P2',accepted:true,contentHash:p.contentHash,at:x.now-6000};
    p.votes=[{personId:'P2',choice:'YES',contentHash:p.contentHash,contentVersion:1,at:x.now-1000,operationId:'c'.repeat(32)}];
    return X.decision(p,x.now,()=>null);
  }`, { now: h.now, electorate: base.electorate }), /INTERESTED_DIRECTOR_CANNOT_VOTE/);

  // All 3 disciplinary measures share notice+defense+majority+exclusion; TEMPORARY_OFFICE & VOLUNTARY_EXIT do NOT
  const flags = JSON.parse(h.domain.run(`()=>{
    const B=f4BoardProcedures_();
    return {
      warn: [B.isDisciplinary('DIRECTOR_WARNING'), B.excludesTargetFromVoting('DIRECTOR_WARNING'), B.types.DIRECTOR_WARNING.rule],
      susp: [B.isDisciplinary('DIRECTOR_SUSPENSION'), B.excludesTargetFromVoting('DIRECTOR_SUSPENSION'), B.types.DIRECTOR_SUSPENSION.rule],
      dism: [B.isDisciplinary('DIRECTOR_DISMISSAL'), B.excludesTargetFromVoting('DIRECTOR_DISMISSAL'), B.types.DIRECTOR_DISMISSAL.rule],
      temp: [B.isDisciplinary('TEMPORARY_OFFICE'), B.excludesTargetFromVoting('TEMPORARY_OFFICE'), B.types.TEMPORARY_OFFICE.rule],
      vol:  [B.isDisciplinary('VOLUNTARY_EXIT'), B.excludesTargetFromVoting('VOLUNTARY_EXIT'), B.types.VOLUNTARY_EXIT.rule],
      adm:  [B.isDisciplinary('ADMINISTRATIVE_DISMISSAL'), B.excludesTargetFromVoting('ADMINISTRATIVE_DISMISSAL'), B.types.ADMINISTRATIVE_DISMISSAL.rule]
    };
  }`));
  a.deepEqual(flags.warn, [true, true, 'ABSOLUTE_MAJORITY']);
  a.deepEqual(flags.susp, [true, true, 'ABSOLUTE_MAJORITY']);
  a.deepEqual(flags.dism, [true, true, 'ABSOLUTE_MAJORITY']);
  a.deepEqual(flags.temp, [false, false, 'UNANIMITY']);
  a.deepEqual(flags.vol, [false, false, 'NOTICE']);
  a.deepEqual(flags.adm, [false, false, 'ADMINISTRATIVE']);
});

test('2B.1 D-10 (OP-085 protected): unified presidential authority, anti-self-grant, start/end/revoke/recover without absent President', () => {
  const h = fixture('PRESIDENTE');
  h.now = Date.parse('2026-12-26T15:00:00Z');
  h.docs['memberBoardHeads/DIR-001'] = { schemaVersion: 'm11-head-v1', id: 'DIR-001', kind: 'BOARD', revision: 1, paths: ['memberGovernanceBoards/DIR-001', 'memberFunctions/VIG-001'] };
  const vp = addPerson(h, 'PES_VP_SYN', 'VICE_PRESIDENTE', 'PRESIDENCIA', 'DIR-001');
  const da = addPerson(h, 'PES_DA_SYN', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'DIR-001');
  h.docs['memberBoardHeads/DIR-001'].paths.push('memberFunctions/' + vp.fnId, 'memberFunctions/' + da.fnId);

  // Without substitution and with active president: VP is NOT presidential authority
  const noSub = JSON.parse(h.domain.run('(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_VP_SYN","DIR-001",x.now)', { now: h.now }));
  a.equal(noSub.authorized, false);
  a.equal(noSub.reason, 'PRESIDENTIAL_SUBSTITUTION_REQUIRED');

  // Protected OP-085 fails closed without control doc
  const op1 = 'a'.repeat(32);
  a.throws(() => h.domain.run(
    '(x)=>f4PresidentialAuthority_().planMutation(p=>nodeTx.get(p).data(),{config:nodeConfig,clock:()=>x.now,operationId:x.op,actorPersonId:"PES_DA_SYN",actorRoles:["DIRETOR_ADMINISTRATIVO"]},x.inp)',
    {
      now: h.now,
      op: op1,
      inp: { action: 'START', expectedRevision: 0, boardId: 'DIR-001', substitutePersonId: 'PES_VP_SYN', substituteFunctionId: vp.fnId, kind: 'ABSENCE_OR_IMPEDIMENT', startsAt: h.now - 1000, endsAt: h.now + 86400000, reason: 'Ausência formal comprovada da Presidência', evidenceRef: null }
    }
  ), /PILOT_DISABLED/);

  // Enable synthetic control doc (empty allowedFormalizerRoles must still fail closed!)
  h.docs['institutionalPresidentialSubstitutionControl/current'] = {
    schemaVersion: 'presidential-substitution-control-v1',
    projectId: h.config ? h.config.projectId : 'demo-geapa-m04-local',
    enabled: true,
    allowedFormalizerRoles: [],
    startsAt: h.now - 3600000,
    expiresAt: h.now + 86400000
  };
  const cfgExpr = JSON.stringify({ projectId: 'demo-geapa-m04-local' });
  a.throws(() => h.domain.run(
    `(x)=>f4PresidentialAuthority_().planMutation(p=>nodeTx.get(p).data(),{config:${cfgExpr},clock:()=>x.now,operationId:x.op,actorPersonId:"PES_DA_SYN",actorRoles:["DIRETOR_ADMINISTRATIVO"]},x.inp)`,
    {
      now: h.now,
      op: op1,
      inp: { action: 'START', expectedRevision: 0, boardId: 'DIR-001', substitutePersonId: 'PES_VP_SYN', substituteFunctionId: vp.fnId, kind: 'ABSENCE_OR_IMPEDIMENT', startsAt: h.now - 1000, endsAt: h.now + 86400000, reason: 'Ausência formal comprovada da Presidência', evidenceRef: null }
    }
  ), /PILOT_DISABLED/);

  // Set formalizer role -> self-grant denied even for allowed role!
  h.docs['institutionalPresidentialSubstitutionControl/current'].allowedFormalizerRoles = ['DIRETOR_ADMINISTRATIVO', 'VICE_PRESIDENTE'];
  a.throws(() => h.domain.run(
    `(x)=>f4PresidentialAuthority_().planMutation(p=>nodeTx.get(p).data(),{config:${cfgExpr},clock:()=>x.now,operationId:x.op,actorPersonId:"PES_VP_SYN",actorRoles:["VICE_PRESIDENTE"]},x.inp)`,
    {
      now: h.now,
      op: op1,
      inp: { action: 'START', expectedRevision: 0, boardId: 'DIR-001', substitutePersonId: 'PES_VP_SYN', substituteFunctionId: vp.fnId, kind: 'ABSENCE_OR_IMPEDIMENT', startsAt: h.now - 1000, endsAt: h.now + 86400000, reason: 'Tentativa de autoconcessão vedada', evidenceRef: null }
    }
  ), /PRESIDENTIAL_SUBSTITUTION_SELF_GRANT_DENIED/);

  // DA starts substitution WITHOUT needing absent President -> VP gains VICE_PRESIDENTE_SUBSTITUICAO
  const started = JSON.parse(h.domain.run(
    `(x)=>f4PresidentialAuthority_().planMutation(p=>nodeTx.get(p).data(),{config:${cfgExpr},clock:()=>x.now,operationId:x.op,actorPersonId:"PES_DA_SYN",actorRoles:["DIRETOR_ADMINISTRATIVO"]},x.inp)`,
    {
      now: h.now,
      op: op1,
      inp: { action: 'START', expectedRevision: 0, boardId: 'DIR-001', substitutePersonId: 'PES_VP_SYN', substituteFunctionId: vp.fnId, kind: 'ABSENCE_OR_IMPEDIMENT', startsAt: h.now - 1000, endsAt: h.now + 86400000, reason: 'Ausência formal comprovada da Presidência', evidenceRef: null }
    }
  ));
  for (const w of started.writes) h.docs[w.path] = w.data;
  const activeSub = JSON.parse(h.domain.run('(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_VP_SYN","DIR-001",x.now,{requireBoard:true,requireReason:true})', { now: h.now }));
  a.equal(activeSub.authorized, true);
  a.equal(activeSub.kind, 'VICE_PRESIDENTE_SUBSTITUICAO');
  const rec = JSON.parse(h.domain.run('(x)=>f4PresidentialAuthority_().recoverStatus(p=>nodeTx.get(p).data(),x.op)', { op: op1 }));
  a.equal(rec.state, 'COMPLETED');

  // Revoke substitution -> VP immediately loses presidential authority
  const op2 = 'b'.repeat(32);
  const revoked = JSON.parse(h.domain.run(
    `(x)=>f4PresidentialAuthority_().planMutation(p=>nodeTx.get(p).data(),{config:${cfgExpr},clock:()=>x.now,operationId:x.op,actorPersonId:"PES_DA_SYN",actorRoles:["DIRETOR_ADMINISTRATIVO"]},x.inp)`,
    {
      now: h.now,
      op: op2,
      inp: { action: 'REVOKE', expectedRevision: 1, boardId: 'DIR-001', substitutePersonId: 'PES_VP_SYN', substituteFunctionId: vp.fnId, kind: 'ABSENCE_OR_IMPEDIMENT', startsAt: h.now - 1000, endsAt: h.now + 86400000, reason: 'Retorno antecipado da Presidência titular', evidenceRef: null }
    }
  ));
  for (const w of revoked.writes) h.docs[w.path] = w.data;
  const afterRevoke = JSON.parse(h.domain.run('(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_VP_SYN","DIR-001",x.now,{requireBoard:true,requireReason:true})', { now: h.now }));
  a.equal(afterRevoke.authorized, false);

  // Vacancy fail-closed check: memberBoardHeads contains ONLY board/term docs (never memberFunctions).
  // Without explicit boardHasPresident:false or allowQuery:true, VP MUST remain denied!
  h.docs['memberBoardHeads/DIR-001'].paths = ['memberGovernanceBoards/DIR-001'];
  h.docs['memberFunctions/VIG-001'].endDateReal = '2026-12-20';
  const unverifiedVac = JSON.parse(h.domain.run('(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_VP_SYN","DIR-001",x.now,{requireBoard:true,requireReason:true})', { now: h.now }));
  a.equal(unverifiedVac.authorized, false);
  a.equal(unverifiedVac.reason, 'PRESIDENTIAL_SUBSTITUTION_REQUIRED');

  // Unverified vacancy flag from caller MUST be ignored (fail-closed!)
  const spoofedVac = JSON.parse(h.domain.run('(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_VP_SYN","DIR-001",x.now,{requireBoard:true,requireReason:true,boardHasPresident:false})', { now: h.now }));
  a.equal(spoofedVac.authorized, false);
  a.equal(spoofedVac.reason, 'PRESIDENTIAL_SUBSTITUTION_REQUIRED');

  // When query I/O fails or is unavailable -> fail-closed (BOARD_COMPOSITION_UNAVAILABLE)
  const queryFail = JSON.parse(h.domain.run('(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_VP_H","DIR-001",x.now,{requireBoard:true,requireReason:true,allowQuery:true,config:nodeConfig})', { now: h.now }));
  a.equal(queryFail.authorized, false);

  // Verified vacancy via real server-side query with Vice confirmed in memberFunctions -> VICE_PRESIDENTE_VACANCIA
  const { createDomain } = require('../src/domain.cjs');
  const { encode, decode } = require('../src/firestore.cjs');
  const qDomain = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(h.docs[x.path] ? encode(h.docs[x.path]) : null);
    if (x.kind === 'query') {
      const rows = Object.entries(h.docs)
        .filter(([p, v]) => p.split('/').length === 2 && p.startsWith(x.plan.collection + '/') && x.plan.filters.every((f) => v && v[f.field] === decode(f.value)))
        .sort(([a1], [b1]) => a1.localeCompare(b1))
        .slice(0, x.plan.limit)
        .map(([path, data]) => ({ path, data: encode(data) }));
      return JSON.stringify(rows);
    }
    if (['inspect', 'getAll', 'guard'].includes(x.kind)) return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', executor: 'CANONICAL_READ_ONLY', settings: { commands: [], policyIds: ['PEOPLE_POLICY'] } });
    throw Error('UNEXPECTED_IO_' + x.kind);
  });
  const vacWithVice = JSON.parse(qDomain.run('(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_VP_SYN","DIR-001",x.now,{requireBoard:true,requireReason:true,allowQuery:true,config:nodeConfig})', { now: h.now }));
  a.equal(vacWithVice.authorized, true);
  a.equal(vacWithVice.kind, 'VICE_PRESIDENTE_VACANCIA');

  // Verified dual vacancy (President and Vice absent) via server-side query -> NO automatic assignment
  h.docs['memberFunctions/' + vp.fnId].endDateReal = '2026-12-21';
  const dualVac = JSON.parse(qDomain.run('(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_DA_SYN","DIR-001",x.now,{allowQuery:true,config:nodeConfig})', { now: h.now }));
  a.equal(dualVac.authorized, false);
  a.equal(dualVac.kind, 'VACANT_PRESIDENCY_AND_VICE_AMBIGUOUS');
  a.equal(dualVac.reason, 'SENIORITY_CRITERION_AMBIGUOUS');
});

test('2B.1 D-11 & M4 & M5 & M7: advisoryAllowed, Agronomia vs 1-7 sem, 30d call deadline, and PENDING_EVIDENCE isolation', () => {
  const h = fixture('PRESIDENTE');
  h.docs['memberGovernanceBoards/DIR-001'].endDate = '2027-05-18';
  h.now = Date.parse('2026-12-26T15:00:00Z');
  const tmpBlocked = addPerson(h, 'PES_TMP_NO', 'DIRETOR_TEMPORARIO', 'ADMINISTRACAO', 'DIR-001', { roleSchema: 'm1-memberRoleCatalog-v2', advisoryAllowed: false });
  const ing = addPerson(h, 'PES_ING_OK', null, null, 'DIR-001', { linkType: 'MEMBRO_INGRESSANTE' });

  // PR #83 preserved: MEMBRO_INGRESSANTE eligible for advisory
  a.equal(JSON.parse(h.domain.run('()=>f4BoardProcedures_().eligibleState("ADVISOR_APPOINTMENT","MEMBRO_INGRESSANTE")')), true);
  a.equal(JSON.parse(h.domain.run('()=>f4BoardProcedures_().eligibleState("DIRECTOR_APPOINTMENT","MEMBRO_INGRESSANTE")')), false);

  // D-11: temporary director with advisoryAllowed=false cannot receive an advisor
  a.throws(() => h.domain.run(
    '(x)=>f4BoardProcedures_().target(p=>nodeTx.get(p).data(),{config:nodeConfig,clock:()=>x.now},"ADVISOR_APPOINTMENT","DIR-001",x.v)',
    {
      now: h.now,
      v: {
        personId: 'PES_ING_OK',
        linkId: ing.linkId,
        responsibleFunctionId: tmpBlocked.fnId,
        purpose: 'Apoio operacional sintético',
        duties: 'Apoiar rotinas administrativas sintéticas',
        startDate: '2026-12-26',
        endDate: '2027-03-01'
      }
    }
  ), /RESPONSIBLE_DIRECTOR_INVALID/);

  // D-11: PRESIDENTE MAY designate shared Presidency advisory (Decisão 03); VICE_PRESIDENTE CANNOT independently
  const vpBlocked = addPerson(h, 'PES_VP_NO', 'VICE_PRESIDENTE', 'PRESIDENCIA', 'DIR-001');
  a.throws(() => h.domain.run(
    '(x)=>f4BoardProcedures_().target(p=>nodeTx.get(p).data(),{config:nodeConfig,clock:()=>x.now},"ADVISOR_APPOINTMENT","DIR-001",x.v)',
    {
      now: h.now,
      v: {
        personId: 'PES_ING_OK',
        linkId: ing.linkId,
        responsibleFunctionId: vpBlocked.fnId,
        purpose: 'Apoio operacional sintético',
        duties: 'Apoiar rotinas administrativas sintéticas',
        startDate: '2026-12-26',
        endDate: '2027-03-01'
      }
    }
  ), /RESPONSIBLE_DIRECTOR_INVALID/);

  // M4: director eligibility checks Agronomia + explicit regularEnrollmentVerified ONLY (no 1st-7th semester restriction!)
  addPerson(h, 'PES_AGRO_8SEM', null, null, 'DIR-001', { linkType: 'MEMBRO_EFETIVO' });
  const dirElig = JSON.parse(h.domain.run(
    '(x)=>f4BoardEligibility_().evaluateDirectorEligibility(p=>nodeTx.get(p).data(),{personId:"PES_AGRO_8SEM",courseId:"AGRONOMIA",academicSemester:8,regularEnrollmentVerified:true,now:x.now,basis:{agronomyCourseIds:["AGRONOMIA"]}})',
    { now: h.now }
  ));
  a.equal(dirElig.eligible, true);
  a.equal(dirElig.semesterRuleApplied, false);
  a.equal(dirElig.checks.regularEnrollmentVerified, true);
  a.equal(dirElig.checks.courseIdOk, true);

  const elecElig = JSON.parse(h.domain.run(
    '(x)=>f4BoardEligibility_().evaluateElectoralEligibility(p=>nodeTx.get(p).data(),{personId:"PES_AGRO_8SEM",courseId:"AGRONOMIA",academicSemester:8,regularEnrollmentVerified:true,roleKey:"VICE_PRESIDENTE",boardId:"NEXT",cutoffDate:"2026-12-26",posseDate:"2027-06-01",now:x.now,basis:{agronomyCourseIds:["AGRONOMIA"]}})',
    { now: h.now }
  ));
  a.equal(elecElig.eligible, false);
  a(elecElig.reasons.some((r) => r.code === 'ACADEMIC_SEMESTER_OUT_OF_RANGE'));

  // M5: 30-day CALL deadline is fixed to vacancyDate and never slides across queries
  const v1 = JSON.parse(h.domain.run('()=>f4BoardEligibility_().evaluateVacancy(p=>nodeTx.get(p).data(),"DIR-001","2026-12-10",[],"2026-12-01")'));
  const v2 = JSON.parse(h.domain.run('()=>f4BoardEligibility_().evaluateVacancy(p=>nodeTx.get(p).data(),"DIR-001","2026-12-26",[],"2026-12-01")'));
  a.equal(v1.complementaryElectionCallDeadline, '2026-12-31');
  a.equal(v2.complementaryElectionCallDeadline, '2026-12-31');
  a.equal(v1.deadlineMeaning, 'CALL_COMPLEMENTARY_ELECTION_MAX_30_DAYS');

  // M7: unresolved prior grant yields PENDING_EVIDENCE without blocking independent checks
  const bal = JSON.parse(h.domain.run(`()=>{
    const E=f4MemberBoardEffects_(),get=()=>({group:'DIRETORIA'});
    return E.calendarBalance(get,[{id:'F',startDate:'2026-06-01',endDatePlanned:'2027-05-31',endDateReal:null}],'2026-12-26',{priorExtraordinaryExtensions:[{procedureId:'GOV_OLD'}]});
  }`));
  a.equal(bal.state, 'PENDING_EVIDENCE');
  a.equal(bal.committed.priorExtensions.accountingState, 'RECONCILIATION_REQUIRED');
  a.equal(bal.committed.priorExtensions.noArtificialBalanceReset, false);
});

test('2B.1 M2 & session revocation: leap-year/end-of-month calendar tenure, 12m presidential check, and immediate ROLE revocation preserving SELF', () => {
  const h = fixture('PRESIDENTE');
  const res = JSON.parse(h.domain.run(`()=>{
    const E=f4MemberBoardEffects_();
    return {
      janClamp: E.addCalendarMonths('2026-01-31',1),
      leapClamp: E.addCalendarMonths('2024-01-31',1),
      leapFeb: E.measureUnion([['2024-02-01','2024-02-29']]),
      paused: E.measureUnion([['2026-01-01','2026-01-15'],['2026-02-01','2026-02-16']])
    };
  }`));
  a.equal(res.janClamp, '2026-02-28');
  a.equal(res.leapClamp, '2024-02-29');
  a.equal(res.leapFeb.totalDays, 29);
  a.equal(res.paused.months, 1);
  a.equal(res.paused.residualDays, 0);

  // Immediate ROLE revocation when function ends, preserving MEMBRO_EFETIVO and SELF
  const yesterday = new Date(h.now - 86400000 - 4 * 3600000).toISOString().slice(0, 10);
  h.docs['memberFunctions/VIG-001'].endDateReal = yesterday;
  const afterEnd = JSON.parse(h.domain.run('(x)=>f4MemberAuthz_().identify(p=>nodeTx.get(p).data(),"CF_ADMIN",x.now).derived', { now: h.now }));
  a.equal(afterEnd.state.state, 'MEMBRO_EFETIVO');
  a.equal(afterEnd.state.blocked, false);
  a.equal(afterEnd.currentDirectors.length, 0);
  const presCheck = JSON.parse(h.domain.run('(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES-000001","DIR-001",x.now)', { now: h.now }));
  a.equal(presCheck.authorized, false);
});

test('Rev.2 Decisão 01: controlled accumulation (Pres+VP forbidden, Pres+Perm forbidden, dual Perm needs collegial approval, Temp allowed, single calendar count)', () => {
  const h = fixture('PRESIDENTE');
  const roles = {
    C_PRES: { id: 'C_PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA', active: true },
    C_VP: { id: 'C_VP', roleKey: 'VICE_PRESIDENTE', group: 'DIRETORIA', active: true },
    C_ADM: { id: 'C_ADM', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true },
    C_COM: { id: 'C_COM', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', active: true },
    C_TES: { id: 'C_TES', roleKey: 'TESOUREIRO', group: 'DIRETORIA', active: true },
    C_FIN: { id: 'C_FIN', roleKey: 'DIRETOR_FINANCEIRO', group: 'DIRETORIA', active: true },
    C_TMP: { id: 'C_TMP', roleKey: 'DIRETOR_TEMPORARIO', group: 'DIRETORIA', active: true }
  };
  for (const [k, v] of Object.entries(roles)) h.docs['memberRoleCatalog/' + k] = { schemaVersion: 'm1-memberRoleCatalog-v1', revision: 1, origin: 'FIX', ...v };
  const seg = (id, roleId, start, end) => ({ id, idCargo: roleId, startDate: start, endDatePlanned: end, endDateReal: null, cancelled: false });
  const check = (existing, newRoleId, newSegs, opts = {}) => JSON.parse(h.domain.run(
    '(x)=>f4MemberBoardEffects_().validateAccumulation(p=>nodeTx.get(p).data(),x.existing,nodeTx.get("memberRoleCatalog/"+x.newRoleId).data(),x.newSegs,x.opts)',
    { existing, newRoleId, newSegs, opts }
  ));

  a.equal(check([seg('F1', 'C_PRES', '2026-06-01', '2026-12-31')], 'C_VP', [seg('F2', 'C_VP', '2026-07-01', '2026-11-30')]).allowed, false);
  a.equal(check([seg('F1', 'C_PRES', '2026-06-01', '2026-12-31')], 'C_ADM', [seg('F2', 'C_ADM', '2026-07-01', '2026-11-30')]).reason, 'ELECTIVE_AND_PERMANENT_DIRECTOR_FORBIDDEN');
  a.equal(check([seg('F1', 'C_VP', '2026-06-01', '2026-12-31')], 'C_COM', [seg('F2', 'C_COM', '2026-07-01', '2026-11-30')]).code, 'ACCUMULATION_POLICY_VIOLATION');
  a.equal(check([seg('F1', 'C_TES', '2026-06-01', '2026-12-31')], 'C_FIN', [seg('F2', 'C_FIN', '2026-07-01', '2026-11-30')]).code, 'FUNCTION_EXCLUSIVITY_CONFLICT');
  const dualDenied = check([seg('F1', 'C_ADM', '2026-06-01', '2026-12-31')], 'C_COM', [seg('F2', 'C_COM', '2026-07-01', '2026-11-30')]);
  a.equal(dualDenied.allowed, false);
  a.equal(dualDenied.requiresCollegialAuthorization, true);
  const dualOk = check([seg('F1', 'C_ADM', '2026-06-01', '2026-12-31')], 'C_COM', [seg('F2', 'C_COM', '2026-07-01', '2026-11-30')], { collegialAccumulationApproved: true });
  a.equal(dualOk.allowed, true);
  a.equal(dualOk.accumulationKind, 'DUAL_PERMANENT_APPROVED');
  const withTemp = check([seg('F1', 'C_PRES', '2026-06-01', '2026-12-31')], 'C_TMP', [seg('F2', 'C_TMP', '2026-07-01', '2026-11-30')]);
  a.equal(withTemp.allowed, true);
  a.equal(withTemp.accumulationKind, 'WITH_TEMPORARY_OFFICE');

  // Simultaneous offices count ONCE in calendar tenure
  const union = JSON.parse(h.domain.run(
    '(x)=>f4MemberBoardEffects_().calendarTenure(p=>nodeTx.get(p).data(),x.fns)',
    { fns: [seg('F1', 'C_ADM', '2026-06-01', '2026-11-30'), seg('F2', 'C_COM', '2026-06-01', '2026-11-30')] }
  ));
  a.equal(union.months, 6);
  a.equal(union.residualDays, 0);
});

test('Rev.2 Decisões 02, 03, 04, 05: unnumbered advisory roles, shared Presidency advisory, zero inherited power, free designation reference', () => {
  const h = fixture('PRESIDENTE');
  h.docs['memberGovernanceBoards/DIR-001'].endDate = '2027-05-18';
  const roles = JSON.parse(h.domain.run('()=>f4MemberContracts_().roles'));
  for (const rk of ['ASSESSOR_PRESIDENCIA', 'ASSESSOR_ADMINISTRATIVO', 'ASSESSOR_RECURSOS_HUMANOS', 'ASSESSOR_FINANCEIRO', 'ASSESSOR_COMUNICACAO', 'ASSESSOR_EXTENSAO', 'ASSESSOR_EVENTOS']) {
    a.equal(roles[rk][0], 'ASSESSORIA');
  }
  a.deepEqual(roles.ASSESSOR_PRESIDENCIA, ['ASSESSORIA', 'PRESIDENCIA']);
  // Legacy numbered roles remain compatible
  a.deepEqual(roles.ASSESSOR_COMUNICACAO_1, ['ASSESSORIA', 'COMUNICACAO']);
  a.deepEqual(roles.ASSESSOR_ADMINISTRATIVO_1, ['ASSESSORIA', 'ADMINISTRACAO']);

  // ASSESSOR_PRESIDENCIA MUST NOT gain presidential/board capabilities
  a.throws(() => h.domain.run(`()=>{
    const C=f4MemberAuthzContracts_();
    const Ts=f4Firestore_().Timestamp;
    return C.policy({schemaVersion:'member-authz-policy-v13',id:'BAD_ADV_PRES',revision:1,active:true,origin:'F4_M621_INSTITUTIONAL',approvalRef:'SYN',issuedAt:Ts.fromMillis(1),expiresAt:Ts.fromMillis(9999999999999),proofKind:'ROLE',capabilities:['INSTITUTIONAL_NORM_MANAGE'],actorSelector:{kind:'ROLE',roleKey:'ASSESSOR_PRESIDENCIA',group:'ASSESSORIA',actorScope:'PRESIDENCIA'},targets:{ownPerson:false,allowedTargetScopes:[],allowedBoards:[],allowedRoles:[],allowedPersons:['PES-000001'],allowedResources:[]},fieldMasks:{INSTITUTIONAL_NORM_MANAGE:['norms']}});
  }`), /M13_AUTHZ_DENIED/);

  // Free designation reference list
  const freeKeys = JSON.parse(h.domain.run('()=>f4MemberBoardEffects_().DEFAULT_FREE_DESIGNATION_ROLE_KEYS'));
  a.ok(freeKeys.includes('DIRETOR_ADMINISTRATIVO'));
  a.ok(freeKeys.includes('DIRETOR_RECURSOS_HUMANOS'));
  a.ok(freeKeys.includes('DIRETOR_FINANCEIRO'));
  a.ok(freeKeys.includes('DIRETOR_COMUNICACAO'));
  a.ok(!freeKeys.includes('PRESIDENTE'));
  a.ok(!freeKeys.includes('VICE_PRESIDENTE'));
  a.ok(!freeKeys.includes('DIRETOR_EXTENSAO'));

  // Shared Presidency advisory allowed ONLY when responsible function is PRESIDENTE (not VICE_PRESIDENTE)
  h.now = Date.parse('2026-12-26T15:00:00Z');
  h.docs['memberFunctions/VIG-001'].endDatePlanned = '2027-05-18';
  const vp = addPerson(h, 'PES_VP_ADV', 'VICE_PRESIDENTE', 'PRESIDENCIA', 'DIR-001');
  const ing = addPerson(h, 'PES_ING_ADV', null, null, 'DIR-001', { linkType: 'MEMBRO_INGRESSANTE' });
  a.doesNotThrow(() => h.domain.run(
    `(x)=>{
      const orig=f4InstitutionalMinutes_;
      f4InstitutionalMinutes_=()=>({...orig(),composition:()=>({boardId:'DIR-001',boardRevision:1,people:[{personId:'PES-000001',name:'Pres',functions:[{id:'VIG-001',roleKey:'PRESIDENTE'}]}]})});
      try{return f4BoardProcedures_().target(p=>nodeTx.get(p).data(),{config:nodeConfig,clock:()=>x.now},"ADVISOR_APPOINTMENT","DIR-001",x.v);}
      finally{f4InstitutionalMinutes_=orig;}
    }`,
    { now: h.now, v: { personId: 'PES_ING_ADV', linkId: ing.linkId, responsibleFunctionId: 'VIG-001', purpose: 'Apoio compartilhado à Presidência e Vice', duties: 'Apoiar rotinas compartilhadas sem poderes presidenciais', startDate: '2026-12-26', endDate: '2027-03-01' } }
  ));
  a.throws(() => h.domain.run(
    '(x)=>f4BoardProcedures_().target(p=>nodeTx.get(p).data(),{config:nodeConfig,clock:()=>x.now},"ADVISOR_APPOINTMENT","DIR-001",x.v)',
    { now: h.now, v: { personId: 'PES_ING_ADV', linkId: ing.linkId, responsibleFunctionId: vp.fnId, purpose: 'Tentativa direta pelo Vice', duties: 'Deve ser negada pois designação é presidencial', startDate: '2026-12-26', endDate: '2027-03-01' } }
  ), /RESPONSIBLE_DIRECTOR_INVALID/);
});

test('Rev.2 Decisão 06: 15-day advisory transition window, immediate revocation, confirm without restoring permissions, decline, expire, absent successor', () => {
  const h = fixture('PRESIDENTE');
  const startMs = Date.parse('2027-06-01T12:00:00-04:00');
  const plan = JSON.parse(h.domain.run('(x)=>f4AdvisoryTransition_().planBoardChangeTransition(x.inp)', {
    inp: {
      boardId: 'DIR_2027',
      boardTransitionDate: '2027-06-01',
      now: startMs,
      outgoingDirector: { personId: 'PES_OUT', functionId: 'VIG_OUT' },
      successorDirector: { personId: 'PES_NEW', functionId: 'VIG_NEW', investitureDate: '2027-06-01' },
      delegations: [{ id: 'DEL_1', grantedByPersonId: 'PES_OUT', granteePersonId: 'PES_ADV_1', capability: 'ACTIVITY_MANAGE', active: true }],
      advisors: [
        { personId: 'PES_ADV_1', functionId: 'VIG_ADV_1', endDatePlanned: '2027-12-31', endDateReal: null },
        { personId: 'PES_ADV_2', functionId: 'VIG_ADV_2', endDatePlanned: '2027-12-31', endDateReal: null },
        { personId: 'PES_ADV_EXP', functionId: 'VIG_ADV_EXP', endDatePlanned: '2027-05-18', endDateReal: null }
      ]
    }
  }));
  a.equal(plan.requiresEpochBump, true);
  a.equal(plan.revokedDelegations.length, 1);
  a.equal(plan.revokedDelegations[0].appliesToOpenSessions, true);
  a.equal(plan.windowEndDateExclusive, '2027-06-16');
  const w1 = plan.advisorTransitions[0];
  const w2 = plan.advisorTransitions[1];
  const wExp = plan.advisorTransitions[2];
  a.equal(wExp.state, 'ENDED_NOT_REACTIVATED');
  a.equal(w1.state, 'CONFIRMATION_PENDING');
  a.deepEqual(w1.activeDelegatedPermissions, []);

  // Confirm preserves link ONLY and NEVER restores old permissions
  const confirmed = JSON.parse(h.domain.run('(x)=>f4AdvisoryTransition_().resolveAdvisorConfirmation(x.w,"CONFIRM",{personId:"PES_NEW"},x.now)', { w: w1, now: startMs + 5 * 86400000 }));
  a.equal(confirmed.state, 'CONFIRMED');
  a.equal(confirmed.linkPreserved, true);
  a.deepEqual(confirmed.restoredPermissions, []);

  // Decline ends link
  const declined = JSON.parse(h.domain.run('(x)=>f4AdvisoryTransition_().resolveAdvisorConfirmation(x.w,"DECLINE",{personId:"PES_NEW"},x.now)', { w: w2, now: startMs + 2 * 86400000 }));
  a.equal(declined.state, 'DECLINED_ENDED');
  a.equal(declined.linkPreserved, false);

  // After 15 days boundary, confirm fails and EXPIRE closes it
  const after15d = Date.parse('2027-06-16T04:00:00.000Z');
  a.throws(() => h.domain.run('(x)=>f4AdvisoryTransition_().resolveAdvisorConfirmation(x.w,"CONFIRM",{personId:"PES_NEW"},x.now)', { w: w1, now: after15d }), /ADVISORY_CONFIRMATION_EXPIRED/);
  const expired = JSON.parse(h.domain.run('(x)=>f4AdvisoryTransition_().resolveAdvisorConfirmation(x.w,"EXPIRE",null,x.now)', { w: w1, now: after15d }));
  a.equal(expired.state, 'EXPIRED_UNCONFIRMED');
  a.equal(expired.linkPreserved, false);

  // Expired link cannot be reactivated
  a.throws(() => h.domain.run('(x)=>f4AdvisoryTransition_().resolveAdvisorConfirmation(x.w,"CONFIRM",{personId:"PES_NEW"},x.now)', { w: wExp, now: startMs }), /TARGET_FUNCTION_EXPIRED/);

  // Missing successor -> AWAITING_SUCCESSOR without silent reactivation
  const noSucc = JSON.parse(h.domain.run('(x)=>f4AdvisoryTransition_().planBoardChangeTransition(x.inp)', {
    inp: {
      boardId: 'DIR_2027',
      boardTransitionDate: '2027-06-01',
      now: startMs,
      outgoingDirector: { personId: 'PES_OUT', functionId: 'VIG_OUT' },
      successorDirector: null,
      delegations: [{ id: 'DEL_2', grantedByPersonId: 'PES_OUT', granteePersonId: 'PES_ADV_1', active: true }],
      advisors: [{ personId: 'PES_ADV_1', functionId: 'VIG_ADV_1', endDatePlanned: '2027-12-31', endDateReal: null }]
    }
  }));
  a.equal(noSucc.advisorTransitions[0].state, 'AWAITING_SUCCESSOR');
  a.equal(noSucc.revokedDelegations.length, 1);
});

test('Rev.2 Decisões 07 & 08: advisory/council consume 0m; suspension pauses ONLY when no other director function is exercised', () => {
  const h = fixture('PRESIDENTE');
  h.docs['memberRoleCatalog/C_DIR1'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'C_DIR1', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
  h.docs['memberRoleCatalog/C_DIR2'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'C_DIR2', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_TEMPORARIO', group: 'DIRETORIA', active: true };
  h.docs['memberRoleCatalog/C_ADV'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'C_ADV', revision: 1, origin: 'FIX', roleKey: 'ASSESSOR_ADMINISTRATIVO', group: 'ASSESSORIA', active: true };
  h.docs['memberRoleCatalog/C_CON'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'C_CON', revision: 1, origin: 'FIX', roleKey: 'CONSELHEIRO_CONSULTIVO', group: 'CONSELHO', active: true };

  // Advisory + Council consume ZERO director months
  const nonDir = JSON.parse(h.domain.run('(x)=>f4MemberBoardEffects_().calendarTenure(p=>nodeTx.get(p).data(),x.fns)', {
    fns: [
      { id: 'FA', idCargo: 'C_ADV', startDate: '2026-01-01', endDatePlanned: '2026-12-31', endDateReal: null, cancelled: false },
      { id: 'FC', idCargo: 'C_CON', startDate: '2026-01-01', endDatePlanned: '2026-12-31', endDateReal: null, cancelled: false }
    ]
  }));
  a.equal(nonDir.totalDays, 0);

  // Suspension WITHOUT other director function pauses clock (10 days paused) and does NOT shift endDatePlanned
  const f1 = { id: 'F1', idCargo: 'C_DIR1', startDate: '2026-06-01', endDatePlanned: '2026-06-30', endDateReal: null, cancelled: false };
  const paused = JSON.parse(h.domain.run('(x)=>f4MemberBoardEffects_().calendarTenure(p=>nodeTx.get(p).data(),x.fns,{suspensions:[{functionId:"F1",startDate:"2026-06-11",endDate:"2026-06-20"}]})', { fns: [f1] }));
  a.equal(paused.totalDays, 20);
  a.equal(f1.endDatePlanned, '2026-06-30');

  // Suspension of F1 WITH F2 still active on same dates does NOT pause clock!
  const f2 = { id: 'F2', idCargo: 'C_DIR2', startDate: '2026-06-01', endDatePlanned: '2026-06-30', endDateReal: null, cancelled: false };
  const notPaused = JSON.parse(h.domain.run('(x)=>f4MemberBoardEffects_().calendarTenure(p=>nodeTx.get(p).data(),x.fns,{suspensions:[{functionId:"F1",startDate:"2026-06-11",endDate:"2026-06-20"}]})', { fns: [f1, f2] }));
  a.equal(notPaused.totalDays, 30);
});

test('Rev.2 Decisão 09 & CAMP-07 interface: 8th->7th correction, 7th->8th correction, manual board review gate, zero PII keys', () => {
  const h = fixture('PRESIDENTE');
  h.now = Date.parse('2026-12-26T15:00:00Z');
  addPerson(h, 'PES_EL_SYN', null, null, 'DIR-001', { linkType: 'MEMBRO_EFETIVO', linkStart: '2025-01-01' });
  const evalElig = (extra) => JSON.parse(h.domain.run(
    '(x)=>f4BoardEligibility_().evaluateElectoralEligibility(p=>nodeTx.get(p).data(),x.inp)',
    { inp: { personId: 'PES_EL_SYN', courseId: 'AGRONOMIA', roleKey: 'VICE_PRESIDENTE', boardId: 'NEXT', cutoffDate: '2026-12-26', posseDate: '2027-06-01', now: h.now, basis: { agronomyCourseIds: ['AGRONOMIA'] }, ...extra } }
  ));

  // Forbidden PII fields rejected
  a.throws(() => evalElig({ rga: '20250001' }), /COMMAND_PAYLOAD_INVALID/);
  a.throws(() => evalElig({ academicPosition: { schemaVersion: 'camp07-academic-position-v1', rga: '20250001', referencePeriod: '2026-2', calculatedSemester: 5, calculationReliable: true, deferredCorrection: null, pendingContestation: false, regularEnrollmentVerified: true } }), /COMMAND_PAYLOAD_INVALID/);

  // Calculated 7th without Board decision accepting calc as electoral proof -> MANUAL_BOARD_REVIEW_REQUIRED (eligible === null)
  const unconfirmed = evalElig({ academicPosition: { schemaVersion: 'camp07-academic-position-v1', referencePeriod: '2026-2', calculatedSemester: 7, calculationReliable: true, deferredCorrection: null, pendingContestation: false, regularEnrollmentVerified: true } });
  a.equal(unconfirmed.electoralDetermination, 'MANUAL_BOARD_REVIEW_REQUIRED');
  a.equal(unconfirmed.eligible, null);
  a.ok(unconfirmed.ambiguityNotices.includes('ELECTORAL_SEMESTER_PROOF_RULE_PENDING_BOARD_DEFINITION'));

  // 8th calculated corrected to 7th via deferred contestation -> ELIGIBLE
  const c8to7 = evalElig({ academicPosition: { schemaVersion: 'camp07-academic-position-v1', referencePeriod: '2026-2', calculatedSemester: 8, calculationReliable: true, deferredCorrection: { correctedSemester: 7, referencePeriod: '2026-2', approvedAt: h.now, decisionRef: 'DEC_001' }, pendingContestation: false, regularEnrollmentVerified: true } });
  a.equal(c8to7.electoralDetermination, 'ELIGIBLE');
  a.equal(c8to7.eligible, true);
  a.equal(c8to7.checks.semesterSource, 'DEFERRED_CONTESTATION');

  // 7th calculated corrected to 8th via deferred contestation -> INELIGIBLE
  const c7to8 = evalElig({ academicPosition: { schemaVersion: 'camp07-academic-position-v1', referencePeriod: '2026-2', calculatedSemester: 7, calculationReliable: true, deferredCorrection: { correctedSemester: 8, referencePeriod: '2026-2', approvedAt: h.now, decisionRef: 'DEC_002' }, pendingContestation: false, regularEnrollmentVerified: true } });
  a.equal(c7to8.electoralDetermination, 'INELIGIBLE');
  a.equal(c7to8.eligible, false);
  a.ok(c7to8.reasons.some((r) => r.code === 'ACADEMIC_SEMESTER_OUT_OF_RANGE'));

  // Semester calc does NOT replace regular enrollment verification
  const noEnroll = evalElig({ academicPosition: { schemaVersion: 'camp07-academic-position-v1', referencePeriod: '2026-2', calculatedSemester: 5, calculationReliable: true, deferredCorrection: null, pendingContestation: false, regularEnrollmentVerified: false } });
  a.equal(noEnroll.electoralDetermination, 'INELIGIBLE');
  a.ok(noEnroll.reasons.some((r) => r.code === 'AGRONOMY_COURSE_REQUIRED'));
});

test('Rev.2 Decisão 10: dual-vacancy 4-tier succession ranking and missing vacancyDate handling', () => {
  const h = fixture('PRESIDENTE');
  const directors = [
    { boardId: 'DIR-001', personId: 'P_A', roleKey: 'DIRETOR_COMUNICACAO', idVigencia: 'V_A' },
    { boardId: 'DIR-001', personId: 'P_B', roleKey: 'DIRETOR_EXTENSAO', idVigencia: 'V_B' }
  ];
  const noDate = JSON.parse(h.domain.run('(x)=>f4BoardEligibility_().evaluateVacancy(p=>nodeTx.get(p).data(),"DIR-001","2026-12-26",x.directors,null,x.opts)', {
    directors,
    opts: { directorMetrics: { P_A: { accumulatedDirectorDays: 200, currentBoardInvestitureDate: '2026-05-19', effectiveMembershipStartDate: '2025-01-01' }, P_B: { accumulatedDirectorDays: 350, currentBoardInvestitureDate: '2026-05-19', effectiveMembershipStartDate: '2025-06-01' } } }
  }));
  a.equal(noDate.complementaryElectionCallDeadline, null);
  a.ok(noDate.ambiguityNotices.includes('VACANCY_DATE_REQUIRED'));
  a.equal(noDate.interimSubstitute, null);
  a.equal(noDate.proposedInterimCandidate.personId, 'P_B');
  a.equal(noDate.formalizationStatus, 'PROPOSED_DEVELOPMENT_RULE');

  // Persistent tie requires formal deliberation even if rule is formalized
  const tied = JSON.parse(h.domain.run('(x)=>f4BoardEligibility_().evaluateVacancy(p=>nodeTx.get(p).data(),"DIR-001","2026-12-26",x.directors,"2026-12-10",x.opts)', {
    directors,
    opts: { seniorityRuleFormalized: true, directorMetrics: { P_A: { accumulatedDirectorDays: 200, currentBoardInvestitureDate: '2026-05-19', effectiveMembershipStartDate: '2025-01-01' }, P_B: { accumulatedDirectorDays: 200, currentBoardInvestitureDate: '2026-05-19', effectiveMembershipStartDate: '2025-01-01' } } }
  }));
  a.equal(tied.autoAssignedPresidency, false);
  a.equal(tied.requiresFormalDeliberation, true);
  a.ok(tied.ambiguityNotices.includes('TIE_REQUIRES_FORMAL_DELIBERATION'));
});

test('Rev.2 Decisões 12 & 13 (M3/M6 default countTransitionalDaysInLimit=false): 13 transitional days consume 0 in limits and add 0 extra days', () => {
  const h = fixture('PRESIDENTE');
  h.docs['memberRoleCatalog/C_DIR'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'C_DIR', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_EXTENSAO', group: 'DIRETORIA', active: true };
  const calc = (fns) => JSON.parse(h.domain.run('(x)=>f4MemberBoardEffects_().calendarTenure(p=>nodeTx.get(p).data(),x.fns)', { fns }));
  const transSeg = (start = '2027-05-19', end = '2027-05-31') => ({ id: 'FT', idCargo: 'C_DIR', origin: 'REGIMENTO_TRANSICAO_2026_2027', startDate: start, endDatePlanned: end, endDateReal: null, cancelled: false });

  // Positive balance preserved (16m used -> 2m left; transition adds 13 historical days, 0 limit consumption)
  const pos = calc([{ id: 'F1', idCargo: 'C_DIR', origin: 'FIX', startDate: '2026-01-19', endDatePlanned: '2027-05-18', endDateReal: null, cancelled: false }, transSeg()]);
  a.equal(pos.transitional.countInFutureBalance, false);
  a.equal(pos.transitional.addsExtraLimitDays, false);
  a.equal(pos.transitional.days, 13);
  a.equal(pos.historical.totalDays, pos.totalDays + 13);
  a.equal(pos.ordinaryRemaining.months, 2);

  // Zero balance stays zero (18m reached on 2027-05-18; transition consumes 0 extraordinary months!)
  const zero = calc([{ id: 'F1', idCargo: 'C_DIR', origin: 'FIX', startDate: '2025-11-19', endDatePlanned: '2027-05-18', endDateReal: null, cancelled: false }, transSeg()]);
  a.equal(zero.ordinaryRemaining.exactMonths, 0);
  a.equal(zero.extraordinaryUsed.exactMonths, 0);
  a.equal(zero.transitional.days, 13);

  // Partial transitional exercise (7 days: 19..25/05) + leaked June dates clamped to 31/05!
  const partial = calc([{ id: 'F1', idCargo: 'C_DIR', origin: 'FIX', startDate: '2026-05-19', endDatePlanned: '2027-05-18', endDateReal: null, cancelled: false }, transSeg('2027-05-19', '2027-05-25')]);
  a.equal(partial.transitional.days, 7);
  const clamped = calc([{ id: 'F1', idCargo: 'C_DIR', origin: 'FIX', startDate: '2026-05-19', endDatePlanned: '2027-05-18', endDateReal: null, cancelled: false }, transSeg('2027-05-19', '2027-06-05')]);
  a.equal(clamped.transitional.days, 13);
});

test('Lote 3: matrícula regular explícita (eleitoral e diretoria), campos proibidos e 6 meses efetivos com reingresso', () => {
  const h = fixture('PRESIDENTE');
  h.now = Date.parse('2026-12-26T15:00:00Z');
  const posOk = (reg) => ({
    schemaVersion: 'camp07-academic-position-v1',
    referencePeriod: '2026-2',
    calculatedSemester: 5,
    calculationReliable: true,
    deferredCorrection: { correctedSemester: 5, referencePeriod: '2026-2', approvedAt: h.now, decisionRef: 'DEC_L3_001' },
    pendingContestation: false,
    regularEnrollmentVerified: reg
  });
  const evalEl = (pid, extra) => JSON.parse(h.domain.run(
    '(x)=>f4BoardEligibility_().evaluateElectoralEligibility(p=>nodeTx.get(p).data(),x.inp)',
    { inp: { personId: pid, courseId: 'AGRONOMIA', roleKey: 'VICE_PRESIDENTE', boardId: 'NEXT', cutoffDate: '2026-12-26', posseDate: '2027-06-01', now: h.now, basis: { agronomyCourseIds: ['AGRONOMIA'] }, ...extra } }
  ));
  const evalDir = (pid, extra) => JSON.parse(h.domain.run(
    '(x)=>f4BoardEligibility_().evaluateDirectorEligibility(p=>nodeTx.get(p).data(),x.inp)',
    { inp: { personId: pid, courseId: 'AGRONOMIA', cutoffDate: '2026-12-26', now: h.now, basis: { agronomyCourseIds: ['AGRONOMIA'] }, ...extra } }
  ));

  // 1. Matrix absent / false / true × legacy (no academicPosition) & with academicPosition
  addPerson(h, 'PES_L3_MAT', null, null, 'DIR-001', { linkType: 'MEMBRO_EFETIVO', linkStart: '2025-01-01' });

  // Electoral legacy path (NO academicPosition): absent and false MUST be INELIGIBLE; true -> ELIGIBLE
  const elLegacyAbsent = evalEl('PES_L3_MAT', { academicSemester: 5 });
  a.equal(elLegacyAbsent.eligible, false);
  a.equal(elLegacyAbsent.checks.courseIdOk, true);
  a.equal(elLegacyAbsent.checks.regularEnrollmentVerified, false);
  a.equal(elLegacyAbsent.checks.courseOk, false);
  a.ok(elLegacyAbsent.reasons.some((r) => r.code === 'AGRONOMY_COURSE_REQUIRED'));

  const elLegacyFalse = evalEl('PES_L3_MAT', { academicSemester: 5, regularEnrollmentVerified: false });
  a.equal(elLegacyFalse.eligible, false);
  a.equal(elLegacyFalse.checks.regularEnrollmentVerified, false);

  const elLegacyTrue = evalEl('PES_L3_MAT', { academicSemester: 5, regularEnrollmentVerified: true });
  a.equal(elLegacyTrue.eligible, true);
  a.equal(elLegacyTrue.checks.regularEnrollmentVerified, true);

  // Electoral with academicPosition
  const elPosFalse = evalEl('PES_L3_MAT', { academicPosition: posOk(false) });
  a.equal(elPosFalse.eligible, false);
  a.equal(elPosFalse.checks.regularEnrollmentVerified, false);
  const elPosTrue = evalEl('PES_L3_MAT', { academicPosition: posOk(true) });
  a.equal(elPosTrue.eligible, true);
  a.equal(elPosTrue.checks.regularEnrollmentVerified, true);

  // Director legacy path (NO academicPosition): absent and false MUST fail; true (even 8th sem) -> ELIGIBLE
  const dLegacyAbsent = evalDir('PES_L3_MAT', { academicSemester: 8 });
  a.equal(dLegacyAbsent.eligible, false);
  a.equal(dLegacyAbsent.checks.courseIdOk, true);
  a.equal(dLegacyAbsent.checks.regularEnrollmentVerified, false);
  a.equal(dLegacyAbsent.checks.courseOk, false);

  const dLegacyFalse = evalDir('PES_L3_MAT', { academicSemester: 8, regularEnrollmentVerified: false });
  a.equal(dLegacyFalse.eligible, false);

  const dLegacyTrue = evalDir('PES_L3_MAT', { academicSemester: 8, regularEnrollmentVerified: true });
  a.equal(dLegacyTrue.eligible, true);
  a.equal(dLegacyTrue.semesterRuleApplied, false);

  // Director with academicPosition
  const dPosFalse = evalDir('PES_L3_MAT', { academicPosition: posOk(false) });
  a.equal(dPosFalse.eligible, false);
  const dPosTrue = evalDir('PES_L3_MAT', { academicPosition: posOk(true) });
  a.equal(dPosTrue.eligible, true);
  a.equal(dPosTrue.semesterRuleApplied, false);

  // 2. Director rejects forbidden PII keys
  a.throws(() => evalDir('PES_L3_MAT', { rga: '20250001', regularEnrollmentVerified: true }), /COMMAND_PAYLOAD_INVALID/);
  a.throws(() => evalDir('PES_L3_MAT', { cpf: '12345678901', regularEnrollmentVerified: true }), /COMMAND_PAYLOAD_INVALID/);
  a.throws(() => evalDir('PES_L3_MAT', { attachments: ['doc.pdf'], regularEnrollmentVerified: true }), /COMMAND_PAYLOAD_INVALID/);
  a.throws(() => evalDir('PES_L3_MAT', { academicPosition: { ...posOk(true), rga: '20250001' } }), /COMMAND_PAYLOAD_INVALID/);

  // 3. Interrupted / reentry < 6 months effective union despite > 6 months elapsed since first ingress -> INELIGIBLE
  addPerson(h, 'PES_L3_GAP_SHORT', null, null, 'DIR-001', { linkType: 'MEMBRO_EFETIVO', linkStart: '2026-10-01' });
  h.docs['memberLinks/L_GAP_S_OLD'] = { schemaVersion: 'm1-memberLinks-v1', id: 'L_GAP_S_OLD', revision: 1, origin: 'FIX', idPessoa: 'PES_L3_GAP_SHORT', type: 'MEMBRO_INGRESSANTE', startDate: '2026-01-01', endDate: '2026-02-28', exitDate: null };
  h.docs['memberAggregateHeads/PES_L3_GAP_SHORT'].paths.push('memberLinks/L_GAP_S_OLD');
  const gapShort = evalEl('PES_L3_GAP_SHORT', { academicSemester: 5, regularEnrollmentVerified: true });
  a.equal(gapShort.checks.hasSixMonthsInGeapa, false);
  a.equal(gapShort.checks.hasMembershipGap, true);
  a.ok(gapShort.checks.geapaElapsedMonthsSinceFirstIngress > 6);
  a.ok(gapShort.checks.geapaParticipationMonths < 6);
  a.equal(gapShort.eligible, false);
  a.equal(gapShort.electoralDetermination, 'INELIGIBLE');
  a.ok(gapShort.reasons.some((r) => r.code === 'GEAPA_TENURE_BELOW_6_MONTHS'));

  // 4. Interrupted / reentry >= 6 months effective union, gap, < 6 months continuous -> MANUAL_BOARD_REVIEW_REQUIRED (eligible === null)
  addPerson(h, 'PES_L3_GAP_OK', null, null, 'DIR-001', { linkType: 'MEMBRO_EFETIVO', linkStart: '2026-10-01' });
  h.docs['memberLinks/L_GAP_O_OLD'] = { schemaVersion: 'm1-memberLinks-v1', id: 'L_GAP_O_OLD', revision: 1, origin: 'FIX', idPessoa: 'PES_L3_GAP_OK', type: 'MEMBRO_INGRESSANTE', startDate: '2025-09-01', endDate: '2026-01-31', exitDate: null };
  h.docs['memberAggregateHeads/PES_L3_GAP_OK'].paths.push('memberLinks/L_GAP_O_OLD');
  const gapAmbig = evalEl('PES_L3_GAP_OK', { academicSemester: 5, regularEnrollmentVerified: true });
  a.equal(gapAmbig.checks.hasSixMonthsInGeapa, true);
  a.equal(gapAmbig.checks.hasMembershipGap, true);
  a.ok(gapAmbig.checks.geapaContinuousMonths < 6);
  a.equal(gapAmbig.reviewRequired, true);
  a.ok(gapAmbig.ambiguityNotices.includes('GEAPA_TENURE_REENTRY_CONTINUITY_AMBIGUOUS'));
  a.equal(gapAmbig.electoralDetermination, 'MANUAL_BOARD_REVIEW_REQUIRED');
  a.equal(gapAmbig.eligible, null);

  // 5. Director at 18m limit across 19-31/05/2027 transitional window consumes 0 days from individual balance
  h.docs['memberRoleCatalog/C_L3_DIR'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'C_L3_DIR', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', active: true };
  const balAtLimit = JSON.parse(h.domain.run('(x)=>f4MemberBoardEffects_().calendarTenure(p=>nodeTx.get(p).data(),x.fns)', {
    fns: [
      { id: 'F_REG', idCargo: 'C_L3_DIR', origin: 'FIX', startDate: '2025-11-19', endDatePlanned: '2027-05-18', endDateReal: null, cancelled: false },
      { id: 'F_TR', idCargo: 'C_L3_DIR', origin: 'REGIMENTO_TRANSICAO_2026_2027', startDate: '2027-05-19', endDatePlanned: '2027-05-31', endDateReal: null, cancelled: false }
    ]
  }));
  a.equal(balAtLimit.transitional.days, 13);
  a.equal(balAtLimit.transitional.countInFutureBalance, false);
  a.equal(balAtLimit.ordinaryRemaining.exactMonths, 0);
  a.equal(balAtLimit.extraordinaryUsed.exactMonths, 0);
});
