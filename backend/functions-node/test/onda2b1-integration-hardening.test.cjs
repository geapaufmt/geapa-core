'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { fixture } = require('./institutional-fixture.cjs');

function addMemberWithFn(h, id, roleKey, scopeKey, boardId, opts = {}) {
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const roleId = opts.roleId || 'CARGO_' + id;
  const linkId = 'VINC_' + id;
  const fnId = opts.fnId || 'VIG_' + id;
  h.docs['memberIdentities/' + id] = {
    schemaVersion: 'm1-memberIdentities-v1', id, revision: 1, origin: 'FIX',
    idPessoa: id, displayName: 'Sintética ' + id, technicalAccount: false, active: true
  };
  h.docs['memberLinks/' + linkId] = {
    schemaVersion: 'm1-memberLinks-v1', id: linkId, revision: 1, origin: 'FIX',
    idPessoa: id, type: opts.linkType || 'MEMBRO_EFETIVO',
    startDate: opts.linkStart || '2025-01-01', endDate: null, exitDate: null
  };
  h.docs['memberPrivateProfiles/' + id] = {
    schemaVersion: 'm1-memberPrivateProfiles-v1', id, revision: 1, origin: 'FIX',
    idPessoa: id, contactEmail: id.toLowerCase() + '@example.invalid', academicReference: 'REF_SYN'
  };
  h.docs['memberCurrentStates/' + id] = {
    schemaVersion: 'member-state-v1', idPessoa: id, state: opts.linkType || 'MEMBRO_EFETIVO',
    blocked: false, stale: false, sourceRevision: 1, accessEpoch: 1, policyVersion: 1,
    asOf: Ts.fromMillis(h.now), startsAt: Ts.fromMillis(h.now - 86400000),
    validUntil: Ts.fromMillis(h.now + 365 * 86400000), egressEndsAtExclusive: null, technicalAccount: false
  };
  h.docs['memberAuthzSubjects/' + id] = {
    schemaVersion: 'member-authz-subject-v13', idPessoa: id, revision: 1, active: true, authzEpoch: 1, approvalRef: 'APV_SYN_1', updatedAt: Ts.fromMillis(h.now)
  };
  if (roleKey) {
    h.docs['memberRoleCatalog/' + roleId] = {
      schemaVersion: 'm1-memberRoleCatalog-v1', id: roleId, revision: 1, origin: 'FIX',
      roleKey, group: opts.group || 'DIRETORIA', active: true
    };
    h.docs['memberFunctions/' + fnId] = {
      schemaVersion: 'm1-memberFunctions-v2', id: fnId, revision: 1, origin: 'FIX',
      idPessoa: id, idVinculo: linkId, idCargo: roleId, scopeKey,
      idDiretoria: boardId, idTermo: opts.termId || 'TERM-001',
      startDate: opts.fnStart || '2026-05-19', endDatePlanned: opts.fnEnd || '2027-05-18',
      endDateReal: opts.endDateReal || null
    };
  }
  h.docs['memberAggregateHeads/' + id] = {
    schemaVersion: 'm11-head-v1', id, kind: 'PERSON', revision: 1,
    paths: ['memberIdentities/' + id, 'memberLinks/' + linkId, 'memberPrivateProfiles/' + id, ...(roleKey ? ['memberFunctions/' + fnId] : [])]
  };
  return { roleId, linkId, fnId };
}

test('Onda 2B.1 hardening: server-only presidential vacancy, OP-085, 118 spoofing guard', () => {
  const { createDomain } = require('../src/domain.cjs');
  const { encode, decode } = require('../src/firestore.cjs');
  const h = fixture('PRESIDENTE');
  h.now = Date.parse('2026-12-26T15:00:00Z');
  addMemberWithFn(h, 'PES_VP_H', 'VICE_PRESIDENTE', 'PRESIDENCIA', 'DIR-001');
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

  // 1. Caller flag boardHasPresident:false is NEVER trusted
  const spoofed = JSON.parse(qDomain.run(
    '(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_VP_H","DIR-001",x.now,{boardHasPresident:false,boardHasVice:false,requireBoard:true,requireReason:true})',
    { now: h.now }
  ));
  a.equal(spoofed.authorized, false);
  a.equal(spoofed.reason, 'PRESIDENTIAL_SUBSTITUTION_REQUIRED');

  // 2. Active president present -> server query denies VP vacancy
  const activePres = JSON.parse(qDomain.run(
    '(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_VP_H","DIR-001",x.now,{allowQuery:true,config:nodeConfig,requireBoard:true,requireReason:true})',
    { now: h.now }
  ));
  a.equal(activePres.authorized, false);
  a.equal(activePres.reason, 'PRESIDENTIAL_SUBSTITUTION_REQUIRED');

  // 3. President ended + missing board doc -> fail-closed (BOARD_COMPOSITION_UNAVAILABLE)
  h.docs['memberFunctions/VIG-001'].endDateReal = '2026-12-20';
  const savedBoard = h.docs['memberGovernanceBoards/DIR-001'];
  delete h.docs['memberGovernanceBoards/DIR-001'];
  const noBoard = JSON.parse(qDomain.run(
    '(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_VP_H","DIR-001",x.now,{allowQuery:true,config:nodeConfig,requireBoard:true,requireReason:true})',
    { now: h.now }
  ));
  a.equal(noBoard.authorized, false);
  a.equal(noBoard.reason, 'BOARD_COMPOSITION_UNAVAILABLE');
  h.docs['memberGovernanceBoards/DIR-001'] = savedBoard;

  // 4. President ended + missing roleCatalog for a board function -> fail-closed
  const savedRole = h.docs['memberRoleCatalog/CARGO_PES_VP_H'];
  delete h.docs['memberRoleCatalog/CARGO_PES_VP_H'];
  const missingRole = JSON.parse(qDomain.run(
    '(x)=>f4PresidentialAuthority_().findActiveBoardRoles(p=>nodeTx.get(p).data(),"DIR-001","2026-12-26",nodeConfig,{allowQuery:true,expectedViceFunctionId:"VIG_PES_VP_H"})',
    {}
  ));
  a.equal(missingRole.verified, false);
  h.docs['memberRoleCatalog/CARGO_PES_VP_H'] = savedRole;

  // 5. President ended + complete verified board query -> VP vacancy granted
  const verified = JSON.parse(qDomain.run(
    '(x)=>f4PresidentialAuthority_().resolve(p=>nodeTx.get(p).data(),"PES_VP_H","DIR-001",x.now,{allowQuery:true,config:nodeConfig,requireBoard:true,requireReason:true})',
    { now: h.now }
  ));
  a.equal(verified.authorized, true);
  a.equal(verified.kind, 'VICE_PRESIDENTE_VACANCIA');

  // 6. OP-085 stays disabled without institutionalPresidentialSubstitutionControl/current
  a.throws(() => qDomain.run(
    '(x)=>f4PresidentialAuthority_().planMutation(p=>nodeTx.get(p).data(),{config:nodeConfig,clock:()=>x.now,actorPersonId:"PES-000001",actorRoles:["DIRETOR_ADMINISTRATIVO"],operationId:"a".repeat(32)},{action:"START",expectedRevision:0,boardId:"DIR-001",substitutePersonId:"PES_VP_H",substituteFunctionId:"VIG_PES_VP_H",kind:"ABSENCE_OR_IMPEDIMENT",startsAt:x.now-1000,endsAt:x.now+3600000,reason:"Ausência temporária sintética",evidenceRef:null})',
    { now: h.now }
  ), /PILOT_DISABLED/);

  // 7. All 10 presidential authority readers delegate cleanly without ad-hoc flags or client vacancy bypass
  const fs = require('node:fs');
  const path = require('node:path');
  const root = path.resolve(__dirname, '../../..');
  for (const rel of [
    'activities/v2/190_act_contextual_edit.gs',
    'activities/v2/191_act_rectification_auth.gs',
    'institutional/204_institutional_parameters.gs',
    'institutional/211_board_procedures.gs',
    'institutional/214_board_automation.gs',
    'institutional/215_institutional_norm_management.gs',
    'institutional/216_institutional_registry.gs',
    'members/93a_member_course_catalog.gs',
    'members/108_member_board_effects.gs',
    'members/118_member_privacy_governance.gs'
  ]) {
    const src = fs.readFileSync(path.join(root, rel), 'utf8');
    a.ok(src.includes('f4PresidentialAuthority_()'), 'Missing f4PresidentialAuthority_() in ' + rel);
    a.equal(src.includes('boardHasPresident:false'), false, 'Client/hardcoded vacancy bypass in ' + rel);
    a.equal(src.includes('vp?.hasActiveSubstitution'), false, 'Ad-hoc flag in ' + rel);
  }
});

test('Onda 2B.1 hardening: voting parity (exclusion, denominator, single vote, composition change) across 211/213/214/108', () => {
  const h = fixture('PRESIDENTE');
  const now = Date.parse('2026-12-26T15:00:00Z');
  h.now = now;
  const baseProc = {
    type: 'EXTRAORDINARY_EXTENSION',
    rule: 'ABSOLUTE_MAJORITY',
    state: 'OPEN',
    contentVersion: 1,
    contentHash: 'c'.repeat(64),
    openedAt: now - 3600000,
    deadline: now + 3600000,
    allowEarlyClose: true,
    electorate: {
      boardId: 'DIR-001',
      boardRevision: 1,
      quorumCount: 3,
      excludedPersonIds: ['PES_TARGET'],
      people: [
        { personId: 'PES_PRES', name: 'Pres', functions: [{ id: 'F1', roleKey: 'PRESIDENTE' }] },
        { personId: 'PES_ADM', name: 'Adm', functions: [{ id: 'F2', roleKey: 'DIRETOR_ADMINISTRATIVO' }] },
        { personId: 'PES_TARGET', name: 'Target', functions: [{ id: 'F3', roleKey: 'DIRETOR_COMUNICACAO' }] }
      ]
    },
    votes: [
      { personId: 'PES_PRES', choice: 'YES', at: now - 1000, contentVersion: 1, contentHash: 'c'.repeat(64), operationId: '1'.repeat(32) },
      { personId: 'PES_TARGET', choice: 'YES', at: now - 900, contentVersion: 1, contentHash: 'c'.repeat(64), operationId: '2'.repeat(32) }
    ]
  };
  // Even with injected YES from excluded interested director, quorum is 3 (need 2 valid YES) -> INSUFFICIENT_MANIFESTATIONS (with 1 absent) and REJECTED (with 1 NO)
  const out = h.domain.run('(x)=>f4BoardProcedures_().outcome(x.p,x.now)', { p: baseProc, now: baseProc.deadline + 1 });
  a.equal(JSON.parse(out), 'INSUFFICIENT_MANIFESTATIONS');
  const withNo = { ...baseProc, votes: [baseProc.votes[0], { personId: 'PES_ADM', choice: 'NO', at: now - 800, contentVersion: 1, contentHash: 'c'.repeat(64), operationId: '4'.repeat(32) }] };
  a.equal(JSON.parse(h.domain.run('(x)=>f4BoardProcedures_().outcome(x.p,x.now)', { p: withNo, now: baseProc.deadline + 1 })), 'REJECTED');
  // Adding second valid YES (from ADM) -> 2/3 -> APPROVED; early close completes when 2 eligible voters voted
  const withAdm = { ...baseProc, votes: [baseProc.votes[0], { personId: 'PES_ADM', choice: 'YES', at: now - 800, contentVersion: 1, contentHash: 'c'.repeat(64), operationId: '3'.repeat(32) }] };
  a.equal(JSON.parse(h.domain.run('(x)=>f4BoardProcedures_().outcome(x.p,x.now)', { p: withAdm, now })), 'APPROVED');
  // electorateBase strips quorumCount and excludedPersonIds for composition hash parity
  const baseObj = JSON.parse(h.domain.run('(e)=>f4BoardProcedures_().electorateBase(e)', baseProc.electorate));
  a.equal(Object.hasOwn(baseObj, 'quorumCount'), false);
  a.equal(Object.hasOwn(baseObj, 'excludedPersonIds'), false);
  a.equal(baseObj.people.length, 3);
});

test('Onda 2B.1 hardening: EFFECTIVE delegation revocation on next operation (open tabs via recheck & new authorize)', () => {
  const h = fixture('DIRETOR_ADMINISTRATIVO');
  const now = Date.parse('2026-12-26T15:00:00Z');
  h.now = now;
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const auth = h.docs['memberAuthorityControl/MEMBERS'];
  const adv = addMemberWithFn(h, 'PES_ADV_SYN', 'ASSESSOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'DIR-001', { group: 'ASSESSORIA' });
  h.docs['memberAuthBindings/UID_ADV_SYN'] = {
    schemaVersion: 'binding-v1', id: 'UID_ADV_SYN', uid: 'UID_ADV_SYN', idPessoa: 'PES_ADV_SYN',
    revision: 1, bindingVersion: 1, policyVersion: 1, sourceRevision: 1, active: true, domainVersion: 'm11',
    origin: 'FIX', createdAt: now - 86400000, updatedAt: now - 86400000
  };
  h.docs['portalUsers/UID_ADV_SYN'] = JSON.parse(h.domain.run(
    '(x)=>f4MemberRepository_().bindingView(x.b,x.p)',
    { b: h.docs['memberAuthBindings/UID_ADV_SYN'], p: h.docs['memberIdentities/PES_ADV_SYN'] }
  ));
  h.docs['memberExplicitGrants/GR_ADV_SYN'] = {
    schemaVersion: 'member-explicit-grant-v13',
    id: 'GR_ADV_SYN',
    revision: 1,
    active: true,
    origin: 'FIX_DELEGATION',
    uid: 'UID_ADV_SYN',
    idPessoa: 'PES_ADV_SYN',
    bindingVersion: 1,
    subjectEpoch: 1,
    issuerRef: 'PES-000001',
    approvalRef: 'APV_SYN_1',
    environment: 'DEV',
    runId: null,
    actorScopes: ['ADMINISTRACAO'],
    capabilities: ['MEMBERS_CASE_READ'],
    fieldMasks: { MEMBERS_CASE_READ: ['idPessoa'] },
    targets: { ownPerson: false, allowedPersons: ['PES_ADV_SYN'], allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: [], allowedRoles: [], commandScopes: [], allowedResources: ['memberIdentities/PES_ADV_SYN'] },
    issuedAt: Ts.fromMillis(now - 86400000),
    expiresAt: Ts.fromMillis(now + 86400000)
  };

  // Pre-loss authorization succeeds and issues proof for an open tab
  const req = {
    schemaVersion: 'member-authz-request-v13',
    uid: 'UID_ADV_SYN',
    kind: 'EXPLICIT',
    sourceId: 'GR_ADV_SYN',
    functionId: null,
    actorScope: 'ADMINISTRACAO',
    capability: 'MEMBERS_CASE_READ',
    expected: {
      authorityEpoch: auth.epoch,
      policyEpoch: auth.policyEpoch,
      readAuthzEpoch: auth.readAuthzEpoch,
      subjectEpoch: 1,
      bindingVersion: 1,
      personRevision: 1,
      authorizationRevision: 1
    },
    target: { personId: 'PES_ADV_SYN', scopeKey: 'ADMINISTRACAO', boardId: null, roleKey: null, resources: ['memberIdentities/PES_ADV_SYN'], caseId: 'CASE_SYN_1', purpose: 'DELEGATION_TEST', fieldMask: ['idPessoa'], linkId: null, effect: null, effectiveDate: null },
    evidenceRefs: [],
    tokenMs: now + 3600000,
    admissionMs: now + 3600000
  };
  const before = JSON.parse(h.domain.run(
    '(x)=>{const T=f4Firestore_().Timestamp;const q={...x.req,tokenExpiresAt:T.fromMillis(x.req.tokenMs),admissionExpiresAt:T.fromMillis(x.req.admissionMs)};delete q.tokenMs;delete q.admissionMs;const p=f4MemberAuthz_().authorize(path=>nodeTx.get(path).data(),q,x.now).proof;return {grantId:p.grantId,issuedMs:p.issuedAt.toMillis(),expiresMs:p.expiresAt.toMillis(),proof:{...p,issuedAt:undefined,expiresAt:undefined}};}',
    { req, now }
  ));
  a.equal(before.grantId, 'GR_ADV_SYN');

  // Plan board change transition (no successor -> AWAITING_SUCCESSOR, zero temporary powers)
  const plan = JSON.parse(h.domain.run(
    '(x)=>f4AdvisoryTransition_().planBoardChangeTransition({boardId:"DIR-001",boardTransitionDate:"2026-12-26",now:x.now,outgoingDirector:{personId:"PES-000001",functionId:"VIG-001"},successorDirector:null,delegations:[{id:"GR_ADV_SYN",grantedByPersonId:"PES-000001",granteePersonId:"PES_ADV_SYN",scopeKey:"ADMINISTRACAO",capability:"MEMBERS_CASE_READ",active:true}],advisors:[{personId:"PES_ADV_SYN",functionId:x.fnId,endDatePlanned:"2027-05-18",endDateReal:null}]})',
    { now, fnId: adv.fnId }
  ));
  a.equal(plan.planningOnly, true);
  a.equal(plan.conventionStatus, 'PROPOSED_TECHNICAL_CONVENTION');
  a.equal(plan.advisorTransitions[0].state, 'AWAITING_SUCCESSOR');
  a.deepEqual(plan.advisorTransitions[0].activeDelegatedPermissions, []);
  a.equal(plan.advisorTransitions[0].grantsNewPermissionsDuringWindow, false);

  // Apply REAL revocation writes
  const rev = JSON.parse(h.domain.run(
    '(x)=>f4AdvisoryTransition_().planDelegationRevocationWrites(p=>nodeTx.get(p).data(),x.plan,x.now)',
    { plan, now }
  ));
  a.equal(rev.authorityControlBumped, true);
  a.deepEqual(rev.revokedGrantIds, ['GR_ADV_SYN']);
  a.deepEqual(rev.bumpedSubjectIds, ['PES_ADV_SYN']);
  for (const w of rev.writes) h.docs[w.path] = w.data;

  // Next operation on OPEN TAB (recheck) AND NEW authorize MUST fail immediately!
  a.throws(() => h.domain.run(
    '(x)=>{const T=f4Firestore_().Timestamp;const q={...x.req,tokenExpiresAt:T.fromMillis(x.req.tokenMs),admissionExpiresAt:T.fromMillis(x.req.admissionMs)};delete q.tokenMs;delete q.admissionMs;const pr={...x.before.proof,issuedAt:T.fromMillis(x.before.issuedMs),expiresAt:T.fromMillis(x.before.expiresMs)};return f4MemberAuthz_().recheck(path=>nodeTx.get(path).data(),q,pr,x.now);}',
    { req, before, now: now + 1000 }
  ));
  a.throws(() => h.domain.run(
    '(x)=>{const T=f4Firestore_().Timestamp;const q={...x.req,tokenExpiresAt:T.fromMillis(x.req.tokenMs),admissionExpiresAt:T.fromMillis(x.req.admissionMs)};delete q.tokenMs;delete q.admissionMs;return f4MemberAuthz_().authorize(path=>nodeTx.get(path).data(),q,x.now);}',
    { req, now: now + 1000 }
  ));

  // 15-day confirmation window check: confirm keeps link ONLY, never restores delegated permissions
  const withSucc = JSON.parse(h.domain.run(
    '(x)=>f4AdvisoryTransition_().planBoardChangeTransition({boardId:"DIR-001",boardTransitionDate:"2026-12-26",now:x.now,outgoingDirector:{personId:"PES-000001",functionId:"VIG-001"},successorDirector:{personId:"PES_SUCC_1",functionId:"VIG_SUCC_1",investitureDate:"2026-12-26"},delegations:[],advisors:[{personId:"PES_ADV_SYN",functionId:x.fnId,endDatePlanned:"2027-05-18",endDateReal:null}]})',
    { now, fnId: adv.fnId }
  ));
  const confirmed = JSON.parse(h.domain.run(
    '(x)=>f4AdvisoryTransition_().resolveAdvisorConfirmation(x.rec,"CONFIRM",{personId:"PES_SUCC_1"},x.now)',
    { rec: withSucc.advisorTransitions[0], now: now + 5 * 86400000 }
  ));
  a.equal(confirmed.state, 'CONFIRMED');
  a.equal(confirmed.linkPreserved, true);
  a.deepEqual(confirmed.restoredPermissions, []);
  const expired = JSON.parse(h.domain.run(
    '(x)=>f4AdvisoryTransition_().resolveAdvisorConfirmation(x.rec,"EXPIRE",null,x.now)',
    { rec: withSucc.advisorTransitions[0], now: withSucc.windowEndsAtExclusive }
  ));
  a.equal(expired.state, 'EXPIRED_UNCONFIRMED');
  a.equal(expired.linkPreserved, false);
});

test('Onda 2B.1 hardening: 13 transitional days (19-31/05/2027) zero limit consumption, positive/zero balance, presidential eligibility, inactive executor, March-ended seat', () => {
  const h = fixture('PRESIDENTE');
  const now = Date.parse('2026-12-26T15:00:00Z');
  h.now = now;
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  h.docs['memberGovernanceBoards/DIR_2026_2027'] = {
    schemaVersion: 'm1-memberGovernanceBoards-v1', id: 'DIR_2026_2027', revision: 1, origin: 'FIX',
    name: 'Diretoria 2026-2027', startDate: '2026-05-19', endDate: '2027-05-18'
  };
  h.docs['memberGovernanceTerms/TERM-2026'] = {
    schemaVersion: 'm1-memberGovernanceTerms-v1', id: 'TERM-2026', revision: 1, origin: 'FIX',
    name: 'Termo 2026-2027', startDate: '2026-05-19', endDate: '2027-05-18'
  };
  h.docs['memberGovernanceBoardTerms/BT_2026'] = {
    schemaVersion: 'm1-memberGovernanceBoardTerms-v1', id: 'BT_2026', revision: 1, origin: 'FIX',
    idDiretoria: 'DIR_2026_2027', idTermo: 'TERM-2026', startDate: '2026-05-19', endDate: '2027-05-18'
  };
  h.docs['memberBoardHeads/DIR_2026_2027'] = {
    schemaVersion: 'm11-head-v1', id: 'DIR_2026_2027', kind: 'BOARD', revision: 1,
    paths: ['memberGovernanceBoards/DIR_2026_2027', 'memberGovernanceBoardTerms/BT_2026']
  };
  // Positive balance (12m used -> 6m ordinary remaining after transition + 13d in history)
  addMemberWithFn(h, 'PES_POS', 'DIRETOR_COMUNICACAO', 'COMUNICACAO', 'DIR_2026_2027', { termId: 'TERM-2026', fnStart: '2026-05-19', fnEnd: '2027-05-18' });
  // Zero balance (24m used -> protected by Art. 43 until 31/05, 0 remaining, blocked after)
  addMemberWithFn(h, 'PES_ZERO', 'DIRETOR_EXTENSAO', 'EXTENSAO', 'DIR_2026_2027', { termId: 'TERM-2026', fnStart: '2025-05-19', fnEnd: '2027-05-18' });
  h.docs['memberGovernanceTerms/TERM-2025'] = {
    schemaVersion: 'm1-memberGovernanceTerms-v1', id: 'TERM-2025', revision: 1, origin: 'FIX',
    name: 'Termo 2025-2026', startDate: '2025-05-19', endDate: '2026-05-18'
  };
  h.docs['memberGovernanceBoardTerms/BT_2025'] = {
    schemaVersion: 'm1-memberGovernanceBoardTerms-v1', id: 'BT_2025', revision: 1, origin: 'FIX',
    idDiretoria: 'DIR_2026_2027', idTermo: 'TERM-2025', startDate: '2025-05-19', endDate: '2026-05-18'
  };
  h.docs['memberBoardHeads/DIR_2026_2027'].paths.push('memberGovernanceBoardTerms/BT_2025');
  h.docs['memberFunctions/VIG_PES_ZERO'].startDate = '2026-05-19';
  h.docs['memberFunctions/VIG_PES_ZERO_OLD'] = {
    schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_PES_ZERO_OLD', revision: 1, origin: 'FIX',
    idPessoa: 'PES_ZERO', idVinculo: 'VINC_PES_ZERO', idCargo: 'CARGO_PES_ZERO', scopeKey: 'EXTENSAO',
    idDiretoria: 'DIR_2026_2027', idTermo: 'TERM-2025', startDate: '2025-05-19', endDatePlanned: '2026-05-18', endDateReal: '2026-05-18'
  };
  h.docs['memberAggregateHeads/PES_ZERO'].paths.push('memberFunctions/VIG_PES_ZERO_OLD');
  // March-ended seat -> must NOT be reactivated
  addMemberWithFn(h, 'PES_MARCH', 'DIRETOR_EVENTOS', 'EVENTOS', 'DIR_2026_2027', { termId: 'TERM-2026', fnStart: '2026-05-19', fnEnd: '2027-05-18', endDateReal: '2027-03-15' });
  // Future Presidential candidate (6m ordinary used -> keeps exactly 12m ordinary remaining!)
  addMemberWithFn(h, 'PES_PRES_CAND', 'DIRETOR_FINANCEIRO', 'FINANCAS', 'DIR_2026_2027', { termId: 'TERM-2026', fnStart: '2026-11-19', fnEnd: '2027-05-18' });

  const sim = JSON.parse(h.domain.run(
    '(x)=>f4BoardTransition2026_().simulateTransition(p=>nodeTx.get(p).data(),{boardId:"DIR_2026_2027",personIds:["PES_POS","PES_ZERO","PES_MARCH","PES_PRES_CAND"],now:x.now})',
    { now }
  ));
  a.equal(sim.planningOnly, true);
  a.equal(sim.defaultCountTransitionalDaysInLimit, false);
  a.equal(sim.boardTransition.transitionalDays, 13);

  const pos = sim.people.find((p) => p.personId === 'PES_POS');
  a.equal(pos.eligibleForExtension, true);
  a.equal(pos.historicalAccounting.transitionalDaysAdded, 13);
  a.equal(Math.round(pos.balanceConsumption.effective.ordinaryRemainingForFuture.exactMonths), 6);
  a.equal(Math.round(pos.balanceConsumption.effective.extraordinaryRemainingForFuture.exactMonths), 6);

  const zero = sim.people.find((p) => p.personId === 'PES_ZERO');
  a.equal(zero.eligibleForExtension, true);
  a.equal(zero.transitionalContinuity.exceeds24mDuringTransition, true);
  a.equal(zero.transitionalContinuity.blockedAfterTransitionEnd, true);
  a.equal(zero.balanceConsumption.effective.ordinaryRemainingForFuture.exactMonths, 0);
  a.equal(zero.balanceConsumption.effective.extraordinaryRemainingForFuture.exactMonths, 0);

  const mar = sim.people.find((p) => p.personId === 'PES_MARCH');
  a.equal(mar.eligibleForExtension, false);
  a.equal(mar.extensionBlocker, 'NO_ACTIVE_FUNCTION_ENDING_2027_05_18');

  const cand = sim.people.find((p) => p.personId === 'PES_PRES_CAND');
  a.equal(cand.eligibleForExtension, true);
  a.equal(cand.historicalAccounting.transitionalDaysAdded, 13);
  a.ok(cand.balanceConsumption.effective.ordinaryRemainingForFuture.exactMonths + 1e-6 >= 12);

  // Confirm memberFunctions v4 is NOT written anywhere (executor inactive)
  a.equal(Object.values(h.docs).some((d) => d?.schemaVersion === 'm1-memberFunctions-v4'), false);
});
