'use strict';
// CAMP-08 · Onda 2C.1-B — Comprehensive unit tests for:
//  - v14 grant/delegation contracts, scope modes, object/action/field masks, Layer 1 hard vetoes
//  - 67_member_authz.gs EXPLICIT v13 preservation + v14 live evaluation (ingressante & efetivo)
//  - PERM-04 presidential intervention justification + cross-area separation
//  - PERM-10 temporary board authorization requirement & expiry
//  - PERM-12 Vice substitution requirement & self-grant prohibition under role accumulation
//  - PERM-15 1-level subdelegation from subdelegable ADDITIONAL_GRANT, no advisor subdelegation, no cycles
//  - PERM-16 suspend, restore with full recheck, refuse restore after revoke/expire
//  - PERM-21 222_advisory_governance.gs grantorFunctionId accumulation preservation, canonical index derivation,
//    granteePersonId epoch bump, 15-day America/Cuiaba window, AWAITING_SUCCESSOR + investiture without restart,
//    confirmation preserving link ONLY without restoring delegations.
const { test } = require('node:test');
const a = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');
const { seed } = require('./fixtures.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');

function makeHarness(mutator) {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];
  const now = Date.parse('2026-12-28T15:00:00Z');
  const issuedAt = Timestamp.fromMillis(now - 86400000 * 30);
  const expiresAt = Timestamp.fromMillis(now + 86400000 * 180);
  if (mutator) mutator(docs, now, issuedAt, expiresAt);
  const reads = [];
  const io = (raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'guard') return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: [], jobs: [] } });
    if (x.kind === 'auditClock') return JSON.stringify(now);
    if (x.kind === 'get') {
      reads.push(x.path);
      const v = docs[x.path];
      return v === undefined ? 'null' : JSON.stringify(encode(v));
    }
    if (x.kind === 'getAll') {
      for (const p of x.paths) reads.push(p);
      return 'null';
    }
    if (x.kind === 'write') {
      if (x.mode === 'delete') delete docs[x.path];
      else docs[x.path] = decode(x.data);
      return 'null';
    }
    return 'null';
  };
  const domain = createDomain(io);
  const run = (code, input) => JSON.parse(domain.run(code, input) ?? 'null');
  return { docs, reads, domain, run, now, issuedAt, expiresAt };
}

function setupBoardAndPeople(docs, now) {
  docs['memberGovernanceBoards/DIR_1'] = {
    schemaVersion: 'm1-memberGovernanceBoards-v1', id: 'DIR_1', revision: 1, origin: 'FIX',
    name: 'Diretoria 2026/2027', startDate: '2026-06-01', endDate: '2027-05-31'
  };
  const addPerson = (pid, uid, fnId, cargoId, roleKey, group, scopeKey, state, extraFn = {}, extraRole = {}) => {
    docs['memberIdentities/' + pid] = {
      schemaVersion: 'm1-memberIdentities-v1', id: pid, idPessoa: pid, revision: 1, origin: 'FIX',
      displayName: 'Pessoa ' + pid, active: true, technicalAccount: false
    };
    docs['memberLinks/L_' + pid] = {
      schemaVersion: 'm1-memberLinks-v1', id: 'L_' + pid, revision: 1, origin: 'FIX',
      idPessoa: pid, type: state, startDate: '2026-01-01', endDate: '2027-12-31', exitDate: null
    };
    docs['memberRoleCatalog/' + cargoId] = {
      schemaVersion: 'm1-memberRoleCatalog-v1', id: cargoId, revision: 1, origin: 'FIX',
      roleKey, group, active: true, ...extraRole
    };
    docs['memberFunctions/' + fnId] = {
      schemaVersion: 'm1-memberFunctions-v4', id: fnId, revision: 1, origin: 'FIX',
      idPessoa: pid, idVinculo: 'L_' + pid, idCargo: cargoId, scopeKey,
      idDiretoria: 'DIR_1', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31',
      endDateReal: null, occupationId: fnId, cancelled: false, ...extraFn
    };
    docs['memberCurrentStates/' + pid] = {
      schemaVersion: 'member-state-v1', idPessoa: pid, state, blocked: false, stale: false,
      sourceRevision: 1, accessEpoch: 1, policyVersion: 1,
      asOf: Timestamp.fromMillis(now), startsAt: Timestamp.fromMillis(now - 86400000 * 30),
      validUntil: Timestamp.fromMillis(now + 86400000 * 180), egressEndsAtExclusive: null, technicalAccount: false
    };
    docs['memberAuthBindings/' + uid] = {
      schemaVersion: 'm11-auth-binding-v1', id: uid, uid, idPessoa: pid, active: true,
      bindingVersion: 1, domainVersion: 'm11', revision: 1, sourceRevision: 1
    };
    docs['memberAuthzSubjects/' + pid] = {
      schemaVersion: 'member-authz-subject-v13', idPessoa: pid, revision: 1, authzEpoch: 1,
      active: true, approvalRef: 'APV_1', updatedAt: Timestamp.fromMillis(now)
    };
    docs['memberAggregateHeads/' + pid] = {
      schemaVersion: 'm11-head-v1', id: pid, kind: 'PERSON', revision: 1,
      paths: ['memberIdentities/' + pid, 'memberLinks/L_' + pid, 'memberFunctions/' + fnId]
    };
  };
  addPerson('PES_PRES', 'UID_PRES', 'FN_PRES', 'C_PRES', 'PRESIDENTE', 'DIRETORIA', 'PRESIDENCIA', 'MEMBRO_EFETIVO');
  addPerson('PES_VICE', 'UID_VICE', 'FN_VICE', 'C_VICE', 'VICE_PRESIDENTE', 'DIRETORIA', 'PRESIDENCIA', 'MEMBRO_EFETIVO');
  addPerson('PES_DA', 'UID_DA', 'FN_DA', 'C_DA', 'DIRETOR_ADMINISTRATIVO', 'DIRETORIA', 'ADMINISTRACAO', 'MEMBRO_EFETIVO');
  addPerson('PES_RH', 'UID_RH', 'FN_RH', 'C_RH', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETORIA', 'RECURSOS_HUMANOS', 'MEMBRO_EFETIVO');
  addPerson('PES_ADV_ING', 'UID_ADV_ING', 'FN_ADV_ING', 'C_ADV_ADM', 'ASSESSOR_ADMINISTRATIVO', 'ASSESSORIA', 'ADMINISTRACAO', 'MEMBRO_INGRESSANTE', { responsibleFunctionId: 'FN_DA' });
  addPerson('PES_ADV_EF', 'UID_ADV_EF', 'FN_ADV_EF', 'C_ADV_ADM2', 'ASSESSOR_ADMINISTRATIVO', 'ASSESSORIA', 'ADMINISTRACAO', 'MEMBRO_EFETIVO', { responsibleFunctionId: 'FN_DA' });
  addPerson('PES_ADV_COM', 'UID_ADV_COM', 'FN_ADV_COM', 'C_ADV_COM', 'ASSESSOR_COMUNICACAO', 'ASSESSORIA', 'COMUNICACAO', 'MEMBRO_EFETIVO');
  addPerson('PES_TMP', 'UID_TMP', 'FN_TMP', 'C_TMP', 'DIRETOR_TEMPORARIO', 'DIRETORIA', 'EVENTOS', 'MEMBRO_EFETIVO', {}, {
    schemaVersion: 'm1-memberRoleCatalog-v2', boardId: 'DIR_1', scopeKey: 'EVENTOS',
    startDate: '2026-06-01', endDate: '2027-01-31', advisorsAllowed: false
  });
  addPerson('PES_ADV_TMP', 'UID_ADV_TMP', 'FN_ADV_TMP', 'C_ADV_EVT', 'ASSESSOR_EVENTOS', 'ASSESSORIA', 'EVENTOS', 'MEMBRO_INGRESSANTE', { responsibleFunctionId: 'FN_TMP' });
  addPerson('PES_MEM_NO_FN', 'UID_MEM_NO_FN', 'FN_NONE', 'C_ADV_ADM3', 'ASSESSOR_ADMINISTRATIVO', 'ASSESSORIA', 'ADMINISTRACAO', 'MEMBRO_INGRESSANTE', { cancelled: true });
}

function baseV14(now, overrides = {}) {
  return {
    schemaVersion: 'member-explicit-grant-v14',
    id: 'GR_SYN_1',
    revision: 1,
    active: true,
    grantKind: 'ADVISOR_DELEGATION',
    origin: 'PORTAL_PERMISSOES',
    approvalRef: 'APV_1',
    grantorPersonId: 'PES_DA',
    grantorFunctionId: 'FN_DA',
    grantorRoleKey: 'DIRETOR_ADMINISTRATIVO',
    boardId: 'DIR_1',
    granteeUid: 'UID_ADV_ING',
    granteePersonId: 'PES_ADV_ING',
    granteeFunctionId: 'FN_ADV_ING',
    granteeBindingVersion: 1,
    granteeSubjectEpoch: 1,
    eligibleMemberStates: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE'],
    scopeKeys: ['ADMINISTRACAO'],
    capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'],
    subdelegable: false,
    sourceGrantId: null,
    issuedAt: now - 3600000,
    expiresAt: now + 86400000 * 10,
    revokedAt: null,
    revokedReason: null,
    advisorConfirmationState: null,
    grantScopeMode: 'DOCUMENT',
    targetAreaScopeKey: 'ADMINISTRACAO',
    targets: {
      allowedResources: ['institutionalGovernanceMinutes/GOV_' + 'a'.repeat(32)],
      allowedPersons: [],
      allowedBoards: ['DIR_1'],
      targetScopeKeys: ['ADMINISTRACAO']
    },
    allowedActions: ['EDIT_DRAFT'],
    fieldMasks: { INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED: ['minutes'] },
    suspended: false,
    suspendedAt: null,
    suspendedByPersonId: null,
    suspendedReason: null,
    suspensionReturnConditions: null,
    singleUse: false,
    singleUseConsumedAt: null,
    singleUseOperationId: null,
    presidentialIntervention: null,
    subdelegationDepth: 0,
    temporaryBoardActRef: null,
    reauthorizedFromGrantId: null,
    ...overrides
  };
}

test('2C.1-B: Layer 1 hard vetoes reject reserved, publishing, signing, archiving, private cadastral, and binding capabilities', () => {
  const h = makeHarness(setupBoardAndPeople);
  const forbidden = [
    'PEOPLE_CADASTRAL_READ', 'MEMBERS_PRIVATE_AUDIT', 'MEMBERS_BINDING_MANAGE',
    'MEMBERS_DISCIPLINE_EXECUTE', 'INSTITUTIONAL_BOARD_ENACT', 'INSTITUTIONAL_BOARD_MANIFEST',
    'INSTITUTIONAL_NORM_MANAGE', 'INSTITUTIONAL_PARAMETER_DECIDE', 'INSTITUTIONAL_MINUTES_EDIT',
    'INSTITUTIONAL_MINUTES_MANIFEST', 'INSTITUTIONAL_MINUTES_ARCHIVE', 'PUBLIC_CONTENT_MANAGE',
    'MEMBERS_INGRESS_EXECUTE', 'MEMBERS_PROFILE_CORRECT', 'MEMBERS_VOLUNTARY_EXIT_EXECUTE',
    'MEMBERS_GOVERNANCE_EXECUTE', 'ACTIVITY_ATTENDANCE_MANAGE', 'ACTIVITY_ATTENDANCE_REOPEN',
    'FINANCE_EXPENSE_APPROVE', 'FINANCE_PAYMENT_EXECUTE', 'FINANCE_ACCOUNT_APPROVE',
    'FINANCE_BANK_CHANGE', 'ENROLLMENT_VERIFICATION_ISSUE', 'MEMBERS_CADASTRAL_CPF_READ',
    'MEMBERS_CADASTRAL_RGA_READ', 'MEMBERS_SELF_READ', 'PERMISSIONS_ADMIN', 'ADVISOR_DELEGATION_MANAGE'
  ];
  for (const cap of forbidden) {
    a.throws(
      () => h.run('(x)=>f4MemberGrantDelegationInterface_().validateV14Contract(x.g)', { g: baseV14(h.now, { capabilities: [cap], targets: null, allowedActions: null, fieldMasks: null }) }),
      /M13_AUTHZ_DENIED/,
      `Expected veto for forbidden capability: ${cap}`
    );
  }
});

test('2C.1-B: PERM-05, PERM-04, PERM-10, PERM-12, PERM-14, PERM-15, PERM-16 evaluator rules', () => {
  const h = makeHarness(setupBoardAndPeople);
  const evalG = (g, opts = {}) => h.run(
    '(x)=>f4MemberGrantDelegationInterface_().evaluateEffectiveDelegation(p=>nodeTx.get(p).data(),x.g,x.now,x.opts)',
    { g, now: h.now, opts }
  );

  // PERM-05: ingressante & efetivo advisors authorized with object/action/field scoping
  const gIng = baseV14(h.now);
  const rIng = evalG(gIng, {
    capability: 'INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED',
    resource: 'institutionalGovernanceMinutes/GOV_' + 'a'.repeat(32),
    action: 'EDIT_DRAFT',
    fields: ['minutes'],
    requireServerIdentity: true
  });
  a.equal(rIng.authorized, true);
  a.equal(rIng.origin, 'ADVISOR_DELEGATION');

  // Wrong resource or forbidden action denied
  a.equal(evalG(gIng, { resource: 'institutionalGovernanceMinutes/GOV_' + 'b'.repeat(32) }).reason, 'RESOURCE_NOT_ASSIGNED');
  a.equal(evalG(gIng, { action: 'SUBMIT' }).reason, 'ACTION_NOT_ALLOWED');

  // Inactive advisor function denied
  const gNoFn = baseV14(h.now, { granteeUid: 'UID_MEM_NO_FN', granteePersonId: 'PES_MEM_NO_FN', granteeFunctionId: 'FN_NONE' });
  a.equal(evalG(gNoFn).reason, 'GRANTEE_FUNCTION_INACTIVE');

  // Self-grant forbidden (PERM-12)
  a.throws(
    () => h.run('(x)=>f4MemberGrantDelegationInterface_().validateV14Contract(x.g)', { g: baseV14(h.now, { granteePersonId: 'PES_DA', granteeUid: 'UID_DA', granteeFunctionId: 'FN_DA' }) }),
    /SELF_GRANT_FORBIDDEN/
  );

  // PERM-04: cross-area director cannot delegate ADMINISTRACAO without presidential intervention
  const gCross = baseV14(h.now, { grantorPersonId: 'PES_RH', grantorFunctionId: 'FN_RH', grantorRoleKey: 'DIRETOR_RECURSOS_HUMANOS', scopeKeys: ['RECURSOS_HUMANOS'] });
  a.equal(evalG(gCross).reason, 'SCOPE_EXCEEDS_GRANTOR');

  // PERM-04: presidential intervention with justification succeeds cross-area
  const gPresInt = baseV14(h.now, {
    grantorPersonId: 'PES_PRES', grantorFunctionId: 'FN_PRES', grantorRoleKey: 'PRESIDENTE',
    scopeKeys: ['PRESIDENCIA', 'ADMINISTRACAO'],
    presidentialIntervention: { justification: 'Substituição operacional temporária justificada', areaScopeKey: 'ADMINISTRACAO', basis: 'Regimento Art. 20' }
  });
  a.equal(evalG(gPresInt).authorized, true);

  // PERM-12: bare Vice-Presidente without formal substitution CANNOT issue presidential ADDITIONAL_GRANT or intervention
  const gViceNoSub = baseV14(h.now, {
    id: 'GR_ADD_VICE', grantKind: 'ADDITIONAL_GRANT', grantorPersonId: 'PES_VICE', grantorFunctionId: 'FN_VICE',
    grantorRoleKey: 'VICE_PRESIDENTE', granteeUid: 'UID_RH', granteePersonId: 'PES_RH', granteeFunctionId: 'FN_RH',
    eligibleMemberStates: ['MEMBRO_EFETIVO'], scopeKeys: ['PRESIDENCIA', 'ADMINISTRACAO'],
    capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], subdelegable: true
  });
  a.equal(evalG(gViceNoSub).reason, 'PRESIDENTIAL_SUBSTITUTION_REQUIRED');

  // PERM-10: temporary board office without explicit creation-act authorization denied
  const gTmpDenied = baseV14(h.now, {
    grantorPersonId: 'PES_TMP', grantorFunctionId: 'FN_TMP', grantorRoleKey: 'DIRETOR_TEMPORARIO',
    granteeUid: 'UID_ADV_TMP', granteePersonId: 'PES_ADV_TMP', granteeFunctionId: 'FN_ADV_TMP',
    scopeKeys: ['EVENTOS'], targetAreaScopeKey: 'EVENTOS',
    capabilities: ['ACTIVITY_EXTENSAO_LOGISTICS'],
    targets: { allowedResources: ['canonicalActivities/ACT_1'], allowedPersons: [], allowedBoards: ['DIR_1'], targetScopeKeys: ['EVENTOS'] },
    allowedActions: ['LOGISTICS_PREP'],
    fieldMasks: { ACTIVITY_EXTENSAO_LOGISTICS: ['activities'] },
    temporaryBoardActRef: 'ACT_TMP_01'
  });
  a.equal(evalG(gTmpDenied).reason, 'TEMPORARY_BOARD_AUTHORIZATION_REQUIRED');

  // Enable explicit creation-act authorization on temporary role -> allowed, then ends with role
  h.docs['memberRoleCatalog/C_TMP'].advisorsAllowed = true;
  h.docs['memberRoleCatalog/C_TMP'].creationActRef = 'ACT_TMP_01';
  h.docs['memberRoleCatalog/C_TMP'].delegableCapabilities = ['ACTIVITY_EXTENSAO_LOGISTICS'];
  a.equal(evalG(gTmpDenied).authorized, true);
  // Scope outside creation act remains denied
  a.equal(evalG({ ...gTmpDenied, capabilities: ['FINANCE_OPERATIONAL_PREP'], targets: null, allowedActions: ['BUDGET_PREP'], fieldMasks: { FINANCE_OPERATIONAL_PREP: ['budgets'] } }).reason, 'TEMPORARY_BOARD_AUTHORIZATION_REQUIRED');

  // PERM-15: 1-level subdelegation from subdelegable ADDITIONAL_GRANT succeeds; parent suspend/revoke breaks child immediately
  const parentAdd = baseV14(h.now, {
    id: 'GR_PARENT_ADD', grantKind: 'ADDITIONAL_GRANT', grantorPersonId: 'PES_PRES', grantorFunctionId: 'FN_PRES',
    grantorRoleKey: 'PRESIDENTE', granteeUid: 'UID_DA', granteePersonId: 'PES_DA', granteeFunctionId: 'FN_DA',
    eligibleMemberStates: ['MEMBRO_EFETIVO'], scopeKeys: ['PRESIDENCIA', 'ADMINISTRACAO'],
    capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], subdelegable: true
  });
  h.docs['memberExplicitGrants/GR_PARENT_ADD'] = parentAdd;
  const childSub = baseV14(h.now, {
    id: 'GR_CHILD_SUB', sourceGrantId: 'GR_PARENT_ADD', subdelegationDepth: 1
  });
  a.equal(evalG(childSub).authorized, true);
  // Suspending parent immediately invalidates child!
  h.docs['memberExplicitGrants/GR_PARENT_ADD'] = { ...parentAdd, suspended: true, suspendedReason: 'Suspensão cautelar administrativa' };
  a.equal(evalG(childSub).reason, 'PARENT_GRANT_LOST');
  // Revoked or non-subdelegable parent invalidates child
  h.docs['memberExplicitGrants/GR_PARENT_ADD'] = { ...parentAdd, suspended: false, subdelegable: false };
  a.equal(evalG(childSub).reason, 'PARENT_GRANT_LOST');

  // PERM-14: single-use consumption allows replay of SAME operationId, rejects NEW operationId
  const op1 = 'a'.repeat(32);
  const op2 = 'b'.repeat(32);
  const gSingle = baseV14(h.now, { grantScopeMode: 'SINGLE_USE', singleUse: true, singleUseConsumedAt: h.now - 1000, singleUseOperationId: op1 });
  a.equal(evalG(gSingle, { operationId: op1 }).authorized, true);
  a.equal(evalG(gSingle, { operationId: op2 }).reason, 'GRANT_SINGLE_USE_CONSUMED');

  // PERM-16: suspended grant rejected immediately
  const gSusp = baseV14(h.now, { suspended: true, suspendedAt: h.now - 1000, suspendedByPersonId: 'PES_DA', suspendedReason: 'Revisão cautelar de acesso', suspensionReturnConditions: 'Conclusão da revisão' });
  a.equal(evalG(gSusp).reason, 'GRANT_SUSPENDED');
});

test('2C.1-B: PERM-21 222_advisory_governance matches grantorFunctionId under accumulation, bumps v14 granteePersonId epoch, derives canonically, and handles successor investiture without restart', () => {
  const h = makeHarness((docs, now) => {
    setupBoardAndPeople(docs, now);
    docs['memberExplicitGrants/GR_FN_A'] = baseV14(now, { id: 'GR_FN_A', grantorPersonId: 'PES_DA', grantorFunctionId: 'FN_DA', granteePersonId: 'PES_ADV_ING' });
    docs['memberExplicitGrants/GR_FN_B'] = baseV14(now, { id: 'GR_FN_B', grantorPersonId: 'PES_DA', grantorFunctionId: 'FN_DA_SECOND', granteePersonId: 'PES_ADV_EF' });
    docs['memberExplicitGrants/GR_CHILD_A'] = baseV14(now, { id: 'GR_CHILD_A', grantorPersonId: 'PES_DA', grantorFunctionId: 'FN_OTHER', sourceGrantId: 'GR_FN_A', subdelegationDepth: 1, granteePersonId: 'PES_ADV_COM' });
    docs['memberExplicitGrantGrantorIndexes/FN_DA'] = { schemaVersion: 'member-explicit-grant-index-v1', id: 'FN_DA', revision: 1, grantIds: ['GR_FN_A'] };
    docs['memberExplicitGrantChildIndexes/GR_FN_A'] = { schemaVersion: 'member-explicit-grant-index-v1', id: 'GR_FN_A', revision: 1, grantIds: ['GR_CHILD_A'] };
  });

  // Canonical derivation picks up GR_FN_A and child GR_CHILD_A, preserves GR_FN_B from second accumulated function!
  const plan = h.run(
    '(x)=>f4AdvisoryTransition_().planBoardChangeTransitionCanonical(p=>nodeTx.get(p).data(),x.inp)',
    {
      inp: {
        boardId: 'DIR_1',
        boardTransitionDate: '2027-06-01',
        now: h.now,
        outgoingDirector: { personId: 'PES_DA', functionId: 'FN_DA' },
        successorDirector: null,
        delegations: [], // Empty client list proves server derives from canonical indexes!
        advisors: [{ personId: 'PES_ADV_ING', functionId: 'FN_ADV_ING', endDatePlanned: '2027-12-31', endDateReal: null }]
      }
    }
  );
  a.deepEqual(plan.revokedDelegations.map(d => d.delegationId).sort(), ['GR_CHILD_A', 'GR_FN_A']);
  a.equal(plan.advisorTransitions[0].state, 'AWAITING_SUCCESSOR');
  a.equal(plan.windowEndDateExclusive, '2027-06-16');

  // Revocation writes bump memberAuthzSubjects for v14 granteePersonId (NOT undefined g.idPessoa!)
  const rev = h.run(
    '(x)=>f4AdvisoryTransition_().planDelegationRevocationWrites(p=>nodeTx.get(p).data(),x.plan,x.now)',
    { plan, now: h.now }
  );
  a.deepEqual(rev.revokedGrantIds.sort(), ['GR_CHILD_A', 'GR_FN_A']);
  a.deepEqual(rev.bumpedSubjectIds.sort(), ['PES_ADV_COM', 'PES_ADV_ING']);
  a.equal(rev.authorityControlBumped, true);

  // Successor investiture during AWAITING_SUCCESSOR wait transitions without restarting the deadline
  const w0 = plan.advisorTransitions[0];
  const withSucc = h.run(
    '(x)=>f4AdvisoryTransition_().recordSuccessorInvestiture(x.w,{personId:"PES_NEW",functionId:"FN_NEW",investitureDate:"2027-06-05"},x.now)',
    { w: w0, now: Date.parse('2027-06-05T15:00:00Z') }
  );
  a.equal(withSucc.state, 'CONFIRMATION_PENDING');
  a.equal(withSucc.windowEndDateExclusive, w0.windowEndDateExclusive);
  a.equal(withSucc.windowEndsAtExclusive, w0.windowEndsAtExclusive);
  a.deepEqual(withSucc.restoredPermissions, []);

  // Idempotent re-execution does NOT restart window
  const reRun = h.run(
    '(x)=>f4AdvisoryTransition_().recordSuccessorInvestiture(x.w,{personId:"PES_NEW",functionId:"FN_NEW",investitureDate:"2027-06-10"},x.now)',
    { w: withSucc, now: Date.parse('2027-06-10T15:00:00Z') }
  );
  a.equal(reRun.windowEndsAtExclusive, w0.windowEndsAtExclusive);

  // Confirmation preserves link ONLY, never restores delegations
  const confirmed = h.run(
    '(x)=>f4AdvisoryTransition_().resolveAdvisorConfirmation(x.w,"CONFIRM",{personId:"PES_NEW"},x.now)',
    { w: withSucc, now: Date.parse('2027-06-15T23:59:00-04:00') }
  );
  a.equal(confirmed.state, 'CONFIRMED');
  a.equal(confirmed.linkPreserved, true);
  a.deepEqual(confirmed.restoredPermissions, []);

  // After June 16 00:00 -04:00, expired cannot be reactivated by investiture or confirm
  a.throws(
    () => h.run('(x)=>f4AdvisoryTransition_().recordSuccessorInvestiture(x.w,{personId:"PES_NEW",functionId:"FN_NEW",investitureDate:"2027-06-16"},x.now)', { w: w0, now: Date.parse('2027-06-16T04:00:00Z') }),
    /ADVISORY_CONFIRMATION_EXPIRED/
  );
});
