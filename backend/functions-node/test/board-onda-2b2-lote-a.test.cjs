'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { fixture } = require('./institutional-fixture.cjs');

function setupDismissalHarness(opts = {}) {
  const h = fixture('PRESIDENTE');
  const { createDomain } = require('../src/domain.cjs');
  const { encode, decode } = require('../src/firestore.cjs');
  const fs = require('node:fs');
  const path = require('node:path');
  const vm = require('node:vm');
  const root = path.resolve(__dirname, '../../..');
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
  const now = opts.now || h.now;
  h.now = now;
  const today = new Date(now - 4 * 3600000).toISOString().slice(0, 10);
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const boardId = 'DIR-001';
  h.docs['memberGovernanceBoards/' + boardId].startDate = '2026-05-19';
  h.docs['memberGovernanceBoards/' + boardId].endDate = '2027-05-18';
  h.docs['memberGovernanceTerms/TERM-001'].startDate = '2026-05-19';
  h.docs['memberGovernanceTerms/TERM-001'].endDate = '2027-05-18';
  for (const k of Object.keys(h.docs)) {
    if (k.startsWith('memberGovernanceBoardTerms/')) {
      h.docs[k].startDate = '2026-05-19';
      h.docs[k].endDate = '2027-05-18';
    }
  }
  h.docs['memberFunctions/VIG-001'].startDate = '2026-05-19';
  h.docs['memberFunctions/VIG-001'].endDatePlanned = '2027-05-18';

  const targetId = opts.targetId || 'PES-000002';
  const targetRoleKey = opts.targetRoleKey || 'DIRETOR_ADMINISTRATIVO';
  const targetScope = opts.targetScope || 'ADMINISTRACAO';
  const roleId = 'CARGO_TGT_' + targetId;
  const fnId = 'VIG_TGT_' + targetId;
  const linkId = opts.linkId || 'VINC-002';

  h.docs['memberRoleCatalog/' + roleId] = {
    schemaVersion: opts.roleSchema || 'm1-memberRoleCatalog-v1',
    id: roleId,
    revision: 1,
    origin: opts.roleSchema === 'm1-memberRoleCatalog-v2' ? 'BOARD_PROCEDURE' : 'FIX',
    roleKey: targetRoleKey,
    group: 'DIRETORIA',
    active: true,
    ...(opts.roleSchema === 'm1-memberRoleCatalog-v2' ? {
      boardId,
      scopeKey: targetScope,
      procedureId: 'GOV_' + '1'.repeat(32),
      name: 'Diretor Temporário Sintético',
      startDate: '2026-05-19',
      endDate: '2027-05-18',
      advisoryAllowed: false,
      ...(Object.hasOwn(opts, 'freeDismissalAllowed') ? { freeDismissalAllowed: opts.freeDismissalAllowed } : {})
    } : {})
  };
  h.docs['memberFunctions/' + fnId] = {
    schemaVersion: 'm1-memberFunctions-v2',
    id: fnId,
    revision: 1,
    origin: 'FIX',
    idPessoa: targetId,
    idVinculo: linkId,
    idCargo: roleId,
    scopeKey: targetScope,
    idDiretoria: boardId,
    idTermo: 'TERM-001',
    startDate: '2026-05-19',
    endDatePlanned: '2027-05-18',
    endDateReal: null
  };
  h.docs['memberLinks/' + linkId].startDate = '2025-01-01';
  h.docs['memberLinks/' + linkId].endDate = null;
  h.docs['memberLinks/' + linkId].exitDate = null;
  h.docs['memberLinks/' + linkId].type = 'MEMBRO_EFETIVO';
  h.docs['memberAggregateHeads/' + targetId].paths = h.docs['memberAggregateHeads/' + targetId].paths.filter((p) => !p.startsWith('memberFunctions/'));
  h.docs['memberAggregateHeads/' + targetId].paths.push('memberFunctions/' + fnId);
  h.docs['memberAuthzSubjects/' + targetId] = {
    schemaVersion: 'member-authz-subject-v13',
    idPessoa: targetId,
    revision: 1,
    authzEpoch: 1,
    active: true,
    approvalRef: 'SYN_APV',
    updatedAt: Ts.fromMillis(now)
  };
  h.docs['memberCurrentStates/' + targetId] = {
    schemaVersion: 'member-state-v1',
    idPessoa: targetId,
    state: 'MEMBRO_EFETIVO',
    blocked: false,
    stale: false,
    sourceRevision: 1,
    accessEpoch: 1,
    policyVersion: 1,
    asOf: Ts.fromMillis(now),
    startsAt: Ts.fromMillis(now - 3600000),
    validUntil: Ts.fromMillis(now + 86400000),
    egressEndsAtExclusive: null,
    technicalAccount: false
  };

  // Normative version + approval
  const norm = {
    schemaVersion: 'institutional-norm-version-v1',
    id: 'NORM_RI_2026',
    revision: 1,
    status: 'CURRENT',
    effectiveFrom: '2026-11-26',
    approvalRef: 'APV_RI_2026',
    immutableVersionRef: 'IMM_RI_2026'
  };
  const approval = {
    schemaVersion: 'institutional-norm-approval-v1',
    id: 'APV_RI_2026',
    revision: 1,
    active: true,
    normId: 'NORM_RI_2026',
    immutableVersionRef: 'IMM_RI_2026'
  };
  h.docs['institutionalNormVersions/NORM_RI_2026'] = norm;
  h.docs['institutionalNormApprovals/APV_RI_2026'] = approval;
  const normHashes = JSON.parse(h.domain.run(
    '(x)=>({n:f4Core_().hash(f4Firestore_().encode(x.norm)),a:f4Core_().hash(f4Firestore_().encode(x.approval))})',
    { norm, approval }
  ));

  const basisSchema = opts.basisSchema || 'member-board-effect-basis-v4';
  const basisBody = {
    schemaVersion: basisSchema,
    boardId,
    types: ['ADMINISTRATIVE_DISMISSAL', 'DIRECTOR_DISMISSAL', 'DIRECTOR_WARNING', 'DIRECTOR_SUSPENSION'],
    normativeReferences: [{ path: 'institutionalNormVersions/NORM_RI_2026', sha256: normHashes.n, approvalHash: normHashes.a }],
    termUnits: [{ termId: 'TERM-001', semesterUnits: 2 }],
    allowedRoleIds: [roleId],
    advisorRoleByScope: { [targetScope]: 'CARGO_ADV_SYN' },
    electronicProcedureEnabled: true,
    exceptionProcedureHashes: [],
    communicationProcedureHashes: [],
    sourceHash: 'a'.repeat(64),
    ...(basisSchema !== 'member-board-effect-basis-v1' ? {
      procedureRequirements: {},
      defenseProcess: { allowProceedWithoutStatement: true, minimumDays: 7, verifiedNoticeOperationIds: [] }
    } : {}),
    ...(basisSchema === 'member-board-effect-basis-v3' || basisSchema === 'member-board-effect-basis-v4' ? {
      individualException: { mode: 'EXPRESS_SEALED_DELIBERATION' }
    } : {}),
    ...(basisSchema === 'member-board-effect-basis-v4' ? {
      normativeRegime: 'REGIMENTO_2026_11_26',
      decoupledFromTerms: true,
      agronomyCourseIds: ['AGRONOMIA'],
      freeDesignationRoleKeys: opts.freeDesignationRoleKeys || ['DIRETOR_ADMINISTRATIVO', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETOR_FINANCEIRO', 'TESOUREIRO', 'DIRETOR_COMUNICACAO'],
      transitionalPolicy: { pauseOnSuspension: true, countTransitionalDaysInLimit: false }
    } : {})
  };
  const contentHash = JSON.parse(h.domain.run(
    '(x)=>f4Core_().hash(x.b)',
    { b: basisBody }
  ));
  if (!opts.omitEvidence) {
    h.docs['memberEvidenceContents/' + contentHash] = basisBody;
    h.docs['memberEvidenceAttestations/EV_BASIS_SYN'] = {
      schemaVersion: 'member-evidence-attestation-v13',
      id: 'EV_BASIS_SYN',
      revision: 1,
      active: true,
      kind: 'BOARD_DECISION',
      holderId: boardId,
      linkId: null,
      targetResourceIds: ['memberGovernanceBoards/' + boardId],
      effect: 'BOARD_PROCEDURE_BASIS',
      effectiveDate: '2026-11-26',
      issuerRef: 'CF_ADMIN',
      approvalRef: 'APV_RI_2026',
      contentHash,
      verifiedAt: Ts.fromMillis(now - 3600000),
      expiresAt: Ts.fromMillis(now + 86400000)
    };
  }

  // Control docs required by view() and BP_ENACT
  const boardPolicies = opts.boardPolicies || ['BOARD_POLICY_ENACT'];
  h.docs['memberAuthzPolicies/BOARD_POLICY_ENACT'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'BOARD_POLICY_ENACT',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_APV',
    issuedAt: Ts.fromMillis(now - 3600000),
    expiresAt: Ts.fromMillis(now + 86400000),
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
    capabilities: ['INSTITUTIONAL_BOARD_PROPOSE', 'INSTITUTIONAL_BOARD_ENACT', 'INSTITUTIONAL_BOARD_MANIFEST'],
    targets: {
      ownPerson: false,
      allowedTargetScopes: [],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: ['PES-000001'],
      allowedResources: ['institutionalGovernanceDrafts/current'],
      commandScopes: []
    },
    fieldMasks: {
      INSTITUTIONAL_BOARD_PROPOSE: ['procedures'],
      INSTITUTIONAL_BOARD_ENACT: ['procedures'],
      INSTITUTIONAL_BOARD_MANIFEST: ['procedures']
    }
  };
  const nodeProj = JSON.parse(h.domain.run('()=>nodeConfig.projectId'));
  h.docs['institutionalGovernanceControl/current'] = {
    schemaVersion: 'institutional-governance-control-v1',
    id: 'current',
    revision: 1,
    enabled: true,
    projectId: nodeProj,
    executor: 'CF_GEN2_DEV_EDIT_V1',
    resource: 'institutionalGovernanceDrafts/current',
    commandType: 'institutional.governance.draft.save',
    epoch: 1,
    actorUids: ['CF_ADMIN'],
    policyIds: boardPolicies,
    publicationEnabled: false,
    formalApprovalEnabled: false,
    appCheck: { mode: 'REQUIRED' },
    availabilityMode: 'TIMEBOXED',
    startsAt: now - 3600000,
    expiresAt: now + 86400000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 20 },
    boardProcedures: {
      enabled: true,
      actions: ['BP_CREATE', 'BP_OPEN', 'BP_VOTE', 'BP_CLOSE', 'BP_CANCEL', 'BP_ENACT', 'BP_ACCESS', 'BP_ACK', 'BP_NOTICE', 'BP_DEFEND'],
      boardIds: [boardId],
      targetPersonIds: ['PES-000001', targetId],
      types: ['ADMINISTRATIVE_DISMISSAL', 'DIRECTOR_DISMISSAL', 'DIRECTOR_WARNING', 'DIRECTOR_SUSPENSION'],
      effectEvidenceByType: opts.omitEvidence ? {} : { ADMINISTRATIVE_DISMISSAL: 'EV_BASIS_SYN', DIRECTOR_DISMISSAL: 'EV_BASIS_SYN' }
    }
  };

  const c = h.docs['institutionalGovernanceControl/current'];
  const actorPres = { actor: { actor: { h: { id: 'PES-000001' } }, derived: { currentDirectors: [{ idDiretoria: boardId, roleKey: 'PRESIDENTE' }] } }, validUntil: now + 60000 };
  const actorDir = { actor: { actor: { h: { id: targetId } }, derived: { currentDirectors: [{ idDiretoria: boardId, roleKey: targetRoleKey }] } }, validUntil: now + 60000 };
  const opId = 'd'.repeat(32);

  function createDismissal(actor = actorPres, endDate = today, customTarget = null) {
    const target = customTarget || {
      personId: targetId,
      functionId: fnId,
      endDate,
      reason: 'Dispensa administrativa de cargo de livre designação sintética.'
    };
    return JSON.parse(h.domain.run(
      '(x)=>{const B=f4BoardProcedures_(),o={config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:x.op};return B.transition(p=>nodeTx.get(p).data(),o,{action:"BP_CREATE",id:"",expectedRevision:0,expectedRecordRevision:0,reason:"Ato administrativo sintético de dispensa",proposal:{type:"ADMINISTRATIVE_DISMISSAL",title:"Dispensa administrativa sintética",object:"Dispensa de cargo de livre designação em teste isolado.",basis:"Art. 27, III e §2º do Regimento",boardId:x.boardId,target:x.target,documents:[],days:7}},{revision:0,records:[]},x.auth,x.c);}',
      { now, op: opId, boardId, target, auth: actor, c }
    )).next;
  }

  function viewRecord(rec, actor = actorPres) {
    return JSON.parse(h.domain.run(
      '(x)=>{const B=f4BoardProcedures_(),o={config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:x.op};return B.view(p=>nodeTx.get(p).data(),o,x.rec,x.auth,x.c);}',
      { now, op: opId, rec, auth: actor, c }
    ));
  }

  function enactRecord(rec, actor = actorPres) {
    return JSON.parse(h.domain.run(
      '(x)=>{const B=f4BoardProcedures_(),o={config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:x.op};return B.transition(p=>nodeTx.get(p).data(),o,{action:"BP_ENACT",id:x.rec.id,expectedRevision:1,expectedRecordRevision:1,reason:"Efetivação da dispensa administrativa sintética"},{revision:1,records:[x.rec]},x.auth,x.c);}',
      { now, op: opId, rec, auth: actor, c }
    ));
  }

  function resolveDirect(rec, actor = actorPres) {
    return JSON.parse(h.domain.run(
      '(x)=>{const o={config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:x.op};return f4MemberBoardEffects_().resolve(p=>nodeTx.get(p).data(),o,x.rec,x.auth,x.c);}',
      { now, op: opId, rec, auth: actor, c }
    ));
  }

  return { h, now, today, boardId, targetId, roleId, fnId, linkId, c, actorPres, actorDir, createDismissal, viewRecord, enactRecord, resolveDirect };
}

test('Lote A.1: ADMINISTRATIVE_DISMISSAL valid free-designation role passes readiness view() and BP_ENACT without TDZ', () => {
  const s = setupDismissalHarness({ targetRoleKey: 'DIRETOR_ADMINISTRATIVO', targetScope: 'ADMINISTRACAO' });
  const created = { ...s.createDismissal(), id: 'GOV_' + 'a'.repeat(32), revision: 1 };
  a.equal(created.procedure.state, 'RECORDED');
  a.equal(created.procedure.rule, 'ADMINISTRATIVE');

  // In addition, ensure view() fails closed when TDZ occurs (blocks !== [])
  // After fix, view() MUST return READY_FOR_ENACTMENT with BP_ENACT enabled!
  const viewed = s.viewRecord(created);
  a.equal(viewed.procedure.enactment.state, 'READY_FOR_ENACTMENT', 'blocks: ' + JSON.stringify(viewed.procedure.enactment.blocks));
  a.ok(viewed.actions.includes('BP_ENACT'));

  // Enactment via real BP_ENACT flow
  const enacted = s.enactRecord(created);
  a.equal(enacted.next.procedure.enactment.state, 'ENACTED');
  const eff = s.resolveDirect(created);
  const fnWrite = eff.changes.find((w) => w.path === 'memberFunctions/' + s.fnId);
  const evtWrite = eff.changes.find((w) => w.path.startsWith('memberEvents/'));
  a.ok(fnWrite, 'must close memberFunction');
  a.equal(fnWrite.data.endDateReal, s.today);
  a.ok(evtWrite, 'must record RETIFICACAO event');
  a.equal(evtWrite.data.type, 'RETIFICACAO');

  // Apply changes and verify loss of board competence + ROLE revocation + preservation of MEMBRO_EFETIVO link and SELF access on next day
  for (const w of eff.changes) s.h.docs[w.path] = w.data;
  s.h.docs['memberAggregateHeads/' + s.targetId].revision += 1;
  s.h.docs['memberAggregateHeads/' + s.targetId].paths.push(evtWrite.path);
  const nextDayMs = s.now + 86400000;
  const afterNextDay = JSON.parse(s.h.domain.run(
    '(x)=>{const A=f4MemberAuthority_().validate(nodeTx.get("memberAuthorityControl/MEMBERS").data());const L=f4MemberAuthz_().load(p=>nodeTx.get(p).data(),x.id,A);return L.M.derive(L.d,x.id,L.h.revision,x.at);}',
    { id: s.targetId, at: nextDayMs }
  ));
  a.equal(afterNextDay.state.state, 'MEMBRO_EFETIVO');
  a.equal(afterNextDay.state.blocked, false);
  a.equal(afterNextDay.currentDirectors.length, 0);

  // Also confirm ROLE policy authorization fails after dismissal while SELF capability remains allowed
  const Ts = s.h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  s.h.docs['memberAuthzPolicies/POL_TARGET_DIR'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_TARGET_DIR', revision: 1, active: true,
    origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN_APV',
    issuedAt: Ts.fromMillis(s.now - 3600000), expiresAt: Ts.fromMillis(s.now + 7 * 86400000),
    proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [s.targetId], allowedResources: ['memberIdentities/' + s.targetId], commandScopes: [] },
    fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel'] }
  };
  s.h.docs['memberAuthBindings/UID_TGT'] = {
    schemaVersion: 'binding-v1', id: 'UID_TGT', revision: 1, origin: 'FIX', uid: 'UID_TGT', idPessoa: s.targetId,
    active: true, bindingVersion: 1, policyVersion: 1, sourceRevision: 1, createdAt: s.now - 3600000, updatedAt: s.now - 3600000, domainVersion: 'm11'
  };
  s.h.docs['portalUsers/UID_TGT'] = {
    schemaVersion: 'portal-binding-v11', uid: 'UID_TGT', idPessoa: s.targetId, active: true, bindingVersion: 1, sourceRevision: 1, policyVersion: 1, technicalAccount: false
  };
  s.h.docs['memberCurrentStates/' + s.targetId] = {
    ...afterNextDay.state,
    asOf: Ts.fromMillis(nextDayMs),
    startsAt: Ts.fromMillis(s.now - 3600000),
    validUntil: Ts.fromMillis(nextDayMs + 86400000),
    egressEndsAtExclusive: null,
    technicalAccount: false
  };
  // Role access denied on next day
  a.throws(() => s.h.domain.run(
    '(x)=>{const A=f4MemberAuthz_(),get=p=>nodeTx.get(p).data();const actor=A.identify(get,"UID_TGT",x.at);return f4InstitutionalRolePolicies_(get,actor,x.at,["POL_TARGET_DIR"],"PEOPLE_DIRECTORY_READ","memberIdentities/"+x.id);}',
    { id: s.targetId, at: nextDayMs }
  ), /AUTHORIZATION_DENIED/);
  // SELF link still active and permitted
  const selfState = JSON.parse(s.h.domain.run(
    '(x)=>{const A=f4MemberAuthz_(),get=p=>nodeTx.get(p).data();const actor=A.identify(get,"UID_TGT",x.at);return {state:actor.state.state,blocked:actor.state.blocked,caps:actor.actor.M.capabilities(actor.actor.d,actor.derived,"SELF")};}',
    { at: nextDayMs }
  ));
  a.equal(selfState.state, 'MEMBRO_EFETIVO');
  a.equal(selfState.blocked, false);
  a.ok(selfState.caps.includes('SELF_PROFILE_READ'));
});

test('Lote A.1: ADMINISTRATIVE_DISMISSAL denies role outside list, temporary with/without freeDismissalAllowed, elective roles, old basis, missing evidence, non-president with zero mutation', () => {
  // 1. Role outside freeDesignationRoleKeys -> ADMINISTRATIVE_DISMISSAL_NOT_ALLOWED + zero mutation
  {
    const s = setupDismissalHarness({ targetRoleKey: 'DIRETOR_EXTENSAO', targetScope: 'EXTENSAO' });
    const created = { ...s.createDismissal(), id: 'GOV_' + '1'.repeat(32), revision: 1 };
    const before = JSON.stringify(s.h.docs);
    a.throws(() => s.enactRecord(created), (err) => err.code === 'ADMINISTRATIVE_DISMISSAL_NOT_ALLOWED' && !(err instanceof ReferenceError));
    a.equal(JSON.stringify(s.h.docs), before);
  }

  // 2. Temporary role WITH freeDismissalAllowed: true -> ALLOWED
  {
    const s = setupDismissalHarness({ targetRoleKey: 'DIRETOR_TEMPORARIO', targetScope: 'ADMINISTRACAO', roleSchema: 'm1-memberRoleCatalog-v2', freeDismissalAllowed: true });
    const created = { ...s.createDismissal(), id: 'GOV_' + '2'.repeat(32), revision: 1 };
    const viewed = s.viewRecord(created);
    a.equal(viewed.procedure.enactment.state, 'READY_FOR_ENACTMENT', 'blocks: ' + JSON.stringify(viewed.procedure.enactment.blocks));
    const enacted = s.enactRecord(created);
    a.equal(enacted.next.procedure.enactment.state, 'ENACTED');
  }

  // 3. Temporary role WITHOUT freeDismissalAllowed (omitted and false) -> DENIED + zero mutation
  for (const extra of [{}, { freeDismissalAllowed: false }]) {
    const s = setupDismissalHarness({ targetRoleKey: 'DIRETOR_TEMPORARIO', targetScope: 'ADMINISTRACAO', roleSchema: 'm1-memberRoleCatalog-v2', ...extra });
    const created = { ...s.createDismissal(), id: 'GOV_' + '3'.repeat(32), revision: 1 };
    const before = JSON.stringify(s.h.docs);
    a.throws(() => s.enactRecord(created), (err) => err.code === 'ADMINISTRATIVE_DISMISSAL_NOT_ALLOWED' && !(err instanceof ReferenceError));
    a.equal(JSON.stringify(s.h.docs), before);
  }

  // 4. President and Vice protected -> ELECTIVE_ROLE_PROTECTED + zero mutation
  for (const rk of ['PRESIDENTE', 'VICE_PRESIDENTE']) {
    const s = setupDismissalHarness({ targetRoleKey: rk, targetScope: 'PRESIDENCIA' });
    const before = JSON.stringify(s.h.docs);
    a.throws(() => s.createDismissal(), (err) => err.code === 'ELECTIVE_ROLE_PROTECTED');
    const forged = {
      id: 'GOV_' + '4'.repeat(32),
      kind: 'BOARD_PROCEDURE',
      revision: 1,
      title: 'Forjada',
      procedure: {
        type: 'ADMINISTRATIVE_DISMISSAL',
        rule: 'ADMINISTRATIVE',
        state: 'RECORDED',
        boardId: s.boardId,
        title: 'Forjada',
        object: 'Tentativa sintética em cargo eletivo.',
        basis: 'Art. 27',
        reason: 'Tentativa sintética em cargo eletivo.',
        documents: [],
        contentVersion: 1,
        createdAt: s.now,
        target: { personId: s.targetId, functionId: s.fnId, endDate: s.today, reason: 'Tentativa sintética em cargo eletivo.' },
        targetSnapshot: { personId: s.targetId, personRevision: 1, functionRevision: 1, boardRevision: 1 },
        enactment: { state: 'NOT_ENACTED' }
      }
    };
    forged.procedure.contentHash = JSON.parse(s.h.domain.run('(x)=>f4BoardProcedures_().hash(f4BoardProcedures_().content(x.p))', { p: forged.procedure }));
    a.throws(() => s.enactRecord(forged), (err) => err.code === 'ELECTIVE_ROLE_PROTECTED' && !(err instanceof ReferenceError));
    a.equal(JSON.stringify(s.h.docs), before);
  }

  // 5. Documentary basis older than v4 (v3) -> ADMINISTRATIVE_DISMISSAL_NOT_ALLOWED + zero mutation
  {
    const s = setupDismissalHarness({ basisSchema: 'member-board-effect-basis-v3' });
    const created = { ...s.createDismissal(), id: 'GOV_' + '5'.repeat(32), revision: 1 };
    const before = JSON.stringify(s.h.docs);
    a.throws(() => s.enactRecord(created), (err) => err.code === 'ADMINISTRATIVE_DISMISSAL_NOT_ALLOWED' && !(err instanceof ReferenceError));
    const viewed = s.viewRecord(created);
    a.equal(viewed.procedure.enactment.state, 'NOT_ENACTED');
    a.deepEqual(viewed.procedure.enactment.blocks, ['ADMINISTRATIVE_DISMISSAL_NOT_ALLOWED']);
    a.equal(JSON.stringify(s.h.docs), before);
  }

  // 6. Missing documentary evidence -> M13_ACT_INVALID + zero mutation
  {
    const s = setupDismissalHarness({ omitEvidence: true });
    const created = { ...s.createDismissal(), id: 'GOV_' + '6'.repeat(32), revision: 1 };
    const before = JSON.stringify(s.h.docs);
    a.throws(() => s.enactRecord(created), (err) => err.code === 'M13_ACT_INVALID' && !(err instanceof ReferenceError));
    a.equal(JSON.stringify(s.h.docs), before);
  }

  // 7. Non-president director -> PRESIDENT_REQUIRED + zero mutation
  {
    const s = setupDismissalHarness();
    const created = { ...s.createDismissal(), id: 'GOV_' + '7'.repeat(32), revision: 1 };
    const before = JSON.stringify(s.h.docs);
    a.throws(() => s.enactRecord(created, s.actorDir), (err) => err.code === 'PRESIDENT_REQUIRED');
    a.equal(JSON.stringify(s.h.docs), before);
  }

  // 8. Distinction between ADMINISTRATIVE_DISMISSAL and disciplinary procedures preserved
  {
    const s = setupDismissalHarness();
    const meta = JSON.parse(s.h.domain.run('()=>{const B=f4BoardProcedures_();return {adm:{d:B.isDisciplinary("ADMINISTRATIVE_DISMISSAL"),r:B.types.ADMINISTRATIVE_DISMISSAL.rule,ex:B.excludesTargetFromVoting("ADMINISTRATIVE_DISMISSAL")},dis:{d:B.isDisciplinary("DIRECTOR_DISMISSAL"),r:B.types.DIRECTOR_DISMISSAL.rule,ex:B.excludesTargetFromVoting("DIRECTOR_DISMISSAL")},warn:{d:B.isDisciplinary("DIRECTOR_WARNING"),r:B.types.DIRECTOR_WARNING.rule},susp:{d:B.isDisciplinary("DIRECTOR_SUSPENSION"),r:B.types.DIRECTOR_SUSPENSION.rule}};}'));
    a.deepEqual(meta.adm, { d: false, r: 'ADMINISTRATIVE', ex: false });
    a.deepEqual(meta.dis, { d: true, r: 'ABSOLUTE_MAJORITY', ex: true });
    a.deepEqual(meta.warn, { d: true, r: 'ABSOLUTE_MAJORITY' });
    a.deepEqual(meta.susp, { d: true, r: 'ABSOLUTE_MAJORITY' });
  }
});

function setupBalanceTableHarness() {
  const now = Date.parse('2027-05-18T12:00:00-04:00');
  const h = fixture('PRESIDENTE');
  h.now = now;
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const boardId = 'DIR_2026_2027';
  h.docs['memberGovernanceBoards/' + boardId] = { schemaVersion: 'm1-memberGovernanceBoards-v1', id: boardId, revision: 1, origin: 'FIX', name: 'Diretoria 2026-2027', startDate: '2026-05-19', endDate: '2027-05-18' };
  for (const [tid, s, e] of [['T_OLD', '2024-01-01', '2026-05-18'], ['T_CUR', '2026-05-19', '2027-05-18']]) {
    h.docs['memberGovernanceTerms/' + tid] = { schemaVersion: 'm1-memberGovernanceTerms-v1', id: tid, revision: 1, origin: 'FIX', name: tid, startDate: s, endDate: e };
    h.docs['memberGovernanceBoardTerms/BT_' + tid] = { schemaVersion: 'm1-memberGovernanceBoardTerms-v1', id: 'BT_' + tid, revision: 1, origin: 'FIX', idDiretoria: boardId, idTermo: tid, startDate: s, endDate: e };
  }
  h.docs['memberBoardHeads/' + boardId] = { schemaVersion: 'm11-head-v1', id: boardId, kind: 'BOARD', revision: 1, paths: ['memberGovernanceBoards/' + boardId, 'memberGovernanceBoardTerms/BT_T_OLD', 'memberGovernanceBoardTerms/BT_T_CUR'] };

  function addCase(id, roleKey, scopeKey, fns, opts = {}) {
    const roleId = 'CARGO_' + id;
    const linkId = 'VINC_' + id;
    h.docs['memberIdentities/' + id] = { schemaVersion: 'm1-memberIdentities-v1', id, revision: 1, origin: 'FIX', idPessoa: id, displayName: id, technicalAccount: false, active: true };
    h.docs['memberLinks/' + linkId] = { schemaVersion: 'm1-memberLinks-v1', id: linkId, revision: 1, origin: 'FIX', idPessoa: id, type: 'MEMBRO_EFETIVO', startDate: opts.linkStart || '2024-01-01', endDate: null, exitDate: null };
    h.docs['memberPrivateProfiles/' + id] = { schemaVersion: 'm1-memberPrivateProfiles-v1', id, revision: 1, origin: 'FIX', idPessoa: id, contactEmail: id.toLowerCase() + '@example.invalid', academicReference: 'REF' };
    h.docs['memberCurrentStates/' + id] = { schemaVersion: 'member-state-v1', idPessoa: id, state: 'MEMBRO_EFETIVO', blocked: false, stale: false, sourceRevision: 1, accessEpoch: 1, policyVersion: 1, asOf: Ts.fromMillis(now), startsAt: Ts.fromMillis(now - 1000), validUntil: Ts.fromMillis(now + 86400000), egressEndsAtExclusive: null, technicalAccount: false };
    h.docs['memberAuthzSubjects/' + id] = { schemaVersion: 'member-authz-subject-v13', idPessoa: id, revision: 1, authzEpoch: 1, active: true, approvalRef: 'SYN', updatedAt: Ts.fromMillis(now) };
    h.docs['memberRoleCatalog/' + roleId] = {
      schemaVersion: opts.roleSchema || 'm1-memberRoleCatalog-v1',
      id: roleId,
      revision: 1,
      origin: opts.roleSchema === 'm1-memberRoleCatalog-v2' ? 'BOARD_PROCEDURE' : 'FIX',
      roleKey,
      group: 'DIRETORIA',
      active: true,
      ...(opts.roleSchema === 'm1-memberRoleCatalog-v2' ? {
        boardId,
        scopeKey,
        procedureId: 'GOV_' + '9'.repeat(32),
        name: 'Temporário ' + id,
        startDate: fns[0].startDate,
        endDate: fns[0].endDatePlanned,
        advisoryAllowed: false
      } : {})
    };
    const fnPaths = [];
    fns.forEach((f, idx) => {
      const fid = 'VIG_' + id + '_' + idx;
      h.docs['memberFunctions/' + fid] = {
        schemaVersion: 'm1-memberFunctions-v2',
        id: fid,
        revision: 1,
        origin: 'FIX',
        idPessoa: id,
        idVinculo: linkId,
        idCargo: roleId,
        scopeKey,
        idDiretoria: boardId,
        idTermo: f.termId || 'T_CUR',
        startDate: f.startDate,
        endDatePlanned: f.endDatePlanned,
        endDateReal: f.endDateReal || null
      };
      fnPaths.push('memberFunctions/' + fid);
    });
    h.docs['memberAggregateHeads/' + id] = { schemaVersion: 'm11-head-v1', id, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + id, 'memberLinks/' + linkId, 'memberPrivateProfiles/' + id, ...fnPaths] };
  }

  // Case 1: < 13 days left for 24m limit (2025-05-24..2027-05-18 = 23m 25d -> 6 days left < 13d!)
  addCase('PES_LT13_24', 'DIRETOR_COMUNICACAO', 'COMUNICACAO', [
    { termId: 'T_OLD', startDate: '2025-05-24', endDatePlanned: '2026-05-18', endDateReal: '2026-05-18' },
    { termId: 'T_CUR', startDate: '2026-05-19', endDatePlanned: '2027-05-18', endDateReal: null }
  ]);
  // Case 2: Total balance exhausted (exact 24m used: 2025-05-19..2027-05-18)
  addCase('PES_EXHAUSTED', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', [
    { termId: 'T_OLD', startDate: '2025-05-19', endDatePlanned: '2026-05-18', endDateReal: '2026-05-18' },
    { termId: 'T_CUR', startDate: '2026-05-19', endDatePlanned: '2027-05-18', endDateReal: null }
  ]);
  // Case 3: < 13 days left for 18m ordinary limit (2025-11-24..2027-05-18 = 17m 25d -> 6 days left < 13d!)
  addCase('PES_LT13_18', 'DIRETOR_FINANCEIRO', 'FINANCAS', [
    { termId: 'T_OLD', startDate: '2025-11-24', endDatePlanned: '2026-05-18', endDateReal: '2026-05-18' },
    { termId: 'T_CUR', startDate: '2026-05-19', endDatePlanned: '2027-05-18', endDateReal: null }
  ]);
  // Case 4: Function ended before 2027-05-18 (must never be reactivated)
  addCase('PES_ENDED', 'DIRETOR_EXTENSAO', 'EXTENSAO', [
    { termId: 'T_CUR', startDate: '2026-05-19', endDatePlanned: '2027-05-18', endDateReal: '2027-04-30' }
  ]);
  // Case 5: Temporary office with < 13 days left for 18m ordinary limit (Decisão 12 applies to all covered roles)
  addCase('PES_TEMP_LT13', 'DIRETOR_TEMPORARIO', 'EVENTOS', [
    { termId: 'T_CUR', startDate: '2026-05-19', endDatePlanned: '2027-05-18', endDateReal: null }
  ], { roleSchema: 'm1-memberRoleCatalog-v2' });
  h.docs['memberFunctions/VIG_PES_TEMP_PRIOR'] = {
    schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_PES_TEMP_PRIOR', revision: 1, origin: 'FIX',
    idPessoa: 'PES_TEMP_LT13', idVinculo: 'VINC_PES_TEMP_LT13', idCargo: 'CARGO_PES_LT13_18', scopeKey: 'FINANCAS',
    idDiretoria: boardId, idTermo: 'T_OLD', startDate: '2025-11-24', endDatePlanned: '2026-05-18', endDateReal: '2026-05-18'
  };
  h.docs['memberAggregateHeads/PES_TEMP_LT13'].paths.push('memberFunctions/VIG_PES_TEMP_PRIOR');

  // Case 6: Presidential candidate with EXACTLY 12 ordinary months available on posseDate 2027-06-01 (6m used 2026-11-19..2027-05-18)
  addCase('PES_PRES_12M', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', [
    { termId: 'T_CUR', startDate: '2026-11-19', endDatePlanned: '2027-05-18', endDateReal: null }
  ]);

  return { h, now, boardId };
}

test('Lote A.2: simulateTransition aligns blockedAfterTransitionEnd with effective balance (Decisão 12) across all 4 table cases + temporary + presidential 12m boundary', () => {
  const { h, now, boardId } = setupBalanceTableHarness();
  const sim = JSON.parse(h.domain.run(
    '(x)=>f4BoardTransition2026_().simulateTransition(p=>nodeTx.get(p).data(),{boardId:x.boardId,personIds:["PES_LT13_24","PES_EXHAUSTED","PES_LT13_18","PES_ENDED","PES_TEMP_LT13","PES_PRES_12M"],now:x.now})',
    { boardId, now }
  ));

  a.equal(sim.defaultCountTransitionalDaysInLimit, false);
  const byId = (id) => sim.people.find((p) => p.personId === id);

  // Case 1: < 13 days left for 24m -> NOT blocked on 01/06, exact same balance preserved!
  const c1 = byId('PES_LT13_24');
  a.equal(c1.eligibleForExtension, true);
  a.equal(c1.transitionalContinuity.authorized, true);
  a.equal(c1.transitionalContinuity.countsAsExtraordinaryExtension, false);
  a.equal(c1.transitionalContinuity.exceeds24mDuringTransition, true); // historical crossing protected by art. 43
  a.equal(c1.transitionalContinuity.blockedAfterTransitionEnd, false, 'BUG A.2: must use extendedNotCounting, not extendedCounting');
  a.equal(c1.transitionalContinuity.hasRemainingBalanceAfterTransition, true);
  a.equal(c1.transitionalContinuity.balanceDoesNotAuthorizeInvestiture, true);
  a.ok(c1.balanceConsumption.effective.extraordinaryRemainingForFuture.exactMonths > 0);
  a.equal(c1.balanceConsumption.effective.ordinaryRemainingForFuture.exactMonths, 0);
  a.equal(c1.historicalAccounting.transitionalDaysAdded, 13);
  a.equal(c1.balanceConsumption.comparativeAlternativeCounting13d.extraordinaryRemainingForFuture.exactMonths, 0);

  // Case 2: Total balance exhausted -> stays through 31/05, remains blocked (0 balance) on 01/06
  const c2 = byId('PES_EXHAUSTED');
  a.equal(c2.eligibleForExtension, true);
  a.equal(c2.transitionalContinuity.authorized, true);
  a.equal(c2.transitionalContinuity.blockedAfterTransitionEnd, true);
  a.equal(c2.transitionalContinuity.hasRemainingBalanceAfterTransition, false);
  a.equal(c2.balanceConsumption.effective.ordinaryRemainingForFuture.exactMonths, 0);
  a.equal(c2.balanceConsumption.effective.extraordinaryRemainingForFuture.exactMonths, 0);
  a.equal(c2.historicalAccounting.transitionalDaysAdded, 13);

  // Case 3: < 13 days left for 18m ordinary -> ordinary remaining untouched, ZERO extraordinary consumed!
  const c3 = byId('PES_LT13_18');
  a.equal(c3.eligibleForExtension, true);
  a.equal(c3.transitionalContinuity.blockedAfterTransitionEnd, false);
  a.ok(c3.balanceConsumption.effective.ordinaryRemainingForFuture.exactMonths > 0);
  a.equal(c3.balanceConsumption.effective.extraordinaryUsed.exactMonths, 0);
  a.equal(c3.balanceConsumption.effective.extraordinaryRemainingForFuture.exactMonths, 6);
  a.equal(c3.historicalAccounting.transitionalDaysAdded, 13);
  a.ok(c3.balanceConsumption.comparativeAlternativeCounting13d.extraordinaryUsed.exactMonths > 0);

  // Case 4: Function ended before 18/05 -> NO reactivation
  const c4 = byId('PES_ENDED');
  a.equal(c4.eligibleForExtension, false);
  a.equal(c4.extensionBlocker, 'NO_ACTIVE_FUNCTION_ENDING_2027_05_18');
  a.equal(c4.transitionalContinuity.authorized, false);
  a.equal(c4.transitionalContinuity.blockedAfterTransitionEnd, false);
  a.equal(c4.historicalAccounting.transitionalDaysAdded, 0);

  // Case 5: Temporary office also covered by Decisão 12 (0 days consumed, not renewed for next board)
  const c5 = byId('PES_TEMP_LT13');
  a.equal(c5.temporaryOfficeFlag, true);
  a.equal(c5.eligibleForExtension, true);
  a.equal(c5.transitionalContinuity.blockedAfterTransitionEnd, false);
  a.equal(c5.balanceConsumption.effective.extraordinaryUsed.exactMonths, 0);
  a.equal(c5.temporaryOffice.endsAtBoardEndUnlessRenewed, true);
  a.equal(c5.temporaryOffice.renewalByNextBoardRequiredAfter, '2027-05-31');

  // Case 6: Presidential eligibility with EXACTLY 12 ordinary months available on posseDate (2027-06-01)
  const c6 = byId('PES_PRES_12M');
  a.equal(c6.eligibleForExtension, true);
  a.equal(c6.historicalAccounting.transitionalDaysAdded, 13);
  // Add transitional segment in-memory to prove 13 days do NOT break exact 12m presidential requirement
  h.docs['memberFunctions/VIG_PRES_12M_TR'] = {
    schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_PRES_12M_TR', revision: 1, origin: 'REGIMENTO_TRANSICAO_2026_2027',
    idPessoa: 'PES_PRES_12M', idVinculo: 'VINC_PES_PRES_12M', idCargo: 'CARGO_PES_PRES_12M', scopeKey: 'RECURSOS_HUMANOS',
    idDiretoria: boardId, idTermo: 'T_CUR', startDate: '2027-05-19', endDatePlanned: '2027-05-31', endDateReal: null
  };
  h.docs['memberAggregateHeads/PES_PRES_12M'].paths.push('memberFunctions/VIG_PRES_12M_TR');
  const presElig = JSON.parse(h.domain.run(
    '(x)=>f4BoardEligibility_().evaluateElectoralEligibility(p=>nodeTx.get(p).data(),x.inp)',
    {
      inp: {
        personId: 'PES_PRES_12M',
        courseId: 'AGRONOMIA',
        roleKey: 'PRESIDENTE',
        boardId: 'DIR_2027_2028',
        cutoffDate: '2027-05-18',
        posseDate: '2027-06-01',
        now: Date.parse('2027-05-18T12:00:00-04:00'),
        regularEnrollmentVerified: true,
        academicSemester: 5,
        basis: { agronomyCourseIds: ['AGRONOMIA'], transitionalPolicy: { pauseOnSuspension: true, countTransitionalDaysInLimit: false } }
      }
    }
  ));
  a.equal(presElig.checks.presidential12mOk, true);
  a.equal(presElig.checks.ordinaryRemainingOnPosse.months, 12);
  a.equal(presElig.checks.ordinaryRemainingOnPosse.residualDays, 0);
  a.equal(presElig.eligible, true);
  a.equal(presElig.checks.transitionalDaysCountedInLimit, false);
});
