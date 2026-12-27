'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const admin = require('firebase-admin');
const { connect } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { applyTransition, revertTransition, validateTransition, encode } = require('../scripts/board-transition-emulator-executor.cjs');

const EMULATOR = process.env.GEAPA_TRANSITION_EMULATOR_TEST === '1' && !!process.env.FIRESTORE_EMULATOR_HOST;

function makeDb(prefix) {
  const app = admin.initializeApp({ projectId: 'demo-geapa-functions-local' }, prefix);
  return { app, db: app.firestore(), storeDb: connect({ projectId: 'demo-geapa-functions-local', environment: 'EMULATOR', emulator: true }) };
}

function hashOf(domain, obj) {
  return JSON.parse(domain.run('(x)=>f4Core_().hash(f4Firestore_().encode(x.v))', { v: obj }));
}

test('B.4 emulator: PEND-08, multi-office accumulation, 18/05->19/05->31/05->01/06 Cuiaba rollover, CAS, replay, error recovery, and safe revert preserving subsequent acts', { skip: !EMULATOR }, async () => {
  const uidTag = crypto.randomBytes(4).toString('hex');
  const { app, db } = makeDb('tr2b2_' + uidTag);
  const Ts = admin.firestore.Timestamp;
  const domain = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: [], jobs: [] } });
    return 'null';
  });

  const cutoffMs = Date.parse('2027-05-18T12:00:00-04:00');
  const may18Late = Date.parse('2027-05-18T23:59:59-04:00');
  const may19Start = Date.parse('2027-05-19T00:00:00-04:00');
  const may31Late = Date.parse('2027-05-31T23:59:59-04:00');
  const jun01Start = Date.parse('2027-06-01T00:00:00-04:00');
  const may19UtcExcl = Date.parse('2027-05-19T04:00:00.000Z');

  const sourceFileSha = 'a'.repeat(64); // Distinct from Firestore record hash!
  const normId = 'NORM_RI_2026_' + uidTag;
  const approvalId = 'APV_RI_2026_' + uidTag;
  const boardId = 'DIR_2026_2027';

  const normDoc = {
    schemaVersion: 'institutional-norm-version-v1',
    id: normId,
    revision: 1,
    status: 'CURRENT',
    effectiveFrom: '2026-11-26',
    approvalRef: approvalId,
    immutableVersionRef: 'IMM_RI_2026',
    sourceSha256: sourceFileSha
  };
  const approvalDoc = {
    schemaVersion: 'institutional-norm-approval-v1',
    id: approvalId,
    revision: 1,
    active: true,
    normId,
    immutableVersionRef: 'IMM_RI_2026'
  };
  const normHash = hashOf(domain, normDoc);
  const approvalHash = hashOf(domain, approvalDoc);
  a.notEqual(sourceFileSha, normHash);

  const authCtrl = {
    schemaVersion: 'member-authority-control-v13',
    id: 'MEMBERS',
    revision: 1,
    mode: 'CANONICAL',
    epoch: 1,
    policyEpoch: 1,
    readAuthzEpoch: 1,
    activeWriterVersion: 'm13',
    approvalRef: 'SYN_APV',
    updatedAt: Ts.fromMillis(cutoffMs),
    nullableFunctionApprovals: {},
    selfReadPolicy: {
      policyId: 'POL_SELF',
      policyRevision: 1,
      eligibleStates: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'],
      fieldMasks: { MEMBERS_SELF_READ: ['idPessoa', 'state', 'displayLabel', 'profileDetails', 'contactEmail'] },
      issuedAt: Ts.fromMillis(cutoffMs - 365 * 86400000),
      expiresAt: Ts.fromMillis(cutoffMs + 365 * 86400000)
    }
  };
  const boardDoc = {
    schemaVersion: 'm1-memberGovernanceBoards-v1', id: boardId, revision: 1, origin: 'FIX',
    name: 'Diretoria 2026-2027', startDate: '2026-05-19', endDate: '2027-05-18'
  };
  const termDoc = {
    schemaVersion: 'm1-memberGovernanceTerms-v1', id: 'TERM_2026', revision: 1, origin: 'FIX',
    name: 'Termo 2026-2027', startDate: '2026-05-19', endDate: '2027-05-18'
  };
  const btDoc = {
    schemaVersion: 'm1-memberGovernanceBoardTerms-v1', id: 'BT_2026', revision: 1, origin: 'FIX',
    idDiretoria: boardId, idTermo: 'TERM_2026', startDate: '2026-05-19', endDate: '2027-05-18'
  };
  const boardHead = {
    schemaVersion: 'm11-head-v1', id: boardId, kind: 'BOARD', revision: 1,
    paths: ['memberGovernanceBoards/' + boardId, 'memberGovernanceBoardTerms/BT_2026']
  };
  const roleAdm = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_ADM', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
  const roleCom = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_COM', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', active: true };
  const roleTmp = {
    schemaVersion: 'm1-memberRoleCatalog-v2', id: 'CARGO_TMP', revision: 1, origin: 'BOARD_PROCEDURE',
    roleKey: 'DIRETOR_TEMPORARIO', group: 'DIRETORIA', active: true, boardId, scopeKey: 'EVENTOS',
    procedureId: 'GOV_' + '1'.repeat(32), name: 'Diretor Temporário Eventos', startDate: '2026-10-01', endDate: '2027-05-18', advisoryAllowed: false
  };

  // PES_DUAL has permitted dual accumulation: DIRETOR_ADMINISTRATIVO + DIRETOR_TEMPORARIO
  // PES_SINGLE has DIRETOR_COMUNICACAO (single permanent office)
  const seedPerson = (pid, uid, fns) => ({
    ['memberIdentities/' + pid]: { schemaVersion: 'm1-memberIdentities-v1', id: pid, revision: 1, origin: 'FIX', idPessoa: pid, displayName: 'Pessoa ' + pid, technicalAccount: false, active: true },
    ['memberLinks/L_' + pid]: { schemaVersion: 'm1-memberLinks-v1', id: 'L_' + pid, revision: 1, origin: 'FIX', idPessoa: pid, type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null, exitDate: null },
    ['memberPrivateProfiles/' + pid]: { schemaVersion: 'm1-memberPrivateProfiles-v1', id: pid, revision: 1, origin: 'FIX', idPessoa: pid, contactEmail: pid.toLowerCase() + '@example.invalid', academicReference: 'SYN' },
    ['memberAuthzSubjects/' + pid]: { schemaVersion: 'member-authz-subject-v13', idPessoa: pid, revision: 1, authzEpoch: 1, active: true, approvalRef: 'SYN', updatedAt: Ts.fromMillis(cutoffMs) },
    ['memberAuthBindings/' + uid]: { schemaVersion: 'binding-v1', id: uid, revision: 1, origin: 'FIX', uid, idPessoa: pid, active: true, bindingVersion: 1, policyVersion: 1, sourceRevision: 1, createdAt: cutoffMs - 86400000, updatedAt: cutoffMs - 86400000, domainVersion: 'm11' },
    ['portalUsers/' + uid]: { schemaVersion: 'portal-binding-v11', uid, idPessoa: pid, active: true, bindingVersion: 1, sourceRevision: 1, policyVersion: 1, technicalAccount: false },
    ['memberCurrentStates/' + pid]: { schemaVersion: 'member-state-v1', idPessoa: pid, state: 'MEMBRO_EFETIVO', blocked: false, stale: false, sourceRevision: 1, accessEpoch: 1, policyVersion: 1, asOf: Ts.fromMillis(cutoffMs), startsAt: Ts.fromMillis(cutoffMs - 86400000), validUntil: Ts.fromMillis(cutoffMs + 365 * 86400000), egressEndsAtExclusive: null, technicalAccount: false },
    ...Object.fromEntries(fns.map((f) => ['memberFunctions/' + f.id, f])),
    ['memberAggregateHeads/' + pid]: {
      schemaVersion: 'm11-head-v1', id: pid, kind: 'PERSON', revision: 1,
      paths: ['memberIdentities/' + pid, 'memberLinks/L_' + pid, 'memberPrivateProfiles/' + pid, ...fns.map((f) => 'memberFunctions/' + f.id)]
    }
  });

  const polAdm = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_ADM_TR', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN', issuedAt: Ts.fromMillis(Date.parse('2026-05-19T04:00:00Z')), expiresAt: Ts.fromMillis(may19UtcExcl),
    proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    targets: { ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: [boardId], allowedRoles: [], allowedPersons: ['PES_DUAL'], allowedResources: ['memberIdentities/PES_DUAL'], commandScopes: [] },
    fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel'] }
  };
  const ctrlMin = {
    schemaVersion: 'institutional-minute-automation-control-v1', id: 'current', revision: 1, enabled: true, expiresAt: may19UtcExcl
  };
  const ctrlNorm = {
    schemaVersion: 'institutional-norm-update-control-v1', id: 'current', revision: 1, enabled: true, expiresAt: may19UtcExcl
  };

  const docs = {
    ['institutionalNormVersions/' + normId]: normDoc,
    ['institutionalNormApprovals/' + approvalId]: approvalDoc,
    'memberAuthorityControl/MEMBERS': authCtrl,
    ['memberGovernanceBoards/' + boardId]: boardDoc,
    'memberGovernanceTerms/TERM_2026': termDoc,
    'memberGovernanceBoardTerms/BT_2026': btDoc,
    ['memberBoardHeads/' + boardId]: boardHead,
    'memberRoleCatalog/CARGO_ADM': roleAdm,
    'memberRoleCatalog/CARGO_COM': roleCom,
    'memberRoleCatalog/CARGO_TMP': roleTmp,
    'memberAuthzPolicies/POL_ADM_TR': polAdm,
    'institutionalMinuteAutomationControl/current': ctrlMin,
    'institutionalNormUpdateControl/current': ctrlNorm,
    ...seedPerson('PES_DUAL', 'UID_DUAL', [
      { schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_DUAL_ADM', revision: 1, origin: 'FIX', idPessoa: 'PES_DUAL', idVinculo: 'L_PES_DUAL', idCargo: 'CARGO_ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: boardId, idTermo: 'TERM_2026', startDate: '2026-05-19', endDatePlanned: '2027-05-18', endDateReal: null },
      { schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_DUAL_TMP', revision: 1, origin: 'BOARD_PROCEDURE', idPessoa: 'PES_DUAL', idVinculo: 'L_PES_DUAL', idCargo: 'CARGO_TMP', scopeKey: 'EVENTOS', idDiretoria: boardId, idTermo: 'TERM_2026', startDate: '2026-10-01', endDatePlanned: '2027-05-18', endDateReal: null }
    ]),
    ...seedPerson('PES_SINGLE', 'UID_SINGLE', [
      { schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_SINGLE_COM', revision: 1, origin: 'FIX', idPessoa: 'PES_SINGLE', idVinculo: 'L_PES_SINGLE', idCargo: 'CARGO_COM', scopeKey: 'COMUNICACAO', idDiretoria: boardId, idTermo: 'TERM_2026', startDate: '2026-05-19', endDatePlanned: '2027-05-18', endDateReal: null }
    ])
  };

  for (const [p, d] of Object.entries(docs)) await db.doc(p).set(d);

  const opId = crypto.randomBytes(16).toString('hex');
  const manifest = {
    operationId: opId,
    normPath: 'institutionalNormVersions/' + normId,
    normHash,
    approvalHash,
    sourceFileSha256: sourceFileSha,
    boardId,
    expectedBoardRevision: 1,
    expectedBoardHeadRevision: 1,
    expectedAuthorityRevision: 1,
    expectedPersonRevisions: { PES_DUAL: 1, PES_SINGLE: 1 },
    personIds: ['PES_DUAL', 'PES_SINGLE'],
    asOf: '2027-05-18',
    countTransitionalDaysInLimit: false,
    extendTemporaryRoleIds: ['CARGO_TMP'],
    policyContinuity: [{ personId: 'PES_DUAL', functionId: 'VIG_DUAL_ADM', policyId: 'POL_ADM_TR', revision: 1, sha256: hashOf(domain, polAdm) }],
    controlContinuity: [
      { path: 'institutionalMinuteAutomationControl/current', revision: 1, sha256: hashOf(domain, ctrlMin) },
      { path: 'institutionalNormUpdateControl/current', revision: 1, sha256: hashOf(domain, ctrlNorm) }
    ]
  };
  const identity = { uid: 'EMU_OP', expiresAt: jun01Start + 86400000 };

  try {
    // 1. Cutoff date enforced (reject May 17 and May 19)
    await a.rejects(() => validateTransition({ db, identity, manifest, now: Date.parse('2027-05-17T23:59:59-04:00') }), /BOARD_NOT_ELIGIBLE_FOR_TRANSITION/);
    await a.rejects(() => validateTransition({ db, identity, manifest, now: may19Start }), /BOARD_NOT_ELIGIBLE_FOR_TRANSITION/);

    // 2. Incomplete manifest rejected with zero mutation
    const badManifest = { ...manifest };
    delete badManifest.sourceFileSha256;
    await a.rejects(() => applyTransition({ db, identity, manifest: badManifest, now: cutoffMs }), /COMMAND_PAYLOAD_INVALID/);

    // 3. PEND-08: superseded / inconsistent norm rejected
    await db.doc('institutionalNormVersions/' + normId).update({ status: 'SUPERSEDED' });
    await a.rejects(() => validateTransition({ db, identity, manifest, now: cutoffMs }), /TRANSITION_NORM_NOT_VERIFIED/);
    await db.doc('institutionalNormVersions/' + normId).update({ status: 'CURRENT' });
    await a.rejects(() => validateTransition({ db, identity, manifest: { ...manifest, sourceFileSha256: 'b'.repeat(64) }, now: cutoffMs }), /TRANSITION_NORM_NOT_VERIFIED/);
    // Valid norm has humanVerificationRecorded === false when no attestation ref supplied
    const valOk = await validateTransition({ db, identity, manifest, now: cutoffMs });
    a.equal(valOk.valid, true);
    a.equal(valOk.plan.normVerification.humanVerificationRecorded, false);
    a.equal(valOk.plan.normVerification.sourceFileHashVerified, true);

    // 4. Error injected before commit -> zero partial state!
    await a.rejects(() => applyTransition({
      db, identity, manifest, now: cutoffMs,
      hooks: { beforeCommit: async () => { throw new Error('INJECTED_PRE_COMMIT_FAILURE'); } }
    }), /INJECTED_PRE_COMMIT_FAILURE/);
    a.equal((await db.doc('memberGovernanceBoards/' + boardId).get()).data().endDate, '2027-05-18');
    a.equal((await db.doc('boardTransitionReceipts/' + opId).get()).exists, false);

    // 5. Concurrent revision conflict -> zero partial state!
    await db.doc('memberGovernanceBoards/' + boardId).update({ revision: 2 });
    await a.rejects(() => applyTransition({ db, identity, manifest, now: cutoffMs }), /REVISION_CONFLICT/);
    await db.doc('memberGovernanceBoards/' + boardId).update({ revision: 1 });

    // 6. Apply transition atomically on 2027-05-18!
    const applied = await applyTransition({ db, identity, manifest, now: cutoffMs });
    a.equal(applied.status, 'APPLY');
    a.equal(applied.receipt.state, 'APPLIED');
    a.equal(applied.receipt.createdSegmentIds.length, 3); // 2 for PES_DUAL + 1 for PES_SINGLE!
    a.equal((await db.doc('memberGovernanceBoards/' + boardId).get()).data().endDate, '2027-05-31');
    a.equal((await db.doc('memberRoleCatalog/CARGO_TMP').get()).data().endDate, '2027-05-31');
    a.equal((await db.doc('memberAuthzPolicies/POL_ADM_TR').get()).data().expiresAt.toMillis(), Date.parse('2027-06-01T04:00:00.000Z'));
    a.equal((await db.doc('institutionalMinuteAutomationControl/current').get()).data().expiresAt, Date.parse('2027-06-01T04:00:00.000Z'));
    a.equal((await db.doc('institutionalNormUpdateControl/current').get()).data().expiresAt, Date.parse('2027-06-01T04:00:00.000Z'));

    // 7. Idempotent replay -> zero duplication!
    const replay = await applyTransition({ db, identity, manifest, now: cutoffMs });
    a.equal(replay.status, 'IDEMPOTENT_REPLAY');
    a.equal(replay.writes.length, 0);
    // Different manifest under same operationId -> OPERATION_CONFLICT
    await a.rejects(() => applyTransition({ db, identity, manifest: { ...manifest, personIds: ['PES_SINGLE'] }, now: cutoffMs }), /OPERATION_CONFLICT/);

    // 8. Date rollover checks (America/Cuiaba): 18/05 23:59, 19/05 00:00, 31/05 23:59, 01/06 00:00
    const allSnap = {};
    for (const col of ['memberAuthorityControl', 'memberGovernanceBoards', 'memberGovernanceTerms', 'memberGovernanceBoardTerms', 'memberBoardHeads', 'memberRoleCatalog', 'memberIdentities', 'memberLinks', 'memberPrivateProfiles', 'memberEvents', 'memberFunctions', 'memberAggregateHeads']) {
      const qs = await db.collection(col).get();
      for (const doc of qs.docs) allSnap[col + '/' + doc.id] = doc.data();
    }
    const deriveAt = (pid, ts) => {
      const d2 = createDomain((raw) => {
        const x = JSON.parse(raw);
        if (x.kind === 'get') return JSON.stringify(allSnap[x.path] ? encode(allSnap[x.path]) : null);
        if (['inspect', 'getAll', 'guard'].includes(x.kind)) return 'null';
        return JSON.stringify({ root: '', executor: 'EMU', settings: { commands: [], policyIds: [] } });
      });
      return JSON.parse(d2.run('(x)=>{const A=f4MemberAuthority_().validate(nodeTx.get("memberAuthorityControl/MEMBERS").data());const L=f4MemberAuthz_().load(p=>nodeTx.get(p).data(),x.pid,A);return L.M.derive(L.d,x.pid,L.h.revision,x.ts);}', { pid, ts }));
    };

    const dualMay18 = deriveAt('PES_DUAL', may18Late);
    const dualMay19 = deriveAt('PES_DUAL', may19Start);
    const dualMay31 = deriveAt('PES_DUAL', may31Late);
    const dualJun01 = deriveAt('PES_DUAL', jun01Start);
    a.equal(dualMay18.currentDirectors.length, 2);
    a.equal(dualMay19.currentDirectors.length, 2);
    a.ok(dualMay19.currentDirectors.every((f) => f.idTermo === null));
    a.equal(dualMay31.currentDirectors.length, 2); // temp + perm both active through 31/05!
    a.equal(dualJun01.currentDirectors.length, 0); // ended cleanly on 01/06, ZERO drift into June!
    a.equal(dualJun01.state.state, 'MEMBRO_EFETIVO'); // SELF preserved!
    a.equal(dualJun01.state.blocked, false);

    // 9. Insert a subsequent institutional event on PES_SINGLE, then revert transition -> MUST preserve subsequent event!
    const subEvtId = 'EVT_SUPER_01';
    const subEvt = {
      schemaVersion: 'm1-memberEvents-v1', id: subEvtId, revision: 1, origin: 'FIX',
      idPessoa: 'PES_SINGLE', idVinculo: 'L_PES_SINGLE', type: 'SUSPENSAO', effect: 'SUSPENSAO',
      effectiveDate: '2027-05-20', endDate: '2027-05-22', supersedes: null, correctionPath: null, prior: null
    };
    await db.doc('memberEvents/' + subEvtId).set(subEvt);
    const singleHead = (await db.doc('memberAggregateHeads/PES_SINGLE').get()).data();
    await db.doc('memberAggregateHeads/PES_SINGLE').update({
      revision: singleHead.revision + 1,
      paths: [...singleHead.paths, 'memberEvents/' + subEvtId].sort()
    });

    const reverted = await revertTransition({ db, identity, operationId: opId, now: Date.parse('2027-05-25T12:00:00-04:00') });
    a.equal(reverted.status, 'REVERT');
    a.equal(reverted.receipt.state, 'REVERTED');
    a.equal((await db.doc('memberGovernanceBoards/' + boardId).get()).data().endDate, '2027-05-18');
    a.equal((await db.doc('memberRoleCatalog/CARGO_TMP').get()).data().endDate, '2027-05-18');
    a.equal((await db.doc('memberEvents/' + subEvtId).get()).exists, true, 'subsequent event MUST be preserved!');
    for (const segId of applied.receipt.createdSegmentIds) {
      a.equal((await db.doc('memberFunctions/' + segId).get()).data().cancelled, true);
    }
    // Idempotent revert replay
    const revReplay = await revertTransition({ db, identity, operationId: opId, now: Date.parse('2027-05-25T12:05:00-04:00') });
    a.equal(revReplay.status, 'IDEMPOTENT_REVERT_REPLAY');
  } finally {
    await app.delete();
  }
});
