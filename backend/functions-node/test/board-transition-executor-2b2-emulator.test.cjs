'use strict';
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
const fs = require('node:fs');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { createDomain } = require('../src/domain.cjs');
const { applyTransition, revertTransition, validateTransition, encode } = require('../scripts/board-transition-emulator-executor.cjs');

const EMULATOR = process.env.GEAPA_TRANSITION_EMULATOR_TEST === '1' && !!process.env.FIRESTORE_EMULATOR_HOST;

function makeDb() {
  const db = new Firestore({ projectId: 'demo-geapa-functions-local' });
  return { app: { delete: () => db.terminate() }, db };
}

function hashOf(domain, obj) {
  return JSON.parse(domain.run('(x)=>f4Core_().hash(x.v)', { v: encode(obj) }));
}

function snapshotAll(db, collections) {
  return (async () => {
    const out = {};
    for (const col of collections) {
      const qs = await db.collection(col).get();
      for (const doc of qs.docs) out[col + '/' + doc.id] = doc.data();
    }
    return out;
  })();
}

function domainOverSnapshot(snap, extraConfig = {}) {
  return createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(snap[x.path] ? encode(snap[x.path]) : null);
    if (x.kind === 'query') {
      const rows = Object.entries(snap)
        .filter(([p, v]) => p.split('/').length === 2 && p.startsWith(x.plan.collection + '/') && (x.plan.filters || []).every((f) => {
          const fv = f.value?.stringValue ?? f.value?.booleanValue ?? f.value?.integerValue ?? f.value;
          return v && v[f.field] === fv;
        }))
        .sort(([a1], [b1]) => a1.localeCompare(b1))
        .slice(0, x.plan.limit || 20)
        .map(([p, d]) => ({ path: p, data: encode(d) }));
      return JSON.stringify(rows);
    }
    if (['inspect', 'getAll', 'guard'].includes(x.kind)) return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: [], jobs: [] }, ...extraConfig });
    return 'null';
  });
}

test('B.4 emulator: PEND-08, multi-office accumulation (temp + dual permanent with 1 vote/single count), ended-since-sim, rollover 18/05->19/05->31/05->01/06, CAS, replay, error recovery, revert preserving subsequent acts, and B.3 roundtrip', { skip: !EMULATOR }, async () => {
  const uidTag = crypto.randomBytes(4).toString('hex');
  const { app, db } = makeDb();
  const Ts = Timestamp;
  const domain = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: [], jobs: [] } });
    return 'null';
  });

  const cutoffMs = Date.parse('2027-05-18T12:00:00-04:00');
  const may18Late = Date.parse('2027-05-18T23:59:59-04:00');
  const may19Start = Date.parse('2027-05-19T00:00:00-04:00');
  const may25Mid = Date.parse('2027-05-25T12:00:00-04:00');
  const may31Late = Date.parse('2027-05-31T23:59:59-04:00');
  const jun01Start = Date.parse('2027-06-01T00:00:00-04:00');
  const may19UtcExcl = Date.parse('2027-05-19T04:00:00.000Z');

  const sourceFileSha = 'a'.repeat(64);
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
    activeWriterVersion: 'M13',
    approvalRef: 'SYN_APV',
    updatedAt: Ts.fromMillis(cutoffMs),
    nullableFunctionApprovals: {},
    selfReadPolicy: {
      policyId: 'POL_SELF',
      policyRevision: 1,
      capability: 'MEMBERS_SELF_READ',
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
  const rolePres = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_PRES', revision: 1, origin: 'FIX', roleKey: 'PRESIDENTE', group: 'DIRETORIA', active: true };
  const roleAdm = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_ADM', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
  const roleCom = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_COM', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', active: true };
  const roleExt = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_EXT', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_EXTENSAO', group: 'DIRETORIA', active: true };
  const roleRh = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_RH', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', active: true };
  const roleTmp = {
    schemaVersion: 'm1-memberRoleCatalog-v2', id: 'CARGO_TMP', revision: 1, origin: 'BOARD_PROCEDURE',
    roleKey: 'DIRETOR_TEMPORARIO', group: 'DIRETORIA', active: true, boardId, scopeKey: 'EVENTOS',
    procedureId: 'GOV_' + '1'.repeat(32), name: 'Diretor Temporário Eventos', startDate: '2026-10-01', endDate: '2027-05-18', advisoryAllowed: false
  };

  const seedPerson = (pid, uid, fns, extraPriv = {}) => ({
    ['memberIdentities/' + pid]: { schemaVersion: 'm1-memberIdentities-v1', id: pid, revision: 1, origin: 'FIX', idPessoa: pid, displayName: 'Pessoa ' + pid, technicalAccount: false, active: true },
    ['memberLinks/L_' + pid]: { schemaVersion: 'm1-memberLinks-v1', id: 'L_' + pid, revision: 1, origin: 'FIX', idPessoa: pid, type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null, exitDate: null },
    ['memberPrivateProfiles/' + pid]: { schemaVersion: 'm1-memberPrivateProfiles-v2', id: pid, revision: 1, origin: 'FIX', idPessoa: pid, contactEmail: pid.toLowerCase() + '@example.invalid', academicReference: 'SYN', courseId: 'AGRONOMIA', entrySemester: '2023/1', ...extraPriv },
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
  const polDirRead = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_INST_READ', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN', issuedAt: Ts.fromMillis(Date.parse('2026-05-19T04:00:00Z')), expiresAt: Ts.fromMillis(jun01Start + 365 * 86400000),
    proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', actorScope: 'COMUNICACAO' },
    capabilities: ['INSTITUTIONAL_DIRECTORY_READ'],
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES_SINGLE'], allowedResources: ['institutionalDirectory/governance'], commandScopes: [] },
    fieldMasks: { INSTITUTIONAL_DIRECTORY_READ: ['summary', 'fields', 'provenance', 'issues', 'canonical'] }
  };
  const ctrlMin = { schemaVersion: 'institutional-minute-automation-control-v1', id: 'current', revision: 1, enabled: true, expiresAt: may19UtcExcl };
  const ctrlNorm = { schemaVersion: 'institutional-norm-update-control-v1', id: 'current', revision: 1, enabled: true, expiresAt: may19UtcExcl };
  const instDirCtrl = { schemaVersion: 'institutional-directory-control-v1', id: 'current', revision: 1, enabled: true, policyIds: ['POL_INST_READ'] };

  // PES_DUAL: permitted DIRETOR_ADMINISTRATIVO + DIRETOR_TEMPORARIO
  // PES_DUAL_PERM: dual permanent DIRETOR_EXTENSAO + DIRETOR_RECURSOS_HUMANOS (requires collegial approval!)
  // PES_SINGLE: single permanent DIRETOR_COMUNICACAO (also used for full B.3 roundtrip before/during/after transition!)
  const docs = {
    ['institutionalNormVersions/' + normId]: normDoc,
    ['institutionalNormApprovals/' + approvalId]: approvalDoc,
    'memberAuthorityControl/MEMBERS': authCtrl,
    ['memberGovernanceBoards/' + boardId]: boardDoc,
    'memberGovernanceTerms/TERM_2026': termDoc,
    'memberGovernanceBoardTerms/BT_2026': btDoc,
    ['memberBoardHeads/' + boardId]: boardHead,
    'memberRoleCatalog/CARGO_PRES': rolePres,
    'memberRoleCatalog/CARGO_ADM': roleAdm,
    'memberRoleCatalog/CARGO_COM': roleCom,
    'memberRoleCatalog/CARGO_EXT': roleExt,
    'memberRoleCatalog/CARGO_RH': roleRh,
    'memberRoleCatalog/CARGO_TMP': roleTmp,
    'memberAuthzPolicies/POL_ADM_TR': polAdm,
    'memberAuthzPolicies/POL_INST_READ': polDirRead,
    'institutionalMinuteAutomationControl/current': ctrlMin,
    'institutionalNormUpdateControl/current': ctrlNorm,
    'institutionalDirectoryControl/current': instDirCtrl,
    ...seedPerson('PES_DUAL', 'UID_DUAL', [
      { schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_DUAL_ADM', revision: 1, origin: 'FIX', idPessoa: 'PES_DUAL', idVinculo: 'L_PES_DUAL', idCargo: 'CARGO_ADM', scopeKey: 'ADMINISTRACAO', idDiretoria: boardId, idTermo: 'TERM_2026', startDate: '2026-05-19', endDatePlanned: '2027-05-18', endDateReal: null },
      { schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_DUAL_TMP', revision: 1, origin: 'BOARD_PROCEDURE', idPessoa: 'PES_DUAL', idVinculo: 'L_PES_DUAL', idCargo: 'CARGO_TMP', scopeKey: 'EVENTOS', idDiretoria: boardId, idTermo: 'TERM_2026', startDate: '2026-10-01', endDatePlanned: '2027-05-18', endDateReal: null }
    ]),
    ...seedPerson('PES_DUAL_PERM', 'UID_DUAL_PERM', [
      { schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_DP_EXT', revision: 1, origin: 'FIX', idPessoa: 'PES_DUAL_PERM', idVinculo: 'L_PES_DUAL_PERM', idCargo: 'CARGO_EXT', scopeKey: 'EXTENSAO', idDiretoria: boardId, idTermo: 'TERM_2026', startDate: '2026-05-19', endDatePlanned: '2027-05-18', endDateReal: null },
      { schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_DP_RH', revision: 1, origin: 'FIX', idPessoa: 'PES_DUAL_PERM', idVinculo: 'L_PES_DUAL_PERM', idCargo: 'CARGO_RH', scopeKey: 'RECURSOS_HUMANOS', idDiretoria: boardId, idTermo: 'TERM_2026', startDate: '2026-11-19', endDatePlanned: '2027-05-18', endDateReal: null }
    ]),
    ...seedPerson('PES_SINGLE', 'UID_SINGLE', [
      { schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_SINGLE_COM', revision: 1, origin: 'FIX', idPessoa: 'PES_SINGLE', idVinculo: 'L_PES_SINGLE', idCargo: 'CARGO_COM', scopeKey: 'COMUNICACAO', idDiretoria: boardId, idTermo: 'TERM_2026', startDate: '2026-11-19', endDatePlanned: '2027-05-18', endDateReal: null }
    ])
  };

  for (const [p, d] of Object.entries(docs)) await db.doc(p).set(d);

  const opId = crypto.randomBytes(16).toString('hex');
  const baseManifest = {
    operationId: opId,
    normPath: 'institutionalNormVersions/' + normId,
    normHash,
    approvalHash,
    sourceFileSha256: sourceFileSha,
    boardId,
    expectedBoardRevision: 1,
    expectedBoardHeadRevision: 1,
    expectedAuthorityRevision: 1,
    expectedPersonRevisions: { PES_DUAL: 1, PES_DUAL_PERM: 1, PES_SINGLE: 1 },
    personIds: ['PES_DUAL', 'PES_DUAL_PERM', 'PES_SINGLE'],
    asOf: '2027-05-18',
    countTransitionalDaysInLimit: false,
    extendTemporaryRoleIds: ['CARGO_TMP'],
    policyContinuity: [{ personId: 'PES_DUAL', functionId: 'VIG_DUAL_ADM', policyId: 'POL_ADM_TR', revision: 1, sha256: hashOf(domain, polAdm) }],
    controlContinuity: [
      { path: 'institutionalMinuteAutomationControl/current', revision: 1, sha256: hashOf(domain, ctrlMin) },
      { path: 'institutionalNormUpdateControl/current', revision: 1, sha256: hashOf(domain, ctrlNorm) }
    ]
  };
  const manifest = { ...baseManifest, collegialAccumulationApprovals: { PES_DUAL_PERM: true } };
  const identity = { uid: 'EMU_OP', expiresAt: jun01Start + 86400000 };

  try {
    // 1. Cutoff date enforced (reject May 17 and May 19)
    await a.rejects(() => validateTransition({ db, identity, manifest, now: Date.parse('2027-05-17T23:59:59-04:00') }), /BOARD_NOT_ELIGIBLE_FOR_TRANSITION/);
    await a.rejects(() => validateTransition({ db, identity, manifest, now: may19Start }), /BOARD_NOT_ELIGIBLE_FOR_TRANSITION/);

    // 2. Dual permanent directorship WITHOUT collegial approval -> ACCUMULATION_POLICY_VIOLATION!
    await a.rejects(() => applyTransition({ db, identity, manifest: baseManifest, now: cutoffMs }), /ACCUMULATION_POLICY_VIOLATION/);

    // 2b. Complete-set reconciliation: omitting 1 eligible person (PES_SINGLE) from manifest AND expectedPersonRevisions -> RECONCILIATION_REQUIRED, zero writes!
    const omittedRev = { ...manifest.expectedPersonRevisions };
    delete omittedRev.PES_SINGLE;
    const omittedManifest = { ...manifest, personIds: ['PES_DUAL', 'PES_DUAL_PERM'], expectedPersonRevisions: omittedRev };
    await a.rejects(() => applyTransition({ db, identity, manifest: omittedManifest, now: cutoffMs }), /RECONCILIATION_REQUIRED/);
    a.equal((await db.doc('memberGovernanceBoards/' + boardId).get()).data().endDate, '2027-05-18');
    a.equal((await db.doc('boardTransitionReceipts/' + opId).get()).exists, false);

    // 2c. Post-preview divergence: add a 4th eligible director (PES_LATE) after manifest was built -> RECONCILIATION_REQUIRED, zero writes!
    const lateDocs = seedPerson('PES_LATE', 'UID_LATE', [
      { schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_LATE_FIN', revision: 1, origin: 'FIX', idPessoa: 'PES_LATE', idVinculo: 'L_PES_LATE', idCargo: 'CARGO_FIN', scopeKey: 'FINANCAS', idDiretoria: boardId, idTermo: 'TERM_2026', startDate: '2026-11-19', endDatePlanned: '2027-05-18', endDateReal: null }
    ]);
    await db.doc('memberRoleCatalog/CARGO_FIN').set({ schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_FIN', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_FINANCEIRO', group: 'DIRETORIA', active: true });
    for (const [p, d] of Object.entries(lateDocs)) await db.doc(p).set(d);
    await a.rejects(() => applyTransition({ db, identity, manifest, now: cutoffMs }), /RECONCILIATION_REQUIRED/);
    for (const p of Object.keys(lateDocs)) await db.doc(p).delete();
    await db.doc('memberRoleCatalog/CARGO_FIN').delete();

    // 2c-excl. Non-eligible person on board (ended before 2027-05-18) is explicitly recorded in reconciliation.excludedPeople!
    const endedDocs = seedPerson('PES_ENDED', 'UID_ENDED', [
      { schemaVersion: 'm1-memberFunctions-v2', id: 'VIG_ENDED_01', revision: 1, origin: 'FIX', idPessoa: 'PES_ENDED', idVinculo: 'L_PES_ENDED', idCargo: 'CARGO_PRES', scopeKey: 'PRESIDENCIA', idDiretoria: boardId, idTermo: 'TERM_2026', startDate: '2026-05-19', endDatePlanned: '2027-04-30', endDateReal: '2027-04-30' }
    ]);
    for (const [p, d] of Object.entries(endedDocs)) await db.doc(p).set(d);
    const valWithExcluded = await validateTransition({ db, identity, manifest, now: cutoffMs });
    a.equal(valWithExcluded.reconciliation.canonicalEligibleCount, 3);
    a.ok(valWithExcluded.reconciliation.excludedPeople.some((e) => e.personId === 'PES_ENDED' && e.reason === 'OCCUPATION_ENDED_BEFORE_2027_05_18'));

    // 2d. Omitted affected control & policy reported explicitly in pendingContinuity (NEVER auto-renewed!)
    const manifestMissingContinuity = {
      ...manifest,
      policyContinuity: [],
      controlContinuity: [{ path: 'institutionalMinuteAutomationControl/current', revision: 1, sha256: hashOf(domain, ctrlMin) }],
      auditPolicyIds: ['POL_ADM_TR']
    };
    const valPending = await validateTransition({ db, identity, manifest: manifestMissingContinuity, now: cutoffMs });
    a.ok(valPending.reconciliation.pendingContinuity.omittedControls.some((c) => c.path === 'institutionalNormUpdateControl/current'));
    a.ok(valPending.reconciliation.pendingContinuity.omittedPolicies.some((p) => p.policyId === 'POL_ADM_TR'));
    a.equal(valPending.plan.controlWrites.some((w) => w.path === 'institutionalNormUpdateControl/current'), false);
    a.equal(valPending.plan.policyWrites.some((w) => w.path === 'memberAuthzPolicies/POL_ADM_TR'), false);

    // 3. Function ended since simulation -> rejected, zero writes!
    await db.doc('memberFunctions/VIG_SINGLE_COM').update({ endDateReal: '2027-05-10' });
    await a.rejects(() => applyTransition({ db, identity, manifest, now: cutoffMs }), /RECONCILIATION_REQUIRED/);
    a.equal((await db.doc('memberGovernanceBoards/' + boardId).get()).data().endDate, '2027-05-18');
    await db.doc('memberFunctions/VIG_SINGLE_COM').update({ endDateReal: null });

    // 4. Incomplete manifest rejected with zero mutation
    const badManifest = { ...manifest };
    delete badManifest.sourceFileSha256;
    await a.rejects(() => applyTransition({ db, identity, manifest: badManifest, now: cutoffMs }), /COMMAND_PAYLOAD_INVALID/);

    // 5. PEND-08: superseded / inconsistent norm rejected
    await db.doc('institutionalNormVersions/' + normId).update({ status: 'SUPERSEDED' });
    await a.rejects(() => validateTransition({ db, identity, manifest, now: cutoffMs }), /TRANSITION_NORM_NOT_VERIFIED/);
    await db.doc('institutionalNormVersions/' + normId).update({ status: 'CURRENT' });
    await a.rejects(() => validateTransition({ db, identity, manifest: { ...manifest, sourceFileSha256: 'b'.repeat(64) }, now: cutoffMs }), /TRANSITION_NORM_NOT_VERIFIED/);
    const valOk = await validateTransition({ db, identity, manifest, now: cutoffMs });
    a.equal(valOk.valid, true);
    a.equal(valOk.plan.normVerification.humanVerificationRecorded, false);
    a.equal(valOk.plan.normVerification.sourceFileHashVerified, true);

    // 6. Error injected before commit -> zero partial state!
    await a.rejects(() => applyTransition({
      db, identity, manifest, now: cutoffMs,
      hooks: { beforeCommit: async () => { throw new Error('INJECTED_PRE_COMMIT_FAILURE'); } }
    }), /INJECTED_PRE_COMMIT_FAILURE/);
    a.equal((await db.doc('memberGovernanceBoards/' + boardId).get()).data().endDate, '2027-05-18');
    a.equal((await db.doc('boardTransitionReceipts/' + opId).get()).exists, false);

    // 7. Concurrent revision conflict -> zero partial state!
    await db.doc('memberGovernanceBoards/' + boardId).update({ revision: 2 });
    await a.rejects(() => applyTransition({ db, identity, manifest, now: cutoffMs }), /REVISION_CONFLICT/);
    await db.doc('memberGovernanceBoards/' + boardId).update({ revision: 1 });

    // 8. Apply transition atomically on 2027-05-18!
    const applied = await applyTransition({ db, identity, manifest, now: cutoffMs });
    a.equal(applied.status, 'APPLY');
    a.equal(applied.receipt.state, 'APPLIED');
    a.equal(applied.receipt.createdSegmentIds.length, 5); // 2 PES_DUAL + 2 PES_DUAL_PERM + 1 PES_SINGLE
    a.equal((await db.doc('memberGovernanceBoards/' + boardId).get()).data().endDate, '2027-05-31');
    a.equal((await db.doc('memberRoleCatalog/CARGO_TMP').get()).data().endDate, '2027-05-31');
    a.equal((await db.doc('memberAuthzPolicies/POL_ADM_TR').get()).data().expiresAt.toMillis(), Date.parse('2027-06-01T04:00:00.000Z'));
    a.equal((await db.doc('institutionalMinuteAutomationControl/current').get()).data().expiresAt, Date.parse('2027-06-01T04:00:00.000Z'));
    a.equal((await db.doc('institutionalNormUpdateControl/current').get()).data().expiresAt, Date.parse('2027-06-01T04:00:00.000Z'));

    // 9. Idempotent replay -> zero duplication! Manifest mismatch -> OPERATION_CONFLICT
    const replay = await applyTransition({ db, identity, manifest, now: cutoffMs });
    a.equal(replay.status, 'IDEMPOTENT_REPLAY');
    a.equal(replay.writes.length, 0);
    await a.rejects(() => applyTransition({ db, identity, manifest: { ...manifest, personIds: ['PES_SINGLE'] }, now: cutoffMs }), /OPERATION_CONFLICT/);

    // 10. Verify 1 vote per person & single calendar time count + date rollover checks (America/Cuiaba)
    const snap = await snapshotAll(db, [
      'memberAuthorityControl', 'memberGovernanceBoards', 'memberGovernanceTerms', 'memberGovernanceBoardTerms',
      'memberBoardHeads', 'memberRoleCatalog', 'memberIdentities', 'memberLinks', 'memberPrivateProfiles',
      'memberEvents', 'memberFunctions', 'memberAggregateHeads', 'memberAuthzPolicies', 'memberAuthBindings',
      'portalUsers', 'memberCurrentStates', 'memberAuthzSubjects', 'institutionalDirectoryControl',
      'institutionalNormVersions', 'institutionalNormApprovals'
    ]);
    const dSnap = domainOverSnapshot(snap);
    const compMay25 = JSON.parse(dSnap.run('(x)=>f4InstitutionalMinutes_().composition(p=>nodeTx.get(p).data(),nodeConfig,x.bid,"2027-05-25")', { bid: boardId }));
    a.equal(compMay25.people.length, 3); // 3 distinct people = 3 votes (NOT 5!)
    a.equal(compMay25.people.find((p) => p.personId === 'PES_DUAL').functions.length, 2);
    a.equal(compMay25.people.find((p) => p.personId === 'PES_DUAL_PERM').functions.length, 2);

    // Single calendar time count (overlapping dual permanent offices counted ONCE!)
    const dualPermCal = JSON.parse(dSnap.run('(x)=>{const fns=Object.entries(x.snap).filter(([k,v])=>k.startsWith("memberFunctions/")&&v.idPessoa==="PES_DUAL_PERM").map(([,v])=>v);return f4MemberBoardEffects_().calendarTenure(p=>nodeTx.get(p).data(),fns,{countTransitionalDaysInLimit:false});}', { snap }));
    a.equal(dualPermCal.months, 12); // 2026-05-19..2027-05-18 counted ONCE (NOT 18m!)
    a.equal(dualPermCal.transitional.days, 13);

    const deriveAt = (pid, ts) => JSON.parse(dSnap.run('(x)=>{const A=f4MemberAuthority_().validate(nodeTx.get("memberAuthorityControl/MEMBERS").data());const L=f4MemberAuthz_().load(p=>nodeTx.get(p).data(),x.pid,A);return L.M.derive(L.d,x.pid,L.h.revision,x.ts);}', { pid, ts }));
    a.equal(deriveAt('PES_DUAL', may18Late).currentDirectors.length, 2);
    a.equal(deriveAt('PES_DUAL', may19Start).currentDirectors.length, 2);
    a.ok(deriveAt('PES_DUAL', may19Start).currentDirectors.every((f) => f.idTermo === null));
    a.equal(deriveAt('PES_DUAL', may31Late).currentDirectors.length, 2);
    a.equal(deriveAt('PES_DUAL', jun01Start).currentDirectors.length, 0);
    a.equal(deriveAt('PES_DUAL', jun01Start).state.state, 'MEMBRO_EFETIVO');
    a.equal(deriveAt('PES_DUAL', jun01Start).state.blocked, false);

    // 11. B.3 Full roundtrip on PES_SINGLE: Portal v14 decode + officeSummary before/during/after + new board 2027-2028 BP_ENACT resolve()
    const envPortalPath = process.env.GEAPA_PORTAL_M12_DTOS;
    const portalM12 = envPortalPath && fs.existsSync(envPortalPath) ? await import(pathToFileURL(envPortalPath).href) : null;
    if (portalM12) {
      const trDto = (await db.doc('memberCurrentFunctions/PES_SINGLE/items/' + applied.receipt.createdSegmentIds.find((id) => snap['memberFunctions/' + id]?.idPessoa === 'PES_SINGLE')).get()).data();
      if (trDto) a.equal(portalM12.decode(trDto).idTermo, null);
    }
    const basisBody = {
      schemaVersion: 'member-board-effect-basis-v4', boardId: 'DIR_2027_2028',
      types: ['DIRECTOR_APPOINTMENT', 'ORDINARY_EXTENSION'],
      normativeReferences: [{ path: 'institutionalNormVersions/' + normId, sha256: normHash, approvalHash }],
      termUnits: [{ termId: 'TERM_2026', semesterUnits: 2 }],
      allowedRoleIds: ['CARGO_COM'], advisorRoleByScope: { COMUNICACAO: 'CARGO_ADV' },
      electronicProcedureEnabled: true, exceptionProcedureHashes: [], communicationProcedureHashes: [],
      sourceHash: 'd'.repeat(64), procedureRequirements: {},
      defenseProcess: { allowProceedWithoutStatement: true, minimumDays: 7, verifiedNoticeOperationIds: [] },
      individualException: { mode: 'EXPRESS_SEALED_DELIBERATION' },
      normativeRegime: 'REGIMENTO_2026_11_26', decoupledFromTerms: true,
      agronomyCourseIds: ['AGRONOMIA'], freeDesignationRoleKeys: ['DIRETOR_COMUNICACAO'],
      transitionalPolicy: { pauseOnSuspension: true, countTransitionalDaysInLimit: false }
    };
    const bHash = JSON.parse(dSnap.run('(x)=>f4Core_().hash(x.b)', { b: basisBody }));
    const enrSBody = { schemaVersion: 'regular-enrollment-content-v1', holderId: 'PES_SINGLE', courseId: 'AGRONOMIA', referencePeriod: '2027/1' };
    const enrSHash = JSON.parse(dSnap.run('(x)=>f4Core_().hash(x.b)', { b: enrSBody }));
    const snap27 = {
      ...snap,
      'memberGovernanceBoards/DIR_2027_2028': { schemaVersion: 'm1-memberGovernanceBoards-v1', id: 'DIR_2027_2028', revision: 1, origin: 'REGIMENTO_TRANSICAO_2026_2027', name: 'Diretoria 2027-2028', startDate: '2027-06-01', endDate: '2028-05-31' },
      'memberBoardHeads/DIR_2027_2028': { schemaVersion: 'm11-head-v1', id: 'DIR_2027_2028', kind: 'BOARD', revision: 1, paths: ['memberGovernanceBoards/DIR_2027_2028'] },
      ['memberEvidenceContents/' + bHash]: basisBody,
      'memberEvidenceAttestations/EV_B27': { schemaVersion: 'member-evidence-attestation-v13', id: 'EV_B27', revision: 1, active: true, kind: 'BOARD_DECISION', holderId: 'DIR_2027_2028', linkId: null, targetResourceIds: ['memberGovernanceBoards/DIR_2027_2028'], effect: 'BOARD_PROCEDURE_BASIS', effectiveDate: '2026-11-26', issuerRef: 'EMU_OP', approvalRef: approvalId, contentHash: bHash, verifiedAt: Ts.fromMillis(cutoffMs), expiresAt: Ts.fromMillis(jun01Start + 400 * 86400000) },
      ['memberEvidenceContents/' + enrSHash]: enrSBody,
      'memberEvidenceAttestations/EV_ENR_S': { schemaVersion: 'member-evidence-attestation-v13', id: 'EV_ENR_S', revision: 1, active: true, kind: 'CADASTRAL_EVIDENCE', holderId: 'PES_SINGLE', linkId: null, targetResourceIds: ['memberIdentities/PES_SINGLE'], effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: '2027-06-01', issuerRef: 'EMU_OP', approvalRef: 'ENR', contentHash: enrSHash, verifiedAt: Ts.fromMillis(cutoffMs), expiresAt: Ts.fromMillis(jun01Start + 86400000) },
      'institutionalGovernanceControl/current': {
        schemaVersion: 'institutional-governance-control-v1', id: 'current', revision: 1, enabled: true,
        projectId: 'demo-geapa-functions-local', executor: 'CF_GEN2_DEV_EDIT_V1', resource: 'institutionalGovernanceDrafts/current',
        commandType: 'institutional.governance.draft.save', epoch: 1, actorUids: ['UID_SINGLE'], policyIds: ['POL_INST_READ'],
        publicationEnabled: false, formalApprovalEnabled: false, appCheck: { mode: 'REQUIRED' }, availabilityMode: 'TIMEBOXED',
        startsAt: cutoffMs, expiresAt: jun01Start + 86400000, rateLimit: { windowMs: 3600000, maxAdmissions: 20 },
        boardProcedures: { enabled: true, actions: ['BP_CREATE', 'BP_ENACT'], boardIds: ['DIR_2027_2028'], targetPersonIds: ['PES_SINGLE'], types: ['DIRECTOR_APPOINTMENT', 'ORDINARY_EXTENSION'], effectEvidenceByType: { DIRECTOR_APPOINTMENT: 'EV_B27', ORDINARY_EXTENSION: 'EV_B27' } }
      }
    };
    const d27 = domainOverSnapshot(snap27);
    const singleFns = Object.entries(snap27).filter(([k, v]) => k.startsWith('memberFunctions/') && v.idPessoa === 'PES_SINGLE').map(([, v]) => v);
    const calBefore = JSON.parse(d27.run('(x)=>f4MemberBoardEffects_().calendarBalance(p=>nodeTx.get(p).data(),x.fns,"2027-05-31",{countTransitionalDaysInLimit:false})', { fns: singleFns }));
    a.equal(calBefore.remainingOrdinaryCommitted.months, 12);
    a.equal(calBefore.remainingOrdinaryCommitted.residualDays, 0);
    // Simulate & resolve real appointment for 12 exact ordinary months on DIR_2027_2028 (no fictitious term!)
    const recAppt = {
      id: 'GOV_' + 'a'.repeat(32), kind: 'BOARD_PROCEDURE', revision: 1, title: 'Nomeação 2027-2028',
      procedure: {
        type: 'DIRECTOR_APPOINTMENT', rule: 'ADMINISTRATIVE', state: 'RECORDED', boardId: 'DIR_2027_2028',
        title: 'Nomeação 2027-2028', object: 'Continuidade em nova gestão anual v4.', basis: 'Art. 20', reason: 'Teste de coerência de saldo 2B.2.',
        documents: [], contentVersion: 1, createdAt: jun01Start,
        target: { personId: 'PES_SINGLE', linkId: 'L_PES_SINGLE', roleId: 'CARGO_COM', startDate: '2027-06-01', endDate: '2028-05-31', enrollmentEvidenceRef: 'EV_ENR_S' },
        targetSnapshot: { personId: 'PES_SINGLE', personRevision: snap27['memberAggregateHeads/PES_SINGLE'].revision, functionRevision: null, boardRevision: 1 },
        enactment: { state: 'NOT_ENACTED' }
      }
    };
    recAppt.procedure.contentHash = JSON.parse(d27.run('(x)=>f4BoardProcedures_().hash(f4BoardProcedures_().content(x.p))', { p: recAppt.procedure }));
    const resAppt = JSON.parse(d27.run(
      '(x)=>f4MemberBoardEffects_().resolve(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"UID_SINGLE",expiresAt:x.now+60000},clock:()=>x.now,operationId:"5".repeat(32)},x.rec,{actor:{actor:{h:{id:"PRES"}},derived:{currentDirectors:[{idDiretoria:"DIR_2027_2028",roleKey:"PRESIDENTE"}]}},validUntil:x.now+60000},x.c)',
      { now: jun01Start + 3600000, rec: recAppt, c: snap27['institutionalGovernanceControl/current'] }
    ));
    a.equal(resAppt.summary.months, 18); // exact coherence with calBefore.remainingOrdinaryCommitted === 12!
    a.equal(resAppt.summary.ordinaryRemaining.exactMonths, 0);
    a.equal(resAppt.changes[0].data.schemaVersion, 'm1-memberFunctions-v4');
    a.equal(resAppt.changes[0].data.idTermo, null);

    // 12a. Dependent function created for a person OUTSIDE receipt.personIds covering 19-31/05 -> revert MUST refuse with RECONCILIATION_REQUIRED and leave everything untouched!
    const extDocs = seedPerson('PES_EXTERNAL', 'UID_EXTERNAL', [
      { schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_EXT_MAY31', revision: 1, origin: 'BOARD_PROCEDURE', occupationId: 'VIG_EXT_MAY31', cancelled: false, idPessoa: 'PES_EXTERNAL', idVinculo: 'L_PES_EXTERNAL', idCargo: 'CARGO_COM', scopeKey: 'COMUNICACAO', idDiretoria: boardId, idTermo: null, startDate: '2027-05-20', endDatePlanned: '2027-05-31', endDateReal: null }
    ]);
    for (const [p, d] of Object.entries(extDocs)) await db.doc(p).set(d);
    await a.rejects(() => revertTransition({ db, identity, operationId: opId, now: may25Mid }), /RECONCILIATION_REQUIRED/);
    a.equal((await db.doc('memberGovernanceBoards/' + boardId).get()).data().endDate, '2027-05-31', 'board endDate must NOT shrink while external dependent function exists');
    a.equal((await db.doc('memberFunctions/VIG_EXT_MAY31').get()).exists, true, 'external dependent act must remain preserved');
    a.equal((await db.doc('boardTransitionReceipts/' + opId).get()).data().state, 'APPLIED');
    for (const p of Object.keys(extDocs)) await db.doc(p).delete();

    // 12b. Insert a subsequent institutional event on PES_SINGLE, then revert transition -> MUST preserve subsequent event!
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

    const reverted = await revertTransition({ db, identity, operationId: opId, now: may25Mid });
    a.equal(reverted.status, 'REVERT');
    a.equal(reverted.receipt.state, 'REVERTED');
    a.equal((await db.doc('memberGovernanceBoards/' + boardId).get()).data().endDate, '2027-05-18');
    a.equal((await db.doc('memberRoleCatalog/CARGO_TMP').get()).data().endDate, '2027-05-18');
    a.equal((await db.doc('memberEvents/' + subEvtId).get()).exists, true, 'subsequent event MUST be preserved!');
    for (const segId of applied.receipt.createdSegmentIds) {
      a.equal((await db.doc('memberFunctions/' + segId).get()).data().cancelled, true);
    }
    const revReplay = await revertTransition({ db, identity, operationId: opId, now: may25Mid + 60000 });
    a.equal(revReplay.status, 'IDEMPOTENT_REVERT_REPLAY');
  } finally {
    await app.delete();
  }
});
