'use strict';
// Opt-in real Chromium + Firebase Emulator E2E test for Onda 2B.2 Section 2.5.
// Drives the REAL built Portal board-procedures.mts UI via loopback Express -> Core src/http.cjs
// (readAct + editGovernance) against Firestore & Auth emulators. ZERO synthetic field injection!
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
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const express = require('express');
const { initializeApp, deleteApp } = require('firebase-admin/app');
const { getAuth } = require('firebase-admin/auth');
const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { handler, ORIGIN } = require('../src/http.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { editGovernance } = require('../src/institutional-governance.cjs');
const { createDomain } = require('../src/domain.cjs');
const { encode } = require('../src/firestore.cjs');
const { DEMO, PROJECT, ROOT } = require('../src/environment.cjs');

const ENABLED = process.env.GEAPA_BOARD_BROWSER_EMULATOR_TEST === '1' && !!process.env.FIRESTORE_EMULATOR_HOST;

function resolvePlaywrightCore() {
  const candidates = [
    process.env.GEAPA_PLAYWRIGHT_CORE,
    path.resolve(__dirname, '../../../..', 'geapa-portal/node_modules/playwright-core'),
    path.resolve(__dirname, '../../../..', 'geapa-portal-onda-2b2-lote-b/node_modules/playwright-core'),
    'playwright-core'
  ].filter(Boolean);
  for (const c of candidates) {
    try { return require(c); } catch {}
  }
  throw new Error('PLAYWRIGHT_CORE_NOT_FOUND');
}

function resolveBrowserPath() {
  const candidates = [
    process.env.PLAYWRIGHT_EXECUTABLE_PATH,
    'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
    'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
    'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
    'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe',
    '/usr/bin/google-chrome',
    '/usr/bin/chromium',
    '/usr/bin/chromium-browser'
  ].filter(Boolean);
  for (const c of candidates) if (fs.existsSync(c)) return c;
  throw new Error('BROWSER_EXECUTABLE_NOT_FOUND');
}

function cuiabaDate(offsetDays = 0) {
  const ms = Date.now() + offsetDays * 86400000 - 4 * 3600000;
  return new Date(ms).toISOString().slice(0, 10);
}

function hashOf(domain, obj) {
  return JSON.parse(domain.run('(x)=>f4Core_().hash(x.v)', { v: encode(obj) }));
}

test('2B.2 browser+emulator E2E: full UI flows for permanent/temporary appointment, regular enrollment states, 8th-sem rule, and administrative dismissal', { skip: !ENABLED, timeout: 240000 }, async () => {
  const portalDist = process.env.GEAPA_PORTAL_DIST || path.resolve(__dirname, '../../../..', 'geapa-portal-onda-2b2-lote-b/dist/dev');
  a.ok(fs.existsSync(path.join(portalDist, 'assets/act-ui/board-procedures.mjs')), 'Portal dist/dev must be built: ' + portalDist);

  const { chromium } = resolvePlaywrightCore();
  const executablePath = resolveBrowserPath();
  const db = new Firestore({ projectId: DEMO });
  const demoApp = initializeApp({ projectId: DEMO }, 'board-2b2-browser-' + crypto.randomBytes(4).toString('hex'));
  const auth = getAuth(demoApp);
  const now = Date.now();
  const today = cuiabaDate(0);
  const startDate = cuiabaDate(0);
  const endDate = cuiabaDate(30);
  const boardStart = cuiabaDate(-60);
  const boardEnd = cuiabaDate(120);
  const tag = crypto.randomBytes(3).toString('hex').toUpperCase();
  const boardId = 'DIR_B2B2_' + tag;
  const normId = 'NORM_B2B2_' + tag;
  const approvalId = 'APV_B2B2_' + tag;
  const minuteId = 'GOV_' + crypto.randomBytes(16).toString('hex');
  const presUid = 'UID_PRES_' + tag;
  const presPid = 'PES_PRES_' + tag;
  const p8Uid = 'UID_P8_' + tag;
  const dismUid = 'UID_DISM_' + tag;
  const email = `pres-${tag.toLowerCase()}@example.invalid`;
  const password = crypto.randomBytes(18).toString('hex');

  const dHelper = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: [], jobs: [] } });
    return 'null';
  });

  const Ts = Timestamp;
  const normDoc = {
    schemaVersion: 'institutional-norm-version-v1', id: normId, revision: 1, status: 'CURRENT',
    effectiveFrom: '2026-11-26', approvalRef: approvalId, immutableVersionRef: 'IMM_' + tag, sourceSha256: 'a'.repeat(64)
  };
  const approvalDoc = {
    schemaVersion: 'institutional-norm-approval-v1', id: approvalId, revision: 1, active: true,
    normId, immutableVersionRef: 'IMM_' + tag
  };
  const minuteDoc = {
    id: minuteId, revision: 1, kind: 'MINUTE', title: 'Ata convencional sintética',
    documentaryState: 'ARCHIVED', publication: 'CLOSED', formalApproval: null, effectiveFrom: null,
    sourceRecordId: null, references: [], createdAt: now - 86400000,
    minutes: {
      number: 'ATA-SYN-' + tag, state: 'ARCHIVED', contentRevision: 1,
      submitted: { contentHash: 'b'.repeat(64) },
      archive: { contentHash: 'b'.repeat(64) }
    }
  };
  const normHash = hashOf(dHelper, normDoc);
  const approvalHash = hashOf(dHelper, approvalDoc);
  const minuteHash = hashOf(dHelper, minuteDoc);

  const basisBody = {
    schemaVersion: 'member-board-effect-basis-v4',
    boardId,
    types: ['DIRECTOR_APPOINTMENT', 'TEMPORARY_OFFICE', 'ADMINISTRATIVE_DISMISSAL'],
    normativeReferences: [{ path: 'institutionalNormVersions/' + normId, sha256: normHash, approvalHash }],
    termUnits: [{ termId: 'TERM_B2B2_' + tag, semesterUnits: 2 }],
    allowedRoleIds: ['CARGO_COM_' + tag, 'CARGO_EXT_' + tag],
    advisorRoleByScope: { COMUNICACAO: 'CARGO_ADV_COM_' + tag, EXTENSAO: 'CARGO_ADV_EXT_' + tag, TEMPORARY_SCOPE: 'EVENTOS' },
    electronicProcedureEnabled: true,
    exceptionProcedureHashes: [],
    communicationProcedureHashes: [],
    sourceHash: 'c'.repeat(64),
    procedureRequirements: {
      TEMPORARY_OFFICE: {
        category: 'MINUTES_REQUIRED',
        conventionalMinuteId: minuteId,
        conventionalMinuteHash: minuteHash,
        authorizedTypes: ['TEMPORARY_OFFICE'],
        authorizesAsynchronous: true
      }
    },
    defenseProcess: { allowProceedWithoutStatement: true, minimumDays: 7, verifiedNoticeOperationIds: [] },
    individualException: { mode: 'EXPRESS_SEALED_DELIBERATION' },
    normativeRegime: 'REGIMENTO_2026_11_26',
    decoupledFromTerms: true,
    agronomyCourseIds: ['AGRONOMIA'],
    freeDesignationRoleKeys: ['DIRETOR_COMUNICACAO', 'DIRETOR_ADMINISTRATIVO', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETOR_FINANCEIRO', 'TESOUREIRO'],
    transitionalPolicy: { pauseOnSuspension: true, countTransitionalDaysInLimit: false }
  };
  const basisHash = JSON.parse(dHelper.run('(x)=>f4Core_().hash(x.b)', { b: basisBody }));
  const enrollContent = (holderId, courseId = 'AGRONOMIA') => {
    const body = { schemaVersion: 'regular-enrollment-content-v1', holderId, courseId, referencePeriod: '2026/2', verifiedBy: 'SYNTHETIC_RH' };
    const contentHash = JSON.parse(dHelper.run('(x)=>f4Core_().hash(x.b)', { b: body }));
    return { body, contentHash };
  };

  const seedPerson = (pid, name, uid, fns = [], extraPriv = {}, links = null) => {
    const lk = links || [{ schemaVersion: 'm1-memberLinks-v1', id: 'L_' + pid, revision: 1, origin: 'FIX', idPessoa: pid, type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null, exitDate: null }];
    return {
      ['memberIdentities/' + pid]: { schemaVersion: 'm1-memberIdentities-v1', id: pid, revision: 1, origin: 'FIX', idPessoa: pid, displayName: name, technicalAccount: false, active: true },
      ['memberPrivateProfiles/' + pid]: { schemaVersion: 'm1-memberPrivateProfiles-v2', id: pid, revision: 1, origin: 'FIX', idPessoa: pid, contactEmail: pid.toLowerCase() + '@example.invalid', academicReference: 'SYN', courseId: 'AGRONOMIA', entrySemester: '2023/1', ...extraPriv },
      ['memberAuthzSubjects/' + pid]: { schemaVersion: 'member-authz-subject-v13', idPessoa: pid, revision: 1, authzEpoch: 1, active: true, approvalRef: 'SYN', updatedAt: Ts.fromMillis(now) },
      ['memberCurrentStates/' + pid]: { schemaVersion: 'member-state-v1', idPessoa: pid, state: 'MEMBRO_EFETIVO', blocked: false, stale: false, sourceRevision: 1, accessEpoch: 1, policyVersion: 1, asOf: Ts.fromMillis(now), startsAt: Ts.fromMillis(now - 86400000), validUntil: Ts.fromMillis(now + 365 * 86400000), egressEndsAtExclusive: null, technicalAccount: false },
      ...(uid ? {
        ['memberAuthBindings/' + uid]: { schemaVersion: 'binding-v1', id: uid, revision: 1, origin: 'FIX', uid, idPessoa: pid, active: true, bindingVersion: 1, policyVersion: 1, sourceRevision: 1, createdAt: now - 86400000, updatedAt: now - 86400000, domainVersion: 'm11' },
        ['portalUsers/' + uid]: { schemaVersion: 'portal-binding-v11', uid, idPessoa: pid, active: true, bindingVersion: 1, sourceRevision: 1, policyVersion: 1, technicalAccount: false }
      } : {}),
      ...Object.fromEntries(lk.map((l) => ['memberLinks/' + l.id, l])),
      ...Object.fromEntries(fns.map((f) => ['memberFunctions/' + f.id, f])),
      ['memberAggregateHeads/' + pid]: {
        schemaVersion: 'm11-head-v1', id: pid, kind: 'PERSON', revision: 1,
        paths: ['memberIdentities/' + pid, 'memberPrivateProfiles/' + pid, ...lk.map((l) => 'memberLinks/' + l.id), ...fns.map((f) => 'memberFunctions/' + f.id)].sort()
      }
    };
  };

  const p8Ok = 'PES_8SEM_' + tag;
  const pMiss = 'PES_MISS_' + tag;
  const pExp = 'PES_EXP_' + tag;
  const pOther = 'PES_OTHER_' + tag;
  const pExpireLater = 'PES_EXLAT_' + tag;
  const pTmpNo = 'PES_TMPN_' + tag;
  const pTmpYes = 'PES_TMPY_' + tag;
  const pPermDism = 'PES_DISM_' + tag;
  const ec8Sem = enrollContent(p8Ok);
  const ecExp = enrollContent(pExp);
  const ecOther = enrollContent('OTHER_PERSON_X');
  const ecExLat = enrollContent(pExpireLater);
  const ecTmpN = enrollContent(pTmpNo);
  const ecTmpY = enrollContent(pTmpYes);

  const docs = {
    ['institutionalNormVersions/' + normId]: normDoc,
    ['institutionalNormApprovals/' + approvalId]: approvalDoc,
    'memberAuthorityControl/MEMBERS': {
      schemaVersion: 'member-authority-control-v13', id: 'MEMBERS', revision: 1, mode: 'CANONICAL',
      epoch: 1, policyEpoch: 1, readAuthzEpoch: 1, activeWriterVersion: 'M13', approvalRef: 'SYN', updatedAt: Ts.fromMillis(now),
      nullableFunctionApprovals: {},
      selfReadPolicy: {
        policyId: 'POL_SELF_' + tag, policyRevision: 1, capability: 'MEMBERS_SELF_READ',
        eligibleStates: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'],
        fieldMasks: { MEMBERS_SELF_READ: ['idPessoa', 'state', 'displayLabel', 'profileDetails', 'contactEmail'] },
        issuedAt: Ts.fromMillis(now - 365 * 86400000), expiresAt: Ts.fromMillis(now + 365 * 86400000)
      }
    },
    ['memberGovernanceBoards/' + boardId]: { schemaVersion: 'm1-memberGovernanceBoards-v1', id: boardId, revision: 1, origin: 'FIX', name: 'Gestão E2E 2B.2', startDate: boardStart, endDate: boardEnd },
    ['memberBoardHeads/' + boardId]: { schemaVersion: 'm11-head-v1', id: boardId, kind: 'BOARD', revision: 1, paths: ['memberGovernanceBoards/' + boardId] },
    ['memberRoleCatalog/CARGO_PRES_' + tag]: { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_PRES_' + tag, revision: 1, origin: 'FIX', roleKey: 'PRESIDENTE', group: 'DIRETORIA', active: true },
    ['memberRoleCatalog/CARGO_COM_' + tag]: { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_COM_' + tag, revision: 1, origin: 'FIX', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', active: true },
    ['memberRoleCatalog/CARGO_EXT_' + tag]: { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_EXT_' + tag, revision: 1, origin: 'FIX', roleKey: 'DIRETOR_EXTENSAO', group: 'DIRETORIA', active: true },
    ['memberRoleCatalog/CARGO_ADM_' + tag]: { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_ADM_' + tag, revision: 1, origin: 'FIX', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true },
    ['memberEvidenceContents/' + basisHash]: basisBody,
    ['memberEvidenceAttestations/EV_BASIS_' + tag]: {
      schemaVersion: 'member-evidence-attestation-v13', id: 'EV_BASIS_' + tag, revision: 1, active: true,
      kind: 'BOARD_DECISION', holderId: boardId, linkId: null, targetResourceIds: ['memberGovernanceBoards/' + boardId],
      effect: 'BOARD_PROCEDURE_BASIS', effectiveDate: '2026-11-26', issuerRef: presUid, approvalRef: approvalId,
      contentHash: basisHash, verifiedAt: Ts.fromMillis(now - 86400000), expiresAt: Ts.fromMillis(now + 400 * 86400000)
    },
    // Valid 8th-semester enrollment attestation (coherent synthetic content)
    ['memberEvidenceContents/' + ec8Sem.contentHash]: ec8Sem.body,
    ['memberEvidenceAttestations/EV_ENR_8SEM_' + tag]: {
      schemaVersion: 'member-evidence-attestation-v13', id: 'EV_ENR_8SEM_' + tag, revision: 1, active: true,
      kind: 'CADASTRAL_EVIDENCE', holderId: p8Ok, linkId: null, targetResourceIds: ['memberIdentities/' + p8Ok],
      effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: today, issuerRef: presUid, approvalRef: 'ENR',
      contentHash: ec8Sem.contentHash, verifiedAt: Ts.fromMillis(now - 3600000), expiresAt: Ts.fromMillis(now + 86400000 * 30)
    },
    // Expired enrollment attestation (coherent synthetic content)
    ['memberEvidenceContents/' + ecExp.contentHash]: ecExp.body,
    ['memberEvidenceAttestations/EV_ENR_EXP_' + tag]: {
      schemaVersion: 'member-evidence-attestation-v13', id: 'EV_ENR_EXP_' + tag, revision: 1, active: true,
      kind: 'CADASTRAL_EVIDENCE', holderId: pExp, linkId: null, targetResourceIds: ['memberIdentities/' + pExp],
      effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: cuiabaDate(-60), issuerRef: presUid, approvalRef: 'ENR',
      contentHash: ecExp.contentHash, verifiedAt: Ts.fromMillis(now - 86400000 * 60), expiresAt: Ts.fromMillis(now - 60000)
    },
    // Wrong-holder attestation (belongs to OTHER_PERSON_X, NOT pOther!)
    ['memberEvidenceContents/' + ecOther.contentHash]: ecOther.body,
    ['memberEvidenceAttestations/EV_ENR_WRONG_' + tag]: {
      schemaVersion: 'member-evidence-attestation-v13', id: 'EV_ENR_WRONG_' + tag, revision: 1, active: true,
      kind: 'CADASTRAL_EVIDENCE', holderId: 'OTHER_PERSON_X', linkId: null, targetResourceIds: ['memberIdentities/OTHER_PERSON_X'],
      effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: today, issuerRef: presUid, approvalRef: 'ENR',
      contentHash: ecOther.contentHash, verifiedAt: Ts.fromMillis(now - 3600000), expiresAt: Ts.fromMillis(now + 86400000 * 30)
    },
    // Valid initially, will expire between BP_CREATE and BP_ENACT
    ['memberEvidenceContents/' + ecExLat.contentHash]: ecExLat.body,
    ['memberEvidenceAttestations/EV_ENR_EXLAT_' + tag]: {
      schemaVersion: 'member-evidence-attestation-v13', id: 'EV_ENR_EXLAT_' + tag, revision: 1, active: true,
      kind: 'CADASTRAL_EVIDENCE', holderId: pExpireLater, linkId: null, targetResourceIds: ['memberIdentities/' + pExpireLater],
      effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: today, issuerRef: presUid, approvalRef: 'ENR',
      contentHash: ecExLat.contentHash, verifiedAt: Ts.fromMillis(now - 3600000), expiresAt: Ts.fromMillis(now + 86400000 * 30)
    },
    // Temporary office candidates enrollment attestations
    ['memberEvidenceContents/' + ecTmpN.contentHash]: ecTmpN.body,
    ['memberEvidenceAttestations/EV_ENR_TMPN_' + tag]: {
      schemaVersion: 'member-evidence-attestation-v13', id: 'EV_ENR_TMPN_' + tag, revision: 1, active: true,
      kind: 'CADASTRAL_EVIDENCE', holderId: pTmpNo, linkId: null, targetResourceIds: ['memberIdentities/' + pTmpNo],
      effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: today, issuerRef: presUid, approvalRef: 'ENR',
      contentHash: ecTmpN.contentHash, verifiedAt: Ts.fromMillis(now - 3600000), expiresAt: Ts.fromMillis(now + 86400000 * 30)
    },
    ['memberEvidenceContents/' + ecTmpY.contentHash]: ecTmpY.body,
    ['memberEvidenceAttestations/EV_ENR_TMPY_' + tag]: {
      schemaVersion: 'member-evidence-attestation-v13', id: 'EV_ENR_TMPY_' + tag, revision: 1, active: true,
      kind: 'CADASTRAL_EVIDENCE', holderId: pTmpYes, linkId: null, targetResourceIds: ['memberIdentities/' + pTmpYes],
      effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: today, issuerRef: presUid, approvalRef: 'ENR',
      contentHash: ecTmpY.contentHash, verifiedAt: Ts.fromMillis(now - 3600000), expiresAt: Ts.fromMillis(now + 86400000 * 30)
    },
    'memberAuthzPolicies/POL_DIR_READ': {
      schemaVersion: 'member-authz-policy-v13', id: 'POL_DIR_READ', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'SYN', issuedAt: Ts.fromMillis(now - 86400000), expiresAt: Ts.fromMillis(now + 86400000 * 30),
      proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
      capabilities: ['INSTITUTIONAL_DIRECTORY_READ'],
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [presPid], allowedResources: ['institutionalDirectory/identity', 'institutionalDirectory/governance'], commandScopes: [] },
      fieldMasks: { INSTITUTIONAL_DIRECTORY_READ: ['summary', 'fields', 'provenance', 'issues', 'canonical'] }
    },
    'memberAuthzPolicies/POL_BP_PROPOSE': {
      schemaVersion: 'member-authz-policy-v13', id: 'POL_BP_PROPOSE', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'SYN', issuedAt: Ts.fromMillis(now - 86400000), expiresAt: Ts.fromMillis(now + 86400000 * 30),
      proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
      capabilities: ['INSTITUTIONAL_BOARD_PROPOSE', 'INSTITUTIONAL_BOARD_MANIFEST', 'INSTITUTIONAL_BOARD_ENACT'],
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [presPid], allowedResources: ['institutionalGovernanceDrafts/current'], commandScopes: [] },
      fieldMasks: {
        INSTITUTIONAL_BOARD_PROPOSE: ['procedures'],
        INSTITUTIONAL_BOARD_MANIFEST: ['procedures'],
        INSTITUTIONAL_BOARD_ENACT: ['procedures']
      }
    },
    'memberAuthzPolicies/POL_BP_COM': {
      schemaVersion: 'member-authz-policy-v13', id: 'POL_BP_COM', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'SYN', issuedAt: Ts.fromMillis(now - 86400000), expiresAt: Ts.fromMillis(now + 86400000 * 30),
      proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', actorScope: 'COMUNICACAO' },
      capabilities: ['INSTITUTIONAL_BOARD_MANIFEST'],
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [p8Ok], allowedResources: ['institutionalGovernanceDrafts/current'], commandScopes: [] },
      fieldMasks: { INSTITUTIONAL_BOARD_MANIFEST: ['procedures'] }
    },
    'memberAuthzPolicies/POL_BP_ADM': {
      schemaVersion: 'member-authz-policy-v13', id: 'POL_BP_ADM', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'SYN', issuedAt: Ts.fromMillis(now - 86400000), expiresAt: Ts.fromMillis(now + 86400000 * 30),
      proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
      capabilities: ['INSTITUTIONAL_BOARD_MANIFEST'],
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [pPermDism], allowedResources: ['institutionalGovernanceDrafts/current'], commandScopes: [] },
      fieldMasks: { INSTITUTIONAL_BOARD_MANIFEST: ['procedures'] }
    },
    'institutionalDirectoryControl/current': {
      schemaVersion: 'institutional-directory-control-v1', id: 'current', revision: 1, enabled: true, policyIds: ['POL_DIR_READ']
    },
    'institutionalDirectory/governance': {
      schemaVersion: 'institutional-directory-v1', id: 'governance', revision: 1, section: 'governance', nature: 'DOCUMENTARY_ONLY', records: [], sourceHash: 'a'.repeat(64)
    },
    'institutionalGovernanceDrafts/current': {
      schemaVersion: 'institutional-governance-drafts-v1', revision: 1, records: [minuteDoc]
    },
    'institutionalGovernanceHistory/current': {
      schemaVersion: 'institutional-governance-history-v1', revision: 0, events: []
    },
    'institutionalGovernanceControl/current': {
      schemaVersion: 'institutional-governance-control-v1', id: 'current', revision: 1, enabled: true,
      projectId: PROJECT, executor: 'CF_GEN2_DEV_EDIT_V1', resource: 'institutionalGovernanceDrafts/current',
      commandType: 'institutional.governance.draft.save', epoch: 1, actorUids: [presUid, p8Uid, dismUid], policyIds: ['POL_BP_PROPOSE', 'POL_BP_COM', 'POL_BP_ADM'],
      publicationEnabled: false, formalApprovalEnabled: false, browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['emu-app'] },
      availabilityMode: 'TIMEBOXED', startsAt: now - 3600000, expiresAt: now + 86400000,
      rateLimit: { windowMs: 3600000, maxAdmissions: 20 },
      boardProcedures: {
        enabled: true,
        actions: ['BP_CREATE', 'BP_OPEN', 'BP_VOTE', 'BP_CLOSE', 'BP_ENACT', 'BP_CANCEL'],
        boardIds: [boardId],
        targetPersonIds: [p8Ok, pMiss, pExp, pOther, pExpireLater, pTmpNo, pTmpYes, pPermDism],
        types: ['DIRECTOR_APPOINTMENT', 'TEMPORARY_OFFICE', 'ADMINISTRATIVE_DISMISSAL'],
        roleIds: ['CARGO_COM_' + tag, 'CARGO_EXT_' + tag],
        votingDaysByType: { TEMPORARY_OFFICE: [7] },
        earlyCloseTypes: ['TEMPORARY_OFFICE'],
        effectEvidenceByType: {
          DIRECTOR_APPOINTMENT: 'EV_BASIS_' + tag,
          TEMPORARY_OFFICE: 'EV_BASIS_' + tag,
          ADMINISTRATIVE_DISMISSAL: 'EV_BASIS_' + tag
        }
      }
    },
    'portalReaderControl/current': {
      schemaVersion: 'portal-reader-control-v1', id: 'current', enabled: true, generation: 1, operationalWrites: false
    },
    'projectionRecoveryControl/current': {
      schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: ROOT,
      enabled: true, revision: 1, startsAt: now - 3600000, expiresAt: now + 3600000,
      readModelCommands: [], policyIds: ['POL_DIR_READ'],
      browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['emu-app'] },
      specializedReaders: { enabled: true, actorUids: [presUid], routes: ['/admin/gestao-institucional', '/admin/pessoas'] }
    },
    ...seedPerson(presPid, 'Presidente Sintético', presUid, [
      { schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_PRES_' + tag, revision: 1, origin: 'FIX', occupationId: 'VIG_PRES_' + tag, cancelled: false, idPessoa: presPid, idVinculo: 'L_' + presPid, idCargo: 'CARGO_PRES_' + tag, scopeKey: 'PRESIDENCIA', idDiretoria: boardId, idTermo: null, startDate: boardStart, endDatePlanned: boardEnd, endDateReal: null }
    ]),
    ...seedPerson(p8Ok, 'Cand 8º Sem Válida', p8Uid, [], { entrySemester: '2023/1' }),
    ...seedPerson(pMiss, 'Cand Sem Comprovante', null, [], { entrySemester: '2025/1' }),
    ...seedPerson(pExp, 'Cand Comprovante Expirado', null, [], { entrySemester: '2025/1' }),
    ...seedPerson(pOther, 'Cand Outro Titular', null, [], { entrySemester: '2025/1' }),
    ...seedPerson(pExpireLater, 'Cand Expira Antes Efetivar', null, [], { entrySemester: '2025/1' }),
    ...seedPerson(pTmpNo, 'Cand Temp Sem Dispensa', null, [], { entrySemester: '2025/1' }),
    ...seedPerson(pTmpYes, 'Cand Temp Com Dispensa', null, [], { entrySemester: '2025/1' }),
    ...seedPerson(pPermDism, 'Diretor Livre Designação', dismUid, [
      { schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_DISM_' + tag, revision: 1, origin: 'FIX', occupationId: 'VIG_DISM_' + tag, cancelled: false, idPessoa: pPermDism, idVinculo: 'L_' + pPermDism, idCargo: 'CARGO_ADM_' + tag, scopeKey: 'ADMINISTRACAO', idDiretoria: boardId, idTermo: null, startDate: boardStart, endDatePlanned: boardEnd, endDateReal: null }
    ])
  };

  for (const [p, d] of Object.entries(docs)) await db.doc(p).set(d);
  await auth.createUser({ uid: presUid, email, password, emailVerified: true });
  await auth.createUser({ uid: p8Uid, email: `p8-${tag.toLowerCase()}@example.invalid`, password, emailVerified: true });
  await auth.createUser({ uid: dismUid, email: `dism-${tag.toLowerCase()}@example.invalid`, password, emailVerified: true });
  const signInEmu = async (em) => {
    const r = await fetch(`http://${process.env.FIREBASE_AUTH_EMULATOR_HOST}/identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=fake`, {
      method: 'POST', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ email: em, password, returnSecureToken: true })
    });
    const j = await r.json();
    a.ok(j.idToken, 'emulator sign-in failed for ' + em);
    return j.idToken;
  };
  const appCheck = { async verifyToken(t) { a.equal(t, 'emu-app-check'); return { appId: 'emu-app' }; } };
  const castOtherDirectorVotes = async (targetPersonId, otherTokens) => {
    for (const tok of otherTokens) {
      const gov = (await db.doc('institutionalGovernanceDrafts/current').get()).data();
      const rec = gov.records.find((r) => r.procedure?.type === 'TEMPORARY_OFFICE' && r.procedure?.target?.personId === targetPersonId);
      const pv = await editGovernance({
        db, auth, appCheck, token: tok, appCheckToken: 'emu-app-check', origin: ORIGIN,
        body: { action: 'institutionalGovernancePreview', request: { operationId: crypto.randomBytes(16).toString('hex'), input: { action: 'BP_VOTE', id: rec.id, expectedRevision: gov.revision, expectedRecordRevision: rec.revision, reason: 'Voto unânime de diretor vigente no E2E.', choice: 'YES', contentHash: rec.procedure.contentHash } } }
      });
      await editGovernance({
        db, auth, appCheck, token: tok, appCheckToken: 'emu-app-check', origin: ORIGIN,
        body: { action: 'institutionalGovernanceExecute', request: pv.result.request }
      });
    }
  };

  // Also verify electoral rule: 8th-semester person MUST remain blocked for PRESIDENTE ticket!
  const eligDomain = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: [], jobs: [] } });
    return 'null';
  });
  const eligSnap = JSON.parse(eligDomain.run(
    '(x)=>{const get=p=>nodeTx.get(p).data();return f4BoardEligibility_().evaluateElectoralEligibility(get,{personId:x.pid,roleKey:"PRESIDENTE",boardId:x.bid,cutoffDate:x.today,now:x.now,basis:{agronomyCourseIds:["AGRONOMIA"],electoralCalculatedSemesterAccepted:true},academicSemester:8,regularEnrollmentVerified:true});}',
    { pid: p8Ok, bid: boardId, today, now }
  ));
  a.equal(eligSnap.eligible, false);
  a.ok(eligSnap.reasons.some((r) => r.code === 'ACADEMIC_SEMESTER_OUT_OF_RANGE'), JSON.stringify(eligSnap));

  const app = express();
  app.disable('x-powered-by');
  app.use(express.json({ limit: '256kb' }));
  app.use('/assets/act-ui', express.static(path.join(portalDist, 'assets/act-ui'), { index: false }));
  const cssLinks = [...fs.readFileSync(path.join(portalDist, 'index.html'), 'utf8').matchAll(/<link\b[^>]*rel="stylesheet"[^>]*href="([^"]+\.css)"[^>]*>/gi)].map((m) => '/' + m[1].replace(/^\//, ''));
  for (const css of cssLinks) app.get(css, (_req, res) => res.sendFile(path.join(portalDist, css)));

  const commands = handler({
    runtime: async () => ({ db, auth, appCheck }),
    log: (line) => console.error('HTTP_LOG:', line),
    actions: ['actRead', 'institutionalGovernancePreview', 'institutionalGovernanceExecute', 'institutionalGovernanceStatus'],
    execute: (opts) => opts.body.action === 'actRead' ? readAct(opts) : editGovernance(opts)
  });
  app.post('/command', (req, res) => { req.headers.origin = ORIGIN; return commands(req, res); });

  let idToken = '';
  const p8Token = await signInEmu(`p8-${tag.toLowerCase()}@example.invalid`);
  const dismToken = await signInEmu(`dism-${tag.toLowerCase()}@example.invalid`);
  const signInRes = await fetch(`http://${process.env.FIREBASE_AUTH_EMULATOR_HOST}/identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=fake`, {
    method: 'POST', headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ email, password, returnSecureToken: true })
  });
  const signInJson = await signInRes.json();
  a.ok(signInJson.idToken, 'emulator auth sign-in must return idToken');
  idToken = signInJson.idToken;

  app.get('/app', (_req, res) => {
    res.type('html').send(`<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">${cssLinks.map((c) => `<link rel="stylesheet" href="${c}">`).join('')}</head><body><main id="root"></main><script type="module">
      import { mountProcedures } from '/assets/act-ui/board-procedures.mjs';
      const callCmd = async (action, request) => {
        const r = await fetch('/command', {
          method: 'POST',
          headers: { 'content-type': 'application/json', 'authorization': 'Bearer ${idToken}', 'x-firebase-appcheck': 'emu-app-check' },
          body: JSON.stringify({ action, request })
        });
        const j = await r.json();
        return { ok: r.ok, status: r.status, message: j.message || j.error?.code || j.code, data: (j.result && typeof j.result === 'object' && j.result.result) ? j.result.result : (j.result || j.data || j) };
      };
      const randomOp = () => Array.from(crypto.getRandomValues(new Uint8Array(16)), b => b.toString(16).padStart(2, '0')).join('');
      window.PortalGeapaApi = {
        apiGet: async (route, params) => callCmd('actRead', { route, params }),
        apiPost: async (_route, body) => {
          const parsed = JSON.parse(body.payload);
          if (parsed.phase === 'preview') return callCmd('institutionalGovernancePreview', { operationId: randomOp(), input: parsed.payload });
          if (parsed.phase === 'execute') return callCmd('institutionalGovernanceExecute', parsed.payload);
          if (parsed.phase === 'status') return callCmd('institutionalGovernanceStatus', {});
          throw new Error('UNEXPECTED_PHASE_' + parsed.phase);
        }
      };
      let dispose = () => {};
      window.__loadGovernance = async () => {
        dispose();
        const root = document.getElementById('root');
        root.innerHTML = '';
        const res = await window.PortalGeapaApi.apiGet('/admin/gestao-institucional', { section: 'governance', view: 'instruments', instrument: '', query: '', visibility: 'VISIBLE', page: 1 });
        if (!res.ok) throw new Error('LOAD_FAILED: ' + JSON.stringify(res));
        const gov = res.data?.governance || res.data?.data?.governance || (Array.isArray(res.data?.records) ? res.data : (Array.isArray(res.data?.data?.records) ? res.data.data : null));
        if (!gov) throw new Error('GOV_SHAPE_UNEXPECTED: ' + JSON.stringify({ keys: Object.keys(res.data || {}), sample: res.data }).slice(0, 600));
        window.__govData = gov;
        dispose = mountProcedures(root, gov, window.__loadGovernance, false);
      };
      window.__ready = window.__loadGovernance();
    </script></body></html>`);
  });

  const server = await new Promise((ok) => { const s = app.listen(0, '127.0.0.1', () => ok(s)); });
  const baseUrl = `http://127.0.0.1:${server.address().port}`;
  let browser;

  try {
    browser = await chromium.launch({ executablePath, headless: true, args: ['--no-sandbox', '--disable-gpu'] });
    const context = await browser.newContext({ viewport: { width: 1440, height: 900 } });
    const page = await context.newPage();
    const pageErrors = [];
    page.on('pageerror', (e) => pageErrors.push(e.message));

    const reloadUi = async () => {
      await page.goto(baseUrl + '/app', { waitUntil: 'networkidle' });
      await page.evaluate(() => window.__ready);
      await page.waitForSelector('[data-board-procedures]');
    };
    const createProposal = async ({ type, personId, fill, expectEnactFail = false }) => {
      await page.click('[data-procedure-new]');
      await page.waitForSelector('[data-procedure-form]');
      await page.selectOption('[data-procedure-form] select[name="type"]', type);
      const fillIfVisible = async (sel, val) => { const loc = page.locator(sel); if (await loc.isVisible().catch(() => false)) await loc.fill(val); };
      const boardLoc = page.locator('[data-procedure-form] select[name="boardId"]');
      if (await boardLoc.isVisible().catch(() => false)) await boardLoc.selectOption(boardId);
      await fillIfVisible('[data-procedure-form] input[name="title"]', 'Proc E2E ' + type + ' ' + (personId || 'VACANT'));
      await fillIfVisible('[data-procedure-form] input[name="object"]', 'Objeto sintético E2E pela interface.');
      await fillIfVisible('[data-procedure-form] textarea[name="basis"]', 'Regimento Interno 26/11/2026.');
      await fillIfVisible('[data-procedure-form] textarea[name="reason"]', 'Teste integrado E2E via navegador real.');
      if (personId) {
        await page.selectOption('[data-procedure-form] select[name="personId"]', personId);
      }
      // Verify NO internal ID input or self-attestation checkbox exists!
      a.equal(await page.locator('[data-procedure-form] input[name="enrollmentEvidenceRef"]').count(), 0);
      await fill();
      const badge = await page.locator('[data-enrollment-badge]').getAttribute('data-enrollment-badge').catch(() => null);
      await page.click('[data-procedure-form] button[type="submit"]');
      await page.waitForSelector('[data-procedure-confirm]', { timeout: 15000 });
      await page.click('[data-procedure-confirm]');
      if (expectEnactFail) {
        await page.waitForSelector('[data-procedure-retry-enact], [data-procedure-feedback] [data-procedure-recover]', { timeout: 15000 });
        await reloadUi();
      } else {
        await page.waitForSelector('[data-procedure-form]', { state: 'detached', timeout: 15000 });
      }
      return badge;
    };
    const openDetailByTitleSub = async (substr) => {
      await reloadUi();
      const card = page.locator('[data-procedure-card]').filter({ hasText: substr }).first();
      await card.locator('[data-procedure-detail], h3').first().click();
      await page.waitForSelector('[role="dialog"]');
      return await page.locator('[role="dialog"]').textContent();
    };
    const runDialogAction = async (action, extra = async () => {}) => {
      await page.locator(`[role="dialog"] [data-procedure-action="${action}"]`).click();
      await page.waitForSelector(`[data-procedure-action-form][data-action="${action}"]`);
      await extra();
      const reasonLoc = page.locator('[data-procedure-action-form] textarea[name="reason"]');
      if (await reasonLoc.isVisible().catch(() => false)) {
        await reasonLoc.fill('Ação E2E autenticada via interface.');
      }
      await page.click('[data-procedure-action-form] button[type="submit"]');
      await page.waitForSelector('[data-procedure-confirm]', { timeout: 15000 });
      await page.click('[data-procedure-confirm]');
      await page.waitForSelector('[data-procedure-action-form]', { state: 'detached', timeout: 15000 });
    };
    const voteYesOnTemp = async () => {
      await page.check('[data-procedure-action-form] input[name="choice"][value="YES"]');
    };

    await reloadUi();

    // SCENARIO 1: Permanent director, 8th semester, VALID regular enrollment -> chained BP_CREATE + BP_ENACT in 1 confirmation!
    const badge8 = await createProposal({
      type: 'DIRECTOR_APPOINTMENT',
      personId: p8Ok,
      fill: async () => {
        await page.selectOption('[data-procedure-form] select[name="roleId"]', 'CARGO_COM_' + tag);
        await page.fill('[data-procedure-form] input[name="startDate"]', startDate);
        await page.fill('[data-procedure-form] input[name="endDate"]', endDate);
      }
    });
    a.equal(badge8, 'VALID');
    const detail1After = await openDetailByTitleSub('Cand 8º Sem Válida');
    a.ok(detail1After.includes('Efetivada no cadastro canônico'));

    const govSnap1 = (await db.doc('institutionalGovernanceDrafts/current').get()).data();
    const rec1 = govSnap1.records.find((r) => r.procedure?.target?.personId === p8Ok);
    a.equal(rec1.procedure.enactment.state, 'ENACTED');
    a.equal(rec1.procedure.enactment.enrollmentEvidenceRef, 'EV_ENR_8SEM_' + tag);
    const fn1 = (await db.doc('memberFunctions/' + rec1.procedure.enactment.functionId).get()).data();
    a.equal(fn1.schemaVersion, 'm1-memberFunctions-v4');
    a.equal(fn1.idTermo, null);

    // SCENARIO 5, 6, 7: MISSING, EXPIRED, WRONG_HOLDER -> chained enact fails closed, UI shows exact status, NO BP_ENACT button!
    for (const [pid, label, expectedBadge, expectedText] of [
      [pMiss, 'Cand Sem Comprovante', 'MISSING', 'Comprovação ausente'],
      [pExp, 'Cand Comprovante Expirado', 'EXPIRED', 'Comprovação expirada'],
      [pOther, 'Cand Outro Titular', 'MISSING', 'Comprovação ausente']
    ]) {
      const b = await createProposal({
        type: 'DIRECTOR_APPOINTMENT',
        personId: pid,
        expectEnactFail: true,
        fill: async () => {
          await page.selectOption('[data-procedure-form] select[name="roleId"]', 'CARGO_EXT_' + tag);
          await page.fill('[data-procedure-form] input[name="startDate"]', startDate);
          await page.fill('[data-procedure-form] input[name="endDate"]', endDate);
        }
      });
      a.equal(b, expectedBadge, pid);
      const det = await openDetailByTitleSub(label);
      a.ok(det.includes(expectedText), pid);
      a.ok(det.includes('matrícula regular no curso de Agronomia'), pid);
      a.equal(await page.locator('[role="dialog"] [data-procedure-action="BP_ENACT"]').count(), 0, pid + ' must NOT expose BP_ENACT');
    }

    // SCENARIO 8: VALID at BP_CREATE, EXPIRED before BP_ENACT -> reload blocks with AGRONOMY_COURSE_REQUIRED!
    // Expire directly after creating record via API to deterministically test the race window.
    const govPre8 = (await db.doc('institutionalGovernanceDrafts/current').get()).data();
    const create8Prev = await editGovernance({
      db, auth, appCheck, token: idToken, appCheckToken: 'emu-app-check', origin: ORIGIN,
      body: { action: 'institutionalGovernancePreview', request: { operationId: crypto.randomBytes(16).toString('hex'), input: { action: 'BP_CREATE', id: '', expectedRevision: govPre8.revision, expectedRecordRevision: 0, reason: '', proposal: { type: 'DIRECTOR_APPOINTMENT', boardId, documents: [], target: { personId: pExpireLater, linkId: 'L_' + pExpireLater, roleId: 'CARGO_EXT_' + tag, startDate, endDate } } } } }
    });
    await editGovernance({ db, auth, appCheck, token: idToken, appCheckToken: 'emu-app-check', origin: ORIGIN, body: { action: 'institutionalGovernanceExecute', request: create8Prev.result.request } });
    await db.doc('memberEvidenceAttestations/EV_ENR_EXLAT_' + tag).update({ expiresAt: Ts.fromMillis(Date.now() - 5000) });
    const detExLat = await openDetailByTitleSub('Cand Expira Antes Efetivar');
    a.ok(detExLat.includes('Comprovação expirada'));
    a.ok(detExLat.includes('matrícula regular no curso de Agronomia'));
    a.equal(await page.locator('[role="dialog"] [data-procedure-action="BP_ENACT"]').count(), 0);
    const exLatRec = (await db.doc('institutionalGovernanceDrafts/current').get()).data().records.find((r) => r.procedure?.target?.personId === pExpireLater);
    const govRevBefore = (await db.doc('institutionalGovernanceDrafts/current').get()).data().revision;
    const directRes = await page.evaluate(async ({ id, rev, recRev }) => {
      return await window.PortalGeapaApi.apiPost('/admin/gestao-institucional/governanca/editar', {
        payload: JSON.stringify({ phase: 'preview', payload: { action: 'BP_ENACT', id, expectedRevision: rev, expectedRecordRevision: recRev, reason: 'Tentativa direta após expiração da matrícula.' } })
      });
    }, { id: exLatRec.id, rev: govRevBefore, recRev: exLatRec.revision });
    a.equal(directRes.ok, false);
    a.equal(directRes.message, 'AGRONOMY_COURSE_REQUIRED');
    a.equal((await db.doc('institutionalGovernanceDrafts/current').get()).data().revision, govRevBefore);

    // Helper for voting on autonomous vacant TEMPORARY_OFFICE
    const castTempVotes = async (roleName, otherTokens) => {
      for (const tok of otherTokens) {
        const gov = (await db.doc('institutionalGovernanceDrafts/current').get()).data();
        const rec = gov.records.find((r) => r.procedure?.type === 'TEMPORARY_OFFICE' && r.procedure?.target?.roleName === roleName);
        const pv = await editGovernance({
          db, auth, appCheck, token: tok, appCheckToken: 'emu-app-check', origin: ORIGIN,
          body: { action: 'institutionalGovernancePreview', request: { operationId: crypto.randomBytes(16).toString('hex'), input: { action: 'BP_VOTE', id: rec.id, expectedRevision: gov.revision, expectedRecordRevision: rec.revision, reason: '', choice: 'YES', contentHash: rec.procedure.contentHash } } }
        });
        await editGovernance({
          db, auth, appCheck, token: tok, appCheckToken: 'emu-app-check', origin: ORIGIN,
          body: { action: 'institutionalGovernanceExecute', request: pv.result.request }
        });
      }
    };

    // SCENARIO 2: Autonomous vacant TEMPORARY_OFFICE WITHOUT freeDismissalAllowed -> vote -> enact -> appoint pTmpNo -> ADMINISTRATIVE_DISMISSAL blocked!
    await createProposal({
      type: 'TEMPORARY_OFFICE',
      fill: async () => {
        await page.fill('[data-procedure-form] input[name="roleName"]', 'Temp Sem Dispensa');
        await page.fill('[data-procedure-form] input[name="purpose"]', 'Projeto temporário sintético protegido.');
        await page.fill('[data-procedure-form] input[name="duties"]', 'Executar atividades temporárias sintéticas.');
        await page.fill('[data-procedure-form] input[name="startDate"]', startDate);
        await page.fill('[data-procedure-form] input[name="endDate"]', endDate);
        a.equal(await page.locator('[data-procedure-form] input[name="freeDismissalAllowed"]').isChecked(), false);
      }
    });
    await openDetailByTitleSub('Temp Sem Dispensa');
    await runDialogAction('BP_OPEN');
    await openDetailByTitleSub('Temp Sem Dispensa');
    await runDialogAction('BP_VOTE', voteYesOnTemp);
    await castTempVotes('Temp Sem Dispensa', [p8Token, dismToken]);
    await openDetailByTitleSub('Temp Sem Dispensa');
    await runDialogAction('BP_CLOSE');
    await openDetailByTitleSub('Temp Sem Dispensa');
    await runDialogAction('BP_ENACT');
    const tmpNoRec = (await db.doc('institutionalGovernanceDrafts/current').get()).data().records.find((r) => r.procedure?.target?.roleName === 'Temp Sem Dispensa');
    const tmpNoRoleId = tmpNoRec.procedure.enactment.roleId;
    a.equal(tmpNoRec.procedure.enactment.vacantRoleOnly, true);
    a.equal((await db.doc('memberRoleCatalog/' + tmpNoRoleId).get()).data().freeDismissalAllowed, false);

    // Appoint pTmpNo into the vacant temporary role
    await createProposal({
      type: 'DIRECTOR_APPOINTMENT',
      personId: pTmpNo,
      fill: async () => {
        await page.selectOption('[data-procedure-form] select[name="roleId"]', tmpNoRoleId);
        await page.fill('[data-procedure-form] input[name="startDate"]', startDate);
        await page.fill('[data-procedure-form] input[name="endDate"]', endDate);
      }
    });
    const tmpNoAppt = (await db.doc('institutionalGovernanceDrafts/current').get()).data().records.find((r) => r.procedure?.type === 'DIRECTOR_APPOINTMENT' && r.procedure?.target?.personId === pTmpNo);
    const tmpNoFnId = tmpNoAppt.procedure.enactment.functionId;

    // Attempt ADMINISTRATIVE_DISMISSAL via Portal -> blocked with ADMINISTRATIVE_DISMISSAL_NOT_ALLOWED!
    await createProposal({
      type: 'ADMINISTRATIVE_DISMISSAL',
      personId: pTmpNo,
      expectEnactFail: true,
      fill: async () => {
        await page.selectOption('[data-procedure-form] select[name="functionId"]', tmpNoFnId);
        await page.fill('[data-procedure-form] input[name="endDate"]', endDate);
        await page.fill('[data-procedure-form] input[name="reason"]', 'Tentativa de dispensa em cargo sem autorização.');
      }
    });
    const detDismNo = await openDetailByTitleSub('Dispensa administrativa');
    a.ok(detDismNo.includes('apenas a cargos de livre designação'));
    a.equal(await page.locator('[role="dialog"] [data-procedure-action="BP_ENACT"]').count(), 0);

    // Clean up Scenario 2 temporary office before Scenario 3
    const tmpNoHead = (await db.doc('memberAggregateHeads/' + pTmpNo).get()).data();
    await db.doc('memberAggregateHeads/' + pTmpNo).update({
      revision: tmpNoHead.revision + 1,
      paths: tmpNoHead.paths.filter((p) => p !== 'memberFunctions/' + tmpNoFnId)
    });
    await db.doc('memberFunctions/' + tmpNoFnId).delete();
    await db.doc('memberRoleCatalog/' + tmpNoRoleId).delete();

    // Reset synthetic hourly rate-limit bucket before Scenario 3 & 4
    const presRateKey = crypto.createHash('sha256').update(JSON.stringify(presUid)).digest('hex').slice(0, 32);
    await db.doc('institutionalGovernanceRate/' + presRateKey).delete();

    // SCENARIO 3: Autonomous vacant TEMPORARY_OFFICE WITH freeDismissalAllowed checked -> vote -> enact -> appoint pTmpYes -> ADMINISTRATIVE_DISMISSAL succeeds!
    await createProposal({
      type: 'TEMPORARY_OFFICE',
      fill: async () => {
        await page.fill('[data-procedure-form] input[name="roleName"]', 'Temp Livre Dispensa');
        await page.fill('[data-procedure-form] input[name="purpose"]', 'Projeto temporário de livre designação.');
        await page.fill('[data-procedure-form] input[name="duties"]', 'Executar atividades temporárias sintéticas.');
        await page.fill('[data-procedure-form] input[name="startDate"]', startDate);
        await page.fill('[data-procedure-form] input[name="endDate"]', endDate);
        await page.check('[data-procedure-form] input[name="freeDismissalAllowed"]');
      }
    });
    await openDetailByTitleSub('Temp Livre Dispensa');
    await runDialogAction('BP_OPEN');
    await openDetailByTitleSub('Temp Livre Dispensa');
    await runDialogAction('BP_VOTE', voteYesOnTemp);
    await castTempVotes('Temp Livre Dispensa', [p8Token, dismToken]);
    await openDetailByTitleSub('Temp Livre Dispensa');
    await runDialogAction('BP_CLOSE');
    await openDetailByTitleSub('Temp Livre Dispensa');
    await runDialogAction('BP_ENACT');
    const tmpYesRec = (await db.doc('institutionalGovernanceDrafts/current').get()).data().records.find((r) => r.procedure?.target?.roleName === 'Temp Livre Dispensa');
    const tmpYesRoleId = tmpYesRec.procedure.enactment.roleId;
    a.equal((await db.doc('memberRoleCatalog/' + tmpYesRoleId).get()).data().freeDismissalAllowed, true);

    await createProposal({
      type: 'DIRECTOR_APPOINTMENT',
      personId: pTmpYes,
      fill: async () => {
        await page.selectOption('[data-procedure-form] select[name="roleId"]', tmpYesRoleId);
        await page.fill('[data-procedure-form] input[name="startDate"]', startDate);
        await page.fill('[data-procedure-form] input[name="endDate"]', endDate);
      }
    });
    const tmpYesAppt = (await db.doc('institutionalGovernanceDrafts/current').get()).data().records.find((r) => r.procedure?.type === 'DIRECTOR_APPOINTMENT' && r.procedure?.target?.personId === pTmpYes);
    const tmpYesFnId = tmpYesAppt.procedure.enactment.functionId;

    await createProposal({
      type: 'ADMINISTRATIVE_DISMISSAL',
      personId: pTmpYes,
      fill: async () => {
        await page.selectOption('[data-procedure-form] select[name="functionId"]', tmpYesFnId);
        await page.fill('[data-procedure-form] input[name="endDate"]', today);
        await page.fill('[data-procedure-form] input[name="reason"]', 'Dispensa administrativa autorizada no ato de criação.');
      }
    });
    a.equal((await db.doc('memberFunctions/' + tmpYesFnId).get()).data().endDateReal, today);
    a.equal((await db.doc('memberCurrentStates/' + pTmpYes).get()).data().state, 'MEMBRO_EFETIVO');

    // SCENARIO 4: Permanent free-designation director ADMINISTRATIVE_DISMISSAL via Portal!
    await db.doc('institutionalGovernanceRate/' + presRateKey).delete();
    await createProposal({
      type: 'ADMINISTRATIVE_DISMISSAL',
      personId: pPermDism,
      fill: async () => {
        await page.selectOption('[data-procedure-form] select[name="functionId"]', 'VIG_DISM_' + tag);
        await page.fill('[data-procedure-form] input[name="endDate"]', today);
        await page.fill('[data-procedure-form] input[name="reason"]', 'Dispensa administrativa de cargo permanente livre.');
      }
    });
    a.equal((await db.doc('memberFunctions/VIG_DISM_' + tag).get()).data().endDateReal, today);
    a.equal((await db.doc('memberCurrentStates/' + pPermDism).get()).data().state, 'MEMBRO_EFETIVO');

    // SCENARIO 9: Neither governance candidates/presentation nor People Directory expose enrollmentEvidenceRef or attestation IDs
    const govPeopleJson = await page.evaluate(() => JSON.stringify(window.__govData.procedurePeople));
    a.ok(!govPeopleJson.includes('EV_ENR_'), 'Governance candidate payload must never expose enrollment attestation IDs');
    a.ok(!govPeopleJson.includes('enrollmentEvidenceRef'), 'Governance candidate payload must never expose enrollmentEvidenceRef');
    const govPresJson = await page.evaluate(() => JSON.stringify((window.__govData.records || []).map((r) => r.presentation?.regularEnrollment || null)));
    a.ok(!govPresJson.includes('EV_ENR_'), 'Procedure presentation regularEnrollment must never expose attestation IDs');
    a.ok(!govPresJson.includes('enrollmentEvidenceRef'), 'Procedure presentation regularEnrollment must never expose enrollmentEvidenceRef');
    const peopleRes = await page.evaluate(() => window.PortalGeapaApi.apiGet('/admin/pessoas', { section: 'directory', page: 1 }));
    const peopleJson = JSON.stringify(peopleRes);
    a.ok(!peopleJson.includes('EV_ENR_'), 'Directory must never leak enrollment attestation IDs');
    a.ok(!peopleJson.includes('enrollmentEvidenceRef'), 'Directory must never leak enrollmentEvidenceRef');
    a.ok(!peopleJson.includes('REGULAR_ENROLLMENT_VERIFIED'), 'Directory must never leak REGULAR_ENROLLMENT_VERIFIED');

    a.deepEqual(pageErrors, []);
  } finally {
    if (browser) await browser.close().catch(() => {});
    server.closeAllConnections();
    await new Promise((ok) => server.close(ok));
    await auth.deleteUser(presUid).catch(() => {});
    await auth.deleteUser(p8Uid).catch(() => {});
    await auth.deleteUser(dismUid).catch(() => {});
    await deleteApp(demoApp).catch(() => {});
    await db.terminate().catch(() => {});
  }
});
