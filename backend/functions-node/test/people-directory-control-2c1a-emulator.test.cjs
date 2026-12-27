'use strict';
// CAMP-08 · Onda 2C.1-A — Real Firestore + Auth Emulator integration suite for:
//  - peopleDirectoryControl/current in LEGACY, COMPARE, and SECTORAL modes
//  - Decision 15 (/admin/pessoas/historico-minimo) with atomic audit & minimal fields
//  - P7-A ON vs OFF, P7-B 18-field preserved, P7-C CPF blocked
//  - 9 directive profiles, Vice independence & formal presidential substitution
//  - DIV-23 static list removal, role/link end, expiry, suspension, board change, 2 open tabs
//  - Fail-closed cutover error rehearsals & explicit rollback
//  - Read-count & wall-clock latency measurements
// Executed only when GEAPA_PEOPLE_EMULATOR_TEST=1 or GEAPA_DIRECTORY_2C1A_EMULATOR_TEST=1.
const ENABLED = process.env.GEAPA_PEOPLE_EMULATOR_TEST === '1' || process.env.GEAPA_DIRECTORY_2C1A_EMULATOR_TEST === '1';
if (ENABLED) {
  Object.assign(process.env, {
    GEAPA_RUNTIME: 'EMULATOR',
    GEAPA_PILOT_MODE: 'SHARED_DEV',
    GCLOUD_PROJECT: 'demo-geapa-functions-local',
    FUNCTIONS_EMULATOR: 'true',
    FIRESTORE_EMULATOR_HOST: process.env.FIRESTORE_EMULATOR_HOST || '127.0.0.1:8187',
    FIREBASE_AUTH_EMULATOR_HOST: process.env.FIREBASE_AUTH_EMULATOR_HOST || '127.0.0.1:9197'
  });
}

const { test } = require('node:test');
const a = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');
const { Firestore } = require('@google-cloud/firestore');
const { seed } = require('./fixtures.cjs');
const { decode } = require('../src/firestore.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { createDomain } = require('../src/domain.cjs');
const { PROJECT, ROOT, DEMO } = require('../src/environment.cjs');

const DIR_7 = ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'];
const DIR_9 = [...DIR_7, 'academicSummary', 'rga'];
const MASK_18 = [
  'displayName', 'givenNames', 'familyNames', 'preferredName', 'nickname',
  'socialName', 'contactEmail', 'phone', 'phoneConfirmationStatus',
  'course', 'entrySemester', 'accountBindingStatus', 'profileCompleteness',
  'cpfMasked', 'birthDate', 'naturalness', 'sex', 'individualAuthorizations'
];
const SYNTHETIC_RGA = '2025887701';
const SYNTHETIC_EMAIL = 'egresso.syn@example.invalid';

test('2C.1-A emulator: LEGACY/COMPARE/SECTORAL, Decision 15, P7-A/B/C, 9 profiles, session/2-tabs, fail-closed cutover & rollback, latency', { skip: !ENABLED, timeout: 120000 }, async () => {
  const db = new Firestore({ projectId: DEMO });
  const ref = (p) => db.doc(ROOT ? `${ROOT}/${p}` : p);
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];

  const now = Date.now();
  const today = new Date(now - 4 * 3600000).toISOString().slice(0, 10);
  const year = Number(today.slice(0, 4));
  const half = Number(today.slice(5, 7)) <= 6 ? 1 : 2;
  const entrySem = (year - 1) + '/' + half;
  const issuedAt = Timestamp.fromMillis(now - 86400000 * 30);
  const expiresAt = Timestamp.fromMillis(now + 86400000 * 120);

  const dHelper = createDomain(() => 'null');
  const buildCatalog = (includeP7a) => JSON.parse(dHelper.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
    includeP7a,
    allowedTemporaryScopes: ['EVENTOS'],
    issuedAt: now - 86400000 * 30,
    expiresAt: now + 86400000 * 120
  }));

  docs['memberCourseCatalog/CRS_AGRO'] = { schemaVersion: 'member-course-v1', id: 'CRS_AGRO', revision: 1, active: true, name: 'Agronomia', shortName: 'Agro', institution: 'UFMT', campus: 'Sinop', academicUnit: 'ICAA' };
  docs['academicSemesters/SEM_CUR'] = { schemaVersion: 'academic-semester-v1', id: 'SEM_CUR', revision: 1, label: year + '/' + half, civilStart: year + (half === 1 ? '-01-01' : '-07-01'), civilEnd: year + (half === 1 ? '-06-30' : '-12-31') };
  docs['memberOperationalConfig/registration'] = { schemaVersion: 'member-registration-policy-v1', revision: 1, enabled: true, courseIds: ['CRS_AGRO'], semesterIds: ['SEM_CUR'] };

  // Realign base board/term dates so fixture stays active regardless of wall clock
  const boardId = docs['memberFunctions/VIG-001'].idDiretoria;
  const termId = docs['memberFunctions/VIG-001'].idTermo;
  const boardStart = new Date(now - 86400000 * 120).toISOString().slice(0, 10);
  const boardEnd = new Date(now + 86400000 * 120).toISOString().slice(0, 10);
  docs['memberGovernanceBoards/' + boardId].startDate = boardStart;
  docs['memberGovernanceBoards/' + boardId].endDate = boardEnd;
  docs['memberGovernanceTerms/' + termId].startDate = boardStart;
  docs['memberGovernanceTerms/' + termId].endDate = boardEnd;
  for (const k of Object.keys(docs)) {
    if (k.startsWith('memberGovernanceBoardTerms/')) {
      docs[k].startDate = boardStart;
      docs[k].endDate = boardEnd;
    }
  }
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberRoleCatalog/CARGO-001'].group = 'DIRETORIA';
  docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  docs['memberFunctions/VIG-001'].startDate = boardStart;
  docs['memberFunctions/VIG-001'].endDatePlanned = boardEnd;
  docs['memberFunctions/VIG-001'].endDateReal = null;
  docs['memberLinks/VINC-001'].startDate = '2024-01-01';
  docs['memberLinks/VINC-001'].endDate = null;
  docs['memberCurrentStates/PES-000001'].state = 'MEMBRO_EFETIVO';
  docs['memberCurrentStates/PES-000001'].blocked = false;
  docs['memberCurrentStates/PES-000001'].startsAt = Timestamp.fromMillis(now - 86400000 * 30);
  docs['memberCurrentStates/PES-000001'].validUntil = Timestamp.fromMillis(now + 86400000 * 180);

  const addTarget = (id, kind, code, rgaVal, emailVal) => {
    docs['memberIdentities/' + id] = { ...docs['memberIdentities/PES-000001'], id, idPessoa: id, displayName: 'Sintético ' + id, institutionalCode: code, active: true, technicalAccount: false };
    const paths = ['memberIdentities/' + id];
    if (kind === 'EFETIVO') {
      docs['memberLinks/L_' + id] = { ...docs['memberLinks/VINC-001'], id: 'L_' + id, revision: 1, idPessoa: id, type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null, exitDate: null };
      paths.push('memberLinks/L_' + id);
      docs['memberCurrentStates/' + id] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: id, state: 'MEMBRO_EFETIVO', blocked: false };
    } else if (kind === 'INGRESSANTE') {
      docs['memberLinks/L_' + id] = { ...docs['memberLinks/VINC-001'], id: 'L_' + id, revision: 1, idPessoa: id, type: 'MEMBRO_INGRESSANTE', startDate: '2026-01-01', endDate: null, exitDate: null };
      paths.push('memberLinks/L_' + id);
      docs['memberCurrentStates/' + id] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: id, state: 'MEMBRO_INGRESSANTE', blocked: false };
    } else if (kind === 'EGRESSO') {
      docs['memberLinks/L_' + id] = { ...docs['memberLinks/VINC-001'], id: 'L_' + id, revision: 1, idPessoa: id, type: 'EGRESSO', startDate: '2026-06-01', endDate: null, exitDate: '2026-05-31' };
      docs['memberEvents/E_' + id] = { schemaVersion: 'm1-memberEvents-v1', id: 'E_' + id, revision: 1, origin: 'SYNTHETIC_M1', idPessoa: id, idVinculo: 'L_' + id, type: 'EGRESSO', effect: 'EGRESSO', effectiveDate: '2026-06-01', endDate: null, supersedes: null, correctionPath: null, prior: null };
      paths.push('memberLinks/L_' + id, 'memberEvents/E_' + id);
      docs['memberCurrentStates/' + id] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: id, state: 'EGRESSO', blocked: false };
    } else if (kind === 'DESLIGADO') {
      docs['memberLinks/L_' + id] = { ...docs['memberLinks/VINC-001'], id: 'L_' + id, revision: 1, idPessoa: id, type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null, exitDate: null };
      docs['memberEvents/E_' + id] = { schemaVersion: 'm1-memberEvents-v1', id: 'E_' + id, revision: 1, origin: 'SYNTHETIC_M1', idPessoa: id, idVinculo: 'L_' + id, type: 'DESLIGAMENTO', effect: 'DESLIGAMENTO', effectiveDate: '2026-05-15', endDate: null, supersedes: null, correctionPath: null, prior: null };
      paths.push('memberLinks/L_' + id, 'memberEvents/E_' + id);
      docs['memberCurrentStates/' + id] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: id, state: 'DESLIGADO', blocked: true };
    }
    docs['memberIdentifiers/R_' + id] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'R_' + id, revision: 1, origin: 'SYNTHETIC_M1', idPessoa: id, kind: 'RGA', value: rgaVal, active: true };
    docs['memberIdentifiers/C_' + id] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'C_' + id, revision: 1, origin: 'SYNTHETIC_M1', idPessoa: id, kind: 'CPF', value: '12345678901', active: true };
    docs['memberPrivateProfiles/' + id] = { schemaVersion: 'm1-memberPrivateProfiles-v2', id, idPessoa: id, revision: 1, origin: 'M13_COMMAND', contactEmail: emailVal, phone: '+5566999990001', courseId: 'CRS_AGRO', entrySemester: entrySem, entrySemesterSource: 'DECLARED', academicReference: rgaVal };
    paths.push('memberIdentifiers/R_' + id, 'memberIdentifiers/C_' + id, 'memberPrivateProfiles/' + id);
    docs['memberAggregateHeads/' + id] = { schemaVersion: 'm11-head-v1', id, kind: 'PERSON', revision: 1, paths };
  };

  addTarget('T_EF_IN', 'EFETIVO', 'GEAPA-201001', SYNTHETIC_RGA, 'ef.in@example.invalid');
  addTarget('T_ING_IN', 'INGRESSANTE', 'GEAPA-201006', '2025887706', 'ing.in@example.invalid');
  addTarget('T_EG_IN', 'EGRESSO', 'GEAPA-201002', '2025887702', SYNTHETIC_EMAIL);
  addTarget('T_EG_OUT', 'EGRESSO', 'GEAPA-201003', '2025887703', 'eg.out@example.invalid');
  addTarget('T_DE_IN', 'DESLIGADO', 'GEAPA-201004', '2025887704', 'de.in@example.invalid');
  addTarget('T_DE_OUT', 'DESLIGADO', 'GEAPA-201005', '2025887705', 'de.out@example.invalid');

  // Legacy DEV-like 13-policy portal slot list (including static list on T_EG_IN and T_DE_IN!)
  const staticList = ['T_EF_IN', 'T_EG_IN', 'T_DE_IN'];
  const selfFields = JSON.parse(dHelper.run('()=>f4MemberAuthzContracts_().selfFields'));
  const expPast = Timestamp.fromMillis(now - 86400000 * 5);
  const mkPol = (id, roleKey, scope, cap, fields, exp, proofKind = 'ROLE', extraTargets = {}) => ({
    schemaVersion: 'member-authz-policy-v13', id, revision: 1, active: true,
    origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'EMU_SYN', issuedAt, expiresAt: exp,
    proofKind, capabilities: [cap],
    actorSelector: proofKind === 'SELF' ? { kind: 'SELF' } : { kind: 'ROLE', roleKey, group: 'DIRETORIA', actorScope: scope },
    targets: { ownPerson: proofKind === 'SELF', allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: [], ...extraTargets },
    fieldMasks: { [cap]: fields }
  });
  const dev13Policies = [
    // 6 expired
    mkPol('SYN_PORTAOB2_PREREG_ADMIN', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'MEMBERS_INGRESS_EXECUTE', [], expPast),
    mkPol('MEMBERS_VOLUNTARY_SELF_DEV', null, null, 'MEMBERS_VOLUNTARY_REQUEST', [], expPast, 'SELF'),
    mkPol('MEMBERS_REGISTRATION_ADMIN_DEV', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'MEMBERS_INGRESS_EXECUTE', [], expPast),
    mkPol('MEMBERS_VOLUNTARY_RH_DEV', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', 'MEMBERS_VOLUNTARY_EXIT_EXECUTE', [], expPast),
    mkPol('MEMBERS_PROFILE_SELF_DEV', null, null, 'MEMBERS_SELF_UPDATE', ['phone'], expPast, 'SELF'),
    mkPol('SYN_ADMISSION_RH_20261121', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', 'MEMBERS_INGRESS_EXECUTE', [], expPast),
    // 1 legacy overlap
    mkPol('BIND_DEV_DIRECTORY_20261112', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'PEOPLE_DIRECTORY_READ', DIR_7, expiresAt, 'ROLE', { allowedPersons: staticList, allowedResources: staticList.map((i) => 'memberIdentities/' + i) }),
    // 2 cadastral pre-P7B
    mkPol('PEOPLE_CADASTRAL_ADMIN_DEV_20261211', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'PEOPLE_CADASTRAL_READ', MASK_18, expiresAt, 'ROLE', { commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] }),
    mkPol('PEOPLE_CADASTRAL_RH_DEV_20261211', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', 'PEOPLE_CADASTRAL_READ', MASK_18, expiresAt, 'ROLE', { commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] }),
    // 3 directive directory (RH, PRES, ADMIN — ADMIN carries static list leak!)
    mkPol('EMU_DIR_RH', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', 'PEOPLE_DIRECTORY_READ', DIR_7, expiresAt, 'ROLE', { commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] }),
    mkPol('EMU_DIR_PRES', 'PRESIDENTE', 'PRESIDENCIA', 'PEOPLE_DIRECTORY_READ', DIR_7, expiresAt, 'ROLE', { commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] }),
    mkPol('EMU_DIR_DA', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'PEOPLE_DIRECTORY_READ', DIR_7, expiresAt, 'ROLE', { allowedPersons: staticList, allowedResources: staticList.map((i) => 'memberIdentities/' + i), commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] }),
    // 1 permanent SELF (aligned with selfReadPolicy in memberAuthorityControl/MEMBERS)
    mkPol('ACT_REAL_MEMBERS_SELF', null, null, 'MEMBERS_SELF_READ', selfFields, expiresAt, 'SELF', { allowedResources: ['memberCurrentStates/PES-000001'], commandScopes: ['OWN_MEMBER_RESOURCES'] })
  ];
  for (const pol of dev13Policies) docs['memberAuthzPolicies/' + pol.id] = pol;
  if (docs['memberAuthorityControl/MEMBERS']?.selfReadPolicy) {
    Object.assign(docs['memberAuthorityControl/MEMBERS'].selfReadPolicy, {
      policyId: 'ACT_REAL_MEMBERS_SELF',
      policyRevision: 1,
      eligibleStates: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'],
      issuedAt,
      expiresAt,
      fieldMasks: { MEMBERS_SELF_READ: selfFields }
    });
  }
  if (docs['portalReaderControl/current']) {
    const prc = docs['portalReaderControl/current'];
    const wrap = (v, ms) => (v && typeof v.toMillis === 'function') ? Timestamp.fromMillis(ms) : ms;
    prc.enabled = true;
    prc.operationalWrites = true;
    if (Object.hasOwn(prc, 'startsAt')) prc.startsAt = wrap(prc.startsAt, now - 86400000);
    if (Object.hasOwn(prc, 'expiresAt')) prc.expiresAt = wrap(prc.expiresAt, now + 86400000);
  }
  docs['memberAuthzPolicies/EMU_CAD_DA'] = mkPol('EMU_CAD_DA', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'PEOPLE_CADASTRAL_READ', MASK_18, expiresAt, 'ROLE', { commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] });
  docs['peopleCadastralControl/current'] = {
    schemaVersion: 'people-cadastral-control-v1', projectId: PROJECT, revision: 1, enabled: true, browserEnabled: true,
    cpfRevealEnabled: false, approvalRef: 'EMU_SYN', appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    policyIds: ['EMU_CAD_DA'], updatedAt: now
  };
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1', revision: 1, enabled: true, approvalRef: 'EMU_SYN', commands: [],
    policyIds: dev13Policies.map((p) => p.id)
  };
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: ROOT,
    mode: 'DEV_READERS_OPERATIONAL', revision: 1, enabled: true, operationalWrites: false, browserEnabled: true,
    startsAt: now - 86400000, expiresAt: now + 86400000, actorUids: ['CF_ADMIN'], readModelCommands: [],
    policyIds: dev13Policies.map((p) => p.id), appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    specializedReaders: {
      enabled: true,
      actorUids: ['CF_ADMIN'],
      routes: ['/admin/pessoas', '/admin/pessoas/detalhe', '/admin/pessoas/rga', '/admin/pessoas/historico-minimo', '/admin/pessoas/dados-cadastrais', '/members/own']
    }
  };
  docs['institutionalRoleCompetencyCatalogs/CAT_OFF'] = buildCatalog(false);
  docs['institutionalRoleCompetencyCatalogs/CAT_P7A'] = buildCatalog(true);

  const auth = { async verifyIdToken(_t, check) { a.equal(check, true); return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: Math.floor(now / 1000) - 5, auth_time: Math.floor(now / 1000) - 5, exp: Math.floor(now / 1000) + 3600 }; } };
  const appCheck = { async verifyToken() { return { appId: 'SYN_APP' }; } };
  const call = (route, params, hooks = {}) => readAct({ db, auth, appCheck, token: 'emu', appCheckToken: 'emu', origin: 'https://geapa-convergencia-dev.web.app', body: { action: 'actRead', request: { route, params } }, hooks });
  const listParams = (extra = {}) => ({ query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 25, ...extra });
  const histParams = (extra = {}) => ({ purpose: 'HISTORICAL_VERIFICATION', justification: 'Conferência histórica institucional sintética.', query: '', state: '', page: 1, pageSize: 25, ...extra });
  const dirCtrl = (mode, extra = {}) => ({
    schemaVersion: 'people-directory-control-v1', projectId: PROJECT, revision: 1, enabled: true, browserEnabled: true,
    mode, approvalRef: 'EMU_2C1A', appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    issuedAt: Timestamp.fromMillis(now - 86400000), expiresAt: Timestamp.fromMillis(now + 86400000 * 30),
    catalogVersionId: 'CAT_OFF', policyIdsByRole: null, p7aEnabled: false, historicalMinimumEnabled: true,
    updatedAt: Timestamp.fromMillis(now), ...extra
  });

  try {
    const entries = Object.entries(docs);
    for (let i = 0; i < entries.length; i += 250) {
      const b = db.batch();
      for (const [p, d] of entries.slice(i, i + 250)) b.set(ref(p), d);
      await b.commit();
    }

    // 1. LEGACY baseline: static list exposes T_EG_IN & T_DE_IN; historical route denied!
    const legRes = await call('/admin/pessoas', listParams());
    const legIds = legRes.result.data.items.map((x) => x.idPessoa);
    a.ok(legIds.includes('T_EG_IN') && legIds.includes('T_DE_IN'));
    a.ok(!legIds.includes('T_EG_OUT') && !legIds.includes('T_DE_OUT'));
    await a.rejects(() => call('/admin/pessoas/historico-minimo', histParams()), /ACCESS_REVOKED/);

    // 2. COMPARE mode (with invalid/missing catalog!): MUST keep legacy working untouched
    await ref('peopleDirectoryControl/current').set(dirCtrl('COMPARE', { catalogVersionId: 'NO_SUCH_CATALOG' }));
    const cmpRes = await call('/admin/pessoas', listParams());
    a.deepEqual(cmpRes.result.data.items.map((x) => x.idPessoa), legIds);
    await a.rejects(() => call('/admin/pessoas/historico-minimo', histParams()), /ACCESS_REVOKED/);

    // 2b. COMPARE mode with valid catalog: measures temporary dual-evaluation cost, legacy still authoritative
    await ref('peopleDirectoryControl/current').set(dirCtrl('COMPARE', { revision: 2, catalogVersionId: 'CAT_OFF' }));
    const cmpValidRes = await call('/admin/pessoas', listParams());
    a.deepEqual(cmpValidRes.result.data.items.map((x) => x.idPessoa), legIds);
    await a.rejects(() => call('/admin/pessoas/historico-minimo', histParams()), /ACCESS_REVOKED/);

    // 3. SECTORAL mode (P7-A OFF): eliminates DIV-23 static leak, enables audited Decision 15!
    await ref('peopleDirectoryControl/current').set(dirCtrl('SECTORAL', { revision: 3, catalogVersionId: 'CAT_OFF', p7aEnabled: false, historicalMinimumEnabled: true }));
    const secOff = await call('/admin/pessoas', listParams());
    const secOffIds = secOff.result.data.items.map((x) => x.idPessoa);
    a.ok(secOffIds.includes('T_EF_IN'));
    a.ok(!secOffIds.includes('T_EG_IN') && !secOffIds.includes('T_DE_IN') && !secOffIds.includes('T_EG_OUT') && !secOffIds.includes('T_DE_OUT'));
    a.equal(JSON.stringify(secOff.result.data).includes(SYNTHETIC_RGA), false);

    // P7-A OFF refuses /admin/pessoas/rga
    await a.rejects(() => call('/admin/pessoas/rga', { personId: 'T_EF_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Teste P7-A desligada no emulador.' }), /ACCESS_REVOKED/);

    // Decision 15: ADMIN accesses /admin/pessoas/historico-minimo with audit & ZERO contact/CPF/RGA/exitReason
    const histRes = await call('/admin/pessoas/historico-minimo', histParams());
    const histIds = histRes.result.data.items.map((x) => x.idPessoa).sort();
    a.deepEqual(histIds, ['T_DE_IN', 'T_DE_OUT', 'T_EG_IN', 'T_EG_OUT']);
    const histJson = JSON.stringify(histRes.result.data.items);
    a.equal(histRes.result.data.privateFieldsIncluded, false);
    a.equal(histRes.result.data.contactFieldsIncluded, false);
    a.equal(histRes.result.data.exitReasonIncluded, false);
    a.equal(histJson.includes(SYNTHETIC_EMAIL), false);
    a.equal(histJson.includes('12345678901'), false);
    a.equal(histJson.includes('2025887702'), false);
    a.equal(histJson.includes('exitReason'), false);
    a.equal(histJson.includes('dismissalReason'), false);
    for (const item of histRes.result.data.items) {
      for (const forbidden of ['contactEmail', 'phone', 'cpf', 'cpfMasked', 'rga', 'academicSummary', 'exitReason', 'dismissalReason']) {
        a.equal(Object.hasOwn(item, forbidden), false, 'Forbidden key in historical minimum item: ' + forbidden);
      }
    }
    // Underlying contact data MUST NOT be deleted
    const egPriv = (await ref('memberPrivateProfiles/T_EG_IN').get()).data();
    a.equal(egPriv.contactEmail, SYNTHETIC_EMAIL);
    // Audit document written
    const audits = await db.collection((ROOT ? ROOT + '/' : '') + 'memberAudit').where('schemaVersion', '==', 'member-historical-directory-read-v1').get();
    a.equal(audits.size, 1);

    // Two open tabs + cache/epoch invalidation:
    // (a) stale snapshot from LEGACY rejected after cutover
    await a.rejects(() => call('/admin/pessoas', listParams({ snapshot: legRes.result.data.snapshot })), /DIRECTORY_CHANGED/);
    // (b) beforeReturn TOCTOU during peopleDirectoryControl/current mode change -> ACCESS_REVOKED
    await a.rejects(() => call('/admin/pessoas', listParams(), {
      beforeReturn: async () => {
        await ref('peopleDirectoryControl/current').update({ revision: 4, mode: 'LEGACY' });
      }
    }), /ACCESS_REVOKED/);
    await ref('peopleDirectoryControl/current').update({ revision: 5, mode: 'SECTORAL' });
    // (c) portalReaderResourceFences/members_operations bump invalidates snapshot
    const snapBeforeFence = (await call('/admin/pessoas', listParams())).result.data.snapshot;
    await ref('portalReaderResourceFences/members_operations').set({ schemaVersion: 'portal-reader-resource-fence-v1', id: 'members_operations', revision: 1, updatedAt: Timestamp.fromMillis(now) });
    await a.rejects(() => call('/admin/pessoas', listParams({ snapshot: snapBeforeFence })), /DIRECTORY_CHANGED/);
    // (d) readAuthzEpoch bump in memberAuthorityControl/MEMBERS invalidates snapshot
    const snapBeforeEpoch = (await call('/admin/pessoas', listParams())).result.data.snapshot;
    const prevAuthCtrl = (await ref('memberAuthorityControl/MEMBERS').get()).data();
    await ref('memberAuthorityControl/MEMBERS').update({ readAuthzEpoch: (prevAuthCtrl.readAuthzEpoch || 1) + 1 });
    await a.rejects(() => call('/admin/pessoas', listParams({ snapshot: snapBeforeEpoch })), /DIRECTORY_CHANGED/);
    await ref('memberAuthorityControl/MEMBERS').update({ readAuthzEpoch: prevAuthCtrl.readAuthzEpoch });

    // 4. SECTORAL mode with P7-A ON: active member gets academicSummary & audited RGA; P7-B stays 18 fields & CPF blocked!
    await ref('peopleDirectoryControl/current').set(dirCtrl('SECTORAL', { revision: 6, catalogVersionId: 'CAT_P7A', p7aEnabled: true, historicalMinimumEnabled: true }));
    const secOn = await call('/admin/pessoas', listParams());
    a.equal(JSON.stringify(secOn.result.data).includes(SYNTHETIC_RGA), false, 'List must NEVER expose raw RGA');
    const efDet = (await call('/admin/pessoas/detalhe', { personId: 'T_EF_IN' })).result.data;
    a.ok(efDet.academicSummary);
    a.equal(efDet.rgaConsultationAvailable, true);
    const rgaRes = (await call('/admin/pessoas/rga', { personId: 'T_EF_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Teste P7-A ligada no emulador.' })).result.data;
    a.equal(rgaRes.rga, SYNTHETIC_RGA);
    const rgaIngRes = (await call('/admin/pessoas/rga', { personId: 'T_ING_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Teste RGA ingressante ativo.' })).result.data;
    a.equal(rgaIngRes.rga, '2025887706');
    // RGA denials on EGRESSO, DESLIGADO, and blocked active member
    await a.rejects(() => call('/admin/pessoas/rga', { personId: 'T_EG_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Teste RGA egresso negado.' }), /ACCESS_REVOKED/);
    await a.rejects(() => call('/admin/pessoas/rga', { personId: 'T_DE_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Teste RGA desligado negado.' }), /ACCESS_REVOKED/);
    const origTargetState = (await ref('memberCurrentStates/T_EF_IN').get()).data();
    await ref('memberCurrentStates/T_EF_IN').update({ blocked: true });
    // Also add suspension event so derived state is blocked (canonical invariant)
    const origEfHead = (await ref('memberAggregateHeads/T_EF_IN').get()).data();
    await ref('memberEvents/E_SUSP_EF').set({ schemaVersion: 'm1-memberEvents-v1', id: 'E_SUSP_EF', revision: 1, origin: 'SYNTHETIC_M1', idPessoa: 'T_EF_IN', idVinculo: 'L_T_EF_IN', type: 'SUSPENSAO', effect: 'SUSPENSAO', effectiveDate: boardStart, endDate: boardEnd, supersedes: null, correctionPath: null, prior: null });
    await ref('memberAggregateHeads/T_EF_IN').update({ paths: [...new Set([...origEfHead.paths, 'memberEvents/E_SUSP_EF'])] });
    await a.rejects(() => call('/admin/pessoas/rga', { personId: 'T_EF_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Teste RGA bloqueado negado.' }), /ACCESS_REVOKED/);
    await ref('memberEvents/E_SUSP_EF').delete();
    await ref('memberAggregateHeads/T_EF_IN').set(origEfHead);
    await ref('memberCurrentStates/T_EF_IN').set(origTargetState);
    const cadRes = (await call('/admin/pessoas/dados-cadastrais', { personId: 'T_EF_IN' })).result.data;
    a.equal(cadRes.authorizedFields.length, 18);
    a.equal(cadRes.canRevealCpf, false);
    a.equal(JSON.stringify(cadRes).includes(SYNTHETIC_RGA), false);

    // 5. All 9 directive profiles in SECTORAL (active directory access + exact Decision 15 boundaries)
    const origRoleDoc = (await ref('memberRoleCatalog/CARGO-001').get()).data();
    const origFnDoc = (await ref('memberFunctions/VIG-001').get()).data();
    const profiles9 = [
      ['PRESIDENTE', 'PRESIDENCIA', true],
      ['VICE_PRESIDENTE', 'PRESIDENCIA', false],
      ['DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', true],
      ['DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', false],
      ['DIRETOR_FINANCEIRO', 'FINANCAS', false],
      ['TESOUREIRO', 'FINANCAS', false],
      ['DIRETOR_COMUNICACAO', 'COMUNICACAO', false],
      ['DIRETOR_EXTENSAO', 'EXTENSAO', false],
      ['DIRETOR_TEMPORARIO', 'EVENTOS', false]
    ];
    for (const [roleKey, scopeKey, expectHist] of profiles9) {
      if (roleKey === 'VICE_PRESIDENTE') {
        // Seed active PRESIDENTE on boardId so vacancy is FALSE when testing bare Vice
        await ref('memberRoleCatalog/CARGO_PRES_OTHER').set({ schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_PRES_OTHER', revision: 1, origin: 'FIX', roleKey: 'PRESIDENTE', group: 'DIRETORIA', active: true });
        await ref('memberFunctions/FN_PRES_OTHER').set({ schemaVersion: 'm1-memberFunctions-v4', id: 'FN_PRES_OTHER', revision: 1, origin: 'FIX', idPessoa: 'PES_PRES_OTHER', idVinculo: 'L_PO', idCargo: 'CARGO_PRES_OTHER', scopeKey: 'PRESIDENCIA', idDiretoria: boardId, idTermo: null, startDate: boardStart, endDatePlanned: boardEnd, endDateReal: null, occupationId: 'FN_PRES_OTHER', cancelled: false });
      }
      if (roleKey === 'DIRETOR_TEMPORARIO') {
        await ref('memberRoleCatalog/CARGO-001').set({
          schemaVersion: 'm1-memberRoleCatalog-v2', id: 'CARGO-001', revision: 2, origin: 'BOARD_PROCEDURE',
          roleKey, group: 'DIRETORIA', active: true, boardId, scopeKey,
          procedureId: 'GOV_' + 'a'.repeat(32), name: 'Diretor Temporário Eventos',
          startDate: boardStart, endDate: boardEnd, advisoryAllowed: false
        });
      } else {
        await ref('memberRoleCatalog/CARGO-001').set({ ...origRoleDoc, roleKey, group: 'DIRETORIA' });
      }
      await ref('memberFunctions/VIG-001').update({ scopeKey });
      const pList = await call('/admin/pessoas', listParams());
      a.ok(pList.result.data.items.some((x) => x.idPessoa === 'T_EF_IN'), 'Expected active dir for ' + roleKey);
      if (expectHist) {
        const pHist = await call('/admin/pessoas/historico-minimo', histParams());
        a.equal(pHist.result.data.items.length, 4, 'Expected Decision 15 read for ' + roleKey);
      } else {
        await a.rejects(() => call('/admin/pessoas/historico-minimo', histParams()), /ACCESS_REVOKED/, 'Expected Decision 15 denied for ' + roleKey);
      }
      if (roleKey === 'VICE_PRESIDENTE') {
        // Formal presidential substitution enables Decision 15 for Vice
        await ref('institutionalPresidentialSubstitutions/current').set({
          active: true, kind: 'ABSENCE_OR_IMPEDIMENT', boardId,
          substitutePersonId: 'PES-000001', substituteFunctionId: 'VIG-001',
          authorizedByPersonId: 'PES_PRES_OTHER',
          startsAt: now - 3600000, endsAt: now + 86400000,
          reason: 'Substituição formal sintética para teste 2C.1-A.'
        });
        const viceSubHist = await call('/admin/pessoas/historico-minimo', histParams());
        a.equal(viceSubHist.result.data.items.length, 4);
        // Removing formal substitution immediately revokes Decision 15 for Vice
        await ref('institutionalPresidentialSubstitutions/current').delete();
        await a.rejects(() => call('/admin/pessoas/historico-minimo', histParams()), /ACCESS_REVOKED/);
        await ref('memberFunctions/FN_PRES_OTHER').delete();
        await ref('memberRoleCatalog/CARGO_PRES_OTHER').delete();
      }
    }
    await ref('memberRoleCatalog/CARGO-001').set(origRoleDoc);
    await ref('memberFunctions/VIG-001').set(origFnDoc);

    // 5b. Lifecycle transitions in SECTORAL (role end, board end, suspension, EGRESSO, DESLIGADO)
    const yesterday = new Date(now - 4 * 3600000 - 86400000).toISOString().slice(0, 10);
    const twoDaysAgo = new Date(now - 4 * 3600000 - 2 * 86400000).toISOString().slice(0, 10);
    const egStart = JSON.parse(dHelper.run('(d)=>f4Core_().nextDay(d)', twoDaysAgo));
    const egEndMs = JSON.parse(dHelper.run('(d)=>f4Core_().civilStart(d)', egStart));
    const origBoard = (await ref('memberGovernanceBoards/' + boardId).get()).data();
    const origLink = (await ref('memberLinks/VINC-001').get()).data();
    const origActorState = (await ref('memberCurrentStates/PES-000001').get()).data();
    const origHead = (await ref('memberAggregateHeads/PES-000001').get()).data();

    // (i) Role ended -> directory revoked, SELF remains active for MEMBRO_EFETIVO
    await ref('memberFunctions/VIG-001').update({ endDateReal: yesterday });
    await a.rejects(() => call('/admin/pessoas', listParams()), /ACCESS_REVOKED/);
    const selfWhileRoleEnded = await call('/members/own', { view: 'profile' });
    a.equal(selfWhileRoleEnded.result.data.idPessoa, 'PES-000001');
    await ref('memberFunctions/VIG-001').set(origFnDoc);

    // (ii) Board ended -> directory revoked
    await ref('memberGovernanceBoards/' + boardId).update({ endDate: yesterday });
    await a.rejects(() => call('/admin/pessoas', listParams()), /ACCESS_REVOKED/);
    await ref('memberGovernanceBoards/' + boardId).set(origBoard);

    // (iii) Suspension (blocked: true) -> directory revoked
    await ref('memberCurrentStates/PES-000001').update({ blocked: true });
    await a.rejects(() => call('/admin/pessoas', listParams()), /ACCESS_REVOKED|M13_AUTHZ_DENIED/);
    await ref('memberCurrentStates/PES-000001').set(origActorState);

    // (iv) Actor becomes EGRESSO (canonical link transition preserving VINC-001 as MEMBRO_EFETIVO) -> directory revoked, SELF remains eligible
    await ref('memberLinks/VINC-001').update({ endDate: twoDaysAgo });
    await ref('memberFunctions/VIG-001').update({ endDateReal: twoDaysAgo });
    await ref('memberLinks/L_ACTOR_EG').set({ ...origLink, id: 'L_ACTOR_EG', revision: 1, type: 'EGRESSO', startDate: egStart, endDate: null, exitDate: twoDaysAgo });
    await ref('memberEvents/E_ACTOR_EG').set({ schemaVersion: 'm1-memberEvents-v1', id: 'E_ACTOR_EG', revision: 1, origin: 'SYNTHETIC_M1', idPessoa: 'PES-000001', idVinculo: 'L_ACTOR_EG', type: 'EGRESSO', effect: 'EGRESSO', effectiveDate: egStart, endDate: null, supersedes: null, correctionPath: null, prior: null });
    await ref('memberAggregateHeads/PES-000001').update({ paths: [...new Set([...origHead.paths, 'memberLinks/L_ACTOR_EG', 'memberEvents/E_ACTOR_EG'])] });
    await ref('memberCurrentStates/PES-000001').update({ state: 'EGRESSO', blocked: false, egressEndsAtExclusive: Timestamp.fromMillis(egEndMs) });
    await a.rejects(() => call('/admin/pessoas', listParams()), /ACCESS_REVOKED|M13_AUTHZ_DENIED/);
    const selfAsEgresso = await call('/members/own', { view: 'profile' });
    a.equal(selfAsEgresso.result.data.idPessoa, 'PES-000001');
    await ref('memberEvents/E_ACTOR_EG').delete();
    await ref('memberLinks/L_ACTOR_EG').delete();

    // (v) Actor becomes DESLIGADO -> BOTH directory AND SELF revoked
    await ref('memberLinks/VINC-001').set(origLink);
    await ref('memberFunctions/VIG-001').update({ endDateReal: yesterday });
    await ref('memberEvents/E_ACTOR_DE').set({ schemaVersion: 'm1-memberEvents-v1', id: 'E_ACTOR_DE', revision: 1, origin: 'SYNTHETIC_M1', idPessoa: 'PES-000001', idVinculo: 'VINC-001', type: 'DESLIGAMENTO', effect: 'DESLIGAMENTO', effectiveDate: yesterday, endDate: null, supersedes: null, correctionPath: null, prior: null });
    await ref('memberAggregateHeads/PES-000001').update({ paths: [...new Set([...origHead.paths, 'memberEvents/E_ACTOR_DE'])] });
    await ref('memberCurrentStates/PES-000001').update({ state: 'DESLIGADO', blocked: true, egressEndsAtExclusive: null });
    await a.rejects(() => call('/admin/pessoas', listParams()), /ACCESS_REVOKED|M13_AUTHZ_DENIED/);
    await a.rejects(() => call('/members/own', { view: 'profile' }), /M13_AUTHZ_DENIED|ACCESS_REVOKED|PILOT_DISABLED/);

    // Restore actor for fail-closed & rollback checks
    await ref('memberEvents/E_ACTOR_DE').delete();
    await ref('memberFunctions/VIG-001').set(origFnDoc);
    await ref('memberLinks/VINC-001').set(origLink);
    await ref('memberAggregateHeads/PES-000001').set(origHead);
    await ref('memberCurrentStates/PES-000001').set(origActorState);

    // 6. Fail-closed cutover error rehearsals (expired control, missing catalog, disabled control)
    await ref('peopleDirectoryControl/current').set(dirCtrl('SECTORAL', { revision: 7, expiresAt: Timestamp.fromMillis(now - 1000) }));
    await a.rejects(() => call('/admin/pessoas', listParams()), /ACCESS_REVOKED/);
    await ref('peopleDirectoryControl/current').set(dirCtrl('SECTORAL', { revision: 8, catalogVersionId: 'MISSING_CAT' }));
    await a.rejects(() => call('/admin/pessoas', listParams()), /ACCESS_REVOKED/);
    await ref('peopleDirectoryControl/current').set(dirCtrl('SECTORAL', { revision: 9, enabled: false }));
    await a.rejects(() => call('/admin/pessoas', listParams()), /ACCESS_REVOKED/);

    // Explicit rollback to LEGACY (restoring DA) works immediately
    await ref('peopleDirectoryControl/current').set(dirCtrl('LEGACY', { revision: 10 }));
    const rbRes = await call('/admin/pessoas', listParams());
    a.ok(rbRes.result.data.items.some((x) => x.idPessoa === 'T_EF_IN'));

    // 7. Reproducible cold + warm benchmarks: Series A (uniform active-only via state filter) & Series B (mixed cohort)
    const measurePair = async (params) => {
      const cold = await call('/admin/pessoas', params);
      const warm = await call('/admin/pessoas', params);
      return {
        returnedItems: cold.result.data.total,
        params: { state: params.state, pageSize: params.pageSize },
        cold: { reads: cold.metrics.reads, controlReads: cold.metrics.controlReads, totalMs: cold.metrics.totalMs },
        warm: { reads: warm.metrics.reads, controlReads: warm.metrics.controlReads, totalMs: warm.metrics.totalMs }
      };
    };
    const uniformParams = listParams({ state: 'MEMBRO_EFETIVO', pageSize: 25 });
    const mixedParams = listParams({ state: '', pageSize: 25 });
    await ref('peopleDirectoryControl/current').set(dirCtrl('LEGACY', { revision: 11 }));
    const benchLegacyUniform = await measurePair(uniformParams);
    const benchLegacyMixed = await measurePair(mixedParams);
    await ref('peopleDirectoryControl/current').set(dirCtrl('COMPARE', { revision: 12, catalogVersionId: 'CAT_OFF', p7aEnabled: false }));
    const benchCompareUniform = await measurePair(uniformParams);
    const benchCompareMixed = await measurePair(mixedParams);
    await ref('peopleDirectoryControl/current').set(dirCtrl('SECTORAL', { revision: 13, catalogVersionId: 'CAT_OFF', p7aEnabled: false }));
    const benchSecOffUniform = await measurePair(uniformParams);
    const benchSecOffMixed = await measurePair(mixedParams);
    await ref('peopleDirectoryControl/current').set(dirCtrl('SECTORAL', { revision: 14, catalogVersionId: 'CAT_P7A', p7aEnabled: true }));
    const benchSecOnMixed = await measurePair(mixedParams);
    await ref('peopleDirectoryControl/current').set(dirCtrl('LEGACY', { revision: 15 }));
    const benchRollbackMixed = await measurePair(mixedParams);

    // 8. Real HTTP handler -> readAct -> domain-port -> compareSink -> http.cjs log (NO injected compareSink, NO direct compare())
    const { handler: httpHandler, ORIGIN: httpOrigin } = require('../src/http.cjs');
    const httpCall = async (route, params, { customLog = null, hooks = {} } = {}) => {
      const logs = [];
      let statusCode = 200;
      let body = null;
      const res = {
        set() { return this; },
        status(s) { statusCode = s; return this; },
        json(b) { body = b; return this; },
        send(b) { body = b; return this; }
      };
      const req = {
        method: 'POST',
        headers: { origin: httpOrigin, 'content-type': 'application/json', authorization: 'Bearer emu', 'x-firebase-appcheck': 'emu' },
        body: { action: 'actRead', request: { route, params } }
      };
      await httpHandler({
        runtime: async () => ({ db, auth, appCheck }),
        execute: (opts) => readAct({ ...opts, hooks }),
        actions: ['actRead'],
        log: customLog || ((line) => logs.push(JSON.parse(line)))
      })(req, res);
      return { statusCode, body, logs };
    };

    // 8a. LEGACY absent & mode:'LEGACY' -> ZERO directoryCompare log emitted
    await ref('peopleDirectoryControl/current').delete();
    const legAbsentHttp = await httpCall('/admin/pessoas', listParams({ state: 'MEMBRO_EFETIVO', pageSize: 10 }));
    a.equal(legAbsentHttp.statusCode, 200);
    a.equal(legAbsentHttp.logs[0].directoryCompare, undefined);
    await ref('peopleDirectoryControl/current').set(dirCtrl('LEGACY', { revision: 20 }));
    const legModeHttp = await httpCall('/admin/pessoas', listParams({ state: 'MEMBRO_EFETIVO', pageSize: 10 }));
    a.equal(legModeHttp.statusCode, 200);
    a.equal(legModeHttp.logs[0].directoryCompare, undefined);

    // 8b. COMPARE valid LIST (filtered by state='MEMBRO_EFETIVO' so pre-filter processedTargets > displayed items!)
    await ref('peopleDirectoryControl/current').set(dirCtrl('COMPARE', { revision: 21, catalogVersionId: 'CAT_OFF', p7aEnabled: false }));
    const cmpListHttp = await httpCall('/admin/pessoas', listParams({ state: 'MEMBRO_EFETIVO', pageSize: 10 }));
    a.equal(cmpListHttp.statusCode, 200);
    a.equal(Object.hasOwn(cmpListHttp.body.result, 'directoryCompare'), false);
    const listTel = cmpListHttp.logs[0].directoryCompare;
    a.equal(listTel.operation, 'LIST');
    a.equal(listTel.scope, 'PRE_FILTER_COHORT');
    a.equal(listTel.requests, 1);
    a.ok(listTel.evaluatedGroups >= 1);
    a.ok(listTel.processedTargets > cmpListHttp.body.result.data.items.length, 'Expected pre-filter processedTargets > displayed items');
    a.ok(listTel.outcomeCounts.COMPARED >= 1);
    a.ok(listTel.divergenceCounts.MATCH >= 1);
    a.ok(listTel.divergenceCounts.INTENDED_DECISION_15 >= 1);
    a.equal(listTel.collectionStatus, 'COLLECTED');
    const listTelJson = JSON.stringify(listTel);
    for (const forbidden of ['T_EF_IN', 'T_EG_IN', 'T_DE_IN', 'PES-000001', 'DIRETOR_ADMINISTRATIVO', 'SYNTHETIC_RGA', SYNTHETIC_RGA, 'actorRoleKey', 'targetCategory']) {
      a.equal(listTelJson.includes(forbidden), false, 'PII/reid token leaked in LIST telemetry: ' + forbidden);
    }

    // 8c. COMPARE valid DETAIL
    const cmpDetailHttp = await httpCall('/admin/pessoas/detalhe', { personId: 'T_EF_IN' });
    a.equal(cmpDetailHttp.statusCode, 200);
    a.equal(Object.hasOwn(cmpDetailHttp.body.result, 'directoryCompare'), false);
    const detTel = cmpDetailHttp.logs[0].directoryCompare;
    a.equal(detTel.operation, 'DETAIL');
    a.equal(detTel.scope, 'SINGLE_TARGET');
    a.equal(detTel.requests, 1);
    a.equal(detTel.evaluatedGroups, 1);
    a.equal(detTel.processedTargets, 1);
    a.deepEqual(detTel.outcomeCounts, { COMPARED: 1 });
    a.deepEqual(detTel.divergenceCounts, { MATCH: 1 });
    a.equal(detTel.collectionStatus, 'COLLECTED');

    // 8d. Synthetic divergence: UNEXPECTED_LOSS (catalog + revoked policyIdsByRole clamp)
    await ref('memberAuthzPolicies/EMU_CLAMP_REV').set({
      schemaVersion: 'member-authz-policy-v13', id: 'EMU_CLAMP_REV', revision: 1, active: false,
      origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'EMU_SYN', issuedAt, expiresAt,
      proofKind: 'ROLE', capabilities: ['PEOPLE_DIRECTORY_READ'],
      actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
      fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state'] }
    });
    await ref('peopleDirectoryControl/current').set(dirCtrl('COMPARE', { revision: 22, catalogVersionId: 'CAT_OFF', policyIdsByRole: { DIRETOR_ADMINISTRATIVO: 'EMU_CLAMP_REV' } }));
    const lossHttp = await httpCall('/admin/pessoas/detalhe', { personId: 'T_EF_IN' });
    a.equal(lossHttp.statusCode, 200); // LEGACY stays authoritative!
    a.equal(lossHttp.logs[0].directoryCompare.divergenceCounts.UNEXPECTED_LOSS, 1);

    // 8e. Synthetic divergence: UNEXPECTED_FIELD_LOSS (catalog + active 3-field policyIdsByRole clamp)
    await ref('memberAuthzPolicies/EMU_CLAMP_REV').update({ active: true });
    await ref('peopleDirectoryControl/current').set(dirCtrl('COMPARE', { revision: 23, catalogVersionId: 'CAT_OFF', policyIdsByRole: { DIRETOR_ADMINISTRATIVO: 'EMU_CLAMP_REV' } }));
    const fieldLossHttp = await httpCall('/admin/pessoas/detalhe', { personId: 'T_EF_IN' });
    a.equal(fieldLossHttp.statusCode, 200);
    a.equal(fieldLossHttp.logs[0].directoryCompare.divergenceCounts.UNEXPECTED_FIELD_LOSS, 1);
    await ref('memberAuthzPolicies/EMU_CLAMP_REV').delete();

    // 8f. Invalid control & missing/tampered catalog -> CONFIG_OR_EXECUTION_ERROR / CONTROL_OR_CATALOG_INVALID while LEGACY returns 200
    await ref('peopleDirectoryControl/current').set(dirCtrl('COMPARE', { revision: 24, enabled: false }));
    const badEnabledHttp = await httpCall('/admin/pessoas/detalhe', { personId: 'T_EF_IN' });
    a.equal(badEnabledHttp.statusCode, 200);
    a.deepEqual(badEnabledHttp.logs[0].directoryCompare.outcomeCounts, { CONFIG_OR_EXECUTION_ERROR: 1 });
    a.deepEqual(badEnabledHttp.logs[0].directoryCompare.divergenceCounts, { EVALUATION_ERROR: 1 });
    a.deepEqual(badEnabledHttp.logs[0].directoryCompare.technicalErrorCodes, ['CONTROL_OR_CATALOG_INVALID']);

    await ref('peopleDirectoryControl/current').set(dirCtrl('COMPARE', { revision: 25, catalogVersionId: 'NO_SUCH_CAT' }));
    const badCatHttp = await httpCall('/admin/pessoas/detalhe', { personId: 'T_EF_IN' });
    a.equal(badCatHttp.statusCode, 200);
    a.deepEqual(badCatHttp.logs[0].directoryCompare.technicalErrorCodes, ['CONTROL_OR_CATALOG_INVALID']);

    const origCat = docs['institutionalRoleCompetencyCatalogs/CAT_OFF'];
    const tamperedCat = { ...origCat, versionId: 'CAT_TAMPERED', roles: structuredClone(origCat.roles) };
    tamperedCat.roles.DIRETOR_FINANCEIRO.directoryActiveMask = ['idPessoa', 'displayLabel'];
    await ref('institutionalRoleCompetencyCatalogs/CAT_TAMPERED').set(tamperedCat);
    await ref('peopleDirectoryControl/current').set(dirCtrl('COMPARE', { revision: 26, catalogVersionId: 'CAT_TAMPERED' }));
    const badHashHttp = await httpCall('/admin/pessoas/detalhe', { personId: 'T_EF_IN' });
    a.equal(badHashHttp.statusCode, 200);
    a.deepEqual(badHashHttp.logs[0].directoryCompare.technicalErrorCodes, ['CONTROL_OR_CATALOG_INVALID']);
    await ref('institutionalRoleCompetencyCatalogs/CAT_TAMPERED').delete();

    // 8g. Denied request (ended role -> HTTP 403 ACCESS_REVOKED) -> ACTOR_ONLY, processedTargets: 0, NORMAL_DENIAL, zero simulated audits
    const auditBeforeDeny = (await db.collection(ROOT ? `${ROOT}/memberAudit` : 'memberAudit').get()).size;
    await ref('peopleDirectoryControl/current').set(dirCtrl('COMPARE', { revision: 27, catalogVersionId: 'CAT_OFF' }));
    await ref('memberFunctions/VIG-001').update({ endDateReal: yesterday });
    const deniedHttp = await httpCall('/admin/pessoas/detalhe', { personId: 'T_EF_IN' });
    a.equal(deniedHttp.statusCode, 403);
    a.equal(deniedHttp.logs[0].directoryCompare.scope, 'ACTOR_ONLY');
    a.equal(deniedHttp.logs[0].directoryCompare.processedTargets, 0);
    a.deepEqual(deniedHttp.logs[0].directoryCompare.outcomeCounts, { NORMAL_DENIAL: 1 });
    a.deepEqual(deniedHttp.logs[0].directoryCompare.divergenceCounts, { NOT_EVALUATED_SAFE_LIMIT: 1 });
    const auditAfterDeny = (await db.collection(ROOT ? `${ROOT}/memberAudit` : 'memberAudit').get()).size;
    a.equal(auditAfterDeny, auditBeforeDeny, 'Denied COMPARE request must create ZERO audit records');
    await ref('memberFunctions/VIG-001').set(origFnDoc);

    // 8h. Throwing log sink never affects HTTP 200 response
    const sinkBoomHttp = await httpCall('/admin/pessoas/detalhe', { personId: 'T_EF_IN' }, { customLog: () => { throw new Error('LOG_BOOM'); } });
    a.equal(sinkBoomHttp.statusCode, 200);
    a.equal(sinkBoomHttp.body.result.data.idPessoa, 'T_EF_IN');

    // Restore control to absent (LEGACY)
    await ref('peopleDirectoryControl/current').delete();

    console.info('2C1A_EMU_METRICS', JSON.stringify({
      legacy: { reads: legRes.metrics.reads, controlReads: legRes.metrics.controlReads, totalMs: legRes.metrics.totalMs },
      compareErrorIsolated: { reads: cmpRes.metrics.reads, controlReads: cmpRes.metrics.controlReads, totalMs: cmpRes.metrics.totalMs },
      compareValid: { reads: cmpValidRes.metrics.reads, controlReads: cmpValidRes.metrics.controlReads, totalMs: cmpValidRes.metrics.totalMs },
      sectoralP7aOff: { reads: secOff.metrics.reads, controlReads: secOff.metrics.controlReads, totalMs: secOff.metrics.totalMs },
      sectoralP7aOn: { reads: secOn.metrics.reads, controlReads: secOn.metrics.controlReads, totalMs: secOn.metrics.totalMs },
      historicalMinimum: { reads: histRes.metrics.reads, controlReads: histRes.metrics.controlReads, totalMs: histRes.metrics.totalMs },
      rollbackLegacy: { reads: rbRes.metrics.reads, controlReads: rbRes.metrics.controlReads, totalMs: rbRes.metrics.totalMs },
      series: {
        legacyUniform: benchLegacyUniform,
        legacyMixed: benchLegacyMixed,
        compareUniform: benchCompareUniform,
        compareMixed: benchCompareMixed,
        sectoralP7aOffUniform: benchSecOffUniform,
        sectoralP7aOffMixed: benchSecOffMixed,
        sectoralP7aOnMixed: benchSecOnMixed,
        rollbackMixed: benchRollbackMixed
      }
    }));
  } finally {
    await db.terminate();
  }
});
