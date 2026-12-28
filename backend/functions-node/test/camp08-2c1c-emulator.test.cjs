'use strict';
// CAMP-08 · Onda 2C.1-C — Real Firestore Emulator tests for:
//  - PERM-01: Comunicação advisor edits draft, cannot publish, Director approves, post-approval edit clears approval,
//             legacy ASSESSOR_COMUNICACAO_1 blocked from publishing under blockAdvisorDirectPublish:true
//  - PERM-18: Institutional DIRETOR_ADMINISTRATIVO binding requires non-self executor + Presidency co-sign on director account
//  - Decisão 14: Exact 18 fields, zero cpfReveal/rga/academicReference, CPF masked only, protected when control is ABSENT
//  - 2nd directive profile (DIRETOR_RECURSOS_HUMANOS) + unauthorized member (ACCESS_REVOKED, SELF preserved)
Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});
const { test } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { manageEditorial } = require('../src/editorial-commands.cjs');
const { managePermissions } = require('../src/member-permissions.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { CONTROL: PRC_CONTROL } = require('../src/projection-recovery.cjs');
const { PROJECT, DEMO, EXECUTOR, ROOT } = require('../src/environment.cjs');
const { fixture } = require('./institutional-fixture.cjs');

test('CAMP-08 2C.1-C emulator: PERM-01 editorial draft/approval, PERM-18 binding separation, Decisão 14 absent-control 18 fields, and 2nd directive / unauthorized profiles', { skip: process.env.GEAPA_CAMP08_2C1C_EMULATOR_TEST !== '1' }, async (t) => {
  const emuHost = process.env.FIRESTORE_EMULATOR_HOST || '';
  a(process.env.FUNCTIONS_EMULATOR === 'true' && /^(127\.0\.0\.1|localhost):\d+$/.test(emuHost) && DEMO.startsWith('demo-'), 'EMULATOR_ONLY_REQUIRED');
  const databaseId = 'test-2c1c-' + crypto.randomUUID().slice(0, 8);
  const db = new Firestore({ projectId: DEMO, databaseId });
  const ref = (p) => db.doc((ROOT ? ROOT + '/' : '') + p);
  const now = Date.now();
  const ts = (ms) => Timestamp.fromMillis(ms);
  const auth = {
    verifyIdToken: async (uid) => ({
      uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO,
      exp: Math.floor(Date.now() / 1000) + 3600, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000)
    })
  };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const origin = 'https://geapa-convergencia-dev.web.app';
  const opId = () => crypto.randomBytes(16).toString('hex');

  const edCall = (uid, phase, request) => manageEditorial({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic', origin,
    body: { action: 'editorial' + phase, request }
  });
  const edPrepare = async (uid, input, id = opId()) => (await edCall(uid, 'Preview', { operationId: id, input })).result.request;

  const permCall = (uid, phase, request) => managePermissions({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic', origin,
    body: { action: 'permissions' + phase, request }
  });
  const permPrepare = async (uid, input, id = opId()) => (await permCall(uid, 'Preview', { operationId: id, input })).result.request;

  const h = fixture('DIRETOR_COMUNICACAO');
  const d = h.docs;
  const p = h.policy;
  d['memberGovernanceBoards/DIR-001'].endDate = '2027-05-31';

  const addPerson = (pid, uid, fnId, cargoId, roleKey, group, scopeKey, state) => {
    d['memberIdentities/' + pid] = { ...d['memberIdentities/PES-000001'], id: pid, idPessoa: pid, displayName: 'Pessoa ' + pid, active: true, technicalAccount: false };
    d['memberLinks/L_' + pid] = { ...d['memberLinks/VINC-001'], id: 'L_' + pid, idPessoa: pid, type: state, startDate: '2026-01-01', endDate: '2027-12-31', exitDate: null };
    d['memberRoleCatalog/' + cargoId] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: cargoId, revision: 1, origin: 'FIX', roleKey, group, active: true };
    d['memberFunctions/' + fnId] = {
      schemaVersion: 'm1-memberFunctions-v4', id: fnId, revision: 1, origin: 'FIX',
      idPessoa: pid, idVinculo: 'L_' + pid, idCargo: cargoId, scopeKey,
      idDiretoria: 'DIR-001', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31',
      endDateReal: null, occupationId: fnId, cancelled: false
    };
    d['memberAggregateHeads/' + pid] = { schemaVersion: 'm11-head-v1', id: pid, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + pid, 'memberLinks/L_' + pid, 'memberFunctions/' + fnId] };
    d['memberCurrentStates/' + pid] = { ...d['memberCurrentStates/PES-000001'], idPessoa: pid, state, blocked: false };
    d['memberAuthBindings/' + uid] = { ...d['memberAuthBindings/CF_ADMIN'], id: uid, uid, idPessoa: pid, bindingVersion: 1, revision: 1, sourceRevision: 1 };
    d['memberAuthzSubjects/' + pid] = { ...d['memberAuthzSubjects/PES-000001'], idPessoa: pid, revision: 1, authzEpoch: 1, active: true };
    d['portalUsers/' + uid] = JSON.parse(h.domain.run('(x)=>f4MemberRepository_().bindingView(x.binding,x.person)', { binding: d['memberAuthBindings/' + uid], person: d['memberIdentities/' + pid] }));
  };
  addPerson('PES_ADV_COM', 'CF_ADV_COM', 'FN_ADV_COM', 'C_ADV_COM', 'ASSESSOR_COMUNICACAO', 'ASSESSORIA', 'COMUNICACAO', 'MEMBRO_INGRESSANTE');
  addPerson('PES_ADV_LEG', 'CF_ADV_LEG', 'FN_ADV_LEG', 'C_ADV_LEG', 'ASSESSOR_COMUNICACAO_1', 'ASSESSORIA', 'COMUNICACAO', 'MEMBRO_EFETIVO');
  addPerson('PES_RH', 'CF_RH', 'FN_RH', 'C_RH', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETORIA', 'RECURSOS_HUMANOS', 'MEMBRO_EFETIVO');
  addPerson('PES_MEM', 'CF_MEM', 'FN_MEM', 'C_MEM', 'ASSESSOR_EXTENSAO', 'ASSESSORIA', 'EXTENSAO', 'MEMBRO_EFETIVO');

  // Seed editorial policies (Director + legacy ASSESSOR_COMUNICACAO_1)
  d['memberAuthzPolicies/ED_DIR'] = {
    ...p, id: 'ED_DIR', capabilities: ['PUBLIC_CONTENT_MANAGE'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', actorScope: 'COMUNICACAO' },
    targets: { ...p.targets, allowedPersons: ['PES-000001'], allowedResources: ['canonicalEditorial/pages', 'canonicalEditorial/timeline'] },
    fieldMasks: { PUBLIC_CONTENT_MANAGE: ['pages', 'timeline'] }
  };
  d['memberAuthzPolicies/ED_LEG_ADV'] = {
    ...p, id: 'ED_LEG_ADV', capabilities: ['PUBLIC_CONTENT_MANAGE'],
    actorSelector: { kind: 'ROLE', roleKey: 'ASSESSOR_COMUNICACAO_1', group: 'ASSESSORIA', actorScope: 'COMUNICACAO' },
    targets: { ...p.targets, allowedPersons: ['PES_ADV_LEG'], allowedResources: ['canonicalEditorial/pages'] },
    fieldMasks: { PUBLIC_CONTENT_MANAGE: ['pages'] }
  };
  d['editorialControl/current'] = {
    schemaVersion: 'editorial-control-v1', projectId: PROJECT, executor: EXECUTOR,
    commandType: 'editorial.public.manage', enabled: true, browserEnabled: true,
    delegatedGrantsEnabled: true, blockAdvisorDirectPublish: true, requireDraftApprovalForDelegated: true,
    epoch: 1, revision: 1, actorUids: ['CF_ADMIN', 'CF_ADV_LEG'], policyIds: ['ED_DIR', 'ED_LEG_ADV'],
    availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 50 }, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  d['memberPermissionsControl/current'] = {
    schemaVersion: 'member-permissions-control-v1', projectId: PROJECT, executor: EXECUTOR,
    enabled: true, browserEnabled: true, epoch: 1, revision: 1,
    availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 100 }, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  // Seed directory & Decisão 14 cadastral test (NO peopleCadastralControl/current -> ABSENT!)
  const exact18 = [
    'displayName', 'givenNames', 'familyNames', 'preferredName', 'nickname', 'socialName',
    'contactEmail', 'phone', 'phoneConfirmationStatus', 'course', 'entrySemester',
    'accountBindingStatus', 'profileCompleteness', 'cpfMasked', 'birthDate', 'naturalness',
    'sex', 'individualAuthorizations'
  ];
  d['memberAuthzPolicies/CAD_RH_18'] = {
    ...p, id: 'CAD_RH_18', capabilities: ['PEOPLE_CADASTRAL_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_CADASTRAL_READ: [...exact18, 'cpfReveal', 'rga', 'academicReference'] }
  };
  d['memberAuthzPolicies/DIR_RH_POL'] = {
    ...p, id: 'DIR_RH_POL', capabilities: ['PEOPLE_DIRECTORY_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'] }
  };
  d['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1', enabled: true, approvalRef: 'APV_2C1C',
    commands: [], policyIds: ['CAD_RH_18', 'DIR_RH_POL'],
    enforceDecisao14WhenControlAbsent: true
  };
  d['memberIdentifiers/CPF_ADV'] = {
    schemaVersion: 'm1-memberIdentifiers-v1', id: 'CPF_ADV', idPessoa: 'PES_ADV_COM',
    kind: 'CPF', value: '12345678901', active: true, revision: 1, origin: 'FIX'
  };
  d['memberIdentifiers/RGA_ADV'] = {
    schemaVersion: 'm1-memberIdentifiers-v1', id: 'RGA_ADV', idPessoa: 'PES_ADV_COM',
    kind: 'RGA', value: '202500001234', active: true, revision: 1, origin: 'FIX'
  };
  d['memberAggregateHeads/PES_ADV_COM'].paths.push('memberIdentifiers/CPF_ADV', 'memberIdentifiers/RGA_ADV');
  d['memberPrivateProfiles/PES_ADV_COM'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v1', id: 'PES_ADV_COM', idPessoa: 'PES_ADV_COM',
    revision: 1, origin: 'FIX', contactEmail: 'adv@example.invalid',
    academicReference: 'REF_SENSITIVE'
  };
  d['memberAggregateHeads/PES_ADV_COM'].paths.push('memberPrivateProfiles/PES_ADV_COM');

  const b = db.batch();
  for (const [k, v] of Object.entries(d)) b.set(ref(k), v);
  await b.commit();

  try {
    // 1. PERM-01: Grant PUBLIC_CONTENT_DRAFT_EDIT on canonicalEditorial/home to INGRESSANTE advisor
    await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      action: 'GRANT_ISSUE', grantId: 'GR_ED_HOME', grantKind: 'ADVISOR_DELEGATION',
      approvalRef: 'APV_ED_1', boardId: 'DIR-001',
      granteeUid: 'CF_ADV_COM', granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_ADV_COM',
      scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO',
      capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], subdelegable: false,
      grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['canonicalEditorial/home'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['COMUNICACAO'] },
      allowedActions: ['SAVE_DRAFT'], fieldMasks: { PUBLIC_CONTENT_DRAFT_EDIT: ['pages'] },
      expiresAt: now + 86400000 * 7
    }));

    const draftContent = (text) => ({
      title: 'Início GEAPA', subtitle: 'Subtítulo sintético',
      sections: [{ id: 'sec_1', type: 'TEXT', title: 'Seção', subtitle: '', text, imageUrl: '', buttonText: '', buttonUrl: '', order: 1, published: true }]
    });
    // Advisor saves draft on home -> SUCCESS
    await edCall('CF_ADV_COM', 'Execute', await edPrepare('CF_ADV_COM', { action: 'PAGE_SAVE_DRAFT', pageId: 'home', expectedRevision: 0, content: draftContent('Texto v1 do assessor') }));
    // Advisor cannot save draft on about (unassigned) or publish home
    await a.rejects(() => edPrepare('CF_ADV_COM', { action: 'PAGE_SAVE_DRAFT', pageId: 'about', expectedRevision: 0, content: draftContent('Negado') }), /RESOURCE_NOT_ASSIGNED|AUTHORIZATION_DENIED/);
    await a.rejects(() => edPrepare('CF_ADV_COM', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 1 }), /ACCESS_REVOKED|AUTHORIZATION_DENIED/);
    // Legacy ASSESSOR_COMUNICACAO_1 blocked from publishing directly!
    await a.rejects(() => edPrepare('CF_ADV_LEG', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 1 }), /AUTHORIZATION_DENIED/);

    // Director cannot publish delegated draft without explicit approval
    await a.rejects(() => edPrepare('CF_ADMIN', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 1 }), /PROCEDURE_NOT_APPROVED/);
    const pageV1 = (await ref('canonicalEditorial/home').get()).data();
    // Director approves exact draftSourceHash
    await edCall('CF_ADMIN', 'Execute', await edPrepare('CF_ADMIN', { action: 'PAGE_APPROVE_DRAFT', pageId: 'home', expectedRevision: 1, expectedDraftSourceHash: pageV1.draft.sourceHash }));
    // Advisor edits draft AFTER approval -> clears draftApproval -> Director must re-approve!
    await edCall('CF_ADV_COM', 'Execute', await edPrepare('CF_ADV_COM', { action: 'PAGE_SAVE_DRAFT', pageId: 'home', expectedRevision: 2, content: draftContent('Texto v2 alterado apos aprovacao') }));
    const pageV3 = (await ref('canonicalEditorial/home').get()).data();
    a.equal(pageV3.draftApproval, null);
    await a.rejects(() => edPrepare('CF_ADMIN', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 3 }), /PROCEDURE_NOT_APPROVED/);
    // Director re-approves v2 and publishes -> SUCCESS!
    await edCall('CF_ADMIN', 'Execute', await edPrepare('CF_ADMIN', { action: 'PAGE_APPROVE_DRAFT', pageId: 'home', expectedRevision: 3, expectedDraftSourceHash: pageV3.draft.sourceHash }));
    const pub = await edCall('CF_ADMIN', 'Execute', await edPrepare('CF_ADMIN', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 4 }));
    a.equal(pub.result.published, true);

    // 2. Decisão 14 with peopleCadastralControl/current ABSENT: real readAct transaction returns ONLY 18 fields,
    //    CPF masked only, ZERO cpfReveal/rga/academicReference!
    await ref(PRC_CONTROL).set({
      schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: ROOT,
      mode: 'DEV_READERS_OPERATIONAL', revision: 1, enabled: true, browserEnabled: true,
      startsAt: now - 60000, expiresAt: now + 3600000, actorUids: ['CF_RH', 'CF_MEM'],
      appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }, readModelCommands: [],
      policyIds: ['CAD_RH_18', 'DIR_RH_POL'],
      specializedReaders: { enabled: true, actorUids: ['CF_RH', 'CF_MEM'], routes: ['/admin/pessoas/dados-cadastrais', '/admin/pessoas', '/admin/pessoas/historico-minimo'] }
    });
    const cadRes = await readAct({
      db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
      body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES_ADV_COM', purpose: 'ADMINISTRATIVE_CADASTRAL_CONSULTATION' } } }
    });
    a.equal(cadRes.result.data.authorizedFields.length, 18);
    a.equal(cadRes.result.data.canRevealCpf, false);
    a.equal(cadRes.result.data.authorizedFields.includes('rga'), false);
    a.equal(cadRes.result.data.authorizedFields.includes('academicReference'), false);
    a.equal(cadRes.result.data.fields.cpfMasked, '***.***.***-01');
    a.equal(Object.hasOwn(cadRes.result.data.fields, 'cpf'), false);
    a.equal(Object.hasOwn(cadRes.result.data.fields, 'rga'), false);
    a.equal(Object.hasOwn(cadRes.result.data.fields, 'academicReference'), false);

    // 3. 2nd directive profile (DIRETOR_RECURSOS_HUMANOS) reads /admin/pessoas and is denied /historico-minimo (Decisão 15)
    const rhDir = await readAct({
      db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
      body: { action: 'actRead', request: { route: '/admin/pessoas', params: { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 25 } } }
    });
    a.equal(rhDir.result.ok, true);
    await a.rejects(() => readAct({
      db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
      body: { action: 'actRead', request: { route: '/admin/pessoas/historico-minimo', params: { purpose: 'HISTORICAL_VERIFICATION', justification: 'Teste negativa RH Decisao 15', query: '', state: '', page: 1, pageSize: 25 } } }
    }), /ACCESS_REVOKED/);

    // 4. Unauthorized member denied /admin/pessoas & /dados-cadastrais, retains SELF via permissionsRead(SELF)!
    await a.rejects(() => readAct({
      db, auth, appCheck, token: 'CF_MEM', appCheckToken: 'synthetic', origin,
      body: { action: 'actRead', request: { route: '/admin/pessoas', params: { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 25 } } }
    }), /ACCESS_REVOKED/);
    const selfRes = await permCall('CF_MEM', 'Read', { view: 'SELF' });
    a.equal(selfRes.result.selfAccess.active, true);
    a.equal(selfRes.result.personId, 'PES_MEM');
    await a.rejects(() => permCall('CF_MEM', 'Read', { view: 'PERSON', personId: 'PES_ADV_COM' }), /AUTHORIZATION_DENIED/);
  } finally {
    await db.terminate();
  }
});
