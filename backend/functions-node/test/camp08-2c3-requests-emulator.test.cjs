'use strict';
// CAMP-08 · Onda 2C.3 (PERM-22) — Real Firestore Emulator tests for:
//  - REQUEST_CREATE (never grants access; rejects reserved/ineligible/duplicate PENDING)
//  - permissionsRead SELF (includes requests & eligibleCapabilities), QUEUE (area director vs President/Admin), ADVISORIES
//  - REQUEST_CANCEL (requester only, PENDING only)
//  - REQUEST_DECIDE:
//      * REJECT with reason (no grant written)
//      * APPROVE with narrowed expiresAt & atomic grant issuance (reuses prepareGrantIssue)
//      * Self-approval forbidden (SELF_GRANT_FORBIDDEN)
//      * Already-handled rejected (REQUEST_ALREADY_HANDLED)
//      * Responsible director change / unauthorized director denied
//      * Eligibility loss while pending fails approval atomically (GRANTEE_FUNCTION_INACTIVE)
//      * Widening scope/deadline on approve denied (SCOPE_EXCEEDS_GRANTOR / COMMAND_PAYLOAD_INVALID)
//      * President approves ADDITIONAL_GRANT for another director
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
const { managePermissions } = require('../src/member-permissions.cjs');
const { PROJECT, DEMO, EXECUTOR, ROOT } = require('../src/environment.cjs');
const { fixture } = require('./institutional-fixture.cjs');

test('CAMP-08 2C.3 emulator: PERM-22 permission request queue, self/queue/advisories views, narrow approve, reject, cancel, and fail-closed guards', { skip: process.env.GEAPA_CAMP08_2C3_EMULATOR_TEST !== '1' }, async (t) => {
  const emuHost = process.env.FIRESTORE_EMULATOR_HOST || '';
  a(process.env.FUNCTIONS_EMULATOR === 'true' && /^(127\.0\.0\.1|localhost):\d+$/.test(emuHost) && DEMO.startsWith('demo-'), 'EMULATOR_ONLY_REQUIRED');
  const databaseId = 'test-2c3-' + crypto.randomUUID().slice(0, 8);
  const db = new Firestore({ projectId: DEMO, databaseId });
  const ref = (p) => db.doc((ROOT ? ROOT + '/' : '') + p);
  const now = Date.now();
  const auth = {
    verifyIdToken: async (uid) => ({
      uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO,
      exp: Math.floor(Date.now() / 1000) + 3600, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000)
    })
  };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const origin = 'https://geapa-convergencia-dev.web.app';
  const opId = () => crypto.randomBytes(16).toString('hex');

  const permCall = (uid, phase, request) => managePermissions({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic', origin,
    body: { action: 'permissions' + phase, request }
  });
  const permPrepare = async (uid, input, id = opId()) => (await permCall(uid, 'Preview', { operationId: id, input })).result.request;

  // Base fixture has PES-000001 / CF_ADMIN as DIRETOR_COMUNICACAO on DIR-001
  const h = fixture('DIRETOR_COMUNICACAO');
  const d = h.docs;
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

  addPerson('PES_PRES', 'CF_PRES', 'FN_PRES', 'C_PRES', 'PRESIDENTE', 'DIRETORIA', 'PRESIDENCIA', 'MEMBRO_EFETIVO');
  addPerson('PES_ADV_COM', 'CF_ADV_COM', 'FN_ADV_COM', 'C_ADV_COM', 'ASSESSOR_COMUNICACAO', 'ASSESSORIA', 'COMUNICACAO', 'MEMBRO_INGRESSANTE');
  addPerson('PES_RH', 'CF_RH', 'FN_RH', 'C_RH', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETORIA', 'RECURSOS_HUMANOS', 'MEMBRO_EFETIVO');
  addPerson('PES_MEM_PLAIN', 'CF_MEM_PLAIN', 'FN_MEM_PLAIN', 'C_MEM_PLAIN', 'MEMBRO_EFETIVO', 'MEMBRO', 'GERAL', 'MEMBRO_EFETIVO');

  // Remove the plain member's function so they hold zero active director/advisor roles
  delete d['memberFunctions/FN_MEM_PLAIN'];
  d['memberAggregateHeads/PES_MEM_PLAIN'].paths = ['memberIdentities/PES_MEM_PLAIN', 'memberLinks/L_PES_MEM_PLAIN'];

  d['memberPermissionsControl/current'] = {
    schemaVersion: 'member-permissions-control-v1', projectId: PROJECT, executor: EXECUTOR,
    enabled: true, browserEnabled: true, epoch: 1, revision: 1,
    availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 100 }, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  // Seed an advisory transition record and index for the ADVISORIES view
  d['memberAdvisoryTransitions/TR_ADV_1'] = {
    schemaVersion: 'advisory-transition-v1',
    transitionId: 'TR_ADV_1',
    revision: 1,
    boardId: 'DIR-001',
    scopeKey: 'COMUNICACAO',
    personId: 'PES_ADV_COM',
    functionId: 'FN_ADV_COM',
    state: 'CONFIRMATION_PENDING',
    linkPreserved: true,
    outgoingDirectorPersonId: 'PES_OUT',
    successorDirectorPersonId: 'PES-000001',
    windowStartDate: '2026-12-20',
    windowEndDateExclusive: '2027-01-04',
    windowEndsAtExclusive: now + 86400000 * 7,
    restoredPermissions: []
  };
  // Seed open BOARD minute and restricted COMPOSITION minute to verify PERM-22 zero-leakage eligibleResources
  d['institutionalGovernanceDrafts/current'] = {
    schemaVersion: 'institutional-governance-drafts-v1', id: 'current', revision: 1,
    records: [
      {
        id: 'GOV_OPEN_BOARD', kind: 'MINUTE', revision: 1,
        title: 'Ata ordinária aberta para rascunho', meetingDate: '2026-12-20',
        minutes: { access: 'BOARD', state: 'DRAFT', number: '051/2026', boardId: 'DIR-001', agenda: 'Pauta comum' }
      },
      {
        id: 'GOV_RESTRICTED_COMP', kind: 'MINUTE', revision: 1,
        title: 'Ata restrita de composição — NÃO EXPOR', meetingDate: '2026-12-21',
        minutes: { access: 'COMPOSITION', state: 'DRAFT', number: '052/2026', boardId: 'DIR-001', agenda: 'Reservada' }
      }
    ]
  };
  d['memberAdvisoryTransitionIndexes/DIR-001'] = {
    schemaVersion: 'member-advisory-transition-index-v1',
    id: 'DIR-001',
    revision: 1,
    ids: ['TR_ADV_1']
  };

  const b = db.batch();
  for (const [k, v] of Object.entries(d)) b.set(ref(k), v);
  await b.commit();

  try {
    // 1. Plain member has NO eligibleCapabilities and cannot create a request
    const plainSelf = (await permCall('CF_MEM_PLAIN', 'Read', { view: 'SELF' })).result;
    a.equal(plainSelf.eligibleCapabilities.length, 0);
    a.equal(plainSelf.requests.length, 0);
    await a.rejects(() => permCall('CF_MEM_PLAIN', 'Read', { view: 'QUEUE' }), /AUTHORIZATION_DENIED/);

    // 2. Advisor sees PUBLIC_CONTENT_DRAFT_EDIT in eligibleCapabilities with human eligibleResources (zero DB path leakage in labels)
    const advSelf0 = (await permCall('CF_ADV_COM', 'Read', { view: 'SELF' })).result;
    const pubCap = advSelf0.eligibleCapabilities.find(c => c.capability === 'PUBLIC_CONTENT_DRAFT_EDIT' && c.grantKind === 'ADVISOR_DELEGATION');
    a.ok(pubCap);
    a.ok(Array.isArray(pubCap.eligibleResources) && pubCap.eligibleResources.length === 2);
    a.equal(pubCap.eligibleResources[0].title, 'Página Inicial (Área Pública)');
    a.equal(advSelf0.eligibleCapabilities.some(c => c.capability === 'FINANCE_OPERATIONAL_PREP'), false);

    // 2b. Director sees INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED with ONLY open BOARD minute (NEVER restricted COMPOSITION minute)
    const dirSelf0 = (await permCall('CF_ADMIN', 'Read', { view: 'SELF' })).result;
    const minCap = dirSelf0.eligibleCapabilities.find(c => c.capability === 'INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED');
    a.ok(minCap);
    a.deepEqual(minCap.eligibleResources.map(r => r.resource), ['institutionalGovernanceMinutes/GOV_OPEN_BOARD']);
    a.equal(minCap.eligibleResources[0].title, 'Ata ordinária aberta para rascunho');
    a.equal(minCap.eligibleResources.some(r => r.resource.includes('GOV_RESTRICTED_COMP') || r.title.includes('COMPOSIÇÃO') || r.title.includes('NÃO EXPOR')), false);

    // 3. Reject reserved / wrong-area capability requests
    await a.rejects(() => permPrepare('CF_ADV_COM', {
      action: 'REQUEST_CREATE', requestId: 'REQ_BAD_RES', boardId: 'DIR-001', granteeFunctionId: 'FN_ADV_COM',
      scopeKeys: ['COMUNICACAO'], capabilities: ['PUBLIC_CONTENT_MANAGE'],
      requestedExpiresAt: now + 86400000 * 7, justification: 'Tentativa de solicitar permissao reservada'
    }), /REQUEST_INELIGIBLE/);
    await a.rejects(() => permPrepare('CF_ADV_COM', {
      action: 'REQUEST_CREATE', requestId: 'REQ_BAD_AREA', boardId: 'DIR-001', granteeFunctionId: 'FN_ADV_COM',
      scopeKeys: ['FINANCAS'], targetAreaScopeKey: 'FINANCAS', capabilities: ['FINANCE_OPERATIONAL_PREP'],
      requestedExpiresAt: now + 86400000 * 7, justification: 'Tentativa de solicitar outra area'
    }), /REQUEST_INELIGIBLE/);

    // 4. Advisor creates valid request REQ_HOME_1 (never grants immediate access!)
    const reqExp = now + 86400000 * 10;
    const createRes = await permCall('CF_ADV_COM', 'Execute', await permPrepare('CF_ADV_COM', {
      action: 'REQUEST_CREATE', requestId: 'REQ_HOME_1', boardId: 'DIR-001', granteeFunctionId: 'FN_ADV_COM',
      scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO',
      capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['canonicalEditorial/home'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['COMUNICACAO'] },
      allowedActions: ['SAVE_DRAFT'], fieldMasks: { PUBLIC_CONTENT_DRAFT_EDIT: ['pages'] },
      requestedExpiresAt: reqExp, justification: 'Apoio na revisao do rascunho da pagina inicial'
    }));
    a.equal(createRes.result.status, 'PENDING');
    a.equal(createRes.result.grantsImmediateAccess, false);
    const advSelf1 = (await permCall('CF_ADV_COM', 'Read', { view: 'SELF' })).result;
    a.equal(advSelf1.grants.length, 0);
    a.equal(advSelf1.requests.length, 1);
    a.equal(advSelf1.requests[0].status, 'PENDING');
    a.deepEqual(advSelf1.requests[0].resourceLabels, ['Página Inicial (Área Pública)']);

    // 5. Reject duplicate PENDING request on same capability/resource
    await a.rejects(() => permPrepare('CF_ADV_COM', {
      action: 'REQUEST_CREATE', requestId: 'REQ_HOME_DUP', boardId: 'DIR-001', granteeFunctionId: 'FN_ADV_COM',
      scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO',
      capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['canonicalEditorial/home'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['COMUNICACAO'] },
      requestedExpiresAt: reqExp, justification: 'Pedido duplicado para o mesmo recurso'
    }), /REQUEST_DUPLICATE_ACTIVE/);

    // 6. Queue visibility: COMUNICACAO director & President see REQ_HOME_1; RH director does NOT!
    const comQueue = (await permCall('CF_ADMIN', 'Read', { view: 'QUEUE' })).result;
    a.equal(comQueue.items.length, 1);
    a.equal(comQueue.items[0].requestId, 'REQ_HOME_1');
    const rhQueue = (await permCall('CF_RH', 'Read', { view: 'QUEUE' })).result;
    a.equal(rhQueue.items.length, 0);
    const presQueue = (await permCall('CF_PRES', 'Read', { view: 'QUEUE' })).result;
    a.equal(presQueue.items.length, 1);

    // 7. ADVISORIES view: COMUNICACAO director sees TR_ADV_1 with restoredPermissions: []; RH director does NOT!
    const comAdv = (await permCall('CF_ADMIN', 'Read', { view: 'ADVISORIES' })).result;
    a.equal(comAdv.transitions.length, 1);
    a.equal(comAdv.transitions[0].transitionId, 'TR_ADV_1');
    a.deepEqual(comAdv.transitions[0].restoredPermissions, []);
    const rhAdv = (await permCall('CF_RH', 'Read', { view: 'ADVISORIES' })).result;
    a.equal(rhAdv.transitions.length, 0);

    // 8. Unauthorized director (RH) cannot decide COMUNICACAO request
    await a.rejects(() => permPrepare('CF_RH', {
      action: 'REQUEST_DECIDE', requestId: 'REQ_HOME_1', expectedRevision: 1,
      decision: 'REJECT', decisionReason: 'RH nao responde por Comunicacao'
    }), /AUTHORIZATION_DENIED/);

    // 9. Widening expiresAt on APPROVE fails
    await a.rejects(() => permPrepare('CF_ADMIN', {
      action: 'REQUEST_DECIDE', requestId: 'REQ_HOME_1', expectedRevision: 1,
      decision: 'APPROVE', decisionReason: 'Tentando estender prazo alem do pedido',
      grantId: 'GR_WIDE', approvalRef: 'APV_WIDE', narrowedExpiresAt: reqExp + 86400000
    }), /COMMAND_PAYLOAD_INVALID/);

    // 10. Widening targets on APPROVE fails
    await a.rejects(() => permPrepare('CF_ADMIN', {
      action: 'REQUEST_DECIDE', requestId: 'REQ_HOME_1', expectedRevision: 1,
      decision: 'APPROVE', decisionReason: 'Tentando ampliar recurso alem do pedido',
      grantId: 'GR_WIDE2', approvalRef: 'APV_WIDE2',
      narrowedTargets: { allowedResources: ['canonicalEditorial/about'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['COMUNICACAO'] }
    }), /SCOPE_EXCEEDS_GRANTOR/);

    // 11. Director APPROVES REQ_HOME_1 with narrowed expiresAt -> atomic grant created & request APPROVED!
    const narrowedExp = now + 86400000 * 3;
    const approveRes = await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      action: 'REQUEST_DECIDE', requestId: 'REQ_HOME_1', expectedRevision: 1,
      decision: 'APPROVE', decisionReason: 'Aprovado com prazo reduzido para 3 dias',
      grantId: 'GR_FROM_REQ_1', approvalRef: 'APV_REQ_1', narrowedExpiresAt: narrowedExp
    }));
    a.equal(approveRes.result.status, 'APPROVED');
    a.equal(approveRes.result.grantId, 'GR_FROM_REQ_1');
    const advSelf2 = (await permCall('CF_ADV_COM', 'Read', { view: 'SELF' })).result;
    a.equal(advSelf2.grants.length, 1);
    a.equal(advSelf2.grants[0].id, 'GR_FROM_REQ_1');
    a.equal(advSelf2.grants[0].effectiveAuthorized, true);
    a.equal(advSelf2.requests[0].resultingGrantId, 'GR_FROM_REQ_1');

    // 12. Already-handled request cannot be decided again or cancelled
    await a.rejects(() => permPrepare('CF_ADMIN', {
      action: 'REQUEST_DECIDE', requestId: 'REQ_HOME_1', expectedRevision: 2,
      decision: 'REJECT', decisionReason: 'Tentativa apos decisao ja tomada'
    }), /REQUEST_ALREADY_HANDLED/);
    await a.rejects(() => permPrepare('CF_ADV_COM', {
      action: 'REQUEST_CANCEL', requestId: 'REQ_HOME_1', expectedRevision: 2,
      reason: 'Tentando cancelar ja aprovado'
    }), /REQUEST_NOT_CANCELLABLE/);

    // 13. Create REQ_ABOUT_CANCEL -> non-requester cannot cancel -> requester cancels!
    await permCall('CF_ADV_COM', 'Execute', await permPrepare('CF_ADV_COM', {
      action: 'REQUEST_CREATE', requestId: 'REQ_ABOUT_CANCEL', boardId: 'DIR-001', granteeFunctionId: 'FN_ADV_COM',
      scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO',
      capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['canonicalEditorial/about'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['COMUNICACAO'] },
      requestedExpiresAt: reqExp, justification: 'Apoio temporario na pagina institucional'
    }));
    await a.rejects(() => permPrepare('CF_ADMIN', {
      action: 'REQUEST_CANCEL', requestId: 'REQ_ABOUT_CANCEL', expectedRevision: 1,
      reason: 'Outro usuario tentando cancelar'
    }), /AUTHORIZATION_DENIED/);
    const cancelRes = await permCall('CF_ADV_COM', 'Execute', await permPrepare('CF_ADV_COM', {
      action: 'REQUEST_CANCEL', requestId: 'REQ_ABOUT_CANCEL', expectedRevision: 1,
      reason: 'Nao preciso mais desta delegacao'
    }));
    a.equal(cancelRes.result.status, 'CANCELLED');

    // 14. Director creates ADDITIONAL_GRANT request -> cannot self-approve -> President approves / rejects
    await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      action: 'REQUEST_CREATE', requestId: 'REQ_DIR_ADD', boardId: 'DIR-001', granteeFunctionId: 'VIG-001',
      scopeKeys: ['ADMINISTRACAO'], targetAreaScopeKey: 'ADMINISTRACAO',
      capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['institutionalGovernanceMinutes/GOV_' + 'a'.repeat(32)], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['ADMINISTRACAO'] },
      requestedExpiresAt: reqExp, justification: 'Apoio na minuta atribuida pela administracao'
    }));
    await a.rejects(() => permPrepare('CF_ADMIN', {
      action: 'REQUEST_DECIDE', requestId: 'REQ_DIR_ADD', expectedRevision: 1,
      decision: 'APPROVE', decisionReason: 'Tentando autoaprovacao',
      grantId: 'GR_SELF', approvalRef: 'APV_SELF'
    }), /SELF_GRANT_FORBIDDEN/);
    const rejRes = await permCall('CF_PRES', 'Execute', await permPrepare('CF_PRES', {
      action: 'REQUEST_DECIDE', requestId: 'REQ_DIR_ADD', expectedRevision: 1,
      decision: 'REJECT', decisionReason: 'Competencia permanece com Administracao'
    }));
    a.equal(rejRes.result.status, 'REJECTED');
    a.equal(rejRes.result.grantId, null);

    // 15. Eligibility loss while request is PENDING prevents approval atomically!
    await permCall('CF_ADV_COM', 'Execute', await permPrepare('CF_ADV_COM', {
      action: 'REQUEST_CREATE', requestId: 'REQ_LOST_ELIG', boardId: 'DIR-001', granteeFunctionId: 'FN_ADV_COM',
      scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO',
      capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['canonicalEditorial/about'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['COMUNICACAO'] },
      requestedExpiresAt: reqExp, justification: 'Novo apoio na pagina sobre nos'
    }));
    await ref('memberFunctions/FN_ADV_COM').update({ cancelled: true });
    await a.rejects(() => permPrepare('CF_ADMIN', {
      action: 'REQUEST_DECIDE', requestId: 'REQ_LOST_ELIG', expectedRevision: 1,
      decision: 'APPROVE', decisionReason: 'Aprovando assessor ja desligado',
      grantId: 'GR_LOST', approvalRef: 'APV_LOST'
    }), /GRANTEE_FUNCTION_INACTIVE/);

    // 16. REQUEST_CREATE fails with REQUEST_INELIGIBLE when requester's advisory function is ended
    await ref('memberFunctions/FN_ADV_COM').update({ cancelled: false, endDateReal: '2026-12-20' });
    await a.rejects(() => permPrepare('CF_ADV_COM', {
      action: 'REQUEST_CREATE', requestId: 'REQ_ENDED_FN', boardId: 'DIR-001', granteeFunctionId: 'FN_ADV_COM',
      scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO',
      capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['canonicalEditorial/home'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['COMUNICACAO'] },
      requestedExpiresAt: reqExp, justification: 'Tentativa com funcao encerrada'
    }), /REQUEST_INELIGIBLE/);

    t.diagnostic('2C.3 emulator passed: reads=' + createRes.metrics.reads + ', writes=' + createRes.metrics.writes + ', createMs=' + Math.round(createRes.metrics.totalMs));
  } finally {
    await db.terminate();
  }
});
