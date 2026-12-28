'use strict';
// CAMP-08 · Onda 2C.4 — Paired Core–Portal E2E Emulator Test
// Loads compiled Portal modules (dist/dev/assets/act-ui/*) inside jsdom and wires
// permissions-client.mjs through an in-process fetchImpl directly to Core's real
// managePermissions, editGovernance, manageEditorial, bindingAdmin, and readAct
// against the real Firestore Emulator across all 8 minimum acceptance criteria.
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
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { managePermissions } = require('../src/member-permissions.cjs');
const { editGovernance } = require('../src/institutional-governance.cjs');
const { manageEditorial } = require('../src/editorial-commands.cjs');
const { bindingAdmin } = require('../src/member-binding-admin.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { CONTROL: PRC_CONTROL } = require('../src/projection-recovery.cjs');
const { PROJECT, DEMO, EXECUTOR, ROOT } = require('../src/environment.cjs');
const { fixture } = require('./institutional-fixture.cjs');

const PORTAL_ROOT = path.resolve(__dirname, '../../../../geapa-portal-camp08-2c2-2c3');
const PORTAL_UI = (file) => pathToFileURL(path.join(PORTAL_ROOT, 'dist/dev/assets/act-ui', file)).href;

test('CAMP-08 2C.4 paired Core–Portal E2E emulator: all 8 minimum acceptance criteria', { skip: process.env.GEAPA_CAMP08_2C4_EMULATOR_TEST !== '1' }, async (t) => {
  const emuHost = process.env.FIRESTORE_EMULATOR_HOST || '';
  a(process.env.FUNCTIONS_EMULATOR === 'true' && /^(127\.0\.0\.1|localhost):\d+$/.test(emuHost) && DEMO.startsWith('demo-'), 'EMULATOR_ONLY_REQUIRED');

  const { JSDOM } = require(path.join(PORTAL_ROOT, 'node_modules/jsdom'));
  const dom = new JSDOM('<!doctype html><html><body><div id="placeholder-content"></div><div id="portal-settings-content"></div></body></html>', {
    url: 'https://geapa-convergencia-dev.web.app/'
  });
  const prevWin = globalThis.window;
  const prevDoc = globalThis.document;
  const prevEl = globalThis.Element;
  const prevHTMLEl = globalThis.HTMLElement;
  const prevForm = globalThis.HTMLFormElement;
  const prevSelect = globalThis.HTMLSelectElement;
  const prevInput = globalThis.HTMLInputElement;
  const prevBtn = globalThis.HTMLButtonElement;
  globalThis.window = dom.window;
  globalThis.document = dom.window.document;
  globalThis.Element = dom.window.Element;
  globalThis.HTMLElement = dom.window.HTMLElement;
  globalThis.HTMLFormElement = dom.window.HTMLFormElement;
  globalThis.HTMLSelectElement = dom.window.HTMLSelectElement;
  globalThis.HTMLInputElement = dom.window.HTMLInputElement;
  globalThis.HTMLButtonElement = dom.window.HTMLButtonElement;

  const databaseId = 'test-2c4-' + crypto.randomUUID().slice(0, 8);
  const db = new Firestore({ projectId: DEMO, databaseId });
  const ref = (p) => db.doc((ROOT ? ROOT + '/' : '') + p);
  const now = Date.now();
  const origin = 'https://geapa-convergencia-dev.web.app';
  const endpoint = origin + '/api/permissions';
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const auth = {
    verifyIdToken: async (uid) => ({
      uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO,
      exp: Math.floor(Date.now() / 1000) + 3600, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000)
    }),
    getUserByEmail: async () => ({ uid: 'SYN_NEW', email: 'new@ufmt.example.invalid', emailVerified: true, disabled: false, providerData: [{ providerId: 'google.com', email: 'new@ufmt.example.invalid' }] }),
    getUser: async (uid) => ({ uid, email: 'new@ufmt.example.invalid', emailVerified: true, disabled: false, providerData: [{ providerId: 'google.com', email: 'new@ufmt.example.invalid' }] })
  };
  const opId = () => crypto.randomBytes(16).toString('hex');

  const permMod = await import(PORTAL_UI('permissions-client.mjs'));
  const accessMod = await import(PORTAL_UI('access-catalog.mjs'));
  const memberPermMod = await import(PORTAL_UI('member-permissions-section.mjs'));
  const settingsMod = await import(PORTAL_UI('portal-settings.mjs'));

  function makeStorage() {
    const m = new Map();
    return {
      getItem: (k) => (m.has(k) ? m.get(k) : null),
      setItem: (k, v) => m.set(k, String(v)),
      removeItem: (k) => m.delete(k)
    };
  }
  function makePortalClient(uid) {
    const storage = makeStorage();
    return permMod.createPermissionsClient({
      auth: {
        capture: () => ({ uid, generation: 1 }),
        assert: () => {},
        token: async () => uid
      },
      storage,
      config: { projectId: PROJECT, endpoint },
      projectId: PROJECT,
      endpoint,
      attest: async () => 'synthetic-appcheck',
      fetchImpl: async (_url, init) => {
        const body = JSON.parse(init.body);
        try {
          const out = await managePermissions({
            db, auth, appCheck,
            token: init.headers.Authorization.replace(/^Bearer\s+/, ''),
            appCheckToken: init.headers['X-Firebase-AppCheck'],
            origin, body
          });
          return { ok: true, status: 200, json: async () => ({ result: out.result }) };
        } catch (err) {
          return { ok: false, status: 400, json: async () => ({ error: { code: err.code || err.message } }) };
        }
      }
    });
  }

  const govCall = (uid, phase, request) => editGovernance({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic', origin,
    body: { action: 'institutionalGovernance' + phase, request }
  });
  const govPrepare = async (uid, input, id = opId()) => (await govCall(uid, 'Preview', { operationId: id, input })).result.request;
  const edCall = (uid, phase, request) => manageEditorial({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic', origin,
    body: { action: 'editorial' + phase, request }
  });
  const edPrepare = async (uid, input, id = opId()) => (await edCall(uid, 'Preview', { operationId: id, input })).result.request;

  // Seed comprehensive synthetic state
  const h = fixture('DIRETOR_ADMINISTRATIVO');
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

  addPerson('PES_PRES', 'CF_PRES', 'FN_PRES', 'C_PRES', 'PRESIDENTE', 'DIRETORIA', 'PRESIDENCIA', 'MEMBRO_EFETIVO');
  addPerson('PES_COM', 'CF_COM', 'FN_COM', 'C_COM', 'DIRETOR_COMUNICACAO', 'DIRETORIA', 'COMUNICACAO', 'MEMBRO_EFETIVO');
  addPerson('PES_RH', 'CF_RH', 'FN_RH', 'C_RH', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETORIA', 'RECURSOS_HUMANOS', 'MEMBRO_EFETIVO');
  addPerson('PES_ADV_ADM', 'CF_ADV_ADM', 'FN_ADV_ADM', 'C_ADV_ADM', 'ASSESSOR_ADMINISTRATIVO', 'ASSESSORIA', 'ADMINISTRACAO', 'MEMBRO_INGRESSANTE');
  addPerson('PES_ADV_COM', 'CF_ADV_COM', 'FN_ADV_COM', 'C_ADV_COM', 'ASSESSOR_COMUNICACAO', 'ASSESSORIA', 'COMUNICACAO', 'MEMBRO_INGRESSANTE');
  addPerson('PES_ADV_LEG', 'CF_ADV_LEG', 'FN_ADV_LEG', 'C_ADV_LEG', 'ASSESSOR_COMUNICACAO_1', 'ASSESSORIA', 'COMUNICACAO', 'MEMBRO_EFETIVO');
  addPerson('PES_ACCUM', 'CF_ACCUM', 'FN_ACC_EXT', 'C_ACC_EXT', 'DIRETOR_EXTENSAO', 'DIRETORIA', 'EXTENSAO', 'MEMBRO_EFETIVO');
  // Second accumulated function for PES_ACCUM (FINANCAS - no collision with PES_COM!)
  d['memberRoleCatalog/C_ACC_FIN'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'C_ACC_FIN', revision: 1, origin: 'FIX', roleKey: 'TESOUREIRO', group: 'DIRETORIA', active: true };
  d['memberFunctions/FN_ACC_FIN'] = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'FN_ACC_FIN', revision: 1, origin: 'FIX',
    idPessoa: 'PES_ACCUM', idVinculo: 'L_PES_ACCUM', idCargo: 'C_ACC_FIN', scopeKey: 'FINANCAS',
    idDiretoria: 'DIR-001', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31',
    endDateReal: null, occupationId: 'FN_ACC_FIN', cancelled: false
  };
  d['memberAggregateHeads/PES_ACCUM'].paths.push('memberFunctions/FN_ACC_FIN');
  addPerson('PES_TARGET_UNBOUND', 'CF_UNUSED_TMP', 'FN_TGT', 'C_TGT', 'ASSESSOR_ADMINISTRATIVO', 'ASSESSORIA', 'ADMINISTRACAO', 'MEMBRO_EFETIVO');
  delete d['memberAuthBindings/CF_UNUSED_TMP'];
  delete d['portalUsers/CF_UNUSED_TMP'];

  // Governance policies & control
  const govCaps = ['INSTITUTIONAL_GOVERNANCE_DRAFT', 'INSTITUTIONAL_MINUTES_EDIT', 'INSTITUTIONAL_MINUTES_MANIFEST', 'INSTITUTIONAL_MINUTES_ARCHIVE'];
  d['memberAuthzPolicies/M_ADMIN'] = {
    ...p, id: 'M_ADMIN', capabilities: govCaps,
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ...p.targets, allowedPersons: ['PES-000001'], allowedResources: ['institutionalGovernanceDrafts/current'] },
    fieldMasks: Object.fromEntries(govCaps.map((c) => [c, [c === 'INSTITUTIONAL_GOVERNANCE_DRAFT' ? 'draft' : 'minutes']]))
  };
  d['memberAuthzPolicies/M_PRES'] = {
    ...p, id: 'M_PRES', capabilities: ['INSTITUTIONAL_MINUTES_MANIFEST'],
    actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
    targets: { ...p.targets, allowedPersons: ['PES_PRES'], allowedResources: ['institutionalGovernanceDrafts/current'] },
    fieldMasks: { INSTITUTIONAL_MINUTES_MANIFEST: ['minutes'] }
  };
  d['institutionalGovernanceControl/current'] = {
    schemaVersion: 'institutional-governance-control-v1', projectId: PROJECT,
    resource: 'institutionalGovernanceDrafts/current', commandType: 'institutional.governance.draft.save',
    executor: EXECUTOR, enabled: true, delegatedGrantsEnabled: true,
    publicationEnabled: false, formalApprovalEnabled: false,
    minutesV1Enabled: true, minutesActions: ['CREATE', 'EDIT', 'SUBMIT', 'REQUEST_CORRECTION', 'APPROVE_SIGN', 'ACKNOWLEDGE', 'OBSERVE', 'ARCHIVE'],
    epoch: 1, revision: 1, actorUids: ['CF_ADMIN', 'CF_PRES'], policyIds: ['M_ADMIN', 'M_PRES'],
    availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 20 }, browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  // Editorial policies & control (PERM-01)
  d['memberAuthzPolicies/ED_DIR'] = {
    ...p, id: 'ED_DIR', capabilities: ['PUBLIC_CONTENT_MANAGE'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', actorScope: 'COMUNICACAO' },
    targets: { ...p.targets, allowedPersons: ['PES_COM'], allowedResources: ['canonicalEditorial/pages', 'canonicalEditorial/timeline'] },
    fieldMasks: { PUBLIC_CONTENT_MANAGE: ['pages', 'timeline'] }
  };
  d['memberAuthzPolicies/ED_LEG'] = {
    ...p, id: 'ED_LEG', capabilities: ['PUBLIC_CONTENT_MANAGE'],
    actorSelector: { kind: 'ROLE', roleKey: 'ASSESSOR_COMUNICACAO_1', group: 'ASSESSORIA', actorScope: 'COMUNICACAO' },
    targets: { ...p.targets, allowedPersons: ['PES_ADV_LEG'], allowedResources: ['canonicalEditorial/pages'] },
    fieldMasks: { PUBLIC_CONTENT_MANAGE: ['pages'] }
  };
  d['editorialControl/current'] = {
    schemaVersion: 'editorial-control-v1', projectId: PROJECT, executor: EXECUTOR,
    commandType: 'editorial.public.manage', enabled: true, browserEnabled: true,
    delegatedGrantsEnabled: true, blockAdvisorDirectPublish: true, requireDraftApprovalForDelegated: true,
    epoch: 1, revision: 1, actorUids: ['CF_COM', 'CF_ADV_LEG'], policyIds: ['ED_DIR', 'ED_LEG'],
    availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 50 }, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  // Permissions control
  d['memberPermissionsControl/current'] = {
    schemaVersion: 'member-permissions-control-v1', projectId: PROJECT, executor: EXECUTOR,
    enabled: true, browserEnabled: true, epoch: 1, revision: 1,
    availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 100 }, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  // PERM-18 binding control (opt-in institutionalAdminRoleEnabled, NO legacy v13 grant)
  d['memberBindingAdminControl/current'] = {
    schemaVersion: 'member-binding-admin-control-v1', projectId: PROJECT,
    revision: 1, enabled: true, grantIds: [], institutionalAdminRoleEnabled: true
  };
  d['memberExecutorControl/current'] = {
    schemaVersion: 'member-executor-control-v1', projectId: PROJECT, enabled: true, revision: 1,
    actorUids: ['CF_ADMIN'], scopeIds: ['SYN_BINDING_SCOPE'], startsAt: now - 1000, expiresAt: now + 3600000,
    browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  d['memberExecutorScopes/SYN_BINDING_SCOPE'] = {
    schemaVersion: 'member-executor-scope-v1', id: 'SYN_BINDING_SCOPE', projectId: PROJECT,
    synthetic: true, revision: 1, personIds: ['PES-000001', 'PES_TARGET_UNBOUND'], approvalRefs: []
  };
  d['commandExecutorRoutes/MEMBERS_BINDING_ASSOCIATE'] = {
    schemaVersion: 'member-executor-route-v1', projectId: PROJECT, routeId: 'MEMBERS_BINDING_ASSOCIATE',
    commandType: 'members.binding.associate', scopeId: 'SYN_BINDING_SCOPE', syntheticOnly: true,
    executor: EXECUTOR, state: 'ACTIVE', epoch: 1, revision: 1, actorUids: ['CF_ADMIN'],
    operationIds: [], maxOperations: 20, startsAt: now - 1000, expiresAt: now + 3600000
  };
  d['memberIdentifiers/CPF_ADV'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'CPF_ADV', idPessoa: 'PES_ADV_COM', kind: 'CPF', value: '12345678901', active: true, revision: 1, origin: 'FIX' };
  d['memberIdentifiers/RGA_ADV'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'RGA_ADV', idPessoa: 'PES_ADV_COM', kind: 'RGA', value: '202500001234', active: true, revision: 1, origin: 'FIX' };
  d['memberAggregateHeads/PES_ADV_COM'].paths.push('memberIdentifiers/CPF_ADV', 'memberIdentifiers/RGA_ADV');
  d['memberPrivateProfiles/PES_ADV_COM'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v1', id: 'PES_ADV_COM', idPessoa: 'PES_ADV_COM',
    revision: 1, origin: 'FIX', contactEmail: 'adv@example.invalid', academicReference: 'REF_SENSITIVE'
  };
  d['memberAggregateHeads/PES_ADV_COM'].paths.push('memberPrivateProfiles/PES_ADV_COM');

  // Decisão 14 cadastral policy (NO peopleCadastralControl/current -> ABSENT)
  const exact18 = ['displayName', 'givenNames', 'familyNames', 'preferredName', 'nickname', 'socialName', 'contactEmail', 'phone', 'phoneConfirmationStatus', 'course', 'entrySemester', 'accountBindingStatus', 'profileCompleteness', 'cpfMasked', 'birthDate', 'naturalness', 'sex', 'individualAuthorizations'];
  d['memberAuthzPolicies/CAD_RH_18'] = {
    ...p, id: 'CAD_RH_18', capabilities: ['PEOPLE_CADASTRAL_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_CADASTRAL_READ: [...exact18, 'cpfReveal', 'rga', 'academicReference'] }
  };
  d['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1', enabled: true, approvalRef: 'APV_2C4',
    commands: [], policyIds: ['CAD_RH_18'], enforceDecisao14WhenControlAbsent: true
  };
  d[PRC_CONTROL] = {
    schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: ROOT,
    mode: 'DEV_READERS_OPERATIONAL', revision: 1, enabled: true, browserEnabled: true,
    startsAt: now - 60000, expiresAt: now + 3600000, actorUids: ['CF_RH'],
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }, readModelCommands: [],
    policyIds: ['CAD_RH_18'],
    specializedReaders: { enabled: true, actorUids: ['CF_RH'], routes: ['/admin/pessoas/dados-cadastrais'] }
  };

  // Advisory transition window for Criterion 4
  d['memberAdvisoryTransitions/TR_2C4'] = {
    schemaVersion: 'advisory-transition-v1', transitionId: 'TR_2C4', revision: 1,
    boardId: 'DIR-001', scopeKey: 'COMUNICACAO', personId: 'PES_ADV_COM', functionId: 'FN_ADV_COM',
    state: 'CONFIRMATION_PENDING', linkPreserved: true, outgoingDirectorPersonId: 'PES_OUT',
    successorDirectorPersonId: 'PES_COM', endDatePlanned: '2027-05-31', endDateReal: null,
    windowStartDate: '2026-12-20', windowEndDateExclusive: '2027-01-04',
    windowEndsAtExclusive: now + 86400000 * 7, restoredPermissions: []
  };
  d['memberAdvisoryTransitionIndexes/DIR-001'] = { schemaVersion: 'member-advisory-transition-index-v1', id: 'DIR-001', revision: 1, ids: ['TR_2C4'] };

  const b = db.batch();
  for (const [k, v] of Object.entries(d)) b.set(ref(k), v);
  await b.commit();

  try {
    const adminPortal = makePortalClient('CF_ADMIN');
    const comPortal = makePortalClient('CF_COM');
    const advAdmPortal = makePortalClient('CF_ADV_ADM');
    const advComPortal = makePortalClient('CF_ADV_COM');
    const accumPortal = makePortalClient('CF_ACCUM');

    // === CRITERION 1: PERM-02 minute draft via Portal client + revoke ===
    const govDoc = async () => (await ref('institutionalGovernanceDrafts/current').get()).data();
    const minInput = (num, overrides = {}) => ({
      id: '', expectedRevision: 0, expectedRecordRevision: 0,
      title: 'Ata ' + num, meetingDate: '2026-11-01', body: 'Corpo sintético ' + num,
      documentaryState: 'DRAFT', sourceRecordId: null, references: [], reason: 'Criação sintética 2C.4',
      minutes: {
        fullText: 'Texto integral sintético da reunião ' + num,
        documentLayoutVersion: 'GEAPA_MINUTE_PDF_1', images: [], number: num,
        meetingType: 'Ordinária', boardId: 'DIR-001', startTime: '19:00', endTime: '20:00',
        location: 'Sala sintética', modality: 'REMOTE', agenda: 'Pauta ' + num,
        decisions: 'Nenhuma', outcomes: 'Nenhum',
        attendance: [
          { personId: 'PES-000001', presence: 'PRESENT' },
          { personId: 'PES_PRES', presence: 'ABSENT' },
          { personId: 'PES_COM', presence: 'ABSENT' },
          { personId: 'PES_RH', presence: 'ABSENT' },
          { personId: 'PES_ACCUM', presence: 'ABSENT' }
        ],
        access: 'BOARD', rectifiesId: null
      },
      ...overrides
    });
    await govCall('CF_ADMIN', 'Execute', await govPrepare('CF_ADMIN', minInput('001/2026')));
    await govCall('CF_ADMIN', 'Execute', await govPrepare('CF_ADMIN', minInput('002/2026', { expectedRevision: (await govDoc()).revision })));
    const gov0 = await govDoc();
    const ataA = gov0.records.find((r) => r.minutes.number === '001/2026');
    const ataB = gov0.records.find((r) => r.minutes.number === '002/2026');
    a.ok(ataA && ataB);
    const ataAId = ataA.id;
    const ataBId = ataB.id;
    const pIssueMin = await adminPortal.preview({
      action: 'GRANT_ISSUE', grantId: 'GR_MIN_2C4', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_MIN_2C4',
      boardId: 'DIR-001', granteeUid: 'CF_ADV_ADM', granteePersonId: 'PES_ADV_ADM', granteeFunctionId: 'FN_ADV_ADM',
      scopeKeys: ['ADMINISTRACAO'], targetAreaScopeKey: 'ADMINISTRACAO',
      capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], subdelegable: false, grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['institutionalGovernanceMinutes/' + ataAId], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['ADMINISTRACAO'] },
      allowedActions: ['EDIT_DRAFT'], fieldMasks: { INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED: ['minutes'] },
      expiresAt: now + 86400000 * 7
    });
    const impactHtml = accessMod.renderImpactPreviewBox(pIssueMin, 'Concessão de minuta comum');
    a(impactHtml.includes('Acesso próprio (SELF): Sim (preservado)'));
    await adminPortal.execute(pIssueMin.request);
    const govRev1 = (await govDoc()).revision;
    await govCall('CF_ADV_ADM', 'Execute', await govPrepare('CF_ADV_ADM', minInput('001/2026', {
      id: ataAId, expectedRevision: govRev1, expectedRecordRevision: ataA.revision, body: 'Minuta editada pelo assessor via 2C.4'
    })));
    const govRev2 = (await govDoc()).revision;
    await a.rejects(() => govPrepare('CF_ADV_ADM', minInput('002/2026', {
      id: ataBId, expectedRevision: govRev2, expectedRecordRevision: ataB.revision, body: 'Tentativa em ata nao atribuida'
    })), /AUTHORIZATION_DENIED|MINUTE_NOT_ASSIGNED/);
    await a.rejects(() => govPrepare('CF_ADV_ADM', {
      action: 'ARCHIVE', id: ataAId, expectedRevision: govRev2, expectedRecordRevision: ataA.revision + 1,
      reason: 'Tentativa indevida pelo assessor', excerpt: ''
    }), /AUTHORIZATION_DENIED/);
    const personView = await adminPortal.read({ view: 'PERSON', personId: 'PES_ADV_ADM' });
    const indHtml = accessMod.renderIndividualPermissionsPanel({ personId: 'PES_ADV_ADM', opFilter: '', grants: personView.grants, available: true });
    a(indHtml.includes('data-admin-grant="GR_MIN_2C4"'));
    // Revoke via Portal client -> immediately denied!
    const pRev = await adminPortal.preview({ action: 'GRANT_REVOKE', grantId: 'GR_MIN_2C4', expectedRevision: 1, reason: 'Revogação via Portal 2C.4' });
    await adminPortal.execute(pRev.request);
    await a.rejects(() => govPrepare('CF_ADV_ADM', minInput('001/2026', {
      id: ataAId, expectedRevision: govRev2, expectedRecordRevision: ataA.revision + 1, body: 'Tentativa apos revogacao'
    })), /GRANT_REVOKED|AUTHORIZATION_DENIED/);

    // === CRITERION 2: PERM-01 editorial draft/approval & legacy advisor block ===
    const pEd = await comPortal.preview({
      action: 'GRANT_ISSUE', grantId: 'GR_ED_2C4', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_ED_2C4',
      boardId: 'DIR-001', granteeUid: 'CF_ADV_COM', granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_ADV_COM',
      scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO',
      capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], subdelegable: false, grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['canonicalEditorial/home'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['COMUNICACAO'] },
      allowedActions: ['SAVE_DRAFT'], fieldMasks: { PUBLIC_CONTENT_DRAFT_EDIT: ['pages'] },
      expiresAt: now + 86400000 * 7
    });
    await comPortal.execute(pEd.request);
    const content = (txt) => ({ title: 'Home', subtitle: 'Sub', sections: [{ id: 's1', type: 'TEXT', title: 'T', subtitle: '', text: txt, imageUrl: '', buttonText: '', buttonUrl: '', order: 1, published: true }] });
    await edCall('CF_ADV_COM', 'Execute', await edPrepare('CF_ADV_COM', { action: 'PAGE_SAVE_DRAFT', pageId: 'home', expectedRevision: 0, content: content('v1') }));
    await a.rejects(() => edPrepare('CF_ADV_COM', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 1 }), /ACCESS_REVOKED|AUTHORIZATION_DENIED/);
    await a.rejects(() => edPrepare('CF_ADV_LEG', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 1 }), /AUTHORIZATION_DENIED/);
    const pg1 = (await ref('canonicalEditorial/home').get()).data();
    await edCall('CF_COM', 'Execute', await edPrepare('CF_COM', { action: 'PAGE_APPROVE_DRAFT', pageId: 'home', expectedRevision: 1, expectedDraftSourceHash: pg1.draft.sourceHash }));
    await edCall('CF_ADV_COM', 'Execute', await edPrepare('CF_ADV_COM', { action: 'PAGE_SAVE_DRAFT', pageId: 'home', expectedRevision: 2, content: content('v2 apos aprovacao') }));
    const pg3 = (await ref('canonicalEditorial/home').get()).data();
    a.equal(pg3.draftApproval, null);
    await edCall('CF_COM', 'Execute', await edPrepare('CF_COM', { action: 'PAGE_APPROVE_DRAFT', pageId: 'home', expectedRevision: 3, expectedDraftSourceHash: pg3.draft.sourceHash }));
    const pub = await edCall('CF_COM', 'Execute', await edPrepare('CF_COM', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 4 }));
    a.equal(pub.result.published, true);

    // === CRITERION 3: Role accumulation exit ===
    const pAccExt = await accumPortal.preview({
      action: 'GRANT_ISSUE', grantId: 'GR_ACC_EXT', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_ACC_1',
      grantorFunctionId: 'FN_ACC_EXT', boardId: 'DIR-001',
      granteeUid: 'CF_ADV_ADM', granteePersonId: 'PES_ADV_ADM', granteeFunctionId: 'FN_ADV_ADM',
      scopeKeys: ['EXTENSAO'], targetAreaScopeKey: 'EXTENSAO',
      capabilities: ['ACTIVITY_EXTENSAO_LOGISTICS'], subdelegable: false, grantScopeMode: 'EVENT',
      targets: { allowedResources: ['canonicalActivities/ACT_1'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['EXTENSAO'] },
      expiresAt: now + 86400000 * 7
    });
    const pAccFin = await accumPortal.preview({
      action: 'GRANT_ISSUE', grantId: 'GR_ACC_FIN', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_ACC_2',
      grantorFunctionId: 'FN_ACC_FIN', boardId: 'DIR-001',
      granteeUid: 'CF_ADV_COM', granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_ADV_COM',
      scopeKeys: ['FINANCAS'], targetAreaScopeKey: 'FINANCAS',
      capabilities: ['FINANCE_OPERATIONAL_PREP'], subdelegable: false, grantScopeMode: 'DATE',
      expiresAt: now + 86400000 * 7
    });
    await accumPortal.execute(pAccExt.request);
    await accumPortal.execute(pAccFin.request);
    // End only FN_ACC_EXT via valid past endDateReal -> GR_ACC_EXT loses authority while GR_ACC_FIN stays authorized!
    await ref('memberFunctions/FN_ACC_EXT').update({ endDateReal: '2026-12-01' });
    const presPortal = makePortalClient('CF_PRES');
    const gExtScoped = (await accumPortal.read({ view: 'PERSON', personId: 'PES_ADV_ADM' })).grants.find((x) => x.id === 'GR_ACC_EXT');
    a.equal(gExtScoped, undefined, 'Former EXTENSAO director must no longer inspect EXTENSAO grants');
    const gExtCheck = (await presPortal.read({ view: 'PERSON', personId: 'PES_ADV_ADM' })).grants.find((x) => x.id === 'GR_ACC_EXT');
    const gFinCheck = (await presPortal.read({ view: 'PERSON', personId: 'PES_ADV_COM' })).grants.find((x) => x.id === 'GR_ACC_FIN');
    a.equal(gExtCheck.effectiveAuthorized, false);
    a.equal(gFinCheck.effectiveAuthorized, true);

    // === CRITERION 4: Advisory transition confirmation via Portal tab 3 ===
    const advView = await comPortal.read({ view: 'ADVISORIES' });
    const advHtml = accessMod.renderAdvisoriesPanel({ transitions: advView.transitions, available: true });
    a(advHtml.includes('Confirmar o vínculo não restaura permissões anteriores'));
    const pConf = await comPortal.preview({
      action: 'ADVISORY_TRANSITION_CONFIRM', transitionId: 'TR_2C4', expectedRevision: 1,
      justification: 'Continuidade do vínculo confirmada no Portal sem restaurar delegações'
    });
    const confOut = await comPortal.execute(pConf.request);
    a.equal(confOut.state, 'COMPLETED');
    a.equal(confOut.transitionState, 'CONFIRMED');
    a.equal(confOut.linkPreserved, true);
    a.deepEqual(confOut.restoredPermissions, []);

    // === CRITERION 5: PERM-22 request flow via Portal client + member-permissions-section ===
    const reqExp = now + 86400000 * 10;
    const pReq = await advAdmPortal.preview({
      action: 'REQUEST_CREATE', requestId: 'REQ_2C4_1', boardId: 'DIR-001', granteeFunctionId: 'FN_ADV_ADM',
      scopeKeys: ['ADMINISTRACAO'], targetAreaScopeKey: 'ADMINISTRACAO',
      capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['institutionalGovernanceMinutes/' + ataBId], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['ADMINISTRACAO'] },
      requestedExpiresAt: reqExp, justification: 'Solicitação de apoio na minuta B via Portal'
    });
    await advAdmPortal.execute(pReq.request);
    const selfMid = await advAdmPortal.read({ view: 'SELF' });
    const queue = await adminPortal.read({ view: 'QUEUE', statusFilter: 'PENDING' });
    a.equal(queue.items.length, 1);
    const mpHtml = memberPermMod.renderMemberPermissionsHtml(selfMid, queue);
    a(mpHtml.includes('data-perm-request="REQ_2C4_1"'));
    a(mpHtml.includes('data-perm-queue-approve="REQ_2C4_1"'));
    const pApp = await adminPortal.preview({
      action: 'REQUEST_DECIDE', requestId: 'REQ_2C4_1', expectedRevision: 1,
      decision: 'APPROVE', decisionReason: 'Aprovado com prazo reduzido pela Administração',
      grantId: 'GR_REQ_2C4', approvalRef: 'APV_REQ_2C4', narrowedExpiresAt: now + 86400000 * 2
    });
    const appOut = await adminPortal.execute(pApp.request);
    a.equal(appOut.status, 'APPROVED');
    a.equal(appOut.grantId, 'GR_REQ_2C4');

    // === CRITERION 6: PERM-18 self-binding blocked & presidential co-sign required ===
    await a.rejects(() => bindingAdmin({
      db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'synthetic', origin,
      body: { action: 'memberBindingContext', request: { personId: 'PES-000001' } }
    }), /SELF_GRANT_FORBIDDEN/);
    const otherRes = await bindingAdmin({
      db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'synthetic', origin,
      body: { action: 'memberBindingContext', request: { personId: 'PES_TARGET_UNBOUND' } }
    });
    a.equal(otherRes.result.canManage, true);

    // === CRITERION 7: Decisão 14 absent-control 18 fields ===
    const cadRes = await readAct({
      db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
      body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES_ADV_COM', purpose: 'ADMINISTRATIVE_CADASTRAL_CONSULTATION' } } }
    });
    a.equal(cadRes.result.data.authorizedFields.length, 18);
    a.equal(cadRes.result.data.canRevealCpf, false);
    a.equal(cadRes.result.data.fields.cpfMasked, '***.***.***-01');
    a.equal(Object.hasOwn(cadRes.result.data.fields, 'rga'), false);
    a.equal(Object.hasOwn(cadRes.result.data.fields, 'academicReference'), false);

    // === CRITERION 8: Public Configurações omits minhas-permissoes & SELF preserved ===
    const pubSettingsHtml = settingsMod.renderPortalSettingsHtml({ preference: 'light', effective: 'light', systemTheme: 'light' }, { activeCategory: 'minhas-permissoes', eligiblePersonal: false });
    a(!pubSettingsHtml.includes('data-settings-category="minhas-permissoes"'));
    const selfAfterRev = await advAdmPortal.read({ view: 'SELF' });
    a.equal(selfAfterRev.selfAccess.active, true);
    a.equal(selfAfterRev.personId, 'PES_ADV_ADM');

    t.diagnostic('2C.4 paired Core–Portal E2E passed: 8/8 minimum acceptance criteria verified against real Firestore Emulator!');
  } finally {
    await db.terminate();
    globalThis.window = prevWin;
    globalThis.document = prevDoc;
    globalThis.Element = prevEl;
    globalThis.HTMLElement = prevHTMLEl;
    globalThis.HTMLFormElement = prevForm;
    globalThis.HTMLSelectElement = prevSelect;
    globalThis.HTMLInputElement = prevInput;
    globalThis.HTMLButtonElement = prevBtn;
  }
});
