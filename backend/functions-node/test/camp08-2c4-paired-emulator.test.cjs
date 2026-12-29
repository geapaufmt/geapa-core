'use strict';
// CAMP-08 · Onda 2C.4 — Reproducible Paired Core–Portal E2E Emulator Test
// Select the Portal build explicitly via process.env.GEAPA_PORTAL_DIR
// (compatibility pin preserved in config/paired-portal-fixture.json: 48714e7;
//  run against PR #131 candidate with GEAPA_PORTAL_DIR=<path-to-geapa-portal-camp08-2c2-2c3>).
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
const fs = require('node:fs');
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

const PAIRED_FIXTURE = JSON.parse(fs.readFileSync(path.resolve(__dirname, '../config/paired-portal-fixture.json'), 'utf8').replace(/^\uFEFF/, ''));
const PORTAL_ROOT = process.env.GEAPA_PORTAL_DIR ? path.resolve(process.env.GEAPA_PORTAL_DIR) : null;
const PORTAL_UI = (file) => pathToFileURL(path.join(PORTAL_ROOT, 'dist/dev/assets/act-ui', file)).href;

test(
  'CAMP-08 2C.4 paired Core–Portal E2E emulator (granular 8 criteria + negative matrix)',
  {
    skip:
      process.env.GEAPA_CAMP08_2C4_EMULATOR_TEST !== '1'
        ? 'Set GEAPA_CAMP08_2C4_EMULATOR_TEST=1'
        : !PORTAL_ROOT || !fs.existsSync(path.join(PORTAL_ROOT, 'dist/dev/assets/act-ui/permissions-client.mjs'))
          ? `Set GEAPA_PORTAL_DIR to a built Portal checkout (compat pin: ${PAIRED_FIXTURE.repository}@${PAIRED_FIXTURE.commit.slice(0, 7)})`
          : false
  },
  async (t) => {
    const emuHost = process.env.FIRESTORE_EMULATOR_HOST || '';
    a(process.env.FUNCTIONS_EMULATOR === 'true' && /^(127\.0\.0\.1|localhost):\d+$/.test(emuHost) && DEMO.startsWith('demo-'), 'EMULATOR_ONLY_REQUIRED');

    const { JSDOM } = require(path.join(PORTAL_ROOT, 'node_modules/jsdom'));
    const dom = new JSDOM('<!doctype html><html><body><div id="placeholder-content"></div><div id="portal-settings-content"></div></body></html>', {
      url: 'https://geapa-convergencia-dev.web.app/'
    });
    const prevGlobals = {
      window: globalThis.window,
      document: globalThis.document,
      Element: globalThis.Element,
      HTMLElement: globalThis.HTMLElement,
      HTMLFormElement: globalThis.HTMLFormElement,
      HTMLSelectElement: globalThis.HTMLSelectElement,
      HTMLInputElement: globalThis.HTMLInputElement,
      HTMLButtonElement: globalThis.HTMLButtonElement
    };
    Object.assign(globalThis, {
      window: dom.window,
      document: dom.window.document,
      Element: dom.window.Element,
      HTMLElement: dom.window.HTMLElement,
      HTMLFormElement: dom.window.HTMLFormElement,
      HTMLSelectElement: dom.window.HTMLSelectElement,
      HTMLInputElement: dom.window.HTMLInputElement,
      HTMLButtonElement: dom.window.HTMLButtonElement
    });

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
      getUserByEmail: async (email) => {
        const uid = email === 'new@ufmt.example.invalid' ? 'SYN_NEW' : email.split('@')[0].toUpperCase();
        return { uid, email, emailVerified: true, disabled: false, providerData: [{ providerId: 'google.com', email }] };
      },
      getUser: async (uid) => {
        const email = uid === 'SYN_NEW' ? 'new@ufmt.example.invalid' : `${uid.toLowerCase()}@ufmt.example.invalid`;
        return { uid, email, emailVerified: true, disabled: false, providerData: [{ providerId: 'google.com', email }] };
      }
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
      return permMod.createPermissionsClient({
        auth: { capture: () => ({ uid, generation: 1 }), assert: () => {}, token: async () => uid },
        storage: makeStorage(),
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

    const h = fixture('DIRETOR_ADMINISTRATIVO');
    const d = h.docs;
    const p = h.policy;
    d['memberGovernanceBoards/DIR-001'].endDate = '2027-05-31';

    const addPerson = (pid, uid, fnId, cargoId, roleKey, group, scopeKey, state, extra = {}) => {
      d['memberIdentities/' + pid] = { ...d['memberIdentities/PES-000001'], id: pid, idPessoa: pid, displayName: extra.name || ('Pessoa ' + pid), active: true, technicalAccount: false };
      d['memberLinks/L_' + pid] = { ...d['memberLinks/VINC-001'], id: 'L_' + pid, idPessoa: pid, type: state, startDate: '2026-01-01', endDate: '2027-12-31', exitDate: null };
      if (fnId && cargoId) {
        d['memberRoleCatalog/' + cargoId] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: cargoId, revision: 1, origin: 'FIX', roleKey, group, active: true };
        d['memberFunctions/' + fnId] = {
          schemaVersion: 'm1-memberFunctions-v4', id: fnId, revision: 1, origin: 'FIX',
          idPessoa: pid, idVinculo: 'L_' + pid, idCargo: cargoId, scopeKey,
          idDiretoria: 'DIR-001', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31',
          endDateReal: extra.endDateReal ?? null, occupationId: fnId, cancelled: false
        };
      }
      d['memberAggregateHeads/' + pid] = { schemaVersion: 'm11-head-v1', id: pid, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + pid, 'memberLinks/L_' + pid, ...(fnId ? ['memberFunctions/' + fnId] : [])] };
      d['memberCurrentStates/' + pid] = { ...d['memberCurrentStates/PES-000001'], idPessoa: pid, state, blocked: false };
      d['memberAuthBindings/' + uid] = { ...d['memberAuthBindings/CF_ADMIN'], id: uid, uid, idPessoa: pid, bindingVersion: 1, revision: 1, sourceRevision: 1 };
      d['memberAuthzSubjects/' + pid] = { ...d['memberAuthzSubjects/PES-000001'], idPessoa: pid, revision: 1, authzEpoch: 1, active: true };
      d['portalUsers/' + uid] = JSON.parse(h.domain.run('(x)=>f4MemberRepository_().bindingView(x.binding,x.person)', { binding: d['memberAuthBindings/' + uid], person: d['memberIdentities/' + pid] }));
    };

    addPerson('PES_PRES', 'CF_PRES', 'FN_PRES', 'C_PRES', 'PRESIDENTE', 'DIRETORIA', 'PRESIDENCIA', 'MEMBRO_EFETIVO', { name: 'Presidente Sintético', code: 'GEAPA-001' });
    addPerson('PES_ADMIN_2', 'CF_ADMIN_2', 'FN_ADMIN_2', 'C_ADMIN_2', 'DIRETOR_ADMINISTRATIVO', 'DIRETORIA', 'ADMINISTRACAO', 'MEMBRO_EFETIVO', { name: 'Dir. Adm 2 Sintético', code: 'GEAPA-005' });
    addPerson('PES_VICE', 'CF_VICE', 'FN_VICE', 'C_VICE', 'VICE_PRESIDENTE', 'DIRETORIA', 'PRESIDENCIA', 'MEMBRO_EFETIVO', { name: 'Vice Sintético', code: 'GEAPA-002' });
    addPerson('PES_COM', 'CF_COM', 'FN_COM', 'C_COM', 'DIRETOR_COMUNICACAO', 'DIRETORIA', 'COMUNICACAO', 'MEMBRO_EFETIVO', { name: 'Dir. Comunicação', code: 'GEAPA-003' });
    addPerson('PES_RH', 'CF_RH', 'FN_RH', 'C_RH', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETORIA', 'RECURSOS_HUMANOS', 'MEMBRO_EFETIVO', { name: 'Dir. RH', code: 'GEAPA-004' });
    addPerson('PES_ADV_ADM', 'CF_ADV_ADM', 'FN_ADV_ADM', 'C_ADV_ADM', 'ASSESSOR_ADMINISTRATIVO', 'ASSESSORIA', 'ADMINISTRACAO', 'MEMBRO_INGRESSANTE', { name: 'Assessor Adm 1', code: 'GEAPA-010' });
    addPerson('PES_ADV_ADM2', 'CF_ADV_ADM2', 'FN_ADV_ADM2', 'C_ADV_ADM2', 'ASSESSOR_ADMINISTRATIVO', 'ASSESSORIA', 'ADMINISTRACAO', 'MEMBRO_EFETIVO', { name: 'Assessor Adm 2', code: 'GEAPA-011' });
    addPerson('PES_ADV_COM', 'CF_ADV_COM', 'FN_ADV_COM', 'C_ADV_COM', 'ASSESSOR_COMUNICACAO', 'ASSESSORIA', 'COMUNICACAO', 'MEMBRO_INGRESSANTE', { name: 'Assessor Com 1', code: 'GEAPA-012' });
    addPerson('PES_ADV_LEG', 'CF_ADV_LEG', 'FN_ADV_LEG', 'C_ADV_LEG', 'ASSESSOR_COMUNICACAO_1', 'ASSESSORIA', 'COMUNICACAO', 'MEMBRO_EFETIVO', { name: 'Assessor Legado', code: 'GEAPA-013' });
    addPerson('PES_ADV_PRES', 'CF_ADV_PRES', 'FN_ADV_PRES', 'C_ADV_PRES', 'ASSESSOR_PRESIDENCIA', 'ASSESSORIA', 'PRESIDENCIA', 'MEMBRO_EFETIVO', { name: 'Assessor Presidência', code: 'GEAPA-014' });
    addPerson('PES_NO_ROLE', 'CF_NO_ROLE', null, null, null, null, null, 'MEMBRO_EFETIVO', { name: 'Membro Sem Cargo', code: 'GEAPA-099' });
    addPerson('PES_ACCUM', 'CF_ACCUM', 'FN_ACC_EXT', 'C_ACC_EXT', 'DIRETOR_EXTENSAO', 'DIRETORIA', 'EXTENSAO', 'MEMBRO_EFETIVO');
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

    d['memberPermissionsControl/current'] = {
      schemaVersion: 'member-permissions-control-v1', projectId: PROJECT, executor: EXECUTOR,
      enabled: true, browserEnabled: true, epoch: 1, revision: 1,
      availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
      rateLimit: { windowMs: 3600000, maxAdmissions: 100 }, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
    };

    // PERM-18 binding control
    d['memberBindingAdminControl/current'] = {
      schemaVersion: 'member-binding-admin-control-v1', projectId: PROJECT,
      revision: 1, enabled: true, grantIds: [], institutionalAdminRoleEnabled: true
    };
    d['memberExecutorControl/current'] = {
      schemaVersion: 'member-executor-control-v1', projectId: PROJECT, enabled: true, revision: 1,
      actorUids: ['CF_ADMIN', 'CF_ADMIN_2'], scopeIds: ['SYN_BINDING_SCOPE'], startsAt: now - 1000, expiresAt: now + 3600000,
      browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
    };
    d['memberExecutorScopes/SYN_BINDING_SCOPE'] = {
      schemaVersion: 'member-executor-scope-v1', id: 'SYN_BINDING_SCOPE', projectId: PROJECT,
      synthetic: true, revision: 1, personIds: ['PES-000001', 'PES_TARGET_UNBOUND'], approvalRefs: []
    };
    d['commandExecutorRoutes/MEMBERS_BINDING_ASSOCIATE'] = {
      schemaVersion: 'member-executor-route-v1', projectId: PROJECT, routeId: 'MEMBERS_BINDING_ASSOCIATE',
      commandType: 'members.binding.associate', scopeId: 'SYN_BINDING_SCOPE', syntheticOnly: true,
      executor: EXECUTOR, state: 'ACTIVE', epoch: 1, revision: 1, actorUids: ['CF_ADMIN', 'CF_ADMIN_2'],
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

    const adminPortal = makePortalClient('CF_ADMIN');
    const comPortal = makePortalClient('CF_COM');
    const presPortal = makePortalClient('CF_PRES');
    const vicePortal = makePortalClient('CF_VICE');
    const advAdmPortal = makePortalClient('CF_ADV_ADM');
    const advAdm2Portal = makePortalClient('CF_ADV_ADM2');
    const advComPortal = makePortalClient('CF_ADV_COM');
    const noRolePortal = makePortalClient('CF_NO_ROLE');
    const accumPortal = makePortalClient('CF_ACCUM');

    let ataAId = '';
    let ataBId = '';

    try {
      await t.test('C1 PERM-02: minute delegation via Portal client, assigned edit, negative matrix (unassigned/same-area/other-area/no-role/archive), revoke', async () => {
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
              { personId: 'PES_ADMIN_2', presence: 'ABSENT' },
              { personId: 'PES_PRES', presence: 'ABSENT' },
              { personId: 'PES_VICE', presence: 'ABSENT' },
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
        ataAId = ataA.id;
        ataBId = ataB.id;

        const pIssueMin = await adminPortal.preview({
          action: 'GRANT_ISSUE', grantId: 'GR_MIN_2C4', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_MIN_2C4',
          boardId: 'DIR-001', granteePersonId: 'PES_ADV_ADM', granteeFunctionId: 'FN_ADV_ADM',
          scopeKeys: ['ADMINISTRACAO'], targetAreaScopeKey: 'ADMINISTRACAO',
          capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], subdelegable: false, grantScopeMode: 'DOCUMENT',
          targets: { allowedResources: ['institutionalGovernanceMinutes/' + ataAId], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['ADMINISTRACAO'] },
          allowedActions: ['EDIT_DRAFT'], fieldMasks: { INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED: ['minutes'] },
          expiresAt: now + 86400000 * 7
        });
        a(accessMod.renderImpactPreviewBox(pIssueMin, 'Concessão de minuta comum').includes('Acesso próprio (SELF): Sim (preservado)'));
        await adminPortal.execute(pIssueMin.request);

        // Duplicate active grant rejected
        await a.rejects(() => adminPortal.preview({
          action: 'GRANT_ISSUE', grantId: 'GR_MIN_DUP', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_DUP',
          boardId: 'DIR-001', granteePersonId: 'PES_ADV_ADM', granteeFunctionId: 'FN_ADV_ADM',
          scopeKeys: ['ADMINISTRACAO'], targetAreaScopeKey: 'ADMINISTRACAO',
          capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], subdelegable: false, grantScopeMode: 'DOCUMENT',
          targets: { allowedResources: ['institutionalGovernanceMinutes/' + ataAId], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['ADMINISTRACAO'] },
          allowedActions: ['EDIT_DRAFT'], fieldMasks: { INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED: ['minutes'] },
          expiresAt: now + 86400000 * 7
        }), /GRANT_DUPLICATE_ACTIVE/);

        const govRev1 = (await govDoc()).revision;
        await govCall('CF_ADV_ADM', 'Execute', await govPrepare('CF_ADV_ADM', minInput('001/2026', { id: ataAId, expectedRevision: govRev1, expectedRecordRevision: ataA.revision, body: 'Minuta editada pelo assessor via 2C.4' })));
        const govRev2 = (await govDoc()).revision;
        // Negatives: unassigned minute, archive, another advisor same area, advisor other area, account without role
        await a.rejects(() => govPrepare('CF_ADV_ADM', minInput('002/2026', { id: ataBId, expectedRevision: govRev2, expectedRecordRevision: ataB.revision, body: 'Negado' })), /AUTHORIZATION_DENIED|MINUTE_NOT_ASSIGNED/);
        await a.rejects(() => govPrepare('CF_ADV_ADM', { action: 'ARCHIVE', id: ataAId, expectedRevision: govRev2, expectedRecordRevision: ataA.revision + 1, reason: 'Negado', excerpt: '' }), /AUTHORIZATION_DENIED/);
        await a.rejects(() => govPrepare('CF_ADV_ADM2', minInput('001/2026', { id: ataAId, expectedRevision: govRev2, expectedRecordRevision: ataA.revision + 1, body: 'Outro assessor mesma área' })), /PILOT_DISABLED|AUTHORIZATION_DENIED|ACCESS_REVOKED/);
        await a.rejects(() => govPrepare('CF_ADV_COM', minInput('001/2026', { id: ataAId, expectedRevision: govRev2, expectedRecordRevision: ataA.revision + 1, body: 'Assessor outra área' })), /PILOT_DISABLED|AUTHORIZATION_DENIED|ACCESS_REVOKED/);
        await a.rejects(() => govPrepare('CF_NO_ROLE', minInput('001/2026', { id: ataAId, expectedRevision: govRev2, expectedRecordRevision: ataA.revision + 1, body: 'Sem cargo' })), /PILOT_DISABLED|AUTHORIZATION_DENIED|ACCESS_REVOKED/);

        const personView = await adminPortal.read({ view: 'PERSON', personId: 'PES_ADV_ADM' });
        a(accessMod.renderIndividualPermissionsPanel({ personId: 'PES_ADV_ADM', opFilter: '', grants: personView.grants, available: true }).includes('data-admin-grant="GR_MIN_2C4"'));
        const pRev = await adminPortal.preview({ action: 'GRANT_REVOKE', grantId: 'GR_MIN_2C4', expectedRevision: 1, reason: 'Revogação via Portal 2C.4' });
        await adminPortal.execute(pRev.request);
        await a.rejects(() => govPrepare('CF_ADV_ADM', minInput('001/2026', { id: ataAId, expectedRevision: govRev2, expectedRecordRevision: ataA.revision + 1, body: 'Apos revogacao' })), /GRANT_REVOKED|AUTHORIZATION_DENIED/);
      });

      await t.test('C2 PERM-01: editorial draft/approval, post-approval invalidation, legacy block', async () => {
        const pEd = await comPortal.preview({
          action: 'GRANT_ISSUE', grantId: 'GR_ED_2C4', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_ED_2C4',
          boardId: 'DIR-001', granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_ADV_COM',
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
        a.equal((await ref('canonicalEditorial/home').get()).data().draftApproval, null);
        const pg3 = (await ref('canonicalEditorial/home').get()).data();
        await edCall('CF_COM', 'Execute', await edPrepare('CF_COM', { action: 'PAGE_APPROVE_DRAFT', pageId: 'home', expectedRevision: 3, expectedDraftSourceHash: pg3.draft.sourceHash }));
        a.equal((await edCall('CF_COM', 'Execute', await edPrepare('CF_COM', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 4 }))).result.published, true);
      });

      await t.test('C3 Role accumulation exit & Vice presidential boundaries', async () => {
        const pAccExt = await accumPortal.preview({
          action: 'GRANT_ISSUE', grantId: 'GR_ACC_EXT', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_ACC_1',
          grantorFunctionId: 'FN_ACC_EXT', boardId: 'DIR-001',
          granteePersonId: 'PES_ADV_ADM', granteeFunctionId: 'FN_ADV_ADM',
          scopeKeys: ['EXTENSAO'], targetAreaScopeKey: 'EXTENSAO',
          capabilities: ['ACTIVITY_EXTENSAO_LOGISTICS'], subdelegable: false, grantScopeMode: 'EVENT',
          targets: { allowedResources: ['canonicalActivities/ACT_1'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['EXTENSAO'] },
          expiresAt: now + 86400000 * 7
        });
        const pAccFin = await accumPortal.preview({
          action: 'GRANT_ISSUE', grantId: 'GR_ACC_FIN', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_ACC_2',
          grantorFunctionId: 'FN_ACC_FIN', boardId: 'DIR-001',
          granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_ADV_COM',
          scopeKeys: ['FINANCAS'], targetAreaScopeKey: 'FINANCAS',
          capabilities: ['FINANCE_OPERATIONAL_PREP'], subdelegable: false, grantScopeMode: 'DATE',
          expiresAt: now + 86400000 * 7
        });
        await accumPortal.execute(pAccExt.request);
        await accumPortal.execute(pAccFin.request);
        // Vice WITHOUT substitution can assign PRESIDENCIA advisory task (PERM-09) without presidential powers
        const pTask = await vicePortal.preview({
          action: 'PRESIDENCY_TASK_ASSIGN', taskId: 'TASK_VICE_1', boardId: 'DIR-001',
          assigneePersonId: 'PES_ADV_PRES', assigneeFunctionId: 'FN_ADV_PRES',
          title: 'Acompanhar pauta ordinária', scopeRef: 'PAUTA_DEZ'
        });
        const taskOut = await vicePortal.execute(pTask.request);
        a.equal(taskOut.grantsPresidentialPowers, false);
        // Vice WITHOUT substitution CANNOT exercise presidential intervention
        await a.rejects(() => vicePortal.preview({
          action: 'GRANT_ISSUE', grantId: 'GR_VICE_DENY', grantKind: 'ADDITIONAL_GRANT', approvalRef: 'APV_VICE',
          boardId: 'DIR-001', granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_ADV_COM',
          scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO',
          capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], subdelegable: false,
          presidentialIntervention: { areaScopeKey: 'COMUNICACAO', justification: 'Tentativa sem substituição formal' },
          expiresAt: now + 86400000 * 3
        }), /PRESIDENTIAL_SUBSTITUTION_REQUIRED|PRESIDENT_REQUIRED|AUTHORIZATION_DENIED/);

        await ref('memberFunctions/FN_ACC_EXT').update({ endDateReal: '2026-12-01' });
        a.equal((await accumPortal.read({ view: 'PERSON', personId: 'PES_ADV_ADM' })).grants.find((x) => x.id === 'GR_ACC_EXT'), undefined);
        a.equal((await presPortal.read({ view: 'PERSON', personId: 'PES_ADV_ADM' })).grants.find((x) => x.id === 'GR_ACC_EXT').effectiveAuthorized, false);
        a.equal((await presPortal.read({ view: 'PERSON', personId: 'PES_ADV_COM' })).grants.find((x) => x.id === 'GR_ACC_FIN').effectiveAuthorized, true);
      });

      await t.test('C4 PERM-21: advisory transition confirmation preserves link WITHOUT restoring old delegations', async () => {
        const advView = await comPortal.read({ view: 'ADVISORIES' });
        a(accessMod.renderAdvisoriesPanel({ transitions: advView.transitions, available: true }).includes('Confirmar o vínculo não restaura permissões anteriores'));
        const pConf = await comPortal.preview({
          action: 'ADVISORY_TRANSITION_CONFIRM', transitionId: 'TR_2C4', expectedRevision: 1,
          justification: 'Continuidade do vínculo confirmada no Portal sem restaurar delegações'
        });
        const confOut = await comPortal.execute(pConf.request);
        a.equal(confOut.transitionState, 'CONFIRMED');
        a.equal(confOut.linkPreserved, true);
        a.deepEqual(confOut.restoredPermissions, []);
      });

      await t.test('C5 PERM-22: contextual request, QUEUE display labels, narrowed approve, duplicate/cancel/reject', async () => {
        const pReq = await advAdmPortal.preview({
          action: 'REQUEST_CREATE', requestId: 'REQ_2C4_1', boardId: 'DIR-001', granteeFunctionId: 'FN_ADV_ADM',
          scopeKeys: ['ADMINISTRACAO'], targetAreaScopeKey: 'ADMINISTRACAO',
          capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], grantScopeMode: 'DOCUMENT',
          targets: { allowedResources: ['institutionalGovernanceMinutes/' + ataBId], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['ADMINISTRACAO'] },
          requestedExpiresAt: now + 86400000 * 10, justification: 'Solicitação de apoio na minuta B via Portal'
        });
        await advAdmPortal.execute(pReq.request);
        const queue = await adminPortal.read({ view: 'QUEUE', statusFilter: 'PENDING' });
        a.equal(queue.items.length, 1);
        a.equal(queue.items[0].requesterDisplayName, 'Assessor Adm 1');
        a.equal(queue.items[0].requesterInstitutionalCode, null);
        const mpHtml = memberPermMod.renderMemberPermissionsHtml(await advAdmPortal.read({ view: 'SELF' }), queue);
        a(mpHtml.includes('data-perm-request="REQ_2C4_1"'));
        a(mpHtml.includes('data-perm-queue-decide-toggle="REQ_2C4_1"'));
        a(mpHtml.includes('Assessor Adm 1'));

        const pApp = await adminPortal.preview({
          action: 'REQUEST_DECIDE', requestId: 'REQ_2C4_1', expectedRevision: 1,
          decision: 'APPROVE', decisionReason: 'Aprovado com prazo reduzido pela Administração',
          grantId: 'GR_REQ_2C4', approvalRef: 'APV_REQ_2C4', narrowedExpiresAt: now + 86400000 * 2
        });
        const appOut = await adminPortal.execute(pApp.request);
        a.equal(appOut.status, 'APPROVED');
        // Concurrency: stale revision rejected
        await a.rejects(() => adminPortal.preview({
          action: 'REQUEST_DECIDE', requestId: 'REQ_2C4_1', expectedRevision: 1,
          decision: 'REJECT', decisionReason: 'Revisão obsoleta deve falhar'
        }), /REVISION_CONFLICT/);

        // Requester cancel flow
        const pReq2 = await advAdm2Portal.preview({
          action: 'REQUEST_CREATE', requestId: 'REQ_2C4_CANCEL', boardId: 'DIR-001', granteeFunctionId: 'FN_ADV_ADM2',
          scopeKeys: ['ADMINISTRACAO'], targetAreaScopeKey: 'ADMINISTRACAO',
          capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], grantScopeMode: 'DOCUMENT',
          targets: { allowedResources: ['institutionalGovernanceMinutes/' + ataBId], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['ADMINISTRACAO'] },
          requestedExpiresAt: now + 86400000 * 5, justification: 'Solicitação para cancelar'
        });
        await advAdm2Portal.execute(pReq2.request);
        const pCanc = await advAdm2Portal.preview({ action: 'REQUEST_CANCEL', requestId: 'REQ_2C4_CANCEL', expectedRevision: 1, reason: 'Cancelamento pelo titular' });
        a.equal((await advAdm2Portal.execute(pCanc.request)).status, 'CANCELLED');
      });

      await t.test('C6 PERM-18: absent policy fails closed, self-binding blocked, ordinary binding allowed, and own-director binding requires second executor + Presidential co-sign', async () => {
        // 1. Without policyIds on institutionalAdminRoleEnabled -> fail closed (ACCESS_REVOKED)
        await a.rejects(() => bindingAdmin({
          db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'synthetic', origin,
          body: { action: 'memberBindingContext', request: { personId: 'PES_TARGET_UNBOUND' } }
        }), /ACCESS_REVOKED/);

        // 2. Seed valid ROLE policy restricted strictly to ACCOUNT_BINDING
        await ref('memberAuthzPolicies/P_BIND_ADMIN').set({
          ...p, id: 'P_BIND_ADMIN', active: true, proofKind: 'ROLE',
          capabilities: ['MEMBERS_BINDING_MANAGE'],
          actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
          targets: {
            ownPerson: false,
            allowedTargetScopes: ['ADMINISTRACAO'],
            allowedBoards: [],
            allowedRoles: [],
            allowedPersons: ['PES-000001', 'PES_TARGET_UNBOUND'],
            allowedResources: ['memberIdentities/PES-000001', 'memberIdentities/PES_TARGET_UNBOUND'],
            commandScopes: ['ACCOUNT_BINDING']
          },
          fieldMasks: { MEMBERS_BINDING_MANAGE: [] }
        });
        await ref('memberBindingAdminControl/current').update({ policyIds: ['P_BIND_ADMIN'], revision: 2 });

        await a.rejects(() => bindingAdmin({
          db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'synthetic', origin,
          body: { action: 'memberBindingContext', request: { personId: 'PES-000001' } }
        }), /SELF_GRANT_FORBIDDEN/);
        const otherRes = await bindingAdmin({
          db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'synthetic', origin,
          body: { action: 'memberBindingContext', request: { personId: 'PES_TARGET_UNBOUND' } }
        });
        a.equal(otherRes.result.canManage, true);

        // Adjusting the Admin Director's OWN account (PES-000001) by another Admin Director (CF_ADMIN_2):
        // 3. Blocked WITHOUT Presidential co-sign -> PRESIDENT_REQUIRED
        await ref('memberBindingPresidentialCoSigns/PES-000001').delete().catch(() => {});
        await a.rejects(() => bindingAdmin({
          db, auth, appCheck, token: 'CF_ADMIN_2', appCheckToken: 'synthetic', origin,
          body: { action: 'memberBindingContext', request: { personId: 'PES-000001' } }
        }), /PRESIDENT_REQUIRED/);

        // 4. Permitted WITH valid active Presidential co-sign (while CF_ADMIN self-edit remains forbidden!)
        await ref('memberBindingPresidentialCoSigns/PES-000001').set({
          active: true, presidentialPersonId: 'PES_PRES', expiresAt: Timestamp.fromMillis(now + 86400000)
        });
        const coSignedRes = await bindingAdmin({
          db, auth, appCheck, token: 'CF_ADMIN_2', appCheckToken: 'synthetic', origin,
          body: { action: 'memberBindingContext', request: { personId: 'PES-000001' } }
        });
        a.equal(coSignedRes.result.canManage, true);
        await a.rejects(() => bindingAdmin({
          db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'synthetic', origin,
          body: { action: 'memberBindingContext', request: { personId: 'PES-000001' } }
        }), /SELF_GRANT_FORBIDDEN/);
      });

      await t.test('C7 Decisão 14: absent-control returns exact 18 fields, CPF masked only', async () => {
        const cadRes = await readAct({
          db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
          body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES_ADV_COM', purpose: 'ADMINISTRATIVE_CADASTRAL_CONSULTATION' } } }
        });
        a.equal(cadRes.result.data.authorizedFields.length, 18);
        a.equal(cadRes.result.data.canRevealCpf, false);
        a.equal(cadRes.result.data.fields.cpfMasked, '***.***.***-01');
        a.equal(Object.hasOwn(cadRes.result.data.fields, 'rga'), false);
        a.equal(Object.hasOwn(cadRes.result.data.fields, 'academicReference'), false);
      });

      await t.test('C8 Public Configurações isolation, no-role denied, cursor HISTORY & SELF preserved', async () => {
        const pubSettingsHtml = settingsMod.renderPortalSettingsHtml({ preference: 'light', effective: 'light', systemTheme: 'light' }, { activeCategory: 'minhas-permissoes', eligiblePersonal: false });
        a(!pubSettingsHtml.includes('data-settings-category="minhas-permissoes"'));
        await a.rejects(() => noRolePortal.read({ view: 'HISTORY' }), /AUTHORIZATION_DENIED/);
        await a.rejects(() => noRolePortal.read({ view: 'OPTIONS' }), /AUTHORIZATION_DENIED/);
        const hist = await adminPortal.read({ view: 'HISTORY', limit: 3 });
        a(Array.isArray(hist.events) && hist.events.length === 3 && hist.hasMore === true && typeof hist.nextCursor === 'string');
        const selfNoRole = await noRolePortal.read({ view: 'SELF' });
        a.equal(selfNoRole.selfAccess.active, true);
        const selfAfterRev = await advAdmPortal.read({ view: 'SELF' });
        a.equal(selfAfterRev.selfAccess.active, true);
        a.equal(selfAfterRev.personId, 'PES_ADV_ADM');
      });
    } finally {
      await db.terminate();
      Object.assign(globalThis, prevGlobals);
    }
  }
);
