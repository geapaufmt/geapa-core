'use strict';
Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});

const fs = require('node:fs');
const http = require('node:http');
const path = require('node:path');
const crypto = require('node:crypto');
const vm = require('node:vm');
const { createRequire } = require('node:module');
const { pathToFileURL } = require('node:url');
const { test } = require('node:test');
const a = require('node:assert/strict');
const { initializeApp, getApps } = require('firebase-admin/app');
const { getAuth } = require('firebase-admin/auth');
const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { setup } = require('./people-fixture.cjs');
const { PROJECT, DEMO, EXECUTOR } = require('../src/environment.cjs');
const { handler, ORIGIN } = require('../src/http.cjs');
const { executeMember } = require('../src/member-executor.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { recoverProjection } = require('../src/projection-recovery.cjs');
const { readerQuery } = require('../src/reader-query.cjs');
const { Store, encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { READER_ROUTES, BLOCKED_OPERATIONAL_READER_ROUTES } = require('../src/canonical-catalogs.cjs');

test('R0-09 & R0-10 (real HTTP server + compiled Portal dist/dev & dist/prod + Firestore/Auth/Storage emulators): parity, DESLIGAMENTO_VOLUNTARIO, multi-user isolation, real Auth revocation, R0-07, pagination, Storage gate & cleanup', {
  skip: process.env.GEAPA_ONDA0R_EMULATOR_TEST !== '1'
}, async t => {
  const fixtureSpec = JSON.parse(fs.readFileSync(path.join(__dirname, '../config/paired-portal-fixture.json'), 'utf8').replace(/^\uFEFF/, ''));
  a.match(fixtureSpec.commit, /^[0-9a-f]{40}$/);
  a.ok(process.env.FIREBASE_STORAGE_EMULATOR_HOST, 'Storage emulator must run alongside Firestore/Auth in CI');

  const portalRoot = process.env.GEAPA_AXIS_PORTAL_ROOT ||
    ['../../../geapa-portal-onda0r', '../../../geapa-portal', '../../../convergencia-portal']
      .map(p => path.resolve(__dirname, '..', p))
      .find(p => fs.existsSync(path.join(p, 'dist/dev/assets')) && fs.existsSync(path.join(p, 'dist/prod/assets')));

  if (process.env.GEAPA_AXIS_PORTAL_REQUIRED === '1') {
    a.ok(portalRoot && fs.existsSync(path.join(portalRoot, 'dist/dev/assets')) && fs.existsSync(path.join(portalRoot, 'dist/prod/assets')),
      'Paired Portal dist/dev and dist/prod assets are required');
    const prodManifest = JSON.parse(fs.readFileSync(path.join(portalRoot, 'build/prod-manifest.json'), 'utf8'));
    a.equal(prodManifest.sourceCommit, fixtureSpec.commit, 'Paired Portal commit mismatch in CI');
  }
  a.ok(portalRoot, 'Portal workspace root is required for compiled dist/dev & dist/prod integration');

  const { JSDOM } = createRequire(path.join(portalRoot, 'package.json'))('jsdom');
  const { specializedReadersConfig } = await import(pathToFileURL(path.join(portalRoot, 'dist/dev/assets/act-command/specialized-readers-config.mjs')).href);
  for (const r of specializedReadersConfig.routes) a.ok(READER_ROUTES.has(r), 'Portal reader route missing in Core catalog: ' + r);
  for (const b of BLOCKED_OPERATIONAL_READER_ROUTES) a.ok(specializedReadersConfig.blockedRoutes.includes(b), 'Portal must block Core operational disabled route: ' + b);

  // Explicit declaration: Firebase App Check has no local Firebase Emulator; verifier is simulated here.
  const simulatedAppCheck = {
    mode: 'SIMULATED_NO_LOCAL_EMULATOR',
    verifyToken: async tkn => {
      if (tkn !== 'syn-appcheck') throw Object.assign(Error('invalid_app_check'), { code: 'appCheck/invalid-argument' });
      return { appId: 'SYN_APP' };
    }
  };

  const adminApp = getApps().find(x => x.name === 'onda0r-paired') || initializeApp({ projectId: DEMO }, 'onda0r-paired');
  const adminAuth = getAuth(adminApp);
  const db = new Firestore({ projectId: DEMO });
  const authRoot = 'http://127.0.0.1:9197/identitytoolkit.googleapis.com/v1/accounts:';
  const storageOrigin = 'http://' + process.env.FIREBASE_STORAGE_EMULATOR_HOST;
  const bucket = 'demo-geapa-functions-local.appspot.com';

  const createAuthUser = async email => {
    const resp = await fetch(authRoot + 'signUp?key=demo', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ email, password: 'SynTestPassword#2026', returnSecureToken: true })
    });
    a.equal(resp.status, 200, 'signUp ' + email);
    const u = await resp.json();
    await adminAuth.updateUser(u.localId, { emailVerified: true });
    return u;
  };

  const createdUsers = [];
  const createdStorageObjects = [];
  let httpServer = null;

  try {
    const userA = await createAuthUser('rh.director.' + Date.now() + '@geapa.example.invalid');
    const userB = await createAuthUser('other.member.' + Date.now() + '@geapa.example.invalid');
    const userRevoke = await createAuthUser('revoke.target.' + Date.now() + '@geapa.example.invalid');
    createdUsers.push(userA, userB, userRevoke);

    const realUid = userA.localId;
    const now = Date.now();
    const base = setup('DIRETOR_RECURSOS_HUMANOS', 1);
    const rawDocs = base.docs;
    const clone = v => (v === undefined ? undefined : decode(encode(v)));
    const cuiabaDay = (ms, days = 0) => new Date(ms - 4 * 3600000 + days * 86400000).toISOString().slice(0, 10);
    const year = Number(cuiabaDay(now).slice(0, 4));
    const personId = 'PERSON_000';
    const linkId = 'LINK_0';
    const volReqId = 'a'.repeat(32);
    const caseId = cycle => JSON.parse(base.domain.run('x=>f4MemberAttendanceCases_().caseId(x.person,x.cycle)', { person: personId, cycle }));

    const cloneDocValue = v => {
      if (typeof v === 'string') return v.replaceAll('CF_ADMIN', realUid);
      if (v && typeof v === 'object' && v.constructor?.name === 'Timestamp') return new Timestamp(v.seconds, v.nanoseconds);
      if (Array.isArray(v)) return v.map(cloneDocValue);
      if (v && typeof v === 'object') {
        const out = {};
        for (const [pk, pv] of Object.entries(v)) out[pk] = cloneDocValue(pv);
        return out;
      }
      return v;
    };
    const docs = {};
    for (const [k, v] of Object.entries(rawDocs)) {
      docs[k.replaceAll('CF_ADMIN', realUid)] = cloneDocValue(v);
    }

    const actor = docs['memberAuthBindings/' + realUid];
    const subject = docs['memberAuthzSubjects/' + actor.idPessoa];
    const sp = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
    docs['memberAuthzPolicies/' + sp.policyId] = {
      schemaVersion: 'member-authz-policy-v13', id: sp.policyId, revision: sp.policyRevision, active: true,
      origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN_APPROVAL', issuedAt: sp.issuedAt, expiresAt: sp.expiresAt,
      proofKind: 'SELF', capabilities: ['MEMBERS_SELF_READ'], actorSelector: { kind: 'SELF' },
      targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: ['memberCurrentStates/' + actor.idPessoa], commandScopes: ['OWN_MEMBER_RESOURCES'] },
      fieldMasks: sp.fieldMasks
    };

    // Unprivileged User B identity record (no RH policy, not in actorUids)
    docs['memberIdentities/PES_USER_B'] = { ...clone(docs['memberIdentities/PES-000001']), id: 'PES_USER_B', idPessoa: 'PES_USER_B', displayName: 'Outro Membro' };
    docs['memberAuthBindings/' + userB.localId] = {
      schemaVersion: 'member-auth-binding-v1', uid: userB.localId, idPessoa: 'PES_USER_B', active: true, domainVersion: 'm11', bindingVersion: 1,
      updatedAt: Timestamp.fromMillis(now - 1000)
    };
    docs['memberCurrentStates/PES_USER_B'] = { ...clone(docs['memberCurrentStates/PES-000001']), idPessoa: 'PES_USER_B' };
    docs['memberAuthzSubjects/PES_USER_B'] = { ...clone(docs['memberAuthzSubjects/PES-000001']), idPessoa: 'PES_USER_B' };

    // Target PES-000002 for DESLIGAMENTO_VOLUNTARIO (zero active functions)
    docs['memberIdentities/PES-000002'] = { ...clone(docs['memberIdentities/PES-000001']), id: 'PES-000002', idPessoa: 'PES-000002', displayName: 'Membro Desligamento' };
    docs['memberLinks/VINC-002'] = { ...clone(docs['memberLinks/VINC-001']), id: 'VINC-002', idPessoa: 'PES-000002', type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null };
    docs['memberPrivateProfiles/PES-000002'] = { ...clone(docs['memberPrivateProfiles/PES-000001']), id: 'PES-000002', idPessoa: 'PES-000002' };
    docs['memberCurrentStates/PES-000002'] = { ...clone(docs['memberCurrentStates/PES-000001']), idPessoa: 'PES-000002' };
    docs['memberPortalProfiles/PES-000002'] = { ...clone(docs['memberPortalProfiles/PES-000001']), idPessoa: 'PES-000002' };
    docs['memberAuthzSubjects/PES-000002'] = { ...clone(docs['memberAuthzSubjects/PES-000001']), idPessoa: 'PES-000002' };
    docs['memberAggregateHeads/PES-000002'] = {
      schemaVersion: 'm11-head-v1', id: 'PES-000002', kind: 'PERSON', revision: 1,
      paths: ['memberIdentities/PES-000002', 'memberLinks/VINC-002', 'memberPrivateProfiles/PES-000002']
    };
    const minutesObj = {
      parametroId: 'DESLIGAMENTO_VOLUNTARIO_DECISAO_FINAL_EXIGE_ATA',
      valor: false,
      tipoValor: 'BOOLEANO',
      unidade: 'NAO_APLICAVEL',
      baseLegal: 'REGIMENTO_INTERNO',
      vigente: true,
      moduloSistema: 'MEMBROS'
    };
    docs['memberOperationalConfig/voluntaryExit'] = {
      schemaVersion: 'member-voluntary-policy-v1', revision: 1, enabled: true,
      minutes: minutesObj, presentationBlockDays: 0, approvalRef: 'APPR_VOL_EXIT', source: { document: 'regimento' }
    };
    docs['memberVoluntaryIndexes/PES-000002'] = {
      schemaVersion: 'member-voluntary-index-v1', personId: 'PES-000002', revision: 1,
      activeRequestId: volReqId, requestIds: [volReqId]
    };
    docs['memberVoluntaryRequests/' + volReqId] = {
      schemaVersion: 'member-voluntary-request-v1', id: volReqId, revision: 2,
      personId: 'PES-000002', linkId: 'VINC-002', modality: 'DESLIGAMENTO_APOS_HOMOLOGACAO',
      status: 'EM_ANALISE', reason: 'Solicito desligamento voluntario regular.',
      semesterId: null, semesterEndSnapshot: null, minutesSnapshot: clone(minutesObj), policyRevision: 1,
      createdAt: Timestamp.fromMillis(now - 5000), updatedAt: Timestamp.fromMillis(now - 1000),
      createdByUid: realUid,
      history: [{ action: 'SUBMIT', actorUid: realUid, at: Timestamp.fromMillis(now - 5000), before: null, after: 'RECEBIDO', note: '' }],
      decision: null,
      submission: { reasonCategory: 'PESSOAL', documentReference: 'DOC-1', acknowledged: true, version: 'PORTAL_VINCULO_V2' }
    };
    docs['memberAuthzPolicies/POL_EXIT'] = {
      schemaVersion: 'member-authz-policy-v13', id: 'POL_EXIT', revision: 1, active: true,
      origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN_APPROVAL',
      issuedAt: Timestamp.fromMillis(now - 10000), expiresAt: Timestamp.fromMillis(now + 3600000),
      proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
      capabilities: ['MEMBERS_VOLUNTARY_EXIT_EXECUTE'],
      fieldMasks: { MEMBERS_VOLUNTARY_EXIT_EXECUTE: [] },
      targets: { ownPerson: false, allowedTargetScopes: ['RECURSOS_HUMANOS'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000002'], allowedResources: ['memberVoluntaryRequests/' + volReqId], commandScopes: ['VOLUNTARY_REVIEW'] }
    };

    const resources = ['memberLinks/' + linkId, 'memberAttendanceCases/' + caseId('C1')];
    docs['memberAuthzPolicies/RH_CASE_READ'] = {
      ...docs['memberAuthzPolicies/PEOPLE_POLICY'],
      id: 'RH_CASE_READ',
      capabilities: ['MEMBERS_CASE_READ'],
      targets: { ...docs['memberAuthzPolicies/PEOPLE_POLICY'].targets, allowedResources: resources },
      fieldMasks: { MEMBERS_CASE_READ: ['attendanceCases'] }
    };
    docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'] = {
      ...docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'],
      actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' }
    };
    docs['memberExplicitGrants/SYN_RH'] = {
      schemaVersion: 'member-explicit-grant-v13', id: 'SYN_RH', revision: 1, active: true, origin: 'SYN_TEST',
      approvalRef: 'SYN_APPROVAL', issuerRef: 'SYN_AUTHORITY', uid: realUid, idPessoa: actor.idPessoa,
      bindingVersion: actor.bindingVersion, subjectEpoch: subject.authzEpoch,
      issuedAt: Timestamp.fromMillis(now - 1000), expiresAt: Timestamp.fromMillis(now + 3600000),
      capabilities: ['MEMBERS_DISCIPLINE_EXECUTE'], actorScopes: ['RECURSOS_HUMANOS'],
      targets: { ownPerson: false, allowedTargetScopes: ['RECURSOS_HUMANOS'], allowedBoards: [], allowedRoles: [], allowedPersons: [personId], allowedResources: resources, commandScopes: ['ATTENDANCE_RH'] },
      fieldMasks: { MEMBERS_DISCIPLINE_EXECUTE: [] }, environment: 'DEV', runId: null
    };
    docs['memberOperationalConfig/portal'] = {
      ...docs['memberOperationalConfig/portal'],
      policyIds: ['PEOPLE_POLICY', 'RH_CASE_READ', 'POL_EXIT'],
      commands: ['members.attendance.record', 'members.discipline.dismiss', 'members.membership.voluntaryExit', 'members.voluntary.review'],
      disciplineGrantIds: ['SYN_RH']
    };
    docs['memberExecutorControl/current'] = {
      schemaVersion: 'member-executor-control-v1', projectId: PROJECT, enabled: true, revision: 1,
      actorUids: [realUid], scopeIds: ['SYN_RH'], startsAt: now - 1000, expiresAt: now + 3600000,
      browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
    };
    docs['memberExecutorScopes/SYN_RH'] = {
      schemaVersion: 'member-executor-scope-v1', id: 'SYN_RH', projectId: PROJECT, synthetic: true,
      revision: 1, personIds: [personId, 'PES-000002'], approvalRefs: []
    };
    for (const type of ['members.attendance.record', 'members.discipline.dismiss', 'members.membership.voluntaryExit', 'members.voluntary.review']) {
      const routeId = 'MEMBERS_' + type.slice(8).replaceAll('.', '_').toUpperCase();
      docs['commandExecutorRoutes/' + routeId] = {
        schemaVersion: 'member-executor-route-v1', projectId: PROJECT, routeId, commandType: type, scopeId: 'SYN_RH',
        syntheticOnly: true, executor: EXECUTOR, state: 'ACTIVE', epoch: 1, revision: 1, actorUids: [realUid],
        operationIds: [], maxOperations: 40, startsAt: now - 1000, expiresAt: now + 3600000
      };
    }
    docs['presentationCycles/C1'] = {
      id: 'C1', revision: 1, recordMode: 'NEW_V2', status: 'OPEN',
      civilStart: `${year - 1}-01-01`, civilEnd: `${year + 1}-12-31`,
      currentConfigRef: { kind: 'config', parent: 'C1', id: 'CFG' }
    };
    docs['presentationCycles/C1/configRevisions/CFG'] = {
      id: 'CFG', revision: 1, approved: true, parameters: { attendanceDisciplinePolicyRef: { kind: 'policy', id: 'SYN_NORM_C1' } }
    };
    docs['presentationPolicyReferences/SYN_NORM_C1'] = {
      id: 'SYN_NORM_C1', revision: 1, approved: true, active: true, usage: 'ATTENDANCE_DISCIPLINE',
      attendanceDiscipline: {
        schemaVersion: 'attendance-discipline-rules-v1', normativeReference: 'Synthetic paired test',
        informalBasisPoints: 6000, formalBasisPoints: 8000, limitBasisPoints: 10000, manifestationDays: 7
      }
    };
    docs['projectionRecoveryControl/current'] = {
      schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: '', enabled: true, revision: 1,
      startsAt: now - 1000, expiresAt: now + 3600000, readModelCommands: [], policyIds: ['CF_DEV_ACT_POLICY'],
      browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
      specializedReaders: { enabled: true, actorUids: [realUid], routes: ['/act/context', '/admin/frequencia-rh/providencias', '/admin/solicitacoes-vinculo', '/admin/solicitacoes-vinculo/detalhe'] }
    };

    // Seed calendarAssignments & activityPresentations for cursor/tie/page tests
    docs['presentationUnitHeads/U_TIE_A'] = { id: 'U_TIE_A', recordMode: 'NEW_V2', revision: 1, operationId: '0'.repeat(32) };
    const sameTs = Timestamp.fromMillis(now - 5000);
    docs['calendarAssignments/CA_B'] = { id: 'CA_B', unitRef: { kind: 'unit', id: 'U_TIE_A' }, createdAt: sameTs, state: 'ACTIVE' };
    docs['calendarAssignments/CA_A'] = { id: 'CA_A', unitRef: { kind: 'unit', id: 'U_TIE_A' }, createdAt: sameTs, state: 'ACTIVE' };
    docs['calendarAssignments/CA_C'] = { id: 'CA_C', unitRef: { kind: 'unit', id: 'U_TIE_A' }, createdAt: Timestamp.fromMillis(now - 9000), state: 'ACTIVE' };
    const expectedPageIds = [];
    for (let i = 1; i <= 14; i++) {
      const id = 'U-2026-' + String(i).padStart(4, '0');
      expectedPageIds.push(id);
      docs['presentationUnitHeads/' + id] = {
        id, revision: 1, recordMode: 'NEW_V2',
        personRef: { kind: 'person', id: 'PES-PAGE-01' },
        cycleRef: { kind: 'cycle', id: 'CYC_2026' }
      };
    }
    for (let i = 1; i <= 13; i++) {
      const id = 'APR-2026-1-' + String(i).padStart(4, '0');
      expectedPageIds.push(id);
      docs['canonicalPresentations/' + id] = {
        id, revision: 1, recordMode: 'HISTORICAL_PARTIAL',
        personRef: { resolution: 'RESOLVED', ref: { kind: 'person', id: 'PES-PAGE-01' } },
        activityRef: { resolution: 'RESOLVED', ref: { kind: 'activity', id: 'ATV-2026-1-' + String(i).padStart(4, '0') } }
      };
    }
    expectedPageIds.sort((x, y) => (x < y ? -1 : x > y ? 1 : 0));

    await fetch('http://127.0.0.1:8187/emulator/v1/projects/' + DEMO + '/databases/(default)/documents', { method: 'DELETE' });
    const seedBatch = db.batch();
    for (const [p, v] of Object.entries(docs)) seedBatch.set(db.doc(p), v);
    await seedBatch.commit();

    // Real Auth Emulator verifier using firebase-admin/auth (verifyIdToken(..., true)).
    // Separate explicit hook toggle is only activated inside its explicitly labeled hook subtest.
    let explicitHookRevoked = false;
    let activeLogSink = () => {};
    let activeHooks = {};
    const authVerifier = {
      verifyIdToken: async (tok, checkRevoked) => {
        a.equal(checkRevoked, true);
        if (explicitHookRevoked) throw Object.assign(Error('explicit hook simulated revocation'), { code: 'auth/id-token-revoked' });
        return adminAuth.verifyIdToken(tok, true);
      }
    };

    const httpStats = { total: 0, log: [] };
    const coreHttpHandler = handler({
      runtime: async () => ({ db, auth: authVerifier, appCheck: simulatedAppCheck, hooks: activeHooks }),
      execute: opts => {
        if (opts.body?.action === 'actRead') return readAct(opts);
        if (['projectionRecover', 'projectionStatus'].includes(opts.body?.action)) return recoverProjection(opts);
        return executeMember(opts);
      },
      actions: ['actRead', 'projectionRecover', 'projectionStatus', 'memberPrepare', 'memberExecute', 'memberRecover', 'memberStatus'],
      log: s => activeLogSink(s)
    });

    httpServer = http.createServer((req, res) => {
      const chunks = [];
      req.on('data', c => chunks.push(c));
      req.on('end', async () => {
        const rawBody = Buffer.concat(chunks);
        let body = {};
        if (rawBody.length) {
          try { body = JSON.parse(rawBody.toString('utf8')); } catch { body = {}; }
        }
        httpStats.total++;
        httpStats.log.push({ method: req.method, action: body?.action || null, route: body?.request?.route || null });
        const expressReq = {
          method: req.method,
          headers: req.headers,
          rawBody,
          body
        };
        const expressRes = {
          set(k, v) { res.setHeader(k, v); },
          status(n) { res.statusCode = n; return this; },
          json(v) {
            if (!res.headersSent) res.setHeader('Content-Type', 'application/json');
            res.end(JSON.stringify(v));
            return this;
          },
          send(v) {
            res.end(v === undefined ? '' : String(v));
            return this;
          }
        };
        await coreHttpHandler(expressReq, expressRes);
      });
    });

    await new Promise(resolve => httpServer.listen(0, '127.0.0.1', resolve));
    const { port } = httpServer.address();
    const endpoint = `http://127.0.0.1:${port}/`;

    const postOverHttp = async (action, request, { idToken = userA.idToken, log = () => {}, hooks = {} } = {}) => {
      activeLogSink = log;
      activeHooks = hooks;
      try {
        const resp = await fetch(endpoint, {
          method: 'POST',
          headers: {
            origin: ORIGIN,
            authorization: 'Bearer ' + idToken,
            'content-type': 'application/json',
            'x-firebase-appcheck': 'syn-appcheck'
          },
          body: JSON.stringify({ action, request })
        });
        const correlationId = resp.headers.get('x-geapa-correlation-id');
        const json = await resp.json();
        return { status: resp.status, correlationId, body: json };
      } finally {
        activeLogSink = () => {};
        activeHooks = {};
      }
    };

    await t.test('A. Compiled Portal (dist/dev + admin-solicitacoes-vinculo.js) DESLIGAMENTO_VOLUNTARIO over real HTTP (0 HTTP on blocks -> prepare -> execute -> duplicate execute -> recover -> CAS 409)', async () => {
      const { createMemberOperations } = await import(pathToFileURL(path.join(portalRoot, 'dist/dev/assets/act-command/member-operations.mjs')).href);
      const adminVinculoSrc = fs.readFileSync(path.join(portalRoot, 'dist/dev/assets/act-ui/admin-solicitacoes-vinculo.js'), 'utf8');

      const dom = new JSDOM(
        '<!doctype html><html><body><div id="admin-solicitacoes-vinculo-content"></div><div id="admin-vinculo-modal" hidden><div id="admin-vinculo-modal-content"></div></div></body></html>',
        { url: 'https://portal.geapa.example.invalid/', runScripts: 'outside-only' }
      );
      const win = dom.window;
      const toasts = [];
      let currentDetailDto = null;
      let capturedPreparedRequest = null;
      let capturedKey = null;

      const authStub = {
        listeners: new Set(),
        capture: () => ({ uid: userA.localId, generation: 1 }),
        assert: () => {}
      };
      const memberOps = createMemberOperations({
        auth: authStub,
        read: async (route, params) => {
          if (route === '/admin/solicitacoes-vinculo/detalhe') {
            // Confirm real HTTP actRead queries Firestore Emulator and returns the dossier DTO
            const realRead = await postOverHttp('actRead', { route: '/admin/solicitacoes-vinculo/detalhe', params: { payload: JSON.stringify({ idSolicitacao: params.idSolicitacao || volReqId }) } });
            a.equal(realRead.status, 200, JSON.stringify(realRead.body));
            a.equal(realRead.body.route, '/admin/solicitacoes-vinculo/detalhe');
            return { ok: true, data: currentDetailDto || realRead.body.result.data };
          }
          return { ok: true, data: { items: [], nextCursor: null } };
        },
        request: async (_contract, payload) => {
          const opId = crypto.randomBytes(16).toString('hex');
          const res = await postOverHttp('memberPrepare', { operationId: opId, route: payload.route, payload: payload.payload });
          a.equal(res.status, 200, JSON.stringify(res.body));
          capturedPreparedRequest = res.body.request;
          capturedKey = res.body.key;
          return { request: res.body.request, key: res.body.key };
        },
        execute: async (_slot, _input, prepareFn) => {
          const prep = await prepareFn(crypto.randomBytes(16).toString('hex'));
          const exec = await postOverHttp('memberExecute', prep.request);
          a.equal(exec.status, 200, JSON.stringify(exec.body));
          return { operationId: prep.key.operationId, receipt: exec.body.result, dto: exec.body.dto };
        }
      });

      win.PortalDesign = {
        statusBadge: (lbl) => `<span>${lbl}</span>`,
        statusToneFor: () => 'pending',
        formatDatePtBr: v => String(v || ''),
        techDetails: (t, _rows, body) => `<section><h4>${t}</h4>${body || ''}</section>`,
        openDetailDialog: el => { el.hidden = false; },
        closeDetailDialog: el => { if (el) el.hidden = true; },
        header: (t, d, aHtml) => `<header><h1>${t}</h1><p>${d}</p>${aHtml}</header>`,
        filters: (a, b, f) => a + b + f,
        emptyState: ({ title }) => `<p>${title}</p>`
      };
      win.PortalGeapaUi = {
        escaparHtml: s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])),
        mostrarToast: msg => toasts.push(msg)
      };
      win.PortalGeapaNavigation = { getRotaAtual: () => 'admin-solicitacoes-vinculo' };
      win.PortalGeapaApi = {
        apiGet: async (route, query) => {
          const parsed = query?.payload ? JSON.parse(query.payload) : {};
          return memberOps.get(route, parsed);
        },
        apiPost: async (route, { payload }) => memberOps.post(route, JSON.parse(payload))
      };

      const ctx = dom.getInternalVMContext();
      vm.runInContext(adminVinculoSrc, ctx);

      const baseDetail = divergence => ({
        solicitacao: {
          ID_SOLICITACAO: volReqId,
          STATUS_SOLICITACAO: 'EM_ANALISE',
          TIPO_SOLICITACAO: 'DESLIGAMENTO_VOLUNTARIO',
          MODALIDADE_SOLICITADA: 'DESLIGAMENTO_APOS_HOMOLOGACAO',
          VALIDACAO_APRESENTACAO: 'PENDENTE',
          VALIDACAO_FUNCAO_ATIVA: 'CONCLUIDA'
        },
        pessoa: { nome: 'Membro Desligamento' },
        revision: 2,
        parametrosNormativos: { divergencias: [] },
        requisitosDecisaoFinal: divergence
          ? { possuiDivergencia: true, exigeTratamentoTransicao: true, snapshot: null, vigente: null }
          : { possuiDivergencia: false, exigeAta: false, baseLegal: 'REGIMENTO_INTERNO' }
      });

      const doc = win.document;
      const waitFor = async (pred, timeoutMs = 8000) => {
        const deadline = Date.now() + timeoutMs;
        while (Date.now() < deadline) {
          const val = pred();
          if (val) return val;
          await new Promise(r => setTimeout(r, 25));
        }
        return pred();
      };
      const openButtonTrigger = async () => {
        const trigger = doc.createElement('button');
        trigger.setAttribute('data-admin-vinculo-detail', volReqId);
        doc.body.appendChild(trigger);
        trigger.click();
        await waitFor(() => doc.querySelector('[data-admin-vinculo-action]') || doc.querySelector('#admin-vinculo-modal-content .is-error'));
        const contentHtml = doc.getElementById('admin-vinculo-modal-content')?.innerHTML || '';
        a.ok(doc.querySelector('[data-admin-vinculo-action]'), 'Expected [data-admin-vinculo-action], got: ' + contentHtml);
      };

      // 1) Divergence ATA_RULE_CHANGED: client blocks -> 0 HTTP requests on submit
      currentDetailDto = baseDetail(true);
      await openButtonTrigger();
      a.ok(doc.querySelector('[data-admin-vinculo-divergence-block]'));
      {
        const form = doc.querySelector('[data-admin-vinculo-action]');
        form.elements.acao.value = 'homologar-efetivar-desligamento';
        form.elements.acao.dispatchEvent(new win.Event('change', { bubbles: true }));
        a.equal(form.querySelector('[type="submit"]').disabled, true);
        form.elements.justificativaAdministrativaReforcada.value = 'Justificativa valida com mais de 10 chars';
        form.elements.confirmacaoReforcada.checked = true;
        const beforeHttp = httpStats.total;
        form.dispatchEvent(new win.Event('submit', { bubbles: true, cancelable: true }));
        await waitFor(() => toasts.length > 0);
        a.equal(httpStats.total, beforeHttp, 'Divergence submit MUST issue 0 HTTP requests');
        a.ok(toasts.at(-1)?.message.includes('ATA_RULE_CHANGED'), JSON.stringify(toasts));
      }

      // 2) Clean detail fetched LIVE via HTTP actRead -> check minLength 10 / 20 / maxLength 4000 client blocks -> 0 HTTP requests
      currentDetailDto = null;
      await openButtonTrigger();
      {
        const form = doc.querySelector('[data-admin-vinculo-action]');
        const runBlockedSubmit = async (acao, reasonText, checked = true) => {
          form.elements.acao.value = acao;
          form.elements.acao.dispatchEvent(new win.Event('change', { bubbles: true }));
          form.elements.observacao.value = 'Observacao de conferencia RH';
          form.elements.justificativaAdministrativaReforcada.value = reasonText;
          form.elements.confirmacaoReforcada.checked = checked;
          const beforeHttp = httpStats.total;
          const toastCountBefore = toasts.length;
          form.dispatchEvent(new win.Event('submit', { bubbles: true, cancelable: true }));
          await waitFor(() => toasts.length > toastCountBefore);
          a.equal(httpStats.total, beforeHttp, 'Invalid length check must issue 0 HTTP requests for ' + acao);
        };
        await runBlockedSubmit('homologar-efetivar-desligamento', '123456789'); // 9 < 10
        await runBlockedSubmit('indeferir', 'a'.repeat(19)); // 19 < 20
        await runBlockedSubmit('homologar-efetivar-desligamento', 'a'.repeat(4001)); // 4001 > 4000
      }

      // 3) Valid homologar-efetivar-desligamento (11 chars >= 10) -> real HTTP memberPrepare + memberExecute
      toasts.length = 0;
      {
        const form = doc.querySelector('[data-admin-vinculo-action]');
        form.elements.acao.value = 'homologar-efetivar-desligamento';
        form.elements.acao.dispatchEvent(new win.Event('change', { bubbles: true }));
        form.elements.observacao.value = 'Aprovacao documental de desligamento voluntario';
        form.elements.justificativaAdministrativaReforcada.value = 'Parecer RH.'; // 11 chars >= 10
        form.elements.confirmacaoReforcada.checked = true;
        const beforeHttp = httpStats.total;
        form.dispatchEvent(new win.Event('submit', { bubbles: true, cancelable: true }));
        await waitFor(() => toasts.length > 0 && !doc.getElementById('admin-vinculo-modal').hasAttribute('aria-busy'));
        a.ok(httpStats.total > beforeHttp);
        a.ok(toasts.some(x => x.type === 'success'), 'Expected success toast after real HTTP execute, got: ' + JSON.stringify(toasts));
      }

      const savedVolReq = (await db.doc('memberVoluntaryRequests/' + volReqId).get()).data();
      a.equal(savedVolReq.revision, 3);
      a.equal(savedVolReq.status, 'EXECUTADO');
      const eventsSnapBeforeReplay = await db.collection('memberEvents').where('idPessoa', '==', 'PES-000002').get();
      a.equal(eventsSnapBeforeReplay.size, 1);
      a.equal(eventsSnapBeforeReplay.docs[0].data().effect, 'DESLIGAMENTO');

      // 4) Separate duplicate HTTP memberExecute resend of same prepared request -> RECOVERED, no 2nd memberEvents
      const dupExec = await postOverHttp('memberExecute', capturedPreparedRequest);
      a.equal(dupExec.status, 200, JSON.stringify(dupExec.body));
      a.equal(dupExec.body.result.state, 'RECOVERED');
      const eventsSnapAfterDup = await db.collection('memberEvents').where('idPessoa', '==', 'PES-000002').get();
      a.equal(eventsSnapAfterDup.size, 1);

      // 5) Separate HTTP memberRecover -> RECOVERED, no 2nd write
      const recRes = await postOverHttp('memberRecover', capturedKey);
      a.equal(recRes.status, 200);
      a.equal(recRes.body.result.state, 'RECOVERED');
      a.equal((await db.doc('memberVoluntaryRequests/' + volReqId).get()).data().revision, 3);

      // 6) Stale CAS revision -> 409 REVISION_CONFLICT
      const stalePrep = await postOverHttp('memberPrepare', {
        operationId: crypto.randomBytes(16).toString('hex'),
        route: '/admin/solicitacoes-vinculo/acao',
        payload: {
          requestId: volReqId,
          revision: 2, // stale after commit bumped revision to 3
          action: 'APPROVE',
          reason: 'Tentativa obsoleta com revisao antiga',
          minutesReference: '',
          confirmed: true,
          externalReview: { presentations: 'REVIEWED', materials: 'REVIEWED', functions: 'REVIEWED', basis: 'Parecer com revisao obsoleta para testar conflito.' }
        }
      });
      a.equal(stalePrep.status, 409);
      a.equal(stalePrep.body.error.code, 'REVISION_CONFLICT');
    });

    await t.test('B. Multi-user isolation, explicit beforeCommit hook, real Firebase Auth Emulator revokeRefreshTokens, and sync/async logger isolation', async () => {
      const op1 = crypto.randomBytes(16).toString('hex');
      const head = (await db.doc('memberAggregateHeads/' + personId).get()).data();
      const prepInput = {
        operationId: op1,
        route: '/admin/frequencia-rh/providencia',
        payload: {
          personId, linkId, cycleId: 'C1', personRevision: head.revision, caseRevision: 0,
          action: 'FOLLOW_UP', occurrenceDate: cuiabaDay(now, -2),
          reason: 'Decisao administrativa documentada no emulador',
          documentReference: 'SYN_DOC_1', decisionReference: 'SYN_DEC_1', confirmed: true
        }
      };

      const prepRes = await postOverHttp('memberPrepare', prepInput);
      a.equal(prepRes.status, 200, JSON.stringify(prepRes.body));

      // Sync throwing logger on real HTTP execute -> still 200 COMPLETED, 1 execution
      let execLogs = 0;
      const execRes = await postOverHttp('memberExecute', prepRes.body.request, {
        log: () => { execLogs++; throw Error('SIMULATED_SYNC_LOG_OUTAGE'); }
      });
      a.equal(execLogs, 1);
      a.equal(execRes.status, 200);
      a.equal(execRes.body.result.state, 'COMPLETED');
      a.equal((await db.doc('memberAttendanceCases/' + caseId('C1')).get()).data().revision, 1);

      // Async Promise-rejecting logger on real HTTP memberRecover -> 200 RECOVERED, 0 unhandledRejection
      const unhandled = [];
      const onUnhandled = err => unhandled.push(err);
      process.on('unhandledRejection', onUnhandled);
      try {
        const recAsync = await postOverHttp('memberRecover', prepRes.body.key, {
          log: () => Promise.reject(Error('SIMULATED_ASYNC_LOG_OUTAGE'))
        });
        a.equal(recAsync.status, 200);
        a.equal(recAsync.body.result.state, 'RECOVERED');
        await new Promise(r => setImmediate(r));
        a.equal(unhandled.length, 0);
      } finally {
        process.off('unhandledRejection', onUnhandled);
      }

      // User B (real different Auth Emulator user) cannot access User A's operationId or execute RH route
      const userBStatusLogs = [];
      const userBStatus = await postOverHttp('memberStatus', prepRes.body.key, {
        idToken: userB.idToken,
        log: s => userBStatusLogs.push(JSON.parse(s))
      });
      a.ok([403, 404].includes(userBStatus.status));
      a.equal(userBStatusLogs[0].commandType, undefined);
      a.equal(userBStatusLogs[0].operationId, null);

      const userBPrep = await postOverHttp('memberPrepare', {
        ...prepInput,
        operationId: crypto.randomBytes(16).toString('hex')
      }, { idToken: userB.idToken });
      a.equal(userBPrep.status, 403);

      // Explicit beforeCommit hook test (explicitly labeled as hook simulation)
      const opHook = crypto.randomBytes(16).toString('hex');
      const head2 = (await db.doc('memberAggregateHeads/' + personId).get()).data();
      const currentCase = (await db.doc('memberAttendanceCases/' + caseId('C1')).get()).data();
      const prepHook = await postOverHttp('memberPrepare', {
        operationId: opHook,
        route: '/admin/frequencia-rh/providencia',
        payload: {
          personId, linkId, cycleId: 'C1', personRevision: head2.revision, caseRevision: currentCase.revision,
          action: 'FOLLOW_UP', occurrenceDate: cuiabaDay(now, -1),
          reason: 'Segunda decisao antes do hook explicito de revogacao',
          documentReference: 'SYN_DOC_2', decisionReference: 'SYN_DEC_2', confirmed: true
        }
      });
      a.equal(prepHook.status, 200);
      const hookEmitted = [];
      const hookRevRes = await postOverHttp('memberExecute', prepHook.body.request, {
        log: s => hookEmitted.push(JSON.parse(s)),
        hooks: { afterClaim: async () => { explicitHookRevoked = true; } }
      });
      explicitHookRevoked = false;
      a.equal(hookRevRes.status, 401);
      a.equal(hookRevRes.body.error.code, 'AUTH_BINDING_INVALID');
      a.equal((await db.doc('memberAttendanceCases/' + caseId('C1')).get()).data().revision, 1);
      a.equal(hookEmitted[0].commandType, 'members.attendance.record');
      a.equal(hookEmitted[0].operationId, opHook);

      // Real Firebase Auth Emulator revokeRefreshTokens (waits >= 1100ms because JWT auth_time has 1-second resolution)
      await new Promise(r => setTimeout(r, 1200));
      await adminAuth.revokeRefreshTokens(userRevoke.localId);
      const revokedLogs = [];
      const revokedRealRes = await postOverHttp('actRead', { route: '/act/context', params: {} }, {
        idToken: userRevoke.idToken,
        log: s => revokedLogs.push(JSON.parse(s))
      });
      a.equal(revokedRealRes.status, 401);
      a.equal(revokedRealRes.body.error.code, 'AUTH_BINDING_INVALID');
      a.equal(revokedLogs[0].route, undefined);
    });

    await t.test('C. R0-07 compiled dist/prod unavailable actions trigger 0 HTTP requests while enabled actions wire cleanly', async () => {
      const { cycleDashboard } = await import(pathToFileURL(path.join(portalRoot, 'dist/prod/assets/act-ui/admin-panels.mjs')).href);
      const prodRoutesJson = JSON.parse(fs.readFileSync(path.join(portalRoot, 'dist/prod/assets/act-command/act-flow-executor-routes.json'), 'utf8'));
      a.ok(prodRoutesJson.routes.includes('/admin/ciclos-semestres/frequencia/reconhecer'));
      a.ok(!prodRoutesJson.routes.includes('/admin/ciclos-semestres/frequencia/salvar'));
      a.ok(!prodRoutesJson.routes.includes('/admin/ciclos-semestres/semestre'));

      const dom = new JSDOM('<!doctype html><html><body><div id="mount"></div></body></html>', { url: 'https://portal.geapa.example.invalid/' });
      const win = dom.window;
      const mount = win.document.getElementById('mount');
      mount.innerHTML = cycleDashboard({
        canCreateCycle: true,
        canSaveSemester: true,
        cycles: [{ id: 'CYC_2026', label: '2026', status: 'OPEN', revision: 1, civilStart: '2026-01-01', civilEnd: '2026-12-31' }],
        semesters: [{ id: 'SEM_2026_1', label: '2026/1', status: 'ACTIVE', civilStart: '2026-02-01', civilEnd: '2026-07-01', cycleId: 'CYC_2026' }]
      }, 'semesters', { semesterWriteAvailable: false });

      const newSemesterBtn = mount.querySelector('[data-semester-new]');
      a.ok(newSemesterBtn);
      a.equal(newSemesterBtn.disabled, true);
      const beforeHttp = httpStats.total;
      newSemesterBtn.click();
      await new Promise(r => setTimeout(r, 20));
      a.equal(httpStats.total, beforeHttp, 'Clicking disabled unavailable dist/prod control must issue 0 HTTP calls');
    });

    await t.test('D. Real Firestore calendarAssignments ties/cursor, f4ActivitiesOwnPresentationPage_, readAct & Storage gate + cleanup', async () => {
      const q1 = readerQuery(db, {
        collection: 'calendarAssignments',
        filters: [{ field: 'unitRef', op: 'EQUAL', value: encode({ kind: 'unit', id: 'U_TIE_A' }) }],
        order: [{ field: 'createdAt', direction: 'DESCENDING' }, { field: '__name__', direction: 'ASCENDING' }],
        limit: 2
      }, decode);
      const snap1 = await q1.get();
      a.deepEqual(snap1.docs.map(d => 'calendarAssignments/' + d.id), ['calendarAssignments/CA_A', 'calendarAssignments/CA_B']);
      const lastDoc = snap1.docs.at(-1);
      const nextCursor = [
        encode(lastDoc.data().createdAt),
        { referenceValue: 'projects/' + PROJECT + '/databases/(default)/documents/calendarAssignments/' + lastDoc.id }
      ];

      const q2 = readerQuery(db, {
        collection: 'calendarAssignments',
        filters: [{ field: 'unitRef', op: 'EQUAL', value: encode({ kind: 'unit', id: 'U_TIE_A' }) }],
        order: [{ field: 'createdAt', direction: 'DESCENDING' }, { field: '__name__', direction: 'ASCENDING' }],
        limit: 2,
        cursor: nextCursor
      }, decode);
      const snap2 = await q2.get();
      a.deepEqual(snap2.docs.map(d => 'calendarAssignments/' + d.id), ['calendarAssignments/CA_C']);

      const pageStore = new Store(db, { uid: realUid });
      pageStore.specializedReaders = true;
      pageStore.guard = () => {
        pageStore.control = { policyIds: ['CF_DEV_ACT_POLICY'] };
        return pageStore.control;
      };
      const pageDomain = createDomain(raw => pageStore.io(raw));
      const runPage = (pId, cursor, pageSize, fence = 7) => pageStore.read(() => JSON.parse(pageDomain.run(x =>
        f4ActivitiesOwnPresentationPage_({
          db: nodeDb,
          config: { projectId: x.projectId },
          personId: x.pId,
          fence: x.fence,
          cursor: x.cursor,
          includeHistorical: true,
          pageSize: x.pageSize
        }), { projectId: PROJECT, pId, cursor, pageSize, fence })));

      for (const perPage of [10, 15, 20, 25]) {
        let cursor = null;
        const collected = [];
        for (let guard = 0; guard < 5; guard++) {
          const out = await runPage('PES-PAGE-01', cursor, perPage);
          collected.push(...out.items.map(i => i.id));
          if (!out.pagination.hasMore) {
            a.equal(out.pagination.nextCursor, null);
            break;
          }
          a.ok(out.pagination.nextCursor);
          cursor = out.pagination.nextCursor;
        }
        a.deepEqual(collected, expectedPageIds);
      }
      const emptyOut = await runPage('PES-EMPTY-01', null, 20);
      a.deepEqual(emptyOut.items, []);
      a.equal(emptyOut.pagination.hasMore, false);
      const first10 = await runPage('PES-PAGE-01', null, 10, 7);
      await a.rejects(() => runPage('PES-PAGE-01', first10.pagination.nextCursor, 10, 8), /STALE_REVISION/);

      const rhReadLogs = [];
      const rhRead = await postOverHttp('actRead', { route: '/admin/frequencia-rh/providencias', params: { cycleId: 'C1', personId } }, { log: s => rhReadLogs.push(JSON.parse(s)) });
      a.equal(rhRead.status, 200, JSON.stringify(rhRead.body));
      a.equal(rhRead.body.route, '/admin/frequencia-rh/providencias');
      a.equal(rhRead.body.result.data.items.length, 1);
      a.equal(rhReadLogs[0].route, '/admin/frequencia-rh/providencias');

      const badReadLogs = [];
      const badRead = await postOverHttp('actRead', { route: '/evil/probe-in-emulator', params: {} }, { log: s => badReadLogs.push(JSON.parse(s)) });
      a.equal(badRead.status, 403);
      a.equal(badReadLogs[0].route, undefined);

      // Storage Emulator gate verification
      const mediaId = 'edm_' + 'e'.repeat(28);
      const pubObj = 'public-editorial/dev/' + mediaId;
      createdStorageObjects.push(pubObj);
      const up = await fetch(`${storageOrigin}/v0/b/${bucket}/o?name=${encodeURIComponent(pubObj)}`, {
        method: 'POST',
        headers: { Authorization: 'Bearer owner', 'Content-Type': 'image/webp' },
        body: Buffer.from('RIFF\x10\x00\x00\x00WEBPVP8L\x04\x00\x00\x00/\x00\x00\x00\x00', 'binary')
      });
      a.equal(up.status, 200);
      a.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(pubObj)}?alt=media`)).status, 403);
      await db.doc('publicEditorialMedia/' + mediaId).set({
        schemaVersion: 'public-editorial-media-v1', id: mediaId, environment: 'dev', bucket, objectPath: pubObj,
        mime: 'image/webp', size: 24, width: 16, height: 16, sha256: 'e'.repeat(64), published: true, sanitized: true, revision: 1
      });
      a.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(pubObj)}?alt=media`)).status, 200);
      await db.doc('publicEditorialMedia/' + mediaId).delete();
      a.equal((await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(pubObj)}?alt=media`)).status, 403);
    });
  } finally {
    if (httpServer) {
      try { await new Promise(resolve => httpServer.close(resolve)); } catch {}
    }
    try { await fetch('http://127.0.0.1:8187/emulator/v1/projects/' + DEMO + '/databases/(default)/documents', { method: 'DELETE' }); } catch {}
    for (const obj of createdStorageObjects) {
      try {
        await fetch(`${storageOrigin}/v0/b/${bucket}/o/${encodeURIComponent(obj)}`, {
          method: 'DELETE',
          headers: { Authorization: 'Bearer owner' }
        });
      } catch {}
    }
    try { await db.terminate(); } catch {}
    for (const u of createdUsers) {
      try {
        await fetch(authRoot + 'delete?key=demo', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ idToken: u.idToken })
        });
      } catch {}
    }
  }
});
