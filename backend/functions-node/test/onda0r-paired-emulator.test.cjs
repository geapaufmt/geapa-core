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
const path = require('node:path');
const crypto = require('node:crypto');
const { pathToFileURL } = require('node:url');
const { test } = require('node:test');
const a = require('node:assert/strict');
const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { setup } = require('./people-fixture.cjs');
const { PROJECT, DEMO, EXECUTOR } = require('../src/environment.cjs');
const { handler, ORIGIN } = require('../src/http.cjs');
const { executeMember } = require('../src/member-executor.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { readerQuery } = require('../src/reader-query.cjs');
const { Store, encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { READER_ROUTES, BLOCKED_OPERATIONAL_READER_ROUTES } = require('../src/canonical-catalogs.cjs');

test('R0-09 & R0-10 (paired Portal + Firestore/Auth/Storage emulators): exact commit parity, transactional CAS/revocation/replay, pagination & telemetry isolation', {
  skip: process.env.GEAPA_ONDA0R_EMULATOR_TEST !== '1'
}, async t => {
  const fixtureSpec = JSON.parse(fs.readFileSync(path.join(__dirname, '../config/paired-portal-fixture.json'), 'utf8').replace(/^\uFEFF/, ''));
  a.match(fixtureSpec.commit, /^[0-9a-f]{40}$/);
  a.ok(process.env.FIREBASE_STORAGE_EMULATOR_HOST, 'Storage emulator must run alongside Firestore/Auth in CI');

  const portalRoot = process.env.GEAPA_AXIS_PORTAL_ROOT ||
    ['../../../geapa-portal-onda0r', '../../../geapa-portal', '../../../convergencia-portal']
      .map(p => path.resolve(__dirname, '..', p))
      .find(p => fs.existsSync(path.join(p, 'dist/dev/assets')));

  if (process.env.GEAPA_AXIS_PORTAL_REQUIRED === '1') {
    a.ok(portalRoot && fs.existsSync(path.join(portalRoot, 'dist/dev/assets')) && fs.existsSync(path.join(portalRoot, 'dist/prod/assets')),
      'Paired Portal dist/dev and dist/prod assets are required');
    const prodManifest = JSON.parse(fs.readFileSync(path.join(portalRoot, 'build/prod-manifest.json'), 'utf8'));
    a.equal(prodManifest.sourceCommit, fixtureSpec.commit, 'Paired Portal commit mismatch in CI');
  }

  // 1) Paired Portal built artifacts parity against Core canonical contracts
  if (portalRoot && fs.existsSync(path.join(portalRoot, 'src/services/specialized-readers-config.mjs'))) {
    const { specializedReadersConfig } = await import(pathToFileURL(path.join(portalRoot, 'src/services/specialized-readers-config.mjs')).href);
    for (const r of specializedReadersConfig.routes) a.ok(READER_ROUTES.has(r), 'Portal reader route missing in Core catalog: ' + r);
    for (const b of BLOCKED_OPERATIONAL_READER_ROUTES) a.ok(specializedReadersConfig.blockedRoutes.includes(b), 'Portal must block Core operational disabled route: ' + b);

    const adminVinculoSrc = fs.readFileSync(path.join(portalRoot, 'src/modules/admin-solicitacoes-vinculo.js'), 'utf8');
    a.ok(adminVinculoSrc.includes('hasCanonicalMinutesDivergence'));
    a.ok(adminVinculoSrc.includes('maxlength="4000"'));
    a.ok(adminVinculoSrc.includes("return String(action || '') === 'homologar-efetivar-desligamento' ? 10 : 20;"));
    const prodRoutesJson = JSON.parse(fs.readFileSync(path.join(portalRoot, 'dist/prod/assets/act-command/act-flow-executor-routes.json'), 'utf8'));
    a.ok(prodRoutesJson.routes.includes('/admin/ciclos-semestres/frequencia/reconhecer'));
    a.ok(!prodRoutesJson.routes.includes('/admin/ciclos-semestres/frequencia/salvar'));
    a.ok(!prodRoutesJson.routes.includes('/admin/ciclos-semestres/semestre'));
  }

  // 2) Real Auth Emulator + Firestore Emulator transactional member execution via http.cjs handler
  const db = new Firestore({ projectId: DEMO });
  const authRoot = 'http://127.0.0.1:9197/identitytoolkit.googleapis.com/v1/accounts:';
  const signup = await fetch(authRoot + 'signUp?key=demo', {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ returnSecureToken: true })
  });
  a.equal(signup.status, 200);
  const authUser = await signup.json();
  const realUid = authUser.localId;
  const now = Date.now();
  const base = setup('DIRETOR_RECURSOS_HUMANOS', 1);
  const rawDocs = base.docs;
  const cuiabaDay = (ms, days = 0) => new Date(ms - 4 * 3600000 + days * 86400000).toISOString().slice(0, 10);
  const year = Number(cuiabaDay(now).slice(0, 4));
  const personId = 'PERSON_000';
  const linkId = 'LINK_0';
  const caseId = cycle => JSON.parse(base.domain.run('x=>f4MemberAttendanceCases_().caseId(x.person,x.cycle)', { person: personId, cycle }));

  // Rebind CF_ADMIN fixture records cleanly to real Auth Emulator UID while preserving Firestore Timestamps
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
    policyIds: ['PEOPLE_POLICY', 'RH_CASE_READ'],
    commands: ['members.attendance.record', 'members.discipline.dismiss'],
    disciplineGrantIds: ['SYN_RH']
  };
  docs['memberExecutorControl/current'] = {
    schemaVersion: 'member-executor-control-v1', projectId: PROJECT, enabled: true, revision: 1,
    actorUids: [realUid], scopeIds: ['SYN_RH'], startsAt: now - 1000, expiresAt: now + 3600000,
    browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  docs['memberExecutorScopes/SYN_RH'] = {
    schemaVersion: 'member-executor-scope-v1', id: 'SYN_RH', projectId: PROJECT, synthetic: true,
    revision: 1, personIds: [personId], approvalRefs: []
  };
  for (const type of ['members.attendance.record', 'members.discipline.dismiss']) {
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
    specializedReaders: { enabled: true, actorUids: [realUid], routes: ['/act/context', '/admin/frequencia-rh/providencias'] }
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

  let revokeToken = false;
  const auth = {
    verifyIdToken: async (tok, checkRevoked) => {
      if (revokeToken || checkRevoked !== true) throw Object.assign(Error('auth/id-token-revoked'), { code: 'auth/id-token-revoked' });
      const res = await fetch(authRoot + 'lookup?key=demo', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ idToken: tok })
      });
      if (res.status !== 200) throw Error('INVALID_TOKEN');
      return {
        uid: realUid, sub: realUid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO,
        iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000), exp: Math.floor(now / 1000) + 3600
      };
    }
  };
  const appCheck = { verifyToken: async t => { a.equal(t, 'syn-appcheck'); return { appId: 'SYN_APP' }; } };

  try {
    await fetch('http://127.0.0.1:8187/emulator/v1/projects/' + DEMO + '/databases/(default)/documents', { method: 'DELETE' });
    const batch = db.batch();
    for (const [p, v] of Object.entries(docs)) batch.set(db.doc(p), v);
    await batch.commit();

    // Helper invoking real http.cjs handler + real Firestore/Auth emulator
    const callHttp = async (action, request, { log = () => {}, hooks = {} } = {}) => {
      const res = { headers: {}, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } };
      await handler({
        runtime: async () => ({ db, auth, appCheck, hooks }),
        execute: opts => action === 'actRead' ? readAct(opts) : executeMember(opts),
        actions: ['actRead', 'memberPrepare', 'memberExecute', 'memberRecover', 'memberStatus'],
        log
      })({
        method: 'POST',
        headers: { origin: ORIGIN, authorization: 'Bearer ' + authUser.idToken, 'content-type': 'application/json', 'x-firebase-appcheck': 'syn-appcheck' },
        body: { action, request }
      }, res);
      return res;
    };

    await t.test('prepare -> execute -> CAS conflict -> recover receipt -> throwing logger isolation', async () => {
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

      const prepRes = await callHttp('memberPrepare', prepInput);
      a.equal(prepRes.body.request.operationId, op1);

      // Even with a throwing logger, execute must commit ONCE and return receipt intact
      let execLogs = 0;
      const execRes = await callHttp('memberExecute', prepRes.body.request, {
        log: () => { execLogs++; throw Error('SIMULATED_LOG_OUTAGE'); }
      });
      a.equal(execLogs, 1);
      a.equal(execRes.body.result.state, 'COMPLETED');

      const storedCase = (await db.doc('memberAttendanceCases/' + caseId('C1')).get()).data();
      a.equal(storedCase.revision, 1);

      // Idempotent recover replays original receipt without second write
      const recRes = await callHttp('memberRecover', prepRes.body.key);
      a.equal(recRes.body.result.state, 'RECOVERED');
      a.equal((await db.doc('memberAttendanceCases/' + caseId('C1')).get()).data().revision, 1);

      // Stale CAS revision triggers REVISION_CONFLICT
      const opStale = crypto.randomBytes(16).toString('hex');
      const staleRes = await callHttp('memberPrepare', {
        ...prepInput, operationId: opStale
      });
      a.equal(staleRes.statusCode, 409);
      a.equal(staleRes.body.error.code, 'REVISION_CONFLICT');
    });

    await t.test('beforeCommit token revocation blocks execution cleanly and logs sanitized route', async () => {
      const opRev = crypto.randomBytes(16).toString('hex');
      const head = (await db.doc('memberAggregateHeads/' + personId).get()).data();
      const currentCase = (await db.doc('memberAttendanceCases/' + caseId('C1')).get()).data();
      const prepRes = await callHttp('memberPrepare', {
        operationId: opRev,
        route: '/admin/frequencia-rh/providencia',
        payload: {
          personId, linkId, cycleId: 'C1', personRevision: head.revision, caseRevision: currentCase.revision,
          action: 'FOLLOW_UP', occurrenceDate: cuiabaDay(now, -1),
          reason: 'Segunda decisao antes da revogacao',
          documentReference: 'SYN_DOC_2', decisionReference: 'SYN_DEC_2', confirmed: true
        }
      });
      a.equal(prepRes.body.request.operationId, opRev);

      const emitted = [];
      const revokedExec = await callHttp('memberExecute', prepRes.body.request, {
        log: s => emitted.push(JSON.parse(s)),
        hooks: { afterClaim: async () => { revokeToken = true; } }
      });
      a.equal(revokedExec.statusCode, 401);
      a.equal(revokedExec.body.error.code, 'AUTH_BINDING_INVALID');
      a.equal((await db.doc('memberAttendanceCases/' + caseId('C1')).get()).data().revision, 1);
      a.equal(emitted[0].commandType, 'members.attendance.record');
      a.equal(emitted[0].operationId, opRev);
      revokeToken = false;
    });

    await t.test('real Firestore query for calendarAssignments handles ties and cursor + readAct telemetry', async () => {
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

      // f4ActivitiesOwnPresentationPage_ against real Firestore Emulator across [10, 15, 20, 25], empty & stale fence cursor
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
        a.deepEqual(collected, expectedPageIds, 'Real emulator pagination mismatch for pageSize=' + perPage);
      }

      const emptyOut = await runPage('PES-EMPTY-01', null, 20);
      a.deepEqual(emptyOut.items, []);
      a.equal(emptyOut.pagination.hasMore, false);
      a.equal(emptyOut.pagination.nextCursor, null);

      const first10 = await runPage('PES-PAGE-01', null, 10, 7);
      await a.rejects(() => runPage('PES-PAGE-01', first10.pagination.nextCursor, 10, 8), /STALE_REVISION/);

      // readAct with canonical route (reading the case committed in subtest 1) & unknown probe logged safely
      const rhReadLogs = [];
      const rhRead = await callHttp('actRead', { route: '/admin/frequencia-rh/providencias', params: { cycleId: 'C1', personId } }, { log: s => rhReadLogs.push(JSON.parse(s)) });
      a.equal(rhRead.statusCode, undefined, JSON.stringify(rhRead.body));
      a.equal(rhRead.body.route, '/admin/frequencia-rh/providencias');
      a.equal(rhRead.body.result.data.items.length, 1);
      a.equal(rhRead.body.result.data.items[0].cycleId, 'C1');
      a.equal(rhReadLogs[0].route, '/admin/frequencia-rh/providencias');

      const badReadLogs = [];
      const badRead = await callHttp('actRead', { route: '/evil/probe-in-emulator', params: {} }, { log: s => badReadLogs.push(JSON.parse(s)) });
      a.equal(badRead.statusCode, 403);
      a.equal(badReadLogs[0].route, 'UNKNOWN');
    });
  } finally {
    await db.terminate().catch(() => {});
    await fetch(authRoot + 'delete?key=demo', {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ idToken: authUser.idToken })
    }).catch(() => {});
  }
});
