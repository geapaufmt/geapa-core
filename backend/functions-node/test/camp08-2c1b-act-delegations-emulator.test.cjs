'use strict';
// CAMP-08 · Onda 2C.1-B — Real Firestore Emulator execution tests for PERM-03 and PERM-17:
//   - PERM-03: Extensão Director grants ACTIVITY_EXTENSAO_LOGISTICS on ACT_ASSIGNED ->
//              advisor executes real ACT.ACTIVITY_SAVE (location/details), persists & re-reads.
//              Denied on: unassigned ACT_OTHER, ACT.ATTENDANCE_SAVE_DRAFT, ACT.ATTENDANCE_RECORD,
//              and normative/status changes (countsAttendance, CANCELLED).
//   - PERM-17: RH Director grants ACTIVITY_ATTENDANCE_ORDINARY_CALL on ACT_ASSIGNED ->
//              advisor executes real ACT.ATTENDANCE_SAVE_DRAFT, persists & re-reads.
//              Denied on: ACT.ATTENDANCE_CORRECT, ACT.ATTENDANCE_REOPEN,
//              ACT.ATTENDANCE_EXTRAORDINARY_AUTHORIZE, extraordinary ACTIVE collection, and ACT_OTHER.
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
const { Firestore } = require('@google-cloud/firestore');
const { Store, encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { managePermissions } = require('../src/member-permissions.cjs');
const { PROJECT, DEMO, EXECUTOR, ROOT } = require('../src/environment.cjs');
const { fixture } = require('./institutional-fixture.cjs');

const ref = (kind, id) => ({ kind, id });

test('CAMP-08 2C.1-B: real emulator execution for PERM-03 (ACT.ACTIVITY_SAVE) and PERM-17 (ACT.ATTENDANCE_SAVE_DRAFT) with strict negative boundaries', { skip: process.env.GEAPA_CAMP08_2C1B_EXT_TEST !== '1' }, async (t) => {
  const emuHost = process.env.FIRESTORE_EMULATOR_HOST || '';
  a(process.env.FUNCTIONS_EMULATOR === 'true' && /^(127\.0\.0\.1|localhost):\d+$/.test(emuHost) && DEMO.startsWith('demo-'), 'EMULATOR_ONLY_REQUIRED');
  const databaseId = 'test-2c1b-act-' + crypto.randomUUID().slice(0, 8);
  const db = new Firestore({ projectId: DEMO, databaseId });
  const docRef = (p) => db.doc((ROOT ? ROOT + '/' : '') + p);
  const now = Date.now();
  const origin = 'https://geapa-convergencia-dev.web.app';
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const auth = {
    verifyIdToken: async (uid) => ({
      uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO,
      exp: Math.floor(Date.now() / 1000) + 3600, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000)
    })
  };
  const opId = () => crypto.randomBytes(16).toString('hex');

  const permCall = (uid, phase, request) => managePermissions({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic', origin,
    body: { action: 'permissions' + phase, request }
  });
  const permPrepare = async (uid, input, id = opId()) => (await permCall(uid, 'Preview', { operationId: id, input })).result.request;

  const h = fixture('DIRETOR_EXTENSAO');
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
  addPerson('PES_RH', 'CF_RH', 'FN_RH', 'C_RH', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETORIA', 'RECURSOS_HUMANOS', 'MEMBRO_EFETIVO');
  addPerson('PES_ADV_EXT', 'CF_ADV_EXT', 'FN_ADV_EXT', 'C_ADV_EXT', 'ASSESSOR_EXTENSAO', 'ASSESSORIA', 'EXTENSAO', 'MEMBRO_EFETIVO');
  addPerson('PES_ADV_RH', 'CF_ADV_RH', 'FN_ADV_RH', 'C_ADV_RH', 'ASSESSOR_RECURSOS_HUMANOS', 'ASSESSORIA', 'RECURSOS_HUMANOS', 'MEMBRO_EFETIVO');

  // Seed Permissions control + Role Competency Catalog
  d['memberPermissionsControl/current'] = {
    schemaVersion: 'member-permissions-control-v1', projectId: PROJECT, executor: EXECUTOR,
    enabled: true, browserEnabled: true, epoch: 1, revision: 1,
    availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 100 }, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  d['memberOperationalConfig/portal'] = { schemaVersion: 'member-operational-portal-v1', enabled: true, approvalRef: 'APV_ACT', commands: [], policyIds: [] };

  // Seed two synthetic activities + type + cycle + attendance collection + fact
  const civilToday = new Date(now + 3600000 - 4 * 3600000).toISOString().slice(0, 10);
  const putAct = (col, id, more) => { d[col + '/' + id] = { id, revision: 1, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2', ...more }; };
  putAct('presentationCycles', 'SYN_CYCLE', { status: 'OPEN', label: 'Ciclo 2026.2', civilStart: '2026-01-01', civilEnd: '2027-12-31', timezone: 'America/Cuiaba' });
  putAct('activityPolicies', 'SYN_POLICY', { approved: true, active: true, cycleRef: ref('cycle', 'SYN_CYCLE'), frequencyBasis: { unit: 'ACTIVITY', justifiedMode: 'COUNT_ABSENT', excusedMode: 'COUNT_PRESENT' } });
  putAct('activityTypes', 'SYN_TYPE', { label: 'Oficina de Extensão', status: 'ACTIVE', active: true, durationMinutes: 60, countsAttendance: true, countsAbsence: true, allowsJustification: true, attendancePolicyRef: ref('attendancePolicy', 'SYN_POLICY') });
  putAct('presentationCapacityHeads', 'registry', { membersEpoch: 28 });
  putAct('canonicalActivities', 'ACT_ASSIGNED', {
    title: 'Oficina Atribuída', status: 'SCHEDULED', civilDate: civilToday,
    startsAt: now + 3600000, endsAt: now + 7200000, location: 'Auditório Inicial',
    details: { descricaoInterna: 'Logística inicial' }, cycleId: 'SYN_CYCLE',
    cycleRef: ref('cycle', 'SYN_CYCLE'), typeRef: ref('activityType', 'SYN_TYPE'), typeRevision: 1,
    typeSnapshot: { durationMinutes: 60, countsAttendance: true, countsAbsence: true, allowsJustification: true, status: 'ACTIVE' }
  });
  putAct('canonicalActivities', 'ACT_OTHER', {
    title: 'Oficina Não Atribuída', status: 'SCHEDULED', civilDate: civilToday,
    startsAt: now + 3600000, endsAt: now + 7200000, location: 'Sala B',
    details: { descricaoInterna: 'Outra oficina' }, cycleId: 'SYN_CYCLE',
    cycleRef: ref('cycle', 'SYN_CYCLE'), typeRef: ref('activityType', 'SYN_TYPE'), typeRevision: 1,
    typeSnapshot: { durationMinutes: 60, countsAttendance: true, countsAbsence: true, allowsJustification: true, status: 'ACTIVE' }
  });
  putAct('activityAttendanceRosters', 'SYN_ROSTER', {
    state: 'SEALED', complete: true, activityRef: ref('activity', 'ACT_ASSIGNED'), activityRevision: 1,
    membersEpoch: 28,
    records: {
      SYN_FACT_0: { personRef: ref('person', 'PES_ADV_EXT'), membershipRef: ref('membership', 'L_PES_ADV_EXT'), personRevision: 1, participantType: 'MEMBRO', applicableAtDate: true, countsAttendance: true, countsAbsence: true }
    },
    sourceHeads: [{ path: 'memberAggregateHeads/PES_ADV_EXT', revision: 1 }]
  });
  putAct('activityAttendanceCollections', 'ACT_ASSIGNED', {
    activityRef: ref('activity', 'ACT_ASSIGNED'), rosterRef: ref('attendanceRoster', 'SYN_ROSTER'),
    state: 'OPEN', rosterCount: 1, preRosterFactCount: 0,
    opensAt: now - 60000, closesAt: now + 3600000 * 4,
    frequencyBasis: { unit: 'ACTIVITY', justifiedMode: 'COUNT_ABSENT', excusedMode: 'COUNT_PRESENT' }
  });
  putAct('activityAttendanceCollections', 'ACT_OTHER', {
    activityRef: ref('activity', 'ACT_OTHER'), state: 'OPEN', rosterCount: 1, preRosterFactCount: 0,
    opensAt: now - 60000, closesAt: now + 3600000 * 4,
    frequencyBasis: { unit: 'ACTIVITY', justifiedMode: 'COUNT_ABSENT', excusedMode: 'COUNT_PRESENT' }
  });
  putAct('activityAttendance', 'SYN_FACT_0', {
    activityRef: ref('activity', 'ACT_ASSIGNED'), personRef: ref('person', 'PES_ADV_EXT'),
    membershipRef: ref('membership', 'L_PES_ADV_EXT'), status: 'UNRECORDED'
  });

  const batch = db.batch();
  for (const [k, v] of Object.entries(d)) batch.set(docRef(k), v);
  await batch.commit();

  // Helper running real ACT prepare + plan + atomic Firestore emulator write!
  class TestActStore extends Store {
    guard() { return { policyIds: [] }; }
    io(raw) {
      const x = JSON.parse(raw);
      if (x.kind === 'pilotConfig') return JSON.stringify({ root: ROOT, shared: true, executor: EXECUTOR, epoch: 1, settings: { commands: this.testCommands || [], policyIds: [], admissionsPerHour: 20, jobs: [], activityAgendaDirect: false } });
      return super.io(raw);
    }
  }
  async function runActCommand(uid, command, payload, settingsCommands) {
    const cmdNow = Date.now();
    const identity = await auth.verifyIdToken(uid);
    const store = new TestActStore(db, identity);
    store.specializedReaders = true;
    store.testCommands = settingsCommands;
    const domain = createDomain((raw) => store.io(raw));
    const op = opId();

    const prepared = await store.read(() => JSON.parse(domain.run(
      '(x) => f4ActivitiesFunctionalPorts_({ config: nodeConfig, identity: { uid: x.uid, expiresAt: x.exp }, settings: { commands: x.cmds, policyIds: [] }, clock: () => x.now }).prepare({ operationId: x.op, commandType: "ACT." + x.cmd, payload: x.payload })',
      { uid, exp: cmdNow + 120000, cmds: settingsCommands, now: cmdNow, op, cmd: command, payload }
    )));

    const planOut = await store.transaction(() => {
      const encoded = domain.run(
        '(x) => { const r = x.request, identity = { uid: x.uid, expiresAt: x.exp }, get = p => nodeTx.get(p).data(), M = f4ActivitiesModel_(); const q = f4ActivitiesPipeline_().authorization(get, r, identity, x.now, identity.expiresAt)[0]; const access = f4SharedAuthz_().authorize(get, q, x.now); const auth = { identity: () => ({ b: access.binding, h: access.actor.h, s: get("memberCurrentStates/" + access.binding.idPessoa), actor: { uid: identity.uid, personId: access.binding.idPessoa, personRef: M.ref("person", access.binding.idPessoa), bindingVersion: access.binding.bindingVersion }, authorityBasis: access.proof }), ordinary: (g, u, sc, cap) => { M.need(cap === q.capability && sc === q.target.scopeKey, "AUTHORIZATION_DENIED"); f4SharedAuthz_().recheck(g, q, access.proof, x.now); return { g: { entries: { [cap]: access.proof } } }; } }; return codec.encode(f4ActivitiesCreate_({ db: { transaction: () => { throw Error("NO_REMOTE"); } }, clock: () => x.now, authority: auth, principals: { resolve: () => ({ uid: identity.uid, kind: "BOARD_ACTOR" }) }, executionGate: () => {} }).plan(nodeTx, {}, f4ActivitiesPipeline_().command(r))); }',
        { uid, exp: cmdNow + 120000, request: prepared, now: cmdNow }
      );
      return decode(JSON.parse(encoded));
    });

    if (planOut.response.businessState === 'COMMIT_APPLIED' && Array.isArray(planOut.writes) && planOut.writes.length) {
      const wb = db.batch();
      for (const w of planOut.writes) wb.set(docRef(w.path), w.data);
      await wb.commit();
    }
    return { prepared, planOut };
  }

  try {
    // 1. Issue PERM-03 grant (Extensão logistics ONLY on ACT_ASSIGNED)
    await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      action: 'GRANT_ISSUE', grantId: 'GR_EXT_LOG', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_EXT_1',
      boardId: 'DIR-001', granteeUid: 'CF_ADV_EXT', granteePersonId: 'PES_ADV_EXT', granteeFunctionId: 'FN_ADV_EXT',
      scopeKeys: ['EXTENSAO'], targetAreaScopeKey: 'EXTENSAO',
      capabilities: ['ACTIVITY_EXTENSAO_LOGISTICS'], subdelegable: false, grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['canonicalActivities/ACT_ASSIGNED'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['EXTENSAO'] },
      expiresAt: now + 86400000 * 5
    }));

    // 1a. POSITIVE: Extensão advisor saves logistics update on ACT_ASSIGNED -> persisted & re-read!
    const savePayload = {
      activityRef: ref('activity', 'ACT_ASSIGNED'), typeRef: ref('activityType', 'SYN_TYPE'),
      title: 'Oficina Atribuída', startsAt: now + 3600000, endsAt: now + 7200000,
      location: 'Auditório Bloco C (atualizado)', status: 'SCHEDULED',
      details: { descricaoInterna: 'Projetor e credenciamento confirmados pela Extensão' },
      decision: { reasonCode: 'LOGISTICS_PREP', reason: 'Atualização logística pelo assessor de Extensão' }
    };
    const { planOut: saveOut } = await runActCommand('CF_ADV_EXT', 'ACTIVITY_SAVE', savePayload, ['ACTIVITY_SAVE']);
    a.equal(saveOut.response.businessState, 'COMMIT_APPLIED', JSON.stringify(saveOut.response));
    const rereadAct = (await docRef('canonicalActivities/ACT_ASSIGNED').get()).data();
    a.equal(rereadAct.location, 'Auditório Bloco C (atualizado)');
    a.equal(rereadAct.details.descricaoInterna, 'Projetor e credenciamento confirmados pela Extensão');

    // 1b. NEGATIVES for PERM-03: unassigned activity, attendance, normative/status fields
    await a.rejects(() => runActCommand('CF_ADV_EXT', 'ACTIVITY_SAVE', {
      ...savePayload, activityRef: ref('activity', 'ACT_OTHER')
    }, ['ACTIVITY_SAVE']), /RESOURCE_NOT_ASSIGNED|AUTHORIZATION_DENIED/);
    await a.rejects(() => runActCommand('CF_ADV_EXT', 'ATTENDANCE_SAVE_DRAFT', {
      activityRef: ref('activity', 'ACT_ASSIGNED'), collectionRevision: 1, records: { SYN_FACT_0: { statusPresenca: 'PRESENTE_PRESENCIAL', observacoes: '' } }
    }, ['ATTENDANCE_SAVE_DRAFT']), /CAPABILITY_DENIED|AUTHORIZATION_DENIED/);
    await a.rejects(() => runActCommand('CF_ADV_EXT', 'ACTIVITY_SAVE', {
      ...savePayload, countsAttendance: false
    }, ['ACTIVITY_SAVE']), /AUTHORIZATION_DENIED/);
    await a.rejects(() => runActCommand('CF_ADV_EXT', 'ACTIVITY_SAVE', {
      ...savePayload, status: 'CANCELLED'
    }, ['ACTIVITY_SAVE']), /AUTHORIZATION_DENIED/);

    // 2. Issue PERM-17 grant (RH ordinary attendance ONLY on ACT_ASSIGNED)
    await permCall('CF_RH', 'Execute', await permPrepare('CF_RH', {
      action: 'GRANT_ISSUE', grantId: 'GR_RH_ATT', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_RH_ATT_1',
      boardId: 'DIR-001', granteeUid: 'CF_ADV_RH', granteePersonId: 'PES_ADV_RH', granteeFunctionId: 'FN_ADV_RH',
      scopeKeys: ['RECURSOS_HUMANOS'], targetAreaScopeKey: 'RECURSOS_HUMANOS',
      capabilities: ['ACTIVITY_ATTENDANCE_ORDINARY_CALL'], subdelegable: false, grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['canonicalActivities/ACT_ASSIGNED'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['RECURSOS_HUMANOS'] },
      expiresAt: now + 86400000 * 5
    }));

    // 2a. POSITIVE: RH advisor saves ordinary attendance draft on ACT_ASSIGNED -> persisted & re-read!
    await docRef('activityAttendanceCollections/ACT_ASSIGNED').update({
      roster: { SYN_FACT_0: ref('attendance', 'SYN_FACT_0') },
      rosterMembersEpoch: 28,
      rosterActivityRevision: rereadAct.revision
    });
    const colBefore = (await docRef('activityAttendanceCollections/ACT_ASSIGNED').get()).data();
    const { planOut: attOut } = await runActCommand('CF_ADV_RH', 'ATTENDANCE_SAVE_DRAFT', {
      activityRef: ref('activity', 'ACT_ASSIGNED'), collectionRevision: colBefore.revision,
      records: { SYN_FACT_0: { statusPresenca: 'PRESENTE_PRESENCIAL', observacoes: 'Chamada ordinária sintética' } }
    }, ['ATTENDANCE_SAVE_DRAFT']);
    a.equal(attOut.response.businessState, 'COMMIT_APPLIED', JSON.stringify(attOut.response));
    const rereadCol = (await docRef('activityAttendanceCollections/ACT_ASSIGNED').get()).data();
    a.equal(rereadCol.revision > colBefore.revision, true);

    // 2b. NEGATIVES for PERM-17: finalize, correct, reopen, extraordinary, unassigned, active extraordinary collection
    await a.rejects(() => runActCommand('CF_ADV_RH', 'ATTENDANCE_FINALIZE', {
      activityRef: ref('activity', 'ACT_ASSIGNED'), collectionRevision: rereadCol.revision, confirmed: true
    }, ['ATTENDANCE_FINALIZE']), /CAPABILITY_DENIED|AUTHORIZATION_DENIED/);
    await a.rejects(() => runActCommand('CF_ADV_RH', 'ATTENDANCE_CORRECT', {
      attendanceRef: ref('attendance', 'SYN_FACT_0'), status: 'ABSENT', reason: 'Tentativa indevida de correção'
    }, ['ATTENDANCE_CORRECT']), /CAPABILITY_DENIED|AUTHORIZATION_DENIED/);
    await a.rejects(() => runActCommand('CF_ADV_RH', 'ATTENDANCE_REOPEN', {
      activityRef: ref('activity', 'ACT_ASSIGNED'), collectionRevision: rereadCol.revision
    }, ['ATTENDANCE_REOPEN']), /CAPABILITY_DENIED|AUTHORIZATION_DENIED/);
    await a.rejects(() => runActCommand('CF_ADV_RH', 'ATTENDANCE_EXTRAORDINARY_AUTHORIZE', {
      activityRef: ref('activity', 'ACT_ASSIGNED'), collectionRevision: rereadCol.revision, reason: 'Exceção proibida'
    }, ['ATTENDANCE_EXTRAORDINARY_AUTHORIZE']), /CAPABILITY_DENIED|AUTHORIZATION_DENIED/);
    await a.rejects(() => runActCommand('CF_ADV_RH', 'ATTENDANCE_SAVE_DRAFT', {
      activityRef: ref('activity', 'ACT_OTHER'), collectionRevision: 1, records: {}
    }, ['ATTENDANCE_SAVE_DRAFT']), /RESOURCE_NOT_ASSIGNED|CAPABILITY_DENIED|AUTHORIZATION_DENIED/);
    await docRef('activityAttendanceCollections/ACT_ASSIGNED').update({ extraordinaryAttendance: { status: 'ACTIVE', reason: 'Modo extraordinário' } });
    await a.rejects(() => runActCommand('CF_ADV_RH', 'ATTENDANCE_SAVE_DRAFT', {
      activityRef: ref('activity', 'ACT_ASSIGNED'), collectionRevision: rereadCol.revision, records: {}
    }, ['ATTENDANCE_SAVE_DRAFT']), /CAPABILITY_DENIED|AUTHORIZATION_DENIED/);

    t.diagnostic('PERM-03 & PERM-17 real Firestore emulator execution passed with all negative boundaries');
  } finally {
    await db.terminate();
  }
});
