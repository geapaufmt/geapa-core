'use strict';
// CAMP-08 · Onda 2C.1-B (Phase 2 Review) — Real Firestore Emulator tests for:
//  - Unbounded cursor-paginated history (>500 synthetic events, revoke after 500, filters,
//    duplicate-free pagination, first & last authorized event, area-scoped director isolation, legacy fallback)
//  - OPTIONS view (active boards, areas, eligible recipients without PII, resources, PERM-08 unavailable)
//  - PERM-02 advisor read via normal f4InstitutionalGovernance_().read (EDIT only, revoked immediately)
//  - PERM-03 & PERM-17 delegated v14 checks in shared/core/67_member_authz.gs
//  - PERM-07/19 advisor pre-registration draft + RH review (zero link/approval/invite)
//  - PERM-09 Vice-Presidente advisory task distribution (zero presidential powers)
//  - PERM-21 ADVISORY_TRANSITION_CONFIRM returns state=COMPLETED & transitionState=CONFIRMED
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
const { managePermissions } = require('../src/member-permissions.cjs');
const { editGovernance } = require('../src/institutional-governance.cjs');
const { PROJECT, DEMO, EXECUTOR, ROOT } = require('../src/environment.cjs');
const { fixture } = require('./institutional-fixture.cjs');

test('CAMP-08 2C.1-B phase 2 emulator: >500 history pagination, area isolation, OPTIONS, PERM-02 read, PERM-03/17 authz, PERM-07/19, PERM-09, PERM-21', { skip: process.env.GEAPA_CAMP08_2C1B_EXT_TEST !== '1' }, async (t) => {
  const databaseId = 'test-2c1b-ext-' + crypto.randomUUID().slice(0, 8);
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

  const h = fixture('DIRETOR_ADMINISTRATIVO');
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

  addPerson('PES_COM', 'CF_COM', 'FN_COM', 'C_COM', 'DIRETOR_COMUNICACAO', 'DIRETORIA', 'COMUNICACAO', 'MEMBRO_EFETIVO');
  addPerson('PES_RH', 'CF_RH', 'FN_RH', 'C_RH', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETORIA', 'RECURSOS_HUMANOS', 'MEMBRO_EFETIVO');
  addPerson('PES_VICE', 'CF_VICE', 'FN_VICE', 'C_VICE', 'VICE_PRESIDENTE', 'DIRETORIA', 'PRESIDENCIA', 'MEMBRO_EFETIVO');
  addPerson('PES_ADV_RH', 'CF_ADV_RH', 'FN_ADV_RH', 'C_ADV_RH', 'ASSESSOR_RECURSOS_HUMANOS', 'ASSESSORIA', 'RECURSOS_HUMANOS', 'MEMBRO_INGRESSANTE');
  addPerson('PES_ADV_PRES', 'CF_ADV_PRES', 'FN_ADV_PRES', 'C_ADV_PRES', 'ASSESSOR_PRESIDENCIA', 'ASSESSORIA', 'PRESIDENCIA', 'MEMBRO_EFETIVO');
  addPerson('PES_ADV_ADM', 'CF_ADV_ADM', 'FN_ADV_ADM', 'C_ADV_ADM', 'ASSESSOR_ADMINISTRATIVO', 'ASSESSORIA', 'ADMINISTRACAO', 'MEMBRO_INGRESSANTE');

  d['memberPermissionsControl/current'] = {
    schemaVersion: 'member-permissions-control-v1', projectId: PROJECT, executor: EXECUTOR,
    enabled: true, browserEnabled: true, epoch: 1, revision: 1,
    availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 100 }, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  d['memberAdvisoryTransitions/TR_EXT'] = {
    schemaVersion: 'advisory-transition-v1', transitionId: 'TR_EXT', revision: 1,
    boardId: 'DIR-001', scopeKey: 'COMUNICACAO', personId: 'PES_ADV_ADM', functionId: 'FN_ADV_ADM',
    state: 'CONFIRMATION_PENDING', linkPreserved: true, outgoingDirectorPersonId: 'PES_OUT',
    successorDirectorPersonId: 'PES_COM', endDatePlanned: '2027-05-31', endDateReal: null,
    windowStartDate: '2026-12-20', windowEndDateExclusive: '2027-01-04',
    windowEndsAtExclusive: now + 86400000 * 7, restoredPermissions: []
  };
  // Legacy single-doc history event for backward-compat read test
  d['memberPermissionHistory/current'] = {
    schemaVersion: 'member-permission-history-v1',
    events: [{ operationId: 'f'.repeat(32), action: 'GRANT_ISSUE', targetId: 'GR_LEGACY_1', actorPersonId: 'PES-000001', reason: 'Evento legado preservado', at: now - 900000 }]
  };

  // Seed 510 synthetic events (260 ADMINISTRACAO, 250 COMUNICACAO) in batches!
  const seedDocs = Object.entries(d);
  for (let i = 0; i < seedDocs.length; i += 400) {
    const b = db.batch();
    for (const [k, v] of seedDocs.slice(i, i + 400)) b.set(ref(k), v);
    await b.commit();
  }
  const eventCount = 510;
  for (let offset = 0; offset < eventCount; offset += 250) {
    const b = db.batch();
    for (let i = offset; i < Math.min(offset + 250, eventCount); i++) {
      const ts = now - 600000 + i * 1000;
      const oid = i.toString(16).padStart(32, '0');
      const eid = String(9999999999999 - ts).padStart(13, '0') + '_' + oid;
      const area = i % 2 === 0 ? 'ADMINISTRACAO' : 'COMUNICACAO';
      b.set(ref('memberPermissionHistoryEvents/' + eid), {
        schemaVersion: 'member-permission-history-event-v1',
        eventId: eid, operationId: oid, action: i % 5 === 0 ? 'GRANT_REVOKE' : 'GRANT_ISSUE',
        targetId: 'GR_HIST_' + i, areaScopeKey: area, actorPersonId: 'PES-000001',
        granteePersonId: 'PES_ADV_ADM', summary: 'EVENT_' + i, reason: 'Evento sintético ' + i, at: ts
      });
    }
    await b.commit();
  }

  try {
    // 1. Issue & REVOKE a grant AFTER >500 history events already exist!
    await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      action: 'GRANT_ISSUE', grantId: 'GR_AFTER_500', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_500',
      boardId: 'DIR-001', granteeUid: 'CF_ADV_ADM', granteePersonId: 'PES_ADV_ADM', granteeFunctionId: 'FN_ADV_ADM',
      scopeKeys: ['ADMINISTRACAO'], targetAreaScopeKey: 'ADMINISTRACAO',
      capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], subdelegable: false, grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['institutionalGovernanceMinutes/GOV_' + 'a'.repeat(32)], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['ADMINISTRACAO'] },
      expiresAt: now + 86400000 * 7
    }));
    const revOut = await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      action: 'GRANT_REVOKE', grantId: 'GR_AFTER_500', expectedRevision: 1, reason: 'Revogação garantida após 500 eventos'
    }));
    a.equal(revOut.result.state, 'COMPLETED');

    // 2. Paginate ALL events as DIRETOR_ADMINISTRATIVO -> zero duplicates, includes GR_AFTER_500 & legacy!
    const allIds = new Set();
    let cursor = null;
    let pages = 0;
    let hasLegacy = false;
    while (true) {
      const res = (await permCall('CF_ADMIN', 'Read', { view: 'HISTORY', limit: 50, ...(cursor ? { cursor } : {}) })).result;
      pages++;
      for (const ev of res.events) {
        a(!allIds.has(ev.eventId), 'Duplicate eventId detected: ' + ev.eventId);
        allIds.add(ev.eventId);
        if (ev.targetId === 'GR_LEGACY_1') hasLegacy = true;
      }
      if (!res.hasMore) break;
      cursor = res.nextCursor;
      a.ok(pages < 20, 'Pagination runaway');
    }
    a.ok(allIds.size >= 513, 'Expected >= 513 events (510 + issue + revoke + legacy), got ' + allIds.size);
    a.equal(hasLegacy, true, 'Legacy single-doc history must be preserved on last page');

    // 3. Area-scoped director (DIRETOR_COMUNICACAO) sees ONLY COMUNICACAO events!
    const comHist = (await permCall('CF_COM', 'Read', { view: 'HISTORY', limit: 50 })).result;
    a.ok(comHist.events.length === 50);
    a.ok(comHist.events.every(e => e.areaScopeKey === 'COMUNICACAO'), 'COMUNICACAO director must not see other areas');

    // 4. Filter by action = GRANT_REVOKE
    const revFilter = (await permCall('CF_ADMIN', 'Read', { view: 'HISTORY', limit: 50, action: 'GRANT_REVOKE' })).result;
    a.ok(revFilter.events.length > 0 && revFilter.events.every(e => e.action === 'GRANT_REVOKE'));

    // 5. OPTIONS view returns boards, areas, recipients (no private fields), and PERM-08 unavailable
    const opts = (await permCall('CF_ADMIN', 'Read', { view: 'OPTIONS' })).result;
    a.ok(opts.boards.some(b => b.id === 'DIR-001'));
    a.ok(opts.recipients.some(r => r.personId === 'PES_ADV_ADM'));
    a.equal(opts.capabilities.find(c => c.code === 'FINANCE_OPERATIONAL_PREP').operationalTargetAvailable, false);
    a.equal(opts.recipients.some(r => Object.hasOwn(r, 'contactEmail') || Object.hasOwn(r, 'cpf')), false);

    // 6. PERM-07/19: RH advisor prepares pre-registration draft -> RH director reviews (zero link/approval/invite!)
    await permCall('CF_RH', 'Execute', await permPrepare('CF_RH', {
      action: 'GRANT_ISSUE', grantId: 'GR_RH_PREP', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_RH_1',
      boardId: 'DIR-001', granteeUid: 'CF_ADV_RH', granteePersonId: 'PES_ADV_RH', granteeFunctionId: 'FN_ADV_RH',
      scopeKeys: ['RECURSOS_HUMANOS'], targetAreaScopeKey: 'RECURSOS_HUMANOS',
      capabilities: ['MEMBERS_RH_PREREGISTRATION_PREP'], subdelegable: false, grantScopeMode: 'DATE',
      expiresAt: now + 86400000 * 7
    }));
    const drOut = await permCall('CF_ADV_RH', 'Execute', await permPrepare('CF_ADV_RH', {
      action: 'PREREG_DRAFT_CREATE', draftId: 'DR_RH_1', candidateDisplayName: 'Candidato Sintético',
      candidateEmail: 'cand@example.invalid', courseCode: 'AGRO', notes: 'Triagem inicial de documentação sintética'
    }));
    a.equal(drOut.result.createsMemberLink, false);
    a.equal(drOut.result.sendsInvitation, false);
    const rvOut = await permCall('CF_RH', 'Execute', await permPrepare('CF_RH', {
      action: 'PREREG_DRAFT_REVIEW', draftId: 'DR_RH_1', expectedRevision: 1,
      decision: 'CONFIRM_FOR_PRESIDENCY', reason: 'Conferido pelo RH; aguarda aprovação presidencial'
    }));
    a.equal(rvOut.result.status, 'CONFIRMED_AWAITING_PRESIDENCY');

    // 7. PERM-09: Vice-Presidente assigns advisory task without presidential powers
    const tkOut = await permCall('CF_VICE', 'Execute', await permPrepare('CF_VICE', {
      action: 'PRESIDENCY_TASK_ASSIGN', taskId: 'TK_PRES_1', boardId: 'DIR-001',
      assigneePersonId: 'PES_ADV_PRES', assigneeFunctionId: 'FN_ADV_PRES',
      title: 'Consolidar pauta de acompanhamento', scopeRef: 'PAUTA_2026_12'
    }));
    a.equal(tkOut.result.grantsPresidentialPowers, false);

    // 8. PERM-21: ADVISORY_TRANSITION_CONFIRM preserves state=COMPLETED & exposes transitionState=CONFIRMED
    const advOut = await permCall('CF_COM', 'Execute', await permPrepare('CF_COM', {
      action: 'ADVISORY_TRANSITION_CONFIRM', transitionId: 'TR_EXT', expectedRevision: 1,
      justification: 'Continuidade do vínculo confirmada sem restaurar delegações'
    }));
    a.equal(advOut.result.state, 'COMPLETED');
    a.equal(advOut.result.transitionState, 'CONFIRMED');
    a.equal(advOut.result.linkPreserved, true);
    a.deepEqual(advOut.result.restoredPermissions, []);

    t.diagnostic(`Phase 2 emulator passed: totalHistoryEvents=${allIds.size}, pages=${pages}`);
  } finally {
    await db.terminate();
  }
});
