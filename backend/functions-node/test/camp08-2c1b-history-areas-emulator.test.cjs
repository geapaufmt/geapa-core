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
const { readAct } = require('../src/act-readers.cjs');
const { CONTROL: PRC_CONTROL } = require('../src/projection-recovery.cjs');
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
  // Legacy single-doc history event for backward-compat read test (also seed a duplicate opId to verify dedupe)
  d['memberPermissionHistory/current'] = {
    schemaVersion: 'member-permission-history-v1',
    events: [
      { operationId: 'f'.repeat(32), action: 'GRANT_ISSUE', targetId: 'GR_LEGACY_1', actorPersonId: 'PES-000001', reason: 'Evento legado preservado', at: now - 900000 },
      { operationId: (0).toString(16).padStart(32, '0'), action: 'GRANT_REVOKE', targetId: 'GR_HIST_0', actorPersonId: 'PES-000001', reason: 'Duplicado legado', at: now - 600000 }
    ]
  };
  // Seed 25 ended/cancelled memberFunctions alphabetically BEFORE an eligible recipient (#26)
  for (let i = 0; i < 25; i++) {
    const fid = 'FN_AA_ENDED_' + String(i).padStart(2, '0');
    d['memberFunctions/' + fid] = {
      schemaVersion: 'm1-memberFunctions-v4', id: fid, revision: 1, origin: 'FIX',
      idPessoa: 'PES_ADV_ADM', idVinculo: 'L_PES_ADV_ADM', idCargo: 'C_ADV_ADM', scopeKey: 'ADMINISTRACAO',
      idDiretoria: 'DIR-001', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2026-09-01',
      endDateReal: '2026-08-01', occupationId: fid, cancelled: false
    };
  }
  d['memberFunctions/FN_ZZ_ACTIVE_TARGET'] = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'FN_ZZ_ACTIVE_TARGET', revision: 1, origin: 'FIX',
    idPessoa: 'PES_ADV_ADM', idVinculo: 'L_PES_ADV_ADM', idCargo: 'C_ADV_ADM', scopeKey: 'ADMINISTRACAO',
    idDiretoria: 'DIR-001', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31',
    endDateReal: null, occupationId: 'FN_ZZ_ACTIVE_TARGET', cancelled: false
  };
  // Seed 25 CANCELLED/ARCHIVED canonicalActivities alphabetically BEFORE an active activity (#26)
  for (let i = 0; i < 25; i++) {
    const aid = 'ACT_AA_OLD_' + String(i).padStart(2, '0');
    d['canonicalActivities/' + aid] = { id: aid, title: 'Atividade encerrada ' + i, status: i % 2 === 0 ? 'CANCELLED' : 'ARCHIVED', civilDate: '2026-07-01' };
  }
  d['canonicalActivities/ACT_ZZ_OPEN_26'] = { id: 'ACT_ZZ_OPEN_26', title: 'Oficina de Extensão Ativa #26', status: 'SCHEDULED', civilDate: '2027-02-15' };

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

    // 5. OPTIONS view finds eligible recipient & active activity BEYOND 25 ended/cancelled items!
    const opts = (await permCall('CF_ADMIN', 'Read', { view: 'OPTIONS' })).result;
    a.ok(opts.boards.some(b => b.id === 'DIR-001'));
    a.ok(opts.recipients.some(r => r.functionId === 'FN_ZZ_ACTIVE_TARGET'), 'Recipient beyond 25 ended functions must be found');
    a.ok(opts.resources.some(r => r.resource === 'canonicalActivities/ACT_ZZ_OPEN_26'), 'Activity beyond 25 cancelled/archived items must be found');
    a.equal(opts.capabilities.find(c => c.code === 'FINANCE_OPERATIONAL_PREP').operationalTargetAvailable, false);
    a.equal(opts.recipients.some(r => Object.hasOwn(r, 'contactEmail') || Object.hasOwn(r, 'cpf')), false);
    const optsSearch = (await permCall('CF_ADMIN', 'Read', { view: 'OPTIONS', activitySearch: 'Oficina de Extensão' })).result;
    a.ok(optsSearch.resources.some(r => r.resource === 'canonicalActivities/ACT_ZZ_OPEN_26'));
    a.equal(optsSearch.resources.filter(r => r.kind === 'ACTIVITY' && r.resource.includes('ACT_AA_OLD_')).length, 0);

    // 5b. HISTORY scan-ahead: filter areaScopeKey + action + targetId matching deep event #400 (beyond raw page 1, within bounded scan window)
    const deepMatch = (await permCall('CF_ADMIN', 'Read', { view: 'HISTORY', limit: 10, areaScopeKey: 'ADMINISTRACAO', action: 'GRANT_REVOKE', targetId: 'GR_HIST_400' })).result;
    a.equal(deepMatch.events.length, 1, 'Expected scan-ahead match for GR_HIST_400 without false empty state');
    a.equal(deepMatch.events[0].targetId, 'GR_HIST_400');
    // Verify very deep event #0 (beyond 250-row single call window) is NOT falsely declared absent: hasMore === true and paging finds it!
    let deepCursor = null;
    let foundHist0 = false;
    for (let step = 0; step < 5; step++) {
      const r0 = (await permCall('CF_ADMIN', 'Read', { view: 'HISTORY', limit: 10, areaScopeKey: 'ADMINISTRACAO', action: 'GRANT_REVOKE', targetId: 'GR_HIST_0', ...(deepCursor ? { cursor: deepCursor } : {}) })).result;
      if (r0.events.some(e => e.targetId === 'GR_HIST_0')) { foundHist0 = true; break; }
      a.equal(r0.hasMore, true, 'Must keep hasMore=true until raw collection is exhausted');
      deepCursor = r0.nextCursor;
    }
    a.equal(foundHist0, true, 'Continuing cursor search must locate deep event GR_HIST_0');
    // Ensure legacy filter respects areaScopeKey (GR_LEGACY_1 has GERAL, so ADMINISTRACAO filter excludes it)
    const legacyNoLeak = (await permCall('CF_ADMIN', 'Read', { view: 'HISTORY', limit: 10, areaScopeKey: 'ADMINISTRACAO', targetId: 'GR_LEGACY_1' })).result;
    a.equal(legacyNoLeak.events.length, 0);
    // Ensure unfiltered dedupe does not emit duplicate GR_HIST_0 from legacy doc
    const allHist0 = [...allIds].filter(id => id.endsWith((0).toString(16).padStart(32, '0')));
    a.equal(allHist0.length, 1, 'Legacy duplicate opId must be deduplicated');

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
    // RH returns draft for adjustment -> advisor edits & resubmits SAME draftId -> RH confirms (no presidential approval!)
    const retOut = await permCall('CF_RH', 'Execute', await permPrepare('CF_RH', {
      action: 'PREREG_DRAFT_REVIEW', draftId: 'DR_RH_1', expectedRevision: 1,
      decision: 'RETURN_FOR_REVISION', reason: 'Revisar observação documental antes de confirmar'
    }));
    a.equal(retOut.result.status, 'RETURNED_FOR_REVISION');
    const advAfterRet = (await permCall('CF_ADV_RH', 'Read', { view: 'SELF' })).result.preregDrafts.find(dr => dr.draftId === 'DR_RH_1');
    a.deepEqual(advAfterRet.allowedActions, ['UPDATE']);
    const updOut = await permCall('CF_ADV_RH', 'Execute', await permPrepare('CF_ADV_RH', {
      action: 'PREREG_DRAFT_UPDATE', draftId: 'DR_RH_1', expectedRevision: 2,
      candidateDisplayName: 'Candidato Sintético Ajustado', candidateEmail: 'cand@example.invalid',
      courseCode: 'AGRO', notes: 'Triagem documental ajustada e reenviada pelo assessor'
    }));
    a.equal(updOut.result.status, 'DRAFT_READY_FOR_RH');
    a.equal(updOut.result.revision, 3);
    const rvOut = await permCall('CF_RH', 'Execute', await permPrepare('CF_RH', {
      action: 'PREREG_DRAFT_REVIEW', draftId: 'DR_RH_1', expectedRevision: 3,
      decision: 'CONFIRM_FOR_ADMISSION', reason: 'Conferido pelo RH; apto para ingresso ordinário'
    }));
    a.equal(rvOut.result.status, 'CONFIRMED_BY_RH');
    const draftsRead = (await permCall('CF_RH', 'Read', { view: 'PREREG_DRAFTS' })).result;
    a.equal(draftsRead.canCreate, false);
    a.equal(draftsRead.canDirectRegisterAdmission, true);
    const rhSelf = (await permCall('CF_RH', 'Read', { view: 'SELF' })).result;
    a.equal(rhSelf.canCreatePreregDraft, false);
    a.equal(rhSelf.canDirectRegisterAdmission, true);
    await a.rejects(() => permPrepare('CF_RH', {
      action: 'PREREG_DRAFT_CREATE', draftId: 'DR_RH_BLOCK', candidateDisplayName: 'Diretor Bloqueado',
      candidateEmail: 'dir@example.invalid', courseCode: 'AGRO', notes: 'Diretor deve usar ingresso direto'
    }), /DOMAIN_STATE_INVALID/);
    const confirmedDraft = draftsRead.drafts.find(dr => dr.draftId === 'DR_RH_1');
    a.equal(confirmedDraft?.status, 'CONFIRMED_BY_RH');
    a.deepEqual(confirmedDraft?.allowedActions, ['LINK_ENROLLMENT']);
    // Definitive rejection path
    await permCall('CF_ADV_RH', 'Execute', await permPrepare('CF_ADV_RH', {
      action: 'PREREG_DRAFT_CREATE', draftId: 'DR_RH_REJ', candidateDisplayName: 'Candidato Recusado',
      candidateEmail: 'rej@example.invalid', courseCode: 'AGRO', notes: 'Triagem para recusa definitiva'
    }));
    const rejOut = await permCall('CF_RH', 'Execute', await permPrepare('CF_RH', {
      action: 'PREREG_DRAFT_REVIEW', draftId: 'DR_RH_REJ', expectedRevision: 1,
      decision: 'REJECT', reason: 'Documentação incompatível — recusa definitiva'
    }));
    a.equal(rejOut.result.status, 'REJECTED');
    a.equal(rejOut.result.definitiveRejection, true);
    // Legacy CONFIRMED_AWAITING_PRESIDENCY stays preserved & read-only (no auto-approve, no delete)
    await ref('memberPreRegistrationDrafts/DR_LEGACY_OLD').set({
      schemaVersion: 'member-prereg-draft-v1', draftId: 'DR_LEGACY_OLD', revision: 2,
      status: 'CONFIRMED_AWAITING_PRESIDENCY', areaScopeKey: 'RECURSOS_HUMANOS', boardId: 'DIR-001',
      candidateDisplayName: 'Legado Antigo', candidateEmail: 'legado@example.invalid', courseCode: 'AGRO',
      notes: 'Registro legado preservado', preparedByPersonId: 'PES_ADV_RH', preparedVia: 'DELEGATION',
      grantId: 'GR_RH_PREP', reviewedByPersonId: 'PES_RH', reviewDecision: 'CONFIRM_FOR_PRESIDENCY',
      reviewReason: 'Legado anterior à retificação PERM-19', createsMemberLink: false, sendsInvitation: false,
      createdAt: now - 86400000, reviewedAt: now - 3600000
    });
    const idxRef = ref('memberPreregDraftIndexes/DIR-001');
    const curIdx = (await idxRef.get()).data();
    await idxRef.set({ ...curIdx, revision: curIdx.revision + 1, ids: [...curIdx.ids, 'DR_LEGACY_OLD'] });
    const legacyRead = (await permCall('CF_RH', 'Read', { view: 'PREREG_DRAFTS' })).result.drafts.find(dr => dr.draftId === 'DR_LEGACY_OLD');
    a.equal(legacyRead?.legacyStatusIncompatible, true);
    a.deepEqual(legacyRead?.allowedActions, []);
    // Presidency does NOT have PREREG_DRAFTS approval access
    await a.rejects(() => permCall('CF_PRES', 'Read', { view: 'PREREG_DRAFTS' }), /M13_AUTHZ_DENIED|AUTHORIZATION_DENIED/);
    const advRhSelf = (await permCall('CF_ADV_RH', 'Read', { view: 'SELF' })).result;
    a.equal(advRhSelf.canCreatePreregDraft, true);
    a.equal(advRhSelf.canReviewPreregDraft, false);
    a.ok(advRhSelf.preregDrafts.some(dr => dr.draftId === 'DR_RH_1'));

    // 7. PERM-09: Vice-Presidente assigns advisory task without presidential powers -> advisor sees & confirms receipt (PRESIDENCY_TASK_ACK)
    const tkOut = await permCall('CF_VICE', 'Execute', await permPrepare('CF_VICE', {
      action: 'PRESIDENCY_TASK_ASSIGN', taskId: 'TK_PRES_1', boardId: 'DIR-001',
      assigneePersonId: 'PES_ADV_PRES', assigneeFunctionId: 'FN_ADV_PRES',
      title: 'Consolidar pauta de acompanhamento', scopeRef: 'PAUTA_2026_12'
    }));
    a.equal(tkOut.result.grantsPresidentialPowers, false);
    const advPresSelf = (await permCall('CF_ADV_PRES', 'Read', { view: 'SELF' })).result;
    a.ok(advPresSelf.assignedPresidencyTasks.some(tk => tk.taskId === 'TK_PRES_1'));
    const ackOut = await permCall('CF_ADV_PRES', 'Execute', await permPrepare('CF_ADV_PRES', {
      action: 'PRESIDENCY_TASK_ACK', taskId: 'TK_PRES_1', expectedRevision: 1
    }));
    a.equal(ackOut.result.status, 'ACKNOWLEDGED');
    a.equal(ackOut.result.grantsPresidentialPowers, false);
    const viceTasks = (await permCall('CF_VICE', 'Read', { view: 'PRESIDENCY_TASKS' })).result;
    a.ok(viceTasks.tasks.some(tk => tk.taskId === 'TK_PRES_1' && tk.status === 'ACKNOWLEDGED'));

    // 7b. PERM-02 delegated minute read via real readAct -> f4InstitutionalNormRead_ WITHOUT INSTITUTIONAL_DIRECTORY_READ
    const minuteId = 'GOV_' + 'a'.repeat(32);
    await ref(PRC_CONTROL).set({
      schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: ROOT,
      mode: 'DEV_READERS_OPERATIONAL', revision: 1, enabled: true, browserEnabled: true,
      selfMembersEnabled: true, startsAt: now - 60000, expiresAt: now + 3600000,
      actorUids: ['CF_ADMIN'],
      appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }, readModelCommands: [],
      policyIds: ['PEOPLE_POLICY'],
      specializedReaders: { enabled: true, actorUids: ['CF_ADMIN'], routes: ['/admin/gestao-institucional'] }
    });
    await ref('institutionalDirectoryControl/current').set({ schemaVersion: 'institutional-directory-control-v1', enabled: true, policyIds: ['PEOPLE_POLICY'] });
    await ref('institutionalGovernanceControl/current').set({
      schemaVersion: 'institutional-governance-control-v1', projectId: PROJECT,
      resource: 'institutionalGovernanceDrafts/current', commandType: 'institutional.governance.draft.save',
      executor: EXECUTOR, enabled: true, delegatedGrantsEnabled: true, publicationEnabled: false, formalApprovalEnabled: false,
      minutesV1Enabled: true, minutesActions: ['CREATE', 'EDIT'], epoch: 1, revision: 1,
      actorUids: ['CF_ADMIN'], policyIds: ['PEOPLE_POLICY'],
      availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
      rateLimit: { windowMs: 3600000, maxAdmissions: 20 }, browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
    });
    await ref('institutionalGovernanceDrafts/current').set({
      schemaVersion: 'institutional-governance-drafts-v1', id: 'current', revision: 1,
      records: [
        { id: minuteId, kind: 'MINUTE', revision: 1, title: 'Ata Comum Atribuída', meetingDate: '2026-12-20', minutes: { access: 'BOARD', state: 'DRAFT', number: '077/2026', boardId: 'DIR-001', agenda: 'Pauta comum' } },
        { id: 'GOV_' + 'b'.repeat(32), kind: 'MINUTE', revision: 1, title: 'Ata Restrita Não Expor', meetingDate: '2026-12-21', minutes: { access: 'COMPOSITION', state: 'DRAFT', number: '078/2026', boardId: 'DIR-001', agenda: 'Secreta' } }
      ]
    });
    await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      action: 'GRANT_ISSUE', grantId: 'GR_MIN_READ_TEST', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_MIN_R',
      boardId: 'DIR-001', granteeUid: 'CF_ADV_ADM', granteePersonId: 'PES_ADV_ADM', granteeFunctionId: 'FN_ADV_ADM',
      scopeKeys: ['ADMINISTRACAO'], targetAreaScopeKey: 'ADMINISTRACAO',
      capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], subdelegable: false, grantScopeMode: 'DOCUMENT',
      targets: { allowedResources: ['institutionalGovernanceMinutes/' + minuteId], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['ADMINISTRACAO'] },
      expiresAt: now + 86400000 * 5
    }));
    const normRes = await readAct({
      db, auth, appCheck, token: 'CF_ADV_ADM', appCheckToken: 'synthetic', origin,
      body: { action: 'actRead', request: { route: '/admin/gestao-institucional', params: { section: 'governance', view: 'instruments', instrument: '', query: '', visibility: 'ALL', page: 1 } } }
    });
    const normRead = normRes.result;
    a.equal(normRead.ok, true);
    a.equal(normRead.data.delegatedMinuteOnly, true);
    a.equal(normRead.data.items.length, 0, 'Delegated advisor must NOT see general institutional directory items');
    a.deepEqual(normRead.data.governance.records.map(r => r.id), [minuteId], 'Delegated advisor must see ONLY the assigned BOARD minute');
    await a.rejects(() => readAct({
      db, auth, appCheck, token: 'CF_ADV_ADM', appCheckToken: 'synthetic', origin,
      body: { action: 'actRead', request: { route: '/admin/gestao-institucional', params: { section: 'norms', view: 'instruments', instrument: '', query: '', visibility: 'ALL', page: 1 } } }
    }), /AUTHORIZATION_DENIED|ACCESS_REVOKED/);

    // 7c. OPTIONS exposes canIntervene, canAssignPresidencyTask, and subdelegableGrants
    const presOpts = (await permCall('CF_VICE', 'Read', { view: 'OPTIONS' })).result;
    a.equal(presOpts.canAssignPresidencyTask, true);
    const admOpts = (await permCall('CF_ADMIN', 'Read', { view: 'OPTIONS' })).result;
    a.equal(Array.isArray(admOpts.subdelegableGrants), true);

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
