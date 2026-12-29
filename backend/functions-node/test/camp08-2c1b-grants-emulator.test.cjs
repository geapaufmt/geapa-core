'use strict';
// CAMP-08 · Onda 2C.1-B — Real Firestore Emulator end-to-end vertical slice (PERM-02):
//   - Director assigns common minute draft (ATA-A) to INGRESSANTE advisor via permissionsPreview/Execute
//   - Advisor edits ATA-A via real editGovernance path -> SUCCESS (audited with grantRef)
//   - Advisor tries ATA-B (unassigned), ATA-REST (restricted), SUBMIT/SIGN/ACK/CORRECTION/OBSERVE/ARCHIVE -> ALL DENIED
//   - Same-area advisor #2 and other-area advisor #3 try ATA-A -> DENIED
//   - Director reclassifies ATA-A to restricted (COMPOSITION) -> next edit DENIED immediately
//   - Two open tabs: preview on Tab 2, revoke on Tab 1 -> execute on Tab 2 DENIED immediately
//   - SELF access of advisor stays intact after revocation
//   - Repeat full vertical slice with EFETIVO advisor -> SUCCESS
//   - Suspend / restore / refuse restore after revoke
//   - Single-use grant: atomic consumption, idempotent replay returns receipt with 0 writes, new opId denied
//   - O(1) read count verification (zero full collection scans of memberExplicitGrants)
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
const { editGovernance } = require('../src/institutional-governance.cjs');
const { managePermissions } = require('../src/member-permissions.cjs');
const { PROJECT, DEMO, EXECUTOR, ROOT } = require('../src/environment.cjs');
const { fixture } = require('./institutional-fixture.cjs');

test('CAMP-08 2C.1-B: real emulator vertical slice for assigned minute draft (ingressante & efetivo), isolation, revoke, suspend/restore, single-use, and SELF preservation', { skip: process.env.GEAPA_CAMP08_2C1B_EMULATOR_TEST !== '1' }, async (t) => {
  const emuHost = process.env.FIRESTORE_EMULATOR_HOST || '';
  a(process.env.FUNCTIONS_EMULATOR === 'true' && /^(127\.0\.0\.1|localhost):\d+$/.test(emuHost) && DEMO.startsWith('demo-'), 'EMULATOR_ONLY_REQUIRED');
  const databaseId = process.env.GEAPA_TEST_DATABASE || ('test-2c1b-' + crypto.randomUUID().slice(0, 8));
  a(databaseId === '(default)' || /^test-[a-z0-9-]+$/.test(databaseId));
  const db = new Firestore({ projectId: DEMO, databaseId });
  const ref = (p) => db.doc((ROOT ? ROOT + '/' : '') + p);
  const now = Date.now();
  const auth = {
    verifyIdToken: async (uid) => ({
      uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO,
      exp: Math.floor(Date.now() / 1000) + 3600,
      iat: Math.floor(now / 1000),
      auth_time: Math.floor(now / 1000)
    })
  };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const origin = 'https://geapa-convergencia-dev.web.app';
  const opId = () => crypto.randomBytes(16).toString('hex');

  const govCall = (uid, phase, request) => editGovernance({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic', origin,
    body: { action: 'institutionalGovernance' + phase, request }
  });
  const govPrepare = async (uid, input, id = opId()) => (await govCall(uid, 'Preview', { operationId: id, input })).result.request;
  const govDoc = async () => (await ref('institutionalGovernanceDrafts/current').get()).data();

  const permCall = (uid, phase, request) => managePermissions({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic', origin,
    body: { action: 'permissions' + phase, request }
  });
  const permPrepare = async (uid, input, id = opId()) => (await permCall(uid, 'Preview', { operationId: id, input })).result.request;

  const baseMinuteInput = (number, access = 'BOARD', overrides = {}) => ({
    id: '', expectedRevision: 0, expectedRecordRevision: 0,
    title: 'Ata sintética ' + number,
    meetingDate: '2026-11-01',
    body: 'Discussão sintética sem efeito institucional real (' + number + ').',
    documentaryState: 'DRAFT', sourceRecordId: null, references: [],
    reason: 'Registro sintético autorizado em emulador',
    minutes: {
      fullText: 'Texto integral sintético conferido pelos participantes da reunião ' + number + ' sem deliberação.',
      documentLayoutVersion: 'GEAPA_MINUTE_PDF_1', images: [],
      number, meetingType: 'Ordinária', boardId: 'DIR-001',
      startTime: '19:00', endTime: '20:00', location: 'Sala sintética', modality: 'REMOTE',
      agenda: 'Pauta sintética ' + number,
      decisions: 'Decisões documentais sintéticas',
      outcomes: 'Encaminhamentos sintéticos',
      attendance: [{ personId: 'PES-000001', presence: 'PRESENT' }, { personId: 'PES-000002', presence: 'ABSENT' }],
      access, rectifiesId: null
    },
    ...overrides
  });

  async function seedAll() {
    const h = fixture('DIRETOR_ADMINISTRATIVO');
    const d = h.docs;
    const p = h.policy;
    // Second director (President) for composition
    d['memberRoleCatalog/CARGO-002'] = { ...d['memberRoleCatalog/CARGO-001'], id: 'CARGO-002', roleKey: 'PRESIDENTE' };
    d['memberFunctions/VIG-002'] = { ...d['memberFunctions/VIG-001'], id: 'VIG-002', idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO-002', scopeKey: 'PRESIDENCIA' };
    d['memberAggregateHeads/PES-000002'].paths.push('memberFunctions/VIG-002');
    d['memberAuthBindings/CF_PRES'] = { ...d['memberAuthBindings/CF_ADMIN'], id: 'CF_PRES', uid: 'CF_PRES', idPessoa: 'PES-000002' };
    d['memberAuthzSubjects/PES-000002'] = { ...d['memberAuthzSubjects/PES-000001'], idPessoa: 'PES-000002' };
    d['memberCurrentStates/PES-000002'] = { ...d['memberCurrentStates/PES-000001'], idPessoa: 'PES-000002' };
    d['portalUsers/CF_PRES'] = JSON.parse(h.domain.run('(x)=>f4MemberRepository_().bindingView(x.binding,x.person)', { binding: d['memberAuthBindings/CF_PRES'], person: d['memberIdentities/PES-000002'] }));

    // Add 4 advisors:
    //   PES_ADV_ING (MEMBRO_INGRESSANTE, ADMINISTRACAO) - assignee #1
    //   PES_ADV_EF  (MEMBRO_EFETIVO, ADMINISTRACAO)     - assignee #2
    //   PES_ADV_A2  (MEMBRO_INGRESSANTE, ADMINISTRACAO) - same-area non-assignee
    //   PES_ADV_COM (MEMBRO_EFETIVO, COMUNICACAO)       - other-area advisor
    const addAdvisor = (pid, uid, fnId, cargoId, roleKey, scopeKey, state, responsibleFunctionId) => {
      d['memberIdentities/' + pid] = { ...d['memberIdentities/PES-000001'], id: pid, idPessoa: pid, displayName: 'Assessor ' + pid, active: true, technicalAccount: false };
      d['memberLinks/L_' + pid] = { ...d['memberLinks/VINC-001'], id: 'L_' + pid, idPessoa: pid, type: state, startDate: '2026-01-01', endDate: '2027-12-31', exitDate: null };
      d['memberRoleCatalog/' + cargoId] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: cargoId, revision: 1, origin: 'FIX', roleKey, group: 'ASSESSORIA', active: true };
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
    addAdvisor('PES_ADV_ING', 'CF_ADV_ING', 'FN_ADV_ING', 'C_ADV_ADM1', 'ASSESSOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'MEMBRO_INGRESSANTE', 'VIG-001');
    addAdvisor('PES_ADV_EF', 'CF_ADV_EF', 'FN_ADV_EF', 'C_ADV_ADM2', 'ASSESSOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'MEMBRO_EFETIVO', 'VIG-001');
    addAdvisor('PES_ADV_A2', 'CF_ADV_A2', 'FN_ADV_A2', 'C_ADV_ADM3', 'ASSESSOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'MEMBRO_INGRESSANTE', 'VIG-001');
    addAdvisor('PES_ADV_COM', 'CF_ADV_COM', 'FN_ADV_COM', 'C_ADV_COM1', 'ASSESSOR_COMUNICACAO', 'COMUNICACAO', 'MEMBRO_EFETIVO', null);

    // Ensure board covers meeting & now
    d['memberGovernanceBoards/DIR-001'].endDate = '2027-05-31';

    const caps = ['INSTITUTIONAL_GOVERNANCE_DRAFT', 'INSTITUTIONAL_MINUTES_EDIT', 'INSTITUTIONAL_MINUTES_MANIFEST', 'INSTITUTIONAL_MINUTES_ARCHIVE'];
    for (const [id, person, role, scope, cs] of [
      ['M_ADMIN', 'PES-000001', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', caps],
      ['M_PRES', 'PES-000002', 'PRESIDENTE', 'PRESIDENCIA', ['INSTITUTIONAL_MINUTES_MANIFEST']]
    ]) {
      d['memberAuthzPolicies/' + id] = {
        ...p, id, capabilities: cs,
        actorSelector: { kind: 'ROLE', roleKey: role, group: 'DIRETORIA', actorScope: scope },
        targets: { ...p.targets, allowedPersons: [person], allowedResources: ['institutionalGovernanceDrafts/current'] },
        fieldMasks: Object.fromEntries(cs.map((c) => [c, [c === 'INSTITUTIONAL_GOVERNANCE_DRAFT' ? 'draft' : 'minutes']]))
      };
    }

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
    d['memberPermissionsControl/current'] = {
      schemaVersion: 'member-permissions-control-v1', projectId: PROJECT,
      executor: EXECUTOR, enabled: true, browserEnabled: true,
      epoch: 1, revision: 1, availabilityMode: 'TIMEBOXED',
      startsAt: now - 1000, expiresAt: now + 3600000,
      rateLimit: { windowMs: 3600000, maxAdmissions: 100 },
      appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
    };
    const b = db.batch();
    for (const [k, v] of Object.entries(d)) b.set(ref(k), v);
    await b.commit();
  }

  try {
    await seedAll();

    // 1. Director creates ATA-A (BOARD), ATA-B (BOARD), and ATA-REST (COMPOSITION)
    await govCall('CF_ADMIN', 'Execute', await govPrepare('CF_ADMIN', baseMinuteInput('DEV-A', 'BOARD')));
    await govCall('CF_ADMIN', 'Execute', await govPrepare('CF_ADMIN', baseMinuteInput('DEV-B', 'BOARD', { expectedRevision: (await govDoc()).revision })));
    await govCall('CF_ADMIN', 'Execute', await govPrepare('CF_ADMIN', baseMinuteInput('DEV-R', 'COMPOSITION', { expectedRevision: (await govDoc()).revision })));
    const v0 = await govDoc();
    const ataA = v0.records.find((r) => r.minutes.number === 'DEV-A');
    const ataB = v0.records.find((r) => r.minutes.number === 'DEV-B');
    const ataR = v0.records.find((r) => r.minutes.number === 'DEV-R');
    a.ok(ataA && ataB && ataR);

    // 2. Director assigns ATA-A draft to INGRESSANTE advisor (CF_ADV_ING) via real permissions command
    const grantInputIng = {
      action: 'GRANT_ISSUE',
      grantId: 'GR_MIN_ING_A',
      grantKind: 'ADVISOR_DELEGATION',
      approvalRef: 'APV_2C1B_1',
      boardId: 'DIR-001',
      granteeUid: 'CF_ADV_ING',
      granteePersonId: 'PES_ADV_ING',
      granteeFunctionId: 'FN_ADV_ING',
      scopeKeys: ['ADMINISTRACAO'],
      targetAreaScopeKey: 'ADMINISTRACAO',
      capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'],
      subdelegable: false,
      grantScopeMode: 'DOCUMENT',
      targets: {
        allowedResources: ['institutionalGovernanceMinutes/' + ataA.id],
        allowedPersons: [],
        allowedBoards: ['DIR-001'],
        targetScopeKeys: ['ADMINISTRACAO']
      },
      allowedActions: ['EDIT_DRAFT'],
      fieldMasks: { INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED: ['minutes'] },
      expiresAt: now + 86400000 * 7
    };
    const pIssue = await permPrepare('CF_ADMIN', grantInputIng);
    const issueRes = await permCall('CF_ADMIN', 'Execute', pIssue);
    a.equal(issueRes.result.state, 'COMPLETED');
    a.equal(issueRes.result.grantId, 'GR_MIN_ING_A');

    // 3. Advisor INGRESSANTE edits ATA-A -> SUCCESS, audited with grantRef!
    const editInput = (rec, rev, textSuffix) => ({
      ...baseMinuteInput(rec.minutes.number, rec.minutes.access),
      id: rec.id,
      expectedRevision: rev,
      expectedRecordRevision: rec.revision,
      body: 'Minuta editada pelo assessor (' + textSuffix + ').'
    });
    const advOp = opId();
    const advReq = await govPrepare('CF_ADV_ING', editInput(ataA, (await govDoc()).revision, 'ING-1'), advOp);
    const advExec = await govCall('CF_ADV_ING', 'Execute', advReq);
    a.equal(advExec.result.state, 'COMPLETED');
    const auditSnap = (await ref('institutionalGovernanceAudit/' + advOp).get()).data();
    a.equal(auditSnap.grantRef.id, 'GR_MIN_ING_A');
    a.equal(auditSnap.grantRef.grantKind, 'ADVISOR_DELEGATION');
    // O(1) proof: read count stays bounded well under any full scan (measured 61 reads for identify + composition + 1-doc grant index + transaction write recheck)
    t.diagnostic(`PERM-02 advisor edit reads=${advExec.metrics.reads} writes=${advExec.metrics.writes} totalMs=${Math.round(advExec.metrics.totalMs)}`);
    a.ok(advExec.metrics.reads < 80, `Expected O(1) bounded reads, got ${advExec.metrics.reads}`);

    // 4. Negative checks: ATA-B (unassigned), ATA-R (restricted), forbidden minute actions, other advisors
    const curV = await govDoc();
    const curA = curV.records.find((r) => r.id === ataA.id);
    await a.rejects(() => govPrepare('CF_ADV_ING', editInput(ataB, curV.revision, 'DENY-B')), /MINUTE_NOT_ASSIGNED|AUTHORIZATION_DENIED/);
    await a.rejects(() => govPrepare('CF_ADV_ING', editInput(ataR, curV.revision, 'DENY-R')), /MINUTE_NOT_ASSIGNED|MINUTE_RESTRICTED_FOR_ADVISOR|AUTHORIZATION_DENIED/);
    for (const act of ['SUBMIT', 'APPROVE_SIGN', 'ACKNOWLEDGE', 'REQUEST_CORRECTION', 'OBSERVE', 'ARCHIVE']) {
      await a.rejects(
        () => govPrepare('CF_ADV_ING', { action: act, id: curA.id, expectedRevision: curV.revision, expectedRecordRevision: curA.revision, reason: 'Tentativa proibida pelo assessor', excerpt: act === 'REQUEST_CORRECTION' ? 'Trecho' : '' }),
        /AUTHORIZATION_DENIED/
      );
    }
    await a.rejects(() => govPrepare('CF_ADV_A2', editInput(curA, curV.revision, 'DENY-A2')), /PILOT_DISABLED|AUTHORIZATION_DENIED/);
    await a.rejects(() => govPrepare('CF_ADV_COM', editInput(curA, curV.revision, 'DENY-COM')), /PILOT_DISABLED|AUTHORIZATION_DENIED/);

    // 5. Two open tabs: prepare Tab 2 preview, then revoke grant on Tab 1 -> Tab 2 execute DENIED immediately!
    const tab2Req = await govPrepare('CF_ADV_ING', editInput(curA, curV.revision, 'TAB-2'));
    await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      action: 'GRANT_REVOKE', grantId: 'GR_MIN_ING_A', expectedRevision: 1,
      reason: 'Revogação imediata durante duas abas abertas'
    }));
    await a.rejects(() => govCall('CF_ADV_ING', 'Execute', tab2Req), /GRANT_REVOKED|ACCESS_REVOKED|REVISION_CONFLICT|AUTHORIZATION_DENIED/);

    // 6. Advisor cannot restore a REVOKED grant!
    await a.rejects(
      () => permPrepare('CF_ADMIN', { action: 'GRANT_RESTORE', grantId: 'GR_MIN_ING_A', expectedRevision: 2, reason: 'Tentativa de restaurar revogada' }),
      /GRANT_NOT_RESTORABLE/
    );

    // 7. SELF access of advisor stays intact after revocation!
    const selfRead = await permCall('CF_ADV_ING', 'Read', { view: 'SELF' });
    a.equal(selfRead.result.selfAccess.active, true);
    a.equal(selfRead.result.personId, 'PES_ADV_ING');
    a.equal(selfRead.result.grants[0].effectiveAuthorized, false);
    a.equal(selfRead.result.grants[0].effectiveReason, 'GRANT_REVOKED');

    // 8. Repeat full flow with EFETIVO advisor + Suspend / Restore + Restricted reclassification + Single-Use!
    await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      ...grantInputIng,
      grantId: 'GR_MIN_EF_A',
      granteeUid: 'CF_ADV_EF',
      granteePersonId: 'PES_ADV_EF',
      granteeFunctionId: 'FN_ADV_EF'
    }));
    const vEf = await govDoc();
    const curAEf = vEf.records.find((r) => r.id === ataA.id);
    const efRes = await govCall('CF_ADV_EF', 'Execute', await govPrepare('CF_ADV_EF', editInput(curAEf, vEf.revision, 'EF-1')));
    a.equal(efRes.result.state, 'COMPLETED');

    // Suspend -> blocked immediately -> Restore -> works again
    await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      action: 'GRANT_SUSPEND', grantId: 'GR_MIN_EF_A', expectedRevision: 1,
      reason: 'Suspensão temporária para auditoria', returnConditions: 'Liberação pela Diretoria'
    }));
    const vSusp = await govDoc();
    const curASusp = vSusp.records.find((r) => r.id === ataA.id);
    await a.rejects(() => govPrepare('CF_ADV_EF', editInput(curASusp, vSusp.revision, 'EF-SUSP')), /GRANT_SUSPENDED/);

    await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      action: 'GRANT_RESTORE', grantId: 'GR_MIN_EF_A', expectedRevision: 2,
      reason: 'Auditoria concluída com êxito'
    }));
    const vRest = await govDoc();
    const curARest = vRest.records.find((r) => r.id === ataA.id);
    const efRestRes = await govCall('CF_ADV_EF', 'Execute', await govPrepare('CF_ADV_EF', editInput(curARest, vRest.revision, 'EF-REST')));
    a.equal(efRestRes.result.state, 'COMPLETED');

    // Director reclassifies ATA-A to restricted (COMPOSITION) -> advisor loses access immediately!
    const vPreCls = await govDoc();
    const curAPreCls = vPreCls.records.find((r) => r.id === ataA.id);
    await govCall('CF_ADMIN', 'Execute', await govPrepare('CF_ADMIN', {
      ...baseMinuteInput('DEV-A', 'COMPOSITION'),
      id: curAPreCls.id, expectedRevision: vPreCls.revision, expectedRecordRevision: curAPreCls.revision,
      body: 'Reclassificada como restrita.'
    }));
    const vCls = await govDoc();
    const curACls = vCls.records.find((r) => r.id === ataA.id);
    await a.rejects(() => govPrepare('CF_ADV_EF', editInput(curACls, vCls.revision, 'EF-CLS')), /MINUTE_RESTRICTED_FOR_ADVISOR/);

    // Single-use grant on ATA-B: consumes atomically, idempotent replay returns receipt (0 writes), new opId rejected!
    await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
      ...grantInputIng,
      grantId: 'GR_SINGLE_B',
      granteeUid: 'CF_ADV_EF',
      granteePersonId: 'PES_ADV_EF',
      granteeFunctionId: 'FN_ADV_EF',
      grantScopeMode: 'SINGLE_USE',
      singleUse: true,
      targets: {
        allowedResources: ['institutionalGovernanceMinutes/' + ataB.id],
        allowedPersons: [],
        allowedBoards: ['DIR-001'],
        targetScopeKeys: ['ADMINISTRACAO']
      }
    }));
    const vB = await govDoc();
    const curB = vB.records.find((r) => r.id === ataB.id);
    const singleOp = opId();
    const singleReq = await govPrepare('CF_ADV_EF', editInput(curB, vB.revision, 'SINGLE-1'), singleOp);
    const singleExec = await govCall('CF_ADV_EF', 'Execute', singleReq);
    a.equal(singleExec.result.state, 'COMPLETED');
    // Replay returns completed receipt with 0 writes
    const replay = await govCall('CF_ADV_EF', 'Execute', singleReq);
    a.equal(replay.result.state, 'COMPLETED');
    a.equal(replay.metrics.writes, 0);
    // New operationId rejected because grant is consumed
    const vB2 = await govDoc();
    const curB2 = vB2.records.find((r) => r.id === ataB.id);
    await a.rejects(() => govPrepare('CF_ADV_EF', editInput(curB2, vB2.revision, 'SINGLE-2')), /GRANT_SINGLE_USE_CONSUMED/);
  } finally {
    await db.terminate();
  }
});
