'use strict';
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
const { Timestamp } = require('firebase-admin/firestore');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { PermissionsStore } = require('../src/member-permissions.cjs');
const { PROJECT, EXECUTOR } = require('../src/environment.cjs');

const HOUR = 3600000;
const DAY = 86400000;

function makeInMemoryCore(docs, clockRef) {
  const io = (raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'guard') return 'null';
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({ root: '', shared: true, executor: EXECUTOR, settings: { commands: [], policyIds: ['SELF_SYN'], jobs: [] } });
    }
    if (x.kind === 'auditClock') return JSON.stringify(clockRef.now);
    if (x.kind === 'get') {
      const v = docs[x.path];
      return v === undefined ? 'null' : JSON.stringify(encode(v));
    }
    if (x.kind === 'getAll') return 'null';
    if (x.kind === 'write') {
      if (x.mode === 'delete') delete docs[x.path];
      else docs[x.path] = decode(x.data);
      return 'null';
    }
    if (x.kind === 'query') {
      const p = x.plan;
      const prefix = p.collection + '/';
      const matches = Object.entries(docs)
        .filter(([k, v]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/') && v)
        .filter(([, v]) => (p.filters || []).every((f) => v[f.field] === decode(f.value)))
        .sort(([k1], [k2]) => k1.localeCompare(k2))
        .slice(0, p.limit || 20)
        .map(([k, v]) => ({ path: k, data: encode(v) }));
      return JSON.stringify(matches);
    }
    if (x.kind === 'inspect') return JSON.stringify({ environment: 'SYNTHETIC_LOCAL', readSet: [] });
    if (x.kind === 'permissionWrites') return 'null';
    throw Error('UNEXPECTED_IO_' + x.kind);
  };
  const domain = createDomain(io);
  const run = (fn, arg) => {
    const res = domain.run(fn, arg);
    return res === undefined ? undefined : JSON.parse(res);
  };
  return { domain, run };
}

function seedActor(docs, { uid, personId, displayName, roleId, roleKey, group, scopeKey, boardId, now, extraFn = {} }) {
  docs['memberRoleCatalog/' + roleId] = {
    schemaVersion: 'm1-memberRoleCatalog-v1',
    id: roleId,
    revision: 1,
    origin: 'SYN',
    roleKey,
    group,
    active: true
  };
  const fnId = 'FN_' + personId;
  docs['memberFunctions/' + fnId] = {
    schemaVersion: 'm1-memberFunctions-v4',
    id: fnId,
    revision: 1,
    origin: 'SYN',
    idPessoa: personId,
    idVinculo: 'L_' + personId,
    idCargo: roleId,
    scopeKey,
    idDiretoria: boardId,
    idTermo: null,
    startDate: '2026-06-01',
    endDatePlanned: '2027-05-31',
    endDateReal: null,
    occupationId: fnId,
    cancelled: false,
    ...extraFn
  };
  docs['memberIdentities/' + personId] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: personId,
    idPessoa: personId,
    revision: 1,
    origin: 'SYN',
    displayName,
    active: true,
    technicalAccount: false
  };
  docs['memberLinks/L_' + personId] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: 'L_' + personId,
    revision: 1,
    origin: 'SYN',
    idPessoa: personId,
    type: 'MEMBRO_EFETIVO',
    startDate: '2026-01-01',
    endDate: '2027-12-31',
    exitDate: null
  };
  docs['memberAggregateHeads/' + personId] = {
    schemaVersion: 'm11-head-v1',
    id: personId,
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/' + personId, 'memberLinks/L_' + personId, 'memberFunctions/' + fnId]
  };
  docs['memberCurrentStates/' + personId] = {
    schemaVersion: 'member-state-v1',
    idPessoa: personId,
    state: 'MEMBRO_EFETIVO',
    blocked: false,
    stale: false,
    sourceRevision: 1,
    accessEpoch: 1,
    policyVersion: 1,
    asOf: Timestamp.fromMillis(now),
    startsAt: Timestamp.fromMillis(now - 30 * DAY),
    validUntil: Timestamp.fromMillis(now + 180 * DAY),
    egressEndsAtExclusive: null,
    technicalAccount: false
  };
  docs['memberAuthBindings/' + uid] = {
    schemaVersion: 'binding-v1',
    id: uid,
    revision: 1,
    origin: 'SYN',
    uid,
    idPessoa: personId,
    active: true,
    bindingVersion: 1,
    policyVersion: 1,
    sourceRevision: 1,
    createdAt: now,
    updatedAt: now,
    domainVersion: 'm11'
  };
  docs['portalUsers/' + uid] = {
    schemaVersion: 'portal-binding-v11',
    uid,
    idPessoa: personId,
    active: true,
    bindingVersion: 1,
    sourceRevision: 1,
    policyVersion: 1,
    technicalAccount: false
  };
  docs['memberAuthzSubjects/' + personId] = {
    schemaVersion: 'member-authz-subject-v13',
    idPessoa: personId,
    revision: 1,
    authzEpoch: 1,
    active: true,
    approvalRef: 'APV_SYN',
    updatedAt: Timestamp.fromMillis(now)
  };
}

function makeFixture(now) {
  const boardId = 'DIR_PILOT_2026';
  const docs = {
    'memberAuthorityControl/MEMBERS': {
      schemaVersion: 'member-authority-control-v13',
      id: 'MEMBERS',
      mode: 'CANONICAL',
      activeWriterVersion: 'M13',
      revision: 1,
      epoch: 1,
      policyEpoch: 1,
      readAuthzEpoch: 1,
      approvalRef: 'APV_SYN',
      updatedAt: Timestamp.fromMillis(now),
      nullableFunctionApprovals: {},
      selfReadPolicy: {
        policyId: 'SELF_SYN',
        policyRevision: 1,
        capability: 'MEMBERS_SELF_READ',
        eligibleStates: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'],
        fieldMasks: { MEMBERS_SELF_READ: ['idPessoa', 'displayLabel', 'state', 'egressEndsAtExclusive'] },
        issuedAt: Timestamp.fromMillis(now - DAY),
        expiresAt: Timestamp.fromMillis(now + 30 * DAY)
      }
    },
    ['memberGovernanceBoards/' + boardId]: {
      schemaVersion: 'm1-memberGovernanceBoards-v1',
      id: boardId,
      revision: 1,
      origin: 'SYN',
      name: 'Diretoria Piloto 2026',
      startDate: '2026-06-01',
      endDate: '2027-05-31'
    },
    'memberBoardHeads/DIR_PILOT_2026': {
      schemaVersion: 'm11-head-v1',
      id: boardId,
      kind: 'BOARD',
      revision: 1,
      paths: ['memberGovernanceBoards/' + boardId]
    }
  };
  seedActor(docs, { uid: 'UID_DIR_COM', personId: 'PES_DIR_COM', displayName: 'Diretor Comunicação', roleId: 'C_DIR_COM', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', scopeKey: 'COMUNICACAO', boardId, now });
  seedActor(docs, { uid: 'UID_ADV_COM', personId: 'PES_ADV_COM', displayName: 'Assessor Comunicação', roleId: 'C_ADV_COM', roleKey: 'ASSESSOR_COMUNICACAO', group: 'ASSESSORIA', scopeKey: 'COMUNICACAO', boardId, now });
  seedActor(docs, { uid: 'UID_OUTSIDER', personId: 'PES_OUTSIDER', displayName: 'Diretor Externo', roleId: 'C_DIR_EXT', roleKey: 'DIRETOR_EXTENSAO', group: 'DIRETORIA', scopeKey: 'EXTENSAO', boardId, now });
  seedActor(docs, { uid: 'UID_OUT_TARGET', personId: 'PES_OUT_TARGET', displayName: 'Assessor Fora Escopo', roleId: 'C_ADV_COM2', roleKey: 'ASSESSOR_COMUNICACAO', group: 'ASSESSORIA', scopeKey: 'COMUNICACAO', boardId, now });

  docs['memberPermissionsControl/current'] = {
    schemaVersion: 'member-permissions-control-v1',
    projectId: PROJECT,
    executor: EXECUTOR,
    enabled: true,
    availabilityMode: 'TIMEBOXED',
    startsAt: now - 60000,
    expiresAt: now + HOUR,
    revision: 1,
    epoch: 1,
    appCheck: { mode: 'REQUIRED' },
    rateLimit: { windowMs: HOUR, maxAdmissions: 20 },
    pilotScope: {
      pilotId: 'PILOT_CAMP08_SYN',
      actorUids: ['UID_DIR_COM', 'UID_ADV_COM'],
      targetPersonIds: ['PES_ADV_COM'],
      allowedActions: ['GRANT_ISSUE', 'GRANT_REVOKE'],
      allowedCapabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'],
      allowedResources: ['canonicalEditorial/about'],
      allowedBoardIds: [boardId]
    }
  };
  return { docs, boardId };
}

test('CAMP-08 Block 3: restricted pilotScope enforces actors, targets, capabilities, resources, revocation, expiration, rollback (404), and downstream pilotFence', () => {
  const now = Date.parse('2026-12-29T18:00:00Z');
  const clockRef = { now };
  const { docs, boardId } = makeFixture(now);
  const { run } = makeInMemoryCore(docs, clockRef);

  const execOp = (uid, input) => {
    const opId = crypto.randomBytes(16).toString('hex');
    const identity = { uid, expiresAt: clockRef.now + 60000 };
    const previewRes = run(
      '(x)=>{const M=f4MemberPermissionsCommands_();const o={config:nodeConfig,identity:x.identity,clock:()=>x.now,operationId:x.opId};const p=M.preview(nodeTx,o,x.input);const r={operationId:x.opId,input:x.input,documentHash:p.documentHash,epoch:p.epoch,controlRevision:p.controlRevision,validUntil:p.validUntil};return M.execute(nodeTx,o,{...r,digest:M.digest(nodeConfig,x.identity.uid,r)});}',
      { identity, opId, input, now: clockRef.now }
    );
    return previewRes;
  };
  const readView = (uid, query) => run(
    '(x)=>f4MemberPermissionsCommands_().read(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:x.identity,clock:()=>x.now},x.query)',
    { identity: { uid, expiresAt: clockRef.now + 60000 }, query, now: clockRef.now }
  );
  const evalGrant = (grantId, opts = {}) => run(
    '(x)=>f4MemberGrantDelegationInterface_().evaluateEffectiveDelegation(p=>nodeTx.get(p).data(),nodeTx.get("memberExplicitGrants/"+x.gid).data(),x.now,x.opts)',
    { gid: grantId, now: clockRef.now, opts }
  );

  // 1. Out-of-pilot user (even an active Director!) is denied in read and preview/execute.
  a.throws(() => readView('UID_OUTSIDER', { view: 'OPTIONS' }), /PILOT_DISABLED/);
  a.throws(() => execOp('UID_OUTSIDER', {
    action: 'GRANT_ISSUE', grantId: 'GR_OUT', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_1', boardId,
    granteeUid: 'UID_ADV_COM', granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_PES_ADV_COM',
    scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO', capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'],
    subdelegable: false, expiresAt: now + 30 * 60000,
    targets: { allowedResources: ['canonicalEditorial/about'], allowedPersons: [], allowedBoards: [], targetScopeKeys: ['COMUNICACAO'] }
  }), /PILOT_DISABLED/);

  // 2. Pilot membership does NOT grant competency (Advisor inside actorUids cannot issue a grant as Director).
  a.throws(() => execOp('UID_ADV_COM', {
    action: 'GRANT_ISSUE', grantId: 'GR_ADV_SELF', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_1', boardId,
    granteeUid: 'UID_ADV_COM', granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_PES_ADV_COM',
    scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO', capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'],
    subdelegable: false, expiresAt: now + 30 * 60000,
    targets: { allowedResources: ['canonicalEditorial/about'], allowedPersons: [], allowedBoards: [], targetScopeKeys: ['COMUNICACAO'] }
  }), /SELF_GRANT_FORBIDDEN|AUTHORIZATION_DENIED/);

  // 3. Out-of-scope target person, resource, and action are denied.
  a.throws(() => readView('UID_DIR_COM', { view: 'PERSON', personId: 'PES_OUT_TARGET' }), /PILOT_RESOURCE_DENIED/);
  a.throws(() => execOp('UID_DIR_COM', {
    action: 'GRANT_ISSUE', grantId: 'GR_BAD_TARGET', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_1', boardId,
    granteeUid: 'UID_OUT_TARGET', granteePersonId: 'PES_OUT_TARGET', granteeFunctionId: 'FN_PES_OUT_TARGET',
    scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO', capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'],
    subdelegable: false, expiresAt: now + 30 * 60000,
    targets: { allowedResources: ['canonicalEditorial/about'], allowedPersons: [], allowedBoards: [], targetScopeKeys: ['COMUNICACAO'] }
  }), /PILOT_RESOURCE_DENIED/);
  a.throws(() => execOp('UID_DIR_COM', {
    action: 'GRANT_ISSUE', grantId: 'GR_BAD_RES', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_1', boardId,
    granteeUid: 'UID_ADV_COM', granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_PES_ADV_COM',
    scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO', capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'],
    subdelegable: false, expiresAt: now + 30 * 60000,
    targets: { allowedResources: ['canonicalEditorial/home'], allowedPersons: [], allowedBoards: [], targetScopeKeys: ['COMUNICACAO'] }
  }), /PILOT_RESOURCE_DENIED/);

  // 4. OPTIONS view filters recipients, resources, and capabilities strictly to pilotScope.
  const optsView = readView('UID_DIR_COM', { view: 'OPTIONS', boardId });
  a.deepEqual(optsView.resources.map((r) => r.resource), ['canonicalEditorial/about']);
  a.deepEqual(optsView.capabilities.map((c) => c.code), ['PUBLIC_CONTENT_DRAFT_EDIT']);

  // 5. Director delegates allowed operation on canonicalEditorial/about to Advisor -> stamped with pilotFence!
  const grantRes = execOp('UID_DIR_COM', {
    action: 'GRANT_ISSUE', grantId: 'GR_PILOT_OK', grantKind: 'ADVISOR_DELEGATION', approvalRef: 'APV_PILOT', boardId,
    granteeUid: 'UID_ADV_COM', granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_PES_ADV_COM',
    scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO', capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'],
    subdelegable: false, expiresAt: now + 2 * DAY,
    targets: { allowedResources: ['canonicalEditorial/about'], allowedPersons: [], allowedBoards: [], targetScopeKeys: ['COMUNICACAO'] }
  });
  a.equal(grantRes.state, 'COMPLETED');
  const savedGrant = docs['memberExplicitGrants/GR_PILOT_OK'];
  a.ok(savedGrant.pilotFence, 'pilot grant must carry pilotFence');
  a.equal(savedGrant.pilotFence.pilotId, 'PILOT_CAMP08_SYN');
  a.equal(savedGrant.pilotFence.controlEpoch, 1);
  // Clamped to control window expiry (+1h), NOT +2d!
  a.equal(savedGrant.pilotFence.expiresAt, now + HOUR);

  // 6. Advisor inspects SELF and exercises delegated competency downstream!
  const advSelf = readView('UID_ADV_COM', { view: 'SELF' });
  a.equal(advSelf.grants.length, 1);
  a.equal(advSelf.grants[0].effectiveAuthorized, true);
  const okEval = evalGrant('GR_PILOT_OK', { capability: 'PUBLIC_CONTENT_DRAFT_EDIT', resource: 'canonicalEditorial/about', action: 'SAVE_DRAFT', requireServerIdentity: true });
  a.equal(okEval.authorized, true);
  // Resource outside grant fails closed
  const badResEval = evalGrant('GR_PILOT_OK', { capability: 'PUBLIC_CONTENT_DRAFT_EDIT', resource: 'canonicalEditorial/home', action: 'SAVE_DRAFT', requireServerIdentity: true });
  a.equal(badResEval.authorized, false);

  // 7. Expiration immediately invalidates BOTH permissions module AND pilot-issued grant downstream!
  clockRef.now = now + HOUR + 1000;
  a.throws(() => readView('UID_ADV_COM', { view: 'SELF' }), /PILOT_DISABLED/);
  const expEval = evalGrant('GR_PILOT_OK', { capability: 'PUBLIC_CONTENT_DRAFT_EDIT', resource: 'canonicalEditorial/about', action: 'SAVE_DRAFT', requireServerIdentity: true });
  a.equal(expEval.authorized, false);
  a.equal(expEval.reason, 'PILOT_DISABLED');
  clockRef.now = now;

  // 8. Epoch bump or deleting memberPermissionsControl/current (404) immediately invalidates grant downstream!
  const origCtrl = { ...docs['memberPermissionsControl/current'] };
  docs['memberPermissionsControl/current'] = { ...origCtrl, epoch: 2 };
  const epochEval = evalGrant('GR_PILOT_OK', { capability: 'PUBLIC_CONTENT_DRAFT_EDIT', resource: 'canonicalEditorial/about', action: 'SAVE_DRAFT', requireServerIdentity: true });
  a.equal(epochEval.authorized, false);
  a.equal(epochEval.reason, 'PILOT_DISABLED');
  delete docs['memberPermissionsControl/current'];
  const absentEval = evalGrant('GR_PILOT_OK', { capability: 'PUBLIC_CONTENT_DRAFT_EDIT', resource: 'canonicalEditorial/about', action: 'SAVE_DRAFT', requireServerIdentity: true });
  a.equal(absentEval.authorized, false);
  a.equal(absentEval.reason, 'PILOT_DISABLED');
  a.throws(() => readView('UID_DIR_COM', { view: 'OPTIONS' }), /ACCESS_REVOKED/);

  // 9. Restore control -> Director revokes grant -> Advisor immediately loses access.
  docs['memberPermissionsControl/current'] = origCtrl;
  const revRes = execOp('UID_DIR_COM', {
    action: 'GRANT_REVOKE', grantId: 'GR_PILOT_OK', expectedRevision: 1, reason: 'Encerramento do piloto sintético'
  });
  a.equal(revRes.state, 'COMPLETED');
  const postRevEval = evalGrant('GR_PILOT_OK', { capability: 'PUBLIC_CONTENT_DRAFT_EDIT', resource: 'canonicalEditorial/about', action: 'SAVE_DRAFT', requireServerIdentity: true });
  a.equal(postRevEval.authorized, false);
  a.equal(postRevEval.reason, 'GRANT_REVOKED');

  // 10. Codex P2: pre-existing grant on out-of-scope resource (canonicalEditorial/home) CANNOT be revoked inside pilot!
  docs['memberExplicitGrants/GR_HOME_PRE'] = {
    ...savedGrant,
    id: 'GR_HOME_PRE',
    revision: 1,
    active: true,
    revokedAt: null,
    targets: { allowedResources: ['canonicalEditorial/home'], allowedPersons: [], allowedBoards: [], targetScopeKeys: ['COMUNICACAO'] }
  };
  delete docs['memberExplicitGrants/GR_HOME_PRE'].pilotFence;
  a.throws(() => execOp('UID_DIR_COM', {
    action: 'GRANT_REVOKE', grantId: 'GR_HOME_PRE', expectedRevision: 1, reason: 'Tentativa fora do escopo do piloto'
  }), /PILOT_RESOURCE_DENIED/);

  // 11. Codex P2: HISTORY filters out events targeting out-of-pilot people/resources even if the action is allowed!
  docs['memberPermissionHistoryEvents/1000000000001_' + 'a'.repeat(32)] = {
    schemaVersion: 'member-permission-history-event-v1',
    eventId: '1000000000001_' + 'a'.repeat(32),
    operationId: 'a'.repeat(32),
    action: 'GRANT_ISSUE',
    targetId: 'GR_PILOT_OK',
    areaScopeKey: 'COMUNICACAO',
    actorPersonId: 'PES_DIR_COM',
    granteePersonId: 'PES_ADV_COM',
    summary: 'GRANT_ISSUE',
    reason: 'Pilot allowed event',
    at: now
  };
  docs['memberPermissionHistoryEvents/1000000000002_' + 'b'.repeat(32)] = {
    schemaVersion: 'member-permission-history-event-v1',
    eventId: '1000000000002_' + 'b'.repeat(32),
    operationId: 'b'.repeat(32),
    action: 'GRANT_REVOKE',
    targetId: 'GR_HOME_PRE',
    areaScopeKey: 'COMUNICACAO',
    actorPersonId: 'PES_DIR_COM',
    granteePersonId: 'PES_OUT_TARGET',
    summary: 'GRANT_REVOKE',
    reason: 'Should never leak in pilot history',
    at: now - 1000
  };
  const histView = readView('UID_DIR_COM', { view: 'HISTORY', areaScopeKey: 'COMUNICACAO' });
  a.ok(histView.events.length >= 1, 'expected pilot-scoped events');
  a.ok(histView.events.every((ev) => ev.targetId === 'GR_PILOT_OK'), 'all returned history events must stay inside pilot scope');
  a.equal(histView.events.some((ev) => ev.targetId === 'GR_HOME_PRE'), false, 'out-of-pilot history event must never leak');
});

test('CAMP-08 Block 3: PermissionsStore.guard enforces pilotScope actorUids and live window on read/preview/execute', () => {
  const now = Date.now();
  const { docs } = makeFixture(now);
  const makeStore = (uid, action) => {
    const s = new PermissionsStore({ projectId: 'demo-geapa-functions-local' }, { uid, expiresAt: now + 60000 });
    s.action = action;
    s.hostRead = (p) => docs[p];
    return s;
  };
  a.doesNotThrow(() => makeStore('UID_DIR_COM', 'permissionsRead').guard());
  a.doesNotThrow(() => makeStore('UID_ADV_COM', 'permissionsExecute').guard());
  a.throws(() => makeStore('UID_OUTSIDER', 'permissionsRead').guard(), /PILOT_DISABLED/);

  // Codex P2: valid TIMEBOXED window longer than 24h (e.g. 2 days) matches f4ServiceAvailability_().live()
  docs['memberPermissionsControl/current'] = { ...docs['memberPermissionsControl/current'], enabled: true, availabilityMode: 'TIMEBOXED', startsAt: now - 60000, expiresAt: now + 2 * DAY };
  a.doesNotThrow(() => makeStore('UID_DIR_COM', 'permissionsRead').guard());
  a.doesNotThrow(() => makeStore('UID_DIR_COM', 'permissionsExecute').guard());

  // Disabled control blocks read/preview/execute but allows permissionsStatus on existing receipts
  docs['memberPermissionsControl/current'] = { ...docs['memberPermissionsControl/current'], enabled: false };
  a.throws(() => makeStore('UID_DIR_COM', 'permissionsRead').guard(), /PILOT_DISABLED/);
  a.throws(() => makeStore('UID_DIR_COM', 'permissionsExecute').guard(), /PILOT_DISABLED/);
  a.doesNotThrow(() => makeStore('UID_DIR_COM', 'permissionsStatus').guard());
});
