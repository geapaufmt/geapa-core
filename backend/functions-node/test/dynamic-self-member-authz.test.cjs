'use strict';

require('../src/local-network.cjs');
Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GEAPA_MEMBERS_ENABLED: 'true',
  GEAPA_ACTIVITY_COMMANDS_ENABLED: 'true',
  GEAPA_ACT_FLOWS_ENABLED: 'true',
  GEAPA_ACT_STORAGE_ENABLED: 'true',
  GEAPA_ACT_EXTENSIONS_ENABLED: 'true',
  GEAPA_PROJECTION_RECOVERY_ENABLED: 'true',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});

const { test } = require('node:test');
const a = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');
const { setup } = require('./people-fixture.cjs');
const { seed } = require('./fixtures.cjs');
const { decode } = require('../src/firestore.cjs');
const { database } = require('./fixtures/member-memory-db.cjs');
const { createDomain } = require('../src/domain.cjs');
const { PROJECT, DEMO, EXECUTOR, PRODUCTION, profile } = require('../src/environment.cjs');
const { isActiveSelfMember } = require('../src/self-member-actor.cjs');
const { control: readerControl } = require('../src/act-readers.cjs');
const { check: storageCheck, effect: storageEffect } = require('../src/storage-control.cjs');
const { executeMember } = require('../src/member-executor.cjs');
const { execute: executeActivity } = require('../src/executor.cjs');
const { readAct } = require('../src/act-readers.cjs');
const G = require('../src/workspace-storage.cjs');

function makeDocsReader(docs) {
  return (path) => docs[path];
}

function addCanonicalSelfMember(docs, { uid, personId, basePersonId = 'PES-000001', baseLinkId = 'VINC-001', now = Date.now(), email = 'membro@example.invalid' }) {
  const baseId = docs['memberIdentities/' + basePersonId];
  const basePriv = docs['memberPrivateProfiles/' + basePersonId];
  const baseLink = docs['memberLinks/' + baseLinkId];
  docs['memberIdentities/' + personId] = {
    ...baseId,
    id: personId,
    idPessoa: personId,
    displayName: 'Membro Sintetico ' + personId,
    active: true,
    technicalAccount: false
  };
  docs['memberPrivateProfiles/' + personId] = {
    ...basePriv,
    id: personId,
    idPessoa: personId,
    contactEmail: email
  };
  const linkId = 'VINC_' + personId;
  docs['memberLinks/' + linkId] = {
    ...baseLink,
    id: linkId,
    idPessoa: personId,
    type: 'MEMBRO_EFETIVO',
    endDate: null,
    exitDate: null
  };
  docs['memberAggregateHeads/' + personId] = {
    schemaVersion: 'm11-head-v1',
    id: personId,
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/' + personId, 'memberPrivateProfiles/' + personId, 'memberLinks/' + linkId]
  };
  docs['memberIdentifiers/SYN_RGA'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'SYN_RGA',
    idPessoa: personId,
    revision: 1,
    origin: 'SYN_TEST',
    kind: 'RGA',
    value: '20260001',
    active: true
  };
  docs['memberAggregateHeads/' + personId].paths.push('memberIdentifiers/SYN_RGA');
  docs['memberAuthBindings/' + uid] = {
    schemaVersion: 'binding-v1',
    id: uid,
    uid,
    idPessoa: personId,
    revision: 1,
    sourceRevision: 1,
    bindingVersion: 1,
    policyVersion: 1,
    active: true,
    origin: 'SYN_TEST',
    createdAt: now - 1000,
    updatedAt: now - 1000,
    domainVersion: 'm11'
  };
  docs['memberAuthzSubjects/' + personId] = {
    schemaVersion: 'member-authz-subject-v13',
    idPessoa: personId,
    revision: 1,
    authzEpoch: 1,
    active: true,
    approvalRef: 'SYN_SUBJ',
    updatedAt: Timestamp.fromMillis(now - 1000)
  };
  docs['memberCurrentStates/' + personId] = {
    ...docs['memberCurrentStates/' + basePersonId],
    idPessoa: personId,
    state: 'MEMBRO_EFETIVO',
    blocked: false,
    sourceRevision: 1,
    accessEpoch: 1,
    validUntil: Timestamp.fromMillis(now + 3600000)
  };
  docs['portalUsers/' + uid] = {
    ...docs['portalUsers/CF_ADMIN'],
    uid,
    idPessoa: personId
  };
  docs['portalAccessStatus/' + uid] = { schemaVersion: 'access-binding-v12', idPessoa: personId, active: true, bindingVersion: 1 };
}

test('isActiveSelfMember derives from live binding, subject, identity and non-blocked state', () => {
  const { docs: raw, now } = seed();
  const docs = Object.fromEntries(Object.entries(raw).map(([k, v]) => [k, decode({ mapValue: v })]));
  addCanonicalSelfMember(docs, { uid: 'UID_SELF_1', personId: 'PES-000150', now });
  addCanonicalSelfMember(docs, { uid: 'UID_ING_1', personId: 'PES-000151', now });
  docs['memberCurrentStates/PES-000151'].state = 'MEMBRO_INGRESSANTE';
  addCanonicalSelfMember(docs, { uid: 'UID_SUSP_1', personId: 'PES-000152', now });
  docs['memberCurrentStates/PES-000152'] = { ...docs['memberCurrentStates/PES-000152'], state: 'SUSPENSO', blocked: true };
  addCanonicalSelfMember(docs, { uid: 'UID_EGR_1', personId: 'PES-000153', now });
  docs['memberCurrentStates/PES-000153'].state = 'EGRESSO';

  const get = makeDocsReader(docs);
  a.equal(isActiveSelfMember(get, 'UID_SELF_1', now), true);
  a.equal(isActiveSelfMember(get, 'UID_ING_1', now), true);
  a.equal(isActiveSelfMember(get, 'UID_SUSP_1', now), false);
  a.equal(isActiveSelfMember(get, 'UID_EGR_1', now), false);
  a.equal(isActiveSelfMember(get, 'UID_EGR_1', now, { allowEgresso: true }), true);
  a.equal(isActiveSelfMember(get, 'UID_UNKNOWN', now), false);

  docs['memberAuthBindings/UID_SELF_1'].active = false;
  a.equal(isActiveSelfMember(get, 'UID_SELF_1', now), false);
  docs['memberAuthBindings/UID_SELF_1'].active = true;

  docs['memberAuthzSubjects/PES-000150'].active = false;
  a.equal(isActiveSelfMember(get, 'UID_SELF_1', now), false);
  docs['memberAuthzSubjects/PES-000150'].active = true;

  docs['memberCurrentStates/PES-000150'].validUntil = Timestamp.fromMillis(now - 1);
  a.equal(isActiveSelfMember(get, 'UID_SELF_1', now), false);
});

test('readerControl and storageControl honor opt-in selfMembersEnabled without weakening legacy fail-closed mode', () => {
  const { docs: raw, now } = seed();
  const docs = Object.fromEntries(Object.entries(raw).map(([k, v]) => [k, decode({ mapValue: v })]));
  addCanonicalSelfMember(docs, { uid: 'UID_NEW_MEMBER', personId: 'PES-000160', now });
  addCanonicalSelfMember(docs, { uid: 'UID_SUSPENDED', personId: 'PES-000161', now });
  docs['memberCurrentStates/PES-000161'] = { ...docs['memberCurrentStates/PES-000161'], state: 'SUSPENSO', blocked: true };
  const get = makeDocsReader(docs);

  const readerCfg = {
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: PROJECT,
    namespace: '',
    mode: 'DEV_READERS_OPERATIONAL',
    availabilityMode: 'PERMANENT',
    expiresAt: null,
    enabled: true,
    revision: 1,
    startsAt: now - 1000,
    readModelCommands: [],
    policyIds: ['P1'],
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    actorUids: ['ADMIN_1'],
    specializedReaders: { enabled: true, actorUids: ['ADMIN_1'], routes: ['/members/own', '/v2/minha-frequencia'] }
  };

  // Legacy mode without selfMembersEnabled rejects UID not in actorUids
  a.throws(() => readerControl(readerCfg, 'UID_NEW_MEMBER', '/members/own', false, true), /PILOT_DISABLED/);

  // Enabled selfMembersEnabled admits active SELF member even when absent from actorUids, rejects suspended
  const dynamicReaderCfg = { ...readerCfg, selfMembersEnabled: true };
  a.ok(readerControl(dynamicReaderCfg, 'UID_NEW_MEMBER', '/members/own', false, isActiveSelfMember(get, 'UID_NEW_MEMBER', now, { allowEgresso: true })));
  a.throws(() => readerControl(dynamicReaderCfg, 'UID_SUSPENDED', '/members/own', false, isActiveSelfMember(get, 'UID_SUSPENDED', now, { allowEgresso: true })), /PILOT_DISABLED/);

  const parent = { enabled: true, startsAt: now - 1000, expiresAt: now + 3600000 };
  const storageCfg = {
    projectId: PROJECT,
    enabled: true,
    syntheticOnly: !PRODUCTION,
    provider: 'GOOGLE_CLOUD_STORAGE',
    bucket: G.BUCKET,
    actorUids: ['ADMIN_1'],
    effectIds: [],
    scopeIds: ['SCOPE_1'],
    noticeUnitIds: [],
    startsAt: now - 1000,
    expiresAt: now + 3600000
  };
  docs['actStorageControl/current'] = storageCfg;
  a.throws(() => storageCheck(get, 'UID_NEW_MEMBER', parent), /PILOT_DISABLED/);

  docs['actStorageControl/current'] = { ...storageCfg, selfMembersEnabled: true };
  a.equal(storageCheck(get, 'UID_NEW_MEMBER', parent).selfMembersEnabled, true);
  a.throws(() => storageCheck(get, 'UID_SUSPENDED', parent), /PILOT_DISABLED/);

  const opId = 'a'.repeat(32);
  const effId = 'b'.repeat(32);
  docs['jobOutbox/' + effId] = {
    effectKind: 'FILE_CREATE',
    actor: { uid: 'UID_NEW_MEMBER' },
    createdByOperation: opId,
    createdAt: Timestamp.fromMillis(now + 100)
  };
  docs['commandExecutorOwners/' + opId] = { ownerUid: 'UID_NEW_MEMBER', executor: EXECUTOR, routeId: 'ACT_FLOW_ARTIFACT_UPLOAD_REQUEST' };
  docs['commandReceipts/' + opId] = { state: 'COMPLETED' };
  docs['commandExecutorRoutes/ACT_FLOW_ARTIFACT_UPLOAD_REQUEST'] = { scopeId: 'SCOPE_1', state: 'ACTIVE', actorUids: ['ADMIN_1'] };
  docs['actFlowExecutorScopes/SCOPE_1'] = { synthetic: !PRODUCTION, projectId: PROJECT, resourcePaths: ['jobOutbox/' + effId] };
  const checked = storageCheck(get, 'UID_NEW_MEMBER', parent);
  const selectedEffect = storageEffect(get, checked, effId, 'UID_NEW_MEMBER', true, () => true);
  a.equal(selectedEffect.scopePath, 'actFlowExecutorScopes/SCOPE_1');
});

test('Domain executor route validator blocks selfMembersEnabled on administrative routes and ROLE authorizations', () => {
  const h = setup('DIRETOR_ADMINISTRATIVO', 5);
  const now = h.now;
  // Seed canonical member (PERSON_000 already created by setup) with active binding/subject
  h.docs['memberAuthBindings/UID_SELF_ONLY'] = {
    schemaVersion: 'binding-v1', id: 'UID_SELF_ONLY', uid: 'UID_SELF_ONLY', idPessoa: 'PERSON_000',
    revision: 1, sourceRevision: 1, bindingVersion: 1, policyVersion: 1, active: true, origin: 'SYN_TEST',
    createdAt: now - 1000, updatedAt: now - 1000, domainVersion: 'm11'
  };
  h.docs['memberAuthzSubjects/PERSON_000'] = {
    schemaVersion: 'member-authz-subject-v13', idPessoa: 'PERSON_000', revision: 1, authzEpoch: 1,
    active: true, approvalRef: 'SYN_SUBJ', updatedAt: Timestamp.fromMillis(now - 1000)
  };
  h.docs['memberExecutorScopes/SYN_SCOPE'] = {
    schemaVersion: 'member-executor-scope-v1',
    id: 'SYN_SCOPE',
    projectId: PROJECT,
    synthetic: !PRODUCTION,
    revision: 1,
    personIds: [],
    approvalRefs: [],
    selfCurrentMembers: true
  };
  const baseRoute = {
    schemaVersion: 'member-executor-route-v1',
    projectId: PROJECT,
    scopeId: 'SYN_SCOPE',
    syntheticOnly: !PRODUCTION,
    executor: EXECUTOR,
    state: 'ACTIVE',
    epoch: 1,
    revision: 1,
    actorUids: ['CF_ADMIN'],
    operationIds: [],
    maxOperations: 20,
    startsAt: now - 1000,
    expiresAt: now + 3600000
  };
  h.docs['commandExecutorRoutes/MEMBERS_SELF_UPDATE'] = { ...baseRoute, routeId: 'MEMBERS_SELF_UPDATE', commandType: 'members.self.update', selfMembersEnabled: true };
  h.docs['commandExecutorRoutes/MEMBERS_PROFILE_CORRECT'] = { ...baseRoute, routeId: 'MEMBERS_PROFILE_CORRECT', commandType: 'members.profile.correct', selfMembersEnabled: true };

  const run = (code, extra = {}) => JSON.parse(h.domain.run('(x)=>{const get=p=>f4Firestore_().connect(nodeConfig).get(p);' + code + '}', { now, ...extra }));
  a.equal(run('const r={commandType:"members.self.update",target:{personId:"PERSON_000"},payload:{}};const v=f4MemberExecutor_().route(get,nodeConfig,"MEMBERS_SELF_UPDATE");return f4MemberExecutor_().selfActor(get,r,"UID_SELF_ONLY",v);'), true);
  a.equal(run('const r={commandType:"members.self.update",target:{personId:"PERSON_004"},payload:{}};const v=f4MemberExecutor_().route(get,nodeConfig,"MEMBERS_SELF_UPDATE");return f4MemberExecutor_().selfActor(get,r,"UID_SELF_ONLY",v);'), false);
  a.throws(() => run('return f4MemberExecutor_().route(get,nodeConfig,"MEMBERS_PROFILE_CORRECT");'), /ACCESS_REVOKED/);

  h.docs['actFlowExecutorScopes/ACT_SCOPE'] = { id: 'ACT_SCOPE', projectId: PROJECT, synthetic: !PRODUCTION, revision: 1, resourcePaths: ['presentationCycles/C1'] };
  const baseActRoute = {
    schemaVersion: 'geapa-act-flow-route-v1',
    projectId: PROJECT,
    scopeId: 'ACT_SCOPE',
    syntheticOnly: !PRODUCTION,
    executor: EXECUTOR,
    state: 'ACTIVE',
    epoch: 1,
    revision: 1,
    actorUids: ['CF_ADMIN'],
    operationIds: [],
    maxOperations: 20,
    startsAt: now - 1000,
    expiresAt: now + 3600000
  };
  h.docs['commandExecutorRoutes/ACT_FLOW_ACTIVITY_SAVE'] = { ...baseActRoute, routeId: 'ACT_FLOW_ACTIVITY_SAVE', commandType: 'ACT.ACTIVITY_SAVE', selfMembersEnabled: true };
  h.docs['commandExecutorRoutes/ACT_FLOW_CALENDAR_RESERVE'] = { ...baseActRoute, routeId: 'ACT_FLOW_CALENDAR_RESERVE', commandType: 'ACT.CALENDAR_RESERVE', selfMembersEnabled: true };

  a.throws(() => run('return f4ActFlowExecutor_().route(get,nodeConfig,"ACT_FLOW_ACTIVITY_SAVE");'), /ACCESS_REVOKED/);
  a.equal(run('const v=f4ActFlowExecutor_().route(get,nodeConfig,"ACT_FLOW_CALENDAR_RESERVE");return f4ActFlowExecutor_().actorAllowed(get,v,"UID_SELF_ONLY",x.now,{target:{authorization:{kind:"SELF"}}});'), true);
  a.equal(run('const v=f4ActFlowExecutor_().route(get,nodeConfig,"ACT_FLOW_CALENDAR_RESERVE");return f4ActFlowExecutor_().actorAllowed(get,v,"UID_SELF_ONLY",x.now,{target:{authorization:{kind:"ROLE"}}});'), false);
});

test('End-to-end member lifecycle: newly bound member executes SELF commands/reads and ACT flowRoute without list edits and loses access on suspension/dismissal/revocation', async () => {
  const { docs: raw, now } = seed();
  const docs = Object.fromEntries(Object.entries(raw).map(([key, v]) => [key, decode({ mapValue: v })]));
  const own = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  own.eligibleStates = ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'];
  docs['memberAuthzPolicies/' + own.policyId] = {
    schemaVersion: 'member-authz-policy-v13',
    id: own.policyId,
    revision: own.policyRevision,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_SELF',
    issuedAt: own.issuedAt,
    expiresAt: own.expiresAt,
    proofKind: 'SELF',
    capabilities: ['MEMBERS_SELF_READ'],
    actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: own.fieldMasks
  };
  docs['memberAuthzPolicies/SELF_WRITE_POLICY'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'SELF_WRITE_POLICY',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_SELF_WRITE',
    issuedAt: own.issuedAt,
    expiresAt: own.expiresAt,
    proofKind: 'SELF',
    capabilities: ['MEMBERS_SELF_UPDATE'],
    actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: { MEMBERS_SELF_UPDATE: ['contactEmail'] }
  };
  docs['memberOperationalConfig/portal'] = {
    ...docs['memberOperationalConfig/portal'],
    commands: [...new Set([...(docs['memberOperationalConfig/portal'].commands || []), 'members.self.update', 'members.voluntary.submit'])],
    policyIds: ['FAST_MEMBER_ROLE', 'SELF_WRITE_POLICY']
  };

  // Use a separate active regular member UID absent from all static actorUids / personIds
  addCanonicalSelfMember(docs, { uid: 'UID_REGULAR_MEMBER', personId: 'PES-000200', now, email: 'novo.membro@example.invalid' });

  docs['memberExecutorControl/current'] = {
    schemaVersion: 'member-executor-control-v1',
    projectId: PROJECT,
    revision: 1,
    enabled: true,
    actorUids: ['CF_ADMIN'],
    selfMembersEnabled: true,
    scopeIds: ['SYN_SELF_SCOPE'],
    startsAt: now - 1000,
    expiresAt: now + 3600000,
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  docs['memberExecutorScopes/SYN_SELF_SCOPE'] = {
    schemaVersion: 'member-executor-scope-v1',
    id: 'SYN_SELF_SCOPE',
    projectId: PROJECT,
    synthetic: !PRODUCTION,
    revision: 1,
    personIds: [],
    approvalRefs: [],
    selfCurrentMembers: true
  };
  docs['commandExecutorRoutes/MEMBERS_SELF_UPDATE'] = {
    schemaVersion: 'member-executor-route-v1',
    projectId: PROJECT,
    routeId: 'MEMBERS_SELF_UPDATE',
    commandType: 'members.self.update',
    scopeId: 'SYN_SELF_SCOPE',
    syntheticOnly: !PRODUCTION,
    executor: EXECUTOR,
    state: 'ACTIVE',
    epoch: 1,
    revision: 1,
    actorUids: ['CF_ADMIN'],
    selfMembersEnabled: true,
    operationIds: [],
    maxOperations: 50,
    startsAt: now - 1000,
    expiresAt: now + 3600000
  };
  docs['commandExecutorRoutes/MEMBERS_PROFILE_CORRECT'] = {
    schemaVersion: 'member-executor-route-v1',
    projectId: PROJECT,
    routeId: 'MEMBERS_PROFILE_CORRECT',
    commandType: 'members.profile.correct',
    scopeId: 'SYN_SELF_SCOPE',
    syntheticOnly: !PRODUCTION,
    executor: EXECUTOR,
    state: 'ACTIVE',
    epoch: 1,
    revision: 1,
    actorUids: ['CF_ADMIN'],
    operationIds: [],
    maxOperations: 50,
    startsAt: now - 1000,
    expiresAt: now + 3600000
  };
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: PROJECT,
    namespace: '',
    mode: 'DEV_READERS_OPERATIONAL',
    availabilityMode: 'PERMANENT',
    expiresAt: null,
    enabled: true,
    revision: 1,
    startsAt: now - 1000,
    readModelCommands: [],
    policyIds: ['SELF_WRITE_POLICY'],
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    actorUids: ['CF_ADMIN'],
    selfMembersEnabled: true,
    specializedReaders: { enabled: true, actorUids: ['CF_ADMIN'], routes: ['/members/own', '/admin/membros'] }
  };
  docs['activityExecutorControl/current'] = {
    schemaVersion: 'activity-executor-control-v1',
    projectId: PROJECT,
    enabled: true,
    revision: 1,
    actorUids: ['CF_ADMIN'],
    selfMembersEnabled: true,
    policyIds: ['SELF_WRITE_POLICY'],
    startsAt: now - 1000,
    expiresAt: now + 3600000,
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  docs['actFlowExecutorScopes/SYN_ACT_ADMIN'] = {
    id: 'SYN_ACT_ADMIN',
    projectId: PROJECT,
    synthetic: !PRODUCTION,
    revision: 1,
    resourcePaths: ['canonicalActivities/ACT_1']
  };
  docs['canonicalActivities/ACT_1'] = { id: 'ACT_1', presentationSessionRef: { kind: 'session', id: 'S1' } };
  docs['commandExecutorRoutes/ACT_FLOW_ATTENDANCE_RECORD'] = {
    schemaVersion: 'geapa-act-flow-route-v1',
    projectId: PROJECT,
    routeId: 'ACT_FLOW_ATTENDANCE_RECORD',
    commandType: 'ACT.ATTENDANCE_RECORD',
    scopeId: 'SYN_ACT_ADMIN',
    syntheticOnly: !PRODUCTION,
    executor: EXECUTOR,
    state: 'ACTIVE',
    epoch: 1,
    revision: 1,
    actorUids: ['CF_ADMIN'],
    operationIds: [],
    maxOperations: 20,
    startsAt: now - 1000,
    expiresAt: now + 3600000
  };
  docs['commandExecutorRoutes/ACT_FLOW_ACTIVITY_SAVE'] = {
    schemaVersion: 'geapa-act-flow-route-v1',
    projectId: PROJECT,
    routeId: 'ACT_FLOW_ACTIVITY_SAVE',
    commandType: 'ACT.ACTIVITY_SAVE',
    scopeId: 'SYN_ACT_ADMIN',
    syntheticOnly: !PRODUCTION,
    executor: EXECUTOR,
    state: 'ACTIVE',
    epoch: 1,
    revision: 1,
    actorUids: ['CF_ADMIN'],
    operationIds: [],
    maxOperations: 20,
    startsAt: now - 1000,
    expiresAt: now + 3600000
  };
  docs['commandExecutorRoutes/ACT_FLOW_ATTENDANCE_JUSTIFICATION_REQUEST'] = {
    schemaVersion: 'geapa-act-flow-route-v1',
    projectId: PROJECT,
    routeId: 'ACT_FLOW_ATTENDANCE_JUSTIFICATION_REQUEST',
    commandType: 'ACT.ATTENDANCE_JUSTIFICATION_REQUEST',
    scopeId: 'SYN_ACT_ADMIN',
    syntheticOnly: !PRODUCTION,
    executor: EXECUTOR,
    state: 'ACTIVE',
    epoch: 1,
    revision: 1,
    actorUids: ['CF_ADMIN'],
    selfMembersEnabled: true,
    operationIds: [],
    maxOperations: 20,
    startsAt: now - 1000,
    expiresAt: now + 3600000
  };

  const db = database(docs);
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const makeAuth = (uid) => ({
    verifyIdToken: async () => ({
      uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO,
      exp: Math.floor(now / 1000) + 3600, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000),
      email: 'novo.membro@example.invalid', email_verified: true
    })
  });
  const callMember = (uid, action, request) => executeMember({
    db, auth: makeAuth(uid), appCheck, token: 'tok', appCheckToken: 'app', origin: profile.origin, body: { action, request }
  });
  const callRead = (uid, route, params = {}) => readAct({
    db, auth: makeAuth(uid), appCheck, token: 'tok', appCheckToken: 'app', origin: profile.origin, body: { action: 'actRead', request: { route, params } }
  });

  // 1. Newly bound member NOT in actorUids can read /members/own immediately
  const ownRead = await callRead('UID_REGULAR_MEMBER', '/members/own', { view: 'profile' });
  a.equal(ownRead.route, '/members/own');
  a.equal(ownRead.result.data.idPessoa, 'PES-000200');

  // 2. Newly bound member NOT in actorUids can route SELF flow command, still blocked on admin ACT route
  const flowRouted = await executeActivity({
    db, auth: makeAuth('UID_REGULAR_MEMBER'), appCheck, token: 'tok', appCheckToken: 'app', origin: profile.origin,
    body: { action: 'flowRoute', request: { route: '/v2/justificativas/enviar', payload: {} } }
  });
  a.equal(flowRouted.routeId, 'ACT_FLOW_ATTENDANCE_JUSTIFICATION_REQUEST');
  await a.rejects(executeActivity({
    db, auth: makeAuth('UID_REGULAR_MEMBER'), appCheck, token: 'tok', appCheckToken: 'app', origin: profile.origin,
    body: { action: 'flowRoute', request: { route: '/admin/atividades/salvar', payload: { idAtividade: 'ACT_1' } } }
  }), /ACCESS_REVOKED|PILOT_DISABLED/);
  await a.rejects(executeActivity({
    db, auth: makeAuth('UID_REGULAR_MEMBER'), appCheck, token: 'tok', appCheckToken: 'app', origin: profile.origin,
    body: { action: 'flowRoute', request: { route: '/atividades/chamada/salvar', payload: { operacao: 'REGISTRAR' } } }
  }), /ACCESS_REVOKED|PILOT_DISABLED/);

  // 3. Newly bound member NOT in actorUids cannot read /admin/membros (zero privilege escalation!)
  await a.rejects(callRead('UID_REGULAR_MEMBER', '/admin/membros', { filtros: JSON.stringify({ pagina: 1, pageSize: 25 }) }), /AUTHORIZATION_DENIED|ACCESS_REVOKED|M13_AUTHZ_DENIED/);

  // 4. Newly bound member NOT in actorUids can prepare and execute members.self.update and recover idempotently
  const op1 = '1'.repeat(32);
  const preparedSelf = await callMember('UID_REGULAR_MEMBER', 'memberPrepare', {
    operationId: op1,
    route: '/meu-perfil/salvar',
    payload: { patch: { contactEmail: 'atualizado@example.invalid' }, profileRevision: 1, personRevision: 1 }
  });
  const executedSelf = await callMember('UID_REGULAR_MEMBER', 'memberExecute', preparedSelf.request);
  a.equal(executedSelf.dto.receipt.state, 'COMPLETED');
  a.equal(docs['memberPrivateProfiles/PES-000200'].contactEmail, 'atualizado@example.invalid');

  const revAfterCommit = docs['memberPrivateProfiles/PES-000200'].revision;
  const recoveredSelf = await callMember('UID_REGULAR_MEMBER', 'memberRecover', preparedSelf.key);
  a.equal(recoveredSelf.dto.receipt.state, 'COMPLETED');
  a.equal(docs['memberPrivateProfiles/PES-000200'].revision, revAfterCommit);

  // 5. Ordinary member CANNOT execute admin member commands even when selfMembersEnabled: true
  await a.rejects(callMember('UID_REGULAR_MEMBER', 'memberRegistrationApproval', { email: 'a@example.invalid', rga: '123456' }), /PILOT_RESOURCE_DENIED|ACCESS_REVOKED/);
  await a.rejects(callMember('UID_REGULAR_MEMBER', 'memberPrepare', {
    operationId: '2'.repeat(32),
    route: '/admin/membros/corrigir-perfil',
    payload: { personId: 'PES-000001', patch: { displayName: 'Alterado' }, profileRevision: 1, personRevision: 1, justification: 'Teste', documentReference: 'DOC1' }
  }), /ACCESS_REVOKED|PILOT_RESOURCE_DENIED/);

  // 6. Category transition MEMBRO_INGRESSANTE -> MEMBRO_EFETIVO preserves dynamic access
  docs['memberLinks/VINC_PES-000200'].type = 'MEMBRO_INGRESSANTE';
  docs['memberCurrentStates/PES-000200'].state = 'MEMBRO_INGRESSANTE';
  a.equal((await callRead('UID_REGULAR_MEMBER', '/members/own', { view: 'status' })).result.data.state, 'MEMBRO_INGRESSANTE');
  docs['memberLinks/VINC_PES-000200'].type = 'MEMBRO_EFETIVO';
  docs['memberCurrentStates/PES-000200'].state = 'MEMBRO_EFETIVO';
  a.equal((await callRead('UID_REGULAR_MEMBER', '/members/own', { view: 'status' })).result.data.state, 'MEMBRO_EFETIVO');

  // 7. Suspension and dismissal deny dynamic SELF member immediately
  docs['memberCurrentStates/PES-000200'] = { ...docs['memberCurrentStates/PES-000200'], state: 'SUSPENSO', blocked: true };
  await a.rejects(callRead('UID_REGULAR_MEMBER', '/members/own', { view: 'profile' }), /PILOT_DISABLED|ACCESS_REVOKED/);
  await a.rejects(callMember('UID_REGULAR_MEMBER', 'memberPrepare', {
    operationId: '3'.repeat(32),
    route: '/meu-perfil/salvar',
    payload: { patch: { contactEmail: 'bloqueado@example.invalid' }, profileRevision: revAfterCommit, personRevision: 2 }
  }), /PILOT_DISABLED|ACCESS_REVOKED/);

  docs['memberCurrentStates/PES-000200'] = { ...docs['memberCurrentStates/PES-000200'], state: 'DESLIGADO', blocked: true };
  await a.rejects(callRead('UID_REGULAR_MEMBER', '/members/own', { view: 'profile' }), /PILOT_DISABLED|ACCESS_REVOKED/);

  // 8. Revocation of binding or subject denies immediately even when state was active
  docs['memberCurrentStates/PES-000200'] = { ...docs['memberCurrentStates/PES-000200'], state: 'MEMBRO_EFETIVO', blocked: false };
  docs['memberAuthBindings/UID_REGULAR_MEMBER'].active = false;
  await a.rejects(callRead('UID_REGULAR_MEMBER', '/members/own', { view: 'profile' }), /PILOT_DISABLED|ACCESS_REVOKED/);
  docs['memberAuthBindings/UID_REGULAR_MEMBER'].active = true;
  docs['memberAuthzSubjects/PES-000200'].active = false;
  await a.rejects(callRead('UID_REGULAR_MEMBER', '/members/own', { view: 'profile' }), /PILOT_DISABLED|ACCESS_REVOKED/);
});

test('accessBootstrap reactivates existing binding and respects max actorUids ceiling when selfMembersEnabled is true', async () => {
  const base = setup('DIRETOR_ADMINISTRATIVO', 5);
  const docs = base.docs;
  const now = base.now;
  const uid = 'UID_REACTIVATED';
  const personId = 'PERSON_000';
  const admin = docs['memberAuthBindings/CF_ADMIN'];
  const subject = docs['memberAuthzSubjects/' + admin.idPessoa];
  const sp = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  docs['memberAuthzPolicies/' + sp.policyId] = {
    schemaVersion: 'member-authz-policy-v13',
    id: sp.policyId,
    revision: sp.policyRevision,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_APPROVAL',
    issuedAt: sp.issuedAt,
    expiresAt: sp.expiresAt,
    proofKind: 'SELF',
    capabilities: ['MEMBERS_SELF_READ'],
    actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: ['memberCurrentStates/' + admin.idPessoa] },
    fieldMasks: sp.fieldMasks
  };
  const fullActors = Array.from({ length: 16 }, (_, i) => (i === 0 ? 'CF_ADMIN' : 'UID_CAP_' + i));

  docs['memberIdentifiers/SYN_RGA'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'SYN_RGA',
    idPessoa: personId,
    revision: 1,
    origin: 'SYN_TEST',
    kind: 'RGA',
    value: '20260001',
    active: true
  };
  docs['memberAggregateHeads/' + personId].paths.push('memberIdentifiers/SYN_RGA');
  docs['memberExplicitGrants/SYN_BINDING'] = {
    schemaVersion: 'member-explicit-grant-v13',
    id: 'SYN_BINDING',
    revision: 1,
    active: true,
    origin: 'SYN_TEST',
    approvalRef: 'SYN_APPROVAL',
    issuerRef: 'SYN_AUTHORITY',
    uid: 'CF_ADMIN',
    idPessoa: admin.idPessoa,
    bindingVersion: admin.bindingVersion,
    subjectEpoch: subject.authzEpoch,
    issuedAt: Timestamp.fromMillis(now - 1000),
    expiresAt: Timestamp.fromMillis(now + 3600000),
    capabilities: ['MEMBERS_BINDING_MANAGE'],
    actorScopes: ['ADMINISTRACAO'],
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['ADMINISTRACAO'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [personId],
      allowedResources: [],
      commandScopes: ['ACCOUNT_BINDING']
    },
    fieldMasks: { MEMBERS_BINDING_MANAGE: [] },
    environment: 'DEV',
    runId: null
  };
  docs['memberBindingAdminControl/current'] = {
    schemaVersion: 'member-binding-admin-control-v1',
    projectId: PROJECT,
    revision: 1,
    enabled: true,
    grantIds: ['SYN_BINDING']
  };
  docs['memberExecutorControl/current'] = {
    schemaVersion: 'member-executor-control-v1',
    projectId: PROJECT,
    enabled: true,
    revision: 1,
    actorUids: ['CF_ADMIN'],
    scopeIds: ['SYN_BINDING_SCOPE'],
    startsAt: now - 1000,
    expiresAt: now + 3600000,
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  docs['memberExecutorScopes/SYN_BINDING_SCOPE'] = {
    schemaVersion: 'member-executor-scope-v1',
    id: 'SYN_BINDING_SCOPE',
    projectId: PROJECT,
    synthetic: true,
    revision: 1,
    personIds: [personId],
    approvalRefs: []
  };
  docs['commandExecutorRoutes/MEMBERS_BINDING_ASSOCIATE'] = {
    schemaVersion: 'member-executor-route-v1',
    projectId: PROJECT,
    routeId: 'MEMBERS_BINDING_ASSOCIATE',
    commandType: 'members.binding.associate',
    scopeId: 'SYN_BINDING_SCOPE',
    syntheticOnly: true,
    executor: EXECUTOR,
    state: 'ACTIVE',
    epoch: 1,
    revision: 1,
    actorUids: ['CF_ADMIN'],
    operationIds: [],
    maxOperations: 20,
    startsAt: now - 1000,
    expiresAt: now + 3600000
  };
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: PROJECT,
    namespace: '',
    mode: 'DEV_READERS_OPERATIONAL',
    availabilityMode: 'PERMANENT',
    expiresAt: null,
    enabled: true,
    revision: 1,
    startsAt: now - 1000,
    readModelCommands: [],
    policyIds: ['P1'],
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    actorUids: fullActors,
    selfMembersEnabled: true,
    specializedReaders: { enabled: true, actorUids: fullActors, routes: ['/members/own'] }
  };

  // Verify DEV_TECHNICAL precedence remains fail-closed in production (Frente C3 defense-in-depth audit)
  const domain = createDomain((rawIo) => {
    const x = JSON.parse(rawIo);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? require('../src/firestore.cjs').encode(docs[x.path]) : null);
    return JSON.stringify(null);
  });
  const devTechNull = JSON.parse(domain.run('(x)=>{const get=p=>null;return f4DevAdministrativeAccess_().source(get,{uid:"ANY",expiresAt:x.now+60000},x.now,"MEMBERS_INGRESS_EXECUTE");}', { now }));
  a.equal(devTechNull, null);

  // Associate PERSON_000 when projectionRecoveryControl is at 16-actor DEV cap + selfMembersEnabled: true -> succeeds without SCOPE_TOO_LARGE
  const db = database(docs);
  const account = { uid, email: docs['memberPrivateProfiles/' + personId].contactEmail, emailVerified: true, disabled: false, providerData: [{ providerId: 'google.com', email: docs['memberPrivateProfiles/' + personId].contactEmail }] };
  const auth = {
    getUserByEmail: async () => account,
    getUser: async (u) => { if (u !== uid) throw { code: 'auth/user-not-found' }; return account; },
    verifyIdToken: async () => ({ uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000), exp: Math.floor(now / 1000) + 3600 })
  };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const callBind = (action, request) => require('../src/member-binding-admin.cjs').bindingAdmin({
    db, auth, appCheck, token: 'tok', appCheckToken: 'app', origin: profile.origin, body: { action, request }
  });
  const op = 'e'.repeat(32);
  await callBind('memberBindingVerify', {
    operationId: op,
    personId,
    email: account.email,
    evidence: { kind: 'RGA', value: '20260001', reference: 'SYN_ASSOCIATE', identityConfirmed: true }
  });
  const out = await callBind('memberBindingConfirm', { operationId: op, personId, confirmed: true });
  a.equal(out.result.state, 'COMMIT_APPLIED');
  a.equal(docs['memberAuthBindings/' + uid].active, true);
  a.equal(docs['memberAuthBindings/' + uid].revision, 1);
  // Actor list stays bounded at 16 without exceeding ceiling because selfMembersEnabled is true
  a.equal(docs['projectionRecoveryControl/current'].actorUids.length, 16);

  // Verify f4MemberMutationPlan_().planMutation allows accessBootstrap reactivation (expectedRevision: 1) for EXPLICIT + MEMBERS_BINDING_MANAGE and rejects non-binding expectedRevision > 0
  const reactivateOp = 'f'.repeat(32);
  docs['memberBindingVerifications/' + reactivateOp] = {
    schemaVersion: 'member-binding-verification-v1',
    ownerUid: 'CF_ADMIN',
    personId,
    account: { uid }
  };
  const authzReq = {
    schemaVersion: 'member-authz-request-v13',
    uid: 'CF_ADMIN',
    kind: 'EXPLICIT',
    sourceId: 'SYN_BINDING',
    functionId: null,
    actorScope: 'ADMINISTRACAO',
    capability: 'MEMBERS_BINDING_MANAGE',
    expected: {
      authorityEpoch: docs['memberAuthorityControl/MEMBERS'].epoch,
      policyEpoch: docs['memberAuthorityControl/MEMBERS'].policyEpoch,
      readAuthzEpoch: docs['memberAuthorityControl/MEMBERS'].readAuthzEpoch,
      subjectEpoch: docs['memberAuthzSubjects/' + personId].authzEpoch,
      bindingVersion: admin.bindingVersion,
      personRevision: docs['memberAggregateHeads/' + admin.idPessoa].revision,
      authorizationRevision: 1
    },
    target: {
      personId,
      scopeKey: 'ADMINISTRACAO',
      boardId: null,
      roleKey: null,
      resources: ['memberAuthBindings/' + uid, 'portalUsers/' + uid, 'portalAccessStatus/' + uid],
      caseId: reactivateOp,
      purpose: 'ACCOUNT_BINDING',
      fieldMask: [],
      linkId: null,
      effect: null,
      effectiveDate: null
    },
    evidenceRefs: []
  };
  const reactivateNow = Math.max(now, docs['memberAuthBindings/' + uid].createdAt + 1, docs['memberAuthBindings/' + uid].updatedAt + 1);
  const reactivateData = { ...docs['memberAuthBindings/' + uid], revision: 2, sourceRevision: 2, bindingVersion: 2, active: true, updatedAt: reactivateNow };
  const reactivateInput = {
    id: personId,
    expected: docs['memberAggregateHeads/' + personId].revision,
    changes: [{ path: 'memberAuthBindings/' + uid, expectedRevision: 1, data: reactivateData }],
    now: reactivateNow,
    boardExpected: {},
    mode: 'M13',
    deadline: reactivateNow + 60000,
    accessBootstrap: true
  };
  const touched = new Set();
  const planDomain = createDomain((rawIo) => {
    const x = JSON.parse(rawIo);
    if (x.kind === 'get') {
      touched.add(x.path);
      return JSON.stringify(docs[x.path] ? require('../src/firestore.cjs').encode(docs[x.path]) : null);
    }
    if (x.kind === 'inspect') {
      return JSON.stringify({
        environment: 'SYNTHETIC_LOCAL',
        projectId: PROJECT,
        database: '(default)',
        readSet: [...touched].map((p) => ({
          path: p,
          exists: !!docs[p],
          updateTime: null,
          revision: docs[p]?.revision ?? docs[p]?.sourceRevision ?? null
        }))
      });
    }
    if (x.kind === 'preview') return JSON.stringify({ transaction: 'NODE_SDK', writes: [] });
    if (x.kind === 'guard') return JSON.stringify(null);
    return JSON.stringify(null);
  });
  const txPlan = JSON.parse(planDomain.run('(x)=>{const T=f4Firestore_().Timestamp,get=p=>f4Firestore_().connect(nodeConfig).get(p),db=f4Firestore_().connect(nodeConfig);const q={...x.q,tokenExpiresAt:T.fromMillis(x.expMs),admissionExpiresAt:T.fromMillis(x.expMs)};const proof=f4MemberAuthz_().authorize(get,q,x.input.now).proof;return db.transaction(tx=>f4MemberMutationPlan_().planMutation(tx,{...x.input,authorization:{request:q,proof}}));}', { input: reactivateInput, q: authzReq, expMs: now + 3600000 }));
  a.equal(txPlan.kind, 'TB');
  // Disallowed command / non-binding request cannot bootstrap on expectedRevision > 0
  a.throws(() => planDomain.run('(x)=>{const T=f4Firestore_().Timestamp,get=p=>f4Firestore_().connect(nodeConfig).get(p),db=f4Firestore_().connect(nodeConfig);const q={...x.q,tokenExpiresAt:T.fromMillis(x.expMs),admissionExpiresAt:T.fromMillis(x.expMs)};const proof=f4MemberAuthz_().authorize(get,q,x.input.now).proof;return db.transaction(tx=>f4MemberMutationPlan_().planMutation(tx,{...x.input,changes:[{...x.input.changes[0],data:{...x.input.changes[0].data,active:false}}],authorization:{request:q,proof}}));}', { input: reactivateInput, q: authzReq, expMs: now + 3600000 }), /M13_AUTHZ_DENIED|M1_REASSOCIATION_DENIED/);
});
