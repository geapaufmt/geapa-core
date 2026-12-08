'use strict';

Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197',
  GEAPA_ACTIVITY_COMMANDS_ENABLED: 'true',
  GEAPA_ACT_FLOWS_ENABLED: 'true',
  GEAPA_ACT_EXTENSIONS_ENABLED: 'true'
});

const { test } = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const { Firestore, Timestamp } = require('@google-cloud/firestore');

const { execute } = require('../src/executor.cjs');
const { createDomain } = require('../src/domain.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { PROJECT, DEMO, EXECUTOR } = require('../src/environment.cjs');

const clone = (v) => (v === undefined ? undefined : decode(encode(v)));
const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const opId = () => crypto.randomBytes(16).toString('hex');

const { execFileSync } = require('node:child_process');

function buildDenseInstitutionalFixture() {
  const harnessPath = path.join(__dirname, 'command-capacity-harness.cjs');
  const script = [
    'const fs = require("node:fs"), path = require("node:path");',
    `const dir = ${JSON.stringify(__dirname)};`,
    `const src = fs.readFileSync(${JSON.stringify(harnessPath)}, "utf8");`,
    'const mod = { exports: {} };',
    'const fn = new Function("require", "__dirname", "__filename", "module", "exports", src + "\\nreturn { buildDenseInstitutionalFixture };");',
    `const { buildDenseInstitutionalFixture: build } = fn((id) => require(id.startsWith(".") ? path.resolve(dir, id) : id), dir, ${JSON.stringify(harnessPath)}, mod, mod.exports);`,
    'const { encode } = require(path.join(dir, "..", "src", "firestore.cjs"));',
    'const fx = build();',
    'process.stdout.write(JSON.stringify({ ...fx, docs: Object.entries(fx.docs).map(([k, v]) => [k, encode(v)]) }));'
  ].join('\n');
  const raw = JSON.parse(execFileSync(process.execPath, ['-e', script], { maxBuffer: 64 * 1024 * 1024, encoding: 'utf8' }));
  return { ...raw, docs: Object.fromEntries(raw.docs.map(([k, v]) => [k, decode(v)])) };
}

let cachedDenseFixture = null;
function buildEmulatorDocs() {
  if (!cachedDenseFixture) cachedDenseFixture = buildDenseInstitutionalFixture();
  const fx = cachedDenseFixture;
  const docs = clone(fx.docs);
  const now = Date.now();
  const cycleId = fx.cycleId;
  const adminPid = docs['memberAuthBindings/CF_ADMIN'].idPessoa;
  const partnerPid = fx.memberIds[5];

  const dayStr = (offsetDays) =>
    new Intl.DateTimeFormat('en-CA', {
      timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit'
    }).format(new Date(now + offsetDays * 86400000));

  docs['presentationCycles/' + cycleId].civilStart = dayStr(-30);
  docs['presentationCycles/' + cycleId].civilEnd = dayStr(365);
  docs['presentationCycles/' + cycleId].scheduledConfigRef = ref('NONE', 'NONE');
  docs['presentationCapacityHeads/' + cycleId].synchronizedMembersEpoch = docs['presentationCapacityHeads/registry'].membersEpoch;
  docs['presentationCapacityHeads/' + cycleId].synchronizedCycleRegistryEpoch = docs['presentationCapacityHeads/registry'].cycleRegistryEpoch;
  docs['presentationCapacityHeads/' + cycleId].validUntil = Timestamp.fromMillis(now + 86400000);

  const cfgPath = `presentationCycles/${cycleId}/configRevisions/${fx.configId}`;
  docs[cfgPath].parameters.reorganizationWindow = {
    opensAt: now - 3600000,
    endsAtExclusive: now + 86400000 * 30
  };
  docs[cfgPath].parameters.compatibilityGuideRef = ref('policy', 'POL_COMPAT_GUIDE');
  docs[cfgPath].parameters.publicationPolicyRef = ref('policy', 'POL_PUB_DENSE');
  docs[cfgPath].parameters.ordinaryMaterialRequirementRef = ref('policy', 'POL_MAT_TPL_DENSE');

  docs['presentationPolicyReferences/POL_COMPAT_GUIDE'] = {
    id: 'POL_COMPAT_GUIDE', revision: 1, approved: true, active: true,
    usage: 'COMPATIBILITY_GUIDE', cycleRef: ref('cycle', cycleId),
    text: 'Criterios sinteticos de compatibilidade'
  };
  docs['presentationPolicyReferences/POL_PUB_DENSE'] = {
    id: 'POL_PUB_DENSE', revision: 1, approved: true, active: true,
    usage: 'PUBLICATION', cycleRef: ref('cycle', cycleId),
    publicScope: 'PUBLIC',
    publicFieldSelection: ['title', 'civilDate', 'approvedFormat', 'authorizedAxis', 'permittedDisplay'],
    permittedDisplay: 'Exibicao nominal autorizada'
  };
  docs['presentationPolicyReferences/POL_MAT_TPL_DENSE'] = {
    id: 'POL_MAT_TPL_DENSE', revision: 1, approved: true, active: true,
    state: 'SEALED', complete: true,
    items: [{ kind: 'SLIDES', required: true }],
    finalEndExclusive: Timestamp.fromMillis(now + 86400000 * 40),
    uploadPolicyRef: ref('policy', 'POL_UPLOAD_DENSE')
  };
  docs['presentationPolicyReferences/POL_MAT_TPL_DENSE'].digest = domainHash(docs['presentationPolicyReferences/POL_MAT_TPL_DENSE'].items);
  docs['presentationPolicyReferences/POL_UPLOAD_DENSE'] = {
    id: 'POL_UPLOAD_DENSE', revision: 1, approved: true, active: true,
    usage: 'UPLOAD_POLICY', mimeTypes: ['application/pdf'], maxBytes: 10485760
  };
  docs['presentationPolicyReferences/POL_JOINT_DEADLINE'] = {
    id: 'POL_JOINT_DEADLINE', revision: 1, recordMode: 'NEW_V2',
    dueAt: Timestamp.fromMillis(now + 86400000)
  };
  docs['presentationPolicyReferences/EIXO_DENSE'] = {
    id: 'EIXO_DENSE', revision: 1, active: true, approved: true,
    usage: 'THEMATIC_AXIS', label: 'Eixo Sintetico Emulador'
  };

  for (let i = 5; i < 16; i++) {
    const sessId = 'SESS_DENSE_' + i;
    const actId = 'ATV_PRES_DENSE_' + i;
    const presId = 'APR_DENSE_' + i;
    const dStr = dayStr(12 + (i - 5));
    docs['presentationSessions/' + sessId].civilDate = dStr;
    docs['presentationSessions/' + sessId].activityRef = ref('activity', actId);
    docs['presentationSessions/' + sessId].compositionRevision = 1;
    docs['presentationSessions/' + sessId].configRevision = 1;
    docs['canonicalActivities/' + actId].civilDate = dStr;
    docs['canonicalActivities/' + actId].status = 'SCHEDULED';
    docs['canonicalActivities/' + actId].startsAt = now + (12 + (i - 5)) * 86400000;
    docs['canonicalActivities/' + actId].endsAt = now + (12 + (i - 5)) * 86400000 + 3600000;
    delete docs['canonicalPresentations/' + presId].realizationRef;
    docs['presentationDynamicOccupancies/DYN_DENSE_' + i].state = 'RELEASED';
    if (docs['canonicalPresentations/' + presId].unitRef) {
      docs['canonicalPresentations/' + presId].assignmentRef = ref('assignment', 'ASG_DENSE_' + i);
      docs['canonicalPresentations/' + presId].sessionRef = ref('session', sessId);
    }
    docs['presentationThematicRequests/THM_DENSE_' + i].workflowState = 'APPROVED';
    docs['presentationThematicRequests/THM_DENSE_' + i].principalAxisRef = ref('policy', 'EIXO_DENSE');
    docs['presentationThematicRequests/THM_DENSE_' + i].submittedRevisionRef = { id: 'TR_DENSE_' + i, number: 1 };
    docs['presentationThematicRequests/THM_DENSE_' + i].acceptedRevisionRef = { id: 'TR_DENSE_' + i, number: 1 };
    docs['presentationThematicRequests/THM_DENSE_' + i].candidate = {
      titleOrObject: 'Apresentacao Emulador ' + i,
      summary: 'Resumo sintetico emulador ' + i,
      principalAxisRef: ref('policy', 'EIXO_DENSE'),
      materiality: 'SUBSTANTIAL'
    };
  }
  for (const i of [5, 6, 7, 8]) {
    delete docs['publicPresentations/APR_DENSE_' + i];
  }
  if (docs['activityAttendanceRegistry/current'] && !docs['activityAttendanceRegistry/current'].createdAt) {
    docs['activityAttendanceRegistry/current'].createdAt = Timestamp.fromMillis(now - 86400000);
  }

  for (let i = 16; i <= 19; i++) {
    const sessId = 'SESS_DENSE_' + i;
    const actId = 'ATV_PRES_DENSE_' + i;
    const dStr = dayStr(30 + i);
    docs['presentationSessions/' + sessId].civilDate = dStr;
    docs['presentationSessions/' + sessId].activityRef = ref('activity', actId);
    docs['presentationSessions/' + sessId].slots = [];
    docs['presentationSessions/' + sessId].compositionRevision = 1;
    docs['presentationSessions/' + sessId].configRevision = 1;
    docs['canonicalActivities/' + actId].civilDate = dStr;
    docs['canonicalActivities/' + actId].status = 'SCHEDULED';
    docs['canonicalActivities/' + actId].startsAt = now + (30 + i) * 86400000;
    docs['canonicalActivities/' + actId].endsAt = now + (30 + i) * 86400000 + 3600000;
  }

  // Pair 5 (admin) & 6 (partner) on SESS_DENSE_16 for JOINT/COMPOSITION/COMPATIBILITY/PUBLICATION
  for (const [i, pid] of [[5, adminPid], [6, partnerPid]]) {
    docs['presentationUnitHeads/UNIT_DENSE_' + i].personRef = ref('person', pid);
    docs['calendarAssignments/ASG_DENSE_' + i].personRef = ref('person', pid);
    docs['canonicalPresentations/APR_DENSE_' + i].personRef = ref('person', pid);
    docs['presentationThematicRequests/THM_DENSE_' + i].personRef = ref('person', pid);
    docs['presentationObligations/OBL_DENSE_' + i].personRef = ref('person', pid);
    docs['canonicalPresentations/APR_DENSE_' + i].title = 'Apresentacao Emulador ' + i;
    docs['canonicalPresentations/APR_DENSE_' + i].thematicRevisionRef = { id: 'TR_DENSE_' + i, number: 1 };
    docs['presentationFlowCases/FLW_FIN_' + i] = {
      id: 'FLW_FIN_' + i, kind: 'FINAL_CONFIRMATION', state: 'CONFIRMED', revision: 1,
      cycleRef: ref('cycle', cycleId), presentationRef: ref('presentation', 'APR_DENSE_' + i),
      thematicRevisionRef: { id: 'TR_DENSE_' + i, number: 1 }, title: 'Apresentacao Emulador ' + i
    };
    docs['canonicalPresentations/APR_DENSE_' + i].finalConfirmationRef = ref('flow', 'FLW_FIN_' + i);
  }

  // Authz & identities for UID_PARTNER (preserve canonical M1 identity/head/subject schemas)
  const startMs = now - 86400000 * 30;
  const endMs = now + 86400000 * 180;
  for (const pid of [adminPid, partnerPid]) {
    docs['memberCurrentStates/' + pid].startsAt = Timestamp.fromMillis(startMs);
    docs['memberCurrentStates/' + pid].validUntil = Timestamp.fromMillis(endMs);
    docs['memberCurrentStates/' + pid].asOf = Timestamp.fromMillis(now - 1000);
  }
  docs['memberAuthBindings/UID_PARTNER'] = {
    ...clone(docs['memberAuthBindings/CF_ADMIN']),
    id: 'UID_PARTNER', uid: 'UID_PARTNER', idPessoa: partnerPid, revision: 1, bindingVersion: 1, sourceRevision: 1
  };
  docs['portalUsers/UID_PARTNER'] = decode(JSON.parse(helperDomain.run((arg) => {
    const M = f4MemberRepository_();
    return codec.encode(M.bindingView(codec.decode(arg.b), codec.decode(arg.p)));
  }, { b: encode(docs['memberAuthBindings/UID_PARTNER']), p: encode(docs['memberIdentities/' + partnerPid]) })));
  docs['presentationMemberViews/' + partnerPid] = {
    id: partnerPid, personRef: ref('person', partnerPid), cycleRef: ref('cycle', cycleId),
    state: 'READY', viewEpoch: 1, sourceMemberRevision: 1, revision: 1
  };
  docs['presentationMemberViews/' + adminPid] = {
    id: adminPid, personRef: ref('person', adminPid), cycleRef: ref('cycle', cycleId),
    state: 'READY', viewEpoch: 1, sourceMemberRevision: 1, revision: 1
  };

  docs['memberFunctions/VIG-001'].startDate = dayStr(-30);
  docs['memberFunctions/VIG-001'].endDatePlanned = dayStr(365);
  docs['memberFunctions/VIG-PRES'].startDate = dayStr(-30);
  docs['memberFunctions/VIG-PRES'].endDatePlanned = dayStr(365);
  for (const key of ['POL_ACT_ADMIN_PRES', 'POL_ACT_PRES_PRES', 'POL_ACT_SELF_PRES']) {
    docs['memberAuthzPolicies/' + key].issuedAt = Timestamp.fromMillis(startMs);
    docs['memberAuthzPolicies/' + key].expiresAt = Timestamp.fromMillis(endMs);
  }
  docs['memberAuthzPolicies/POL_ACT_ADMIN_PRES'].targets.allowedPersons = Array.from(
    new Set([...(docs['memberAuthzPolicies/POL_ACT_ADMIN_PRES'].targets.allowedPersons || []), adminPid, partnerPid])
  );
  docs['memberAuthzPolicies/POL_ACT_PRES_PRES'].targets.allowedPersons = Array.from(
    new Set([...(docs['memberAuthzPolicies/POL_ACT_PRES_PRES'].targets.allowedPersons || []), adminPid, partnerPid])
  );

  const flowCommands = [
    'CALENDAR_CHANGE_PROPOSE',
    'CALENDAR_CHANGE_CONFIRM',
    'COMPATIBILITY_DECIDE',
    'JOINT_PROPOSE',
    'COMPOSITION_CONFIRM',
    'JOINT_CONSENT',
    'PUBLICATION_APPROVE'
  ];

  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-config-v1',
    id: 'portal',
    policyIds: fx.actPolicyIds,
    commands: ['ACTIVITY_SAVE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE', ...flowCommands],
    admissionsPerHour: 40,
    revision: 1
  };
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: PROJECT,
    namespace: '',
    enabled: true,
    revision: 1,
    startsAt: now - 1000,
    expiresAt: now + 3600000,
    readModelCommands: [],
    policyIds: fx.actPolicyIds,
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    specializedReaders: { enabled: false, actorUids: [], routes: [] }
  };
  docs['activityExecutorControl/current'] = {
    schemaVersion: 'activity-executor-control-v1',
    projectId: PROJECT,
    enabled: true,
    revision: 1,
    actorUids: ['CF_ADMIN', 'UID_PARTNER'],
    policyIds: fx.actPolicyIds,
    startsAt: now - 1000,
    expiresAt: now + 3600000,
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  docs['memberExecutorControl/current'] = {
    schemaVersion: 'member-executor-control-v1',
    projectId: PROJECT,
    enabled: true,
    revision: 1,
    actorUids: ['CF_ADMIN', 'UID_PARTNER'],
    scopeIds: ['SYN_ONDA4A'],
    startsAt: now - 1000,
    expiresAt: now + 3600000,
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  for (const cmd of flowCommands) {
    const routeId = 'ACT_FLOW_' + cmd;
    docs['commandExecutorRoutes/' + routeId] = {
      schemaVersion: 'geapa-act-flow-route-v1',
      projectId: PROJECT,
      routeId,
      commandType: 'ACT.' + cmd,
      syntheticOnly: true,
      scopeId: 'SYN_ONDA4A',
      executor: EXECUTOR,
      state: 'ACTIVE',
      epoch: 1,
      revision: 1,
      actorUids: ['CF_ADMIN', 'UID_PARTNER'],
      operationIds: [],
      maxOperations: 80,
      startsAt: now - 1000,
      expiresAt: now + 3600000
    };
  }

  docs['actFlowExecutorScopes/SYN_ONDA4A'] = {
    schemaVersion: 'act-flow-executor-scope-v1',
    id: 'SYN_ONDA4A',
    projectId: PROJECT,
    synthetic: true,
    revision: 1,
    operational: {
      schemaVersion: 'act-cycle-boundary-v1',
      cycleIds: [cycleId],
      readOnlyPaths: [
        'presentationPolicyReferences/POL_COMPAT_GUIDE',
        'presentationPolicyReferences/POL_CYCLE_DENSE',
        'presentationPolicyReferences/POL_PUB_DENSE',
        'presentationPolicyReferences/POL_MAT_TPL_DENSE',
        'presentationPolicyReferences/POL_JOINT_DEADLINE',
        'presentationPolicyReferences/POL_UPLOAD_DENSE',
        'presentationPolicyReferences/EIXO_DENSE',
        'presentationCapacityHeads/registry',
        'activityAttendanceRegistry/current'
      ],
      commands: flowCommands.map((c) => 'ACT.' + c)
    },
    resourcePaths: [
      'presentationCycles/' + cycleId,
      'canonicalPresentations/APR_DENSE_5',
      'canonicalPresentations/APR_DENSE_6',
      'canonicalPresentations/APR_DENSE_7',
      'canonicalPresentations/APR_DENSE_8',
      'presentationUnitHeads/UNIT_DENSE_5',
      'presentationUnitHeads/UNIT_DENSE_6',
      'presentationUnitHeads/UNIT_DENSE_7',
      'presentationUnitHeads/UNIT_DENSE_8',
      'presentationMemberViews/' + adminPid,
      'presentationMemberViews/' + partnerPid
    ]
  };

  return { fx, docs, cycleId, now };
}

const helperDomain = createDomain(() => { throw Error('UNEXPECTED_IO'); });
function domainHash(value) {
  return JSON.parse(helperDomain.run((v) => f4ActivitiesModel_().hash(v), value));
}

async function sealMovesAssessment(db, cycleId, configRef, id, moves, now) {
  const sortedMoves = [...moves].sort((a, b) => a.unitRef.id.localeCompare(b.unitRef.id));
  const change = { moves: sortedMoves };
  const head = (await db.doc('presentationCapacityHeads/' + cycleId).get()).data();
  const reg = (await db.doc('presentationCapacityHeads/registry').get()).data();
  const items = [];
  await db.doc('presentationCapacityAssessments/' + id).set({
    id,
    revision: 1,
    recordMode: 'NEW_V2',
    schemaVersion: 'act-incidence-coverage-v1',
    state: 'SEALED',
    complete: true,
    approved: true,
    items,
    digest: domainHash(items),
    sourceCoverageComplete: true,
    preservesAcquiredRights: true,
    feasible: true,
    cycleRef: ref('cycle', cycleId),
    configRef,
    membersEpoch: reg.membersEpoch,
    cycleRegistryEpoch: reg.cycleRegistryEpoch,
    basisEpoch: head.capacityEpoch,
    proposedChange: change,
    proposedChangeDigest: domainHash(change),
    validUntil: now + 86400000
  });
  return ref('assessment', id);
}

test('Onda 4A Firestore Emulator: all 3 batches end-to-end, replay recovery, CAS conflict and revocation', {
  skip: process.env.GEAPA_ONDA4A_EMULATOR_TEST !== '1'
}, async (t) => {
  const db = new Firestore({ projectId: DEMO });
  let revokedUids = new Set();
  const makeAuth = (uid) => ({
    verifyIdToken: async () => {
      if (revokedUids.has(uid)) throw Error('revoked');
      const n = Math.floor(Date.now() / 1000);
      return {
        uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO,
        iat: n, auth_time: n, exp: n + 3600
      };
    }
  });
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };

  async function seed() {
    await fetch(`http://127.0.0.1:8187/emulator/v1/projects/${DEMO}/databases/(default)/documents`, { method: 'DELETE' });
    revokedUids = new Set();
    const { fx, docs, cycleId, now } = buildEmulatorDocs();
    const entries = Object.entries(docs);
    for (let i = 0; i < entries.length; i += 400) {
      const b = db.batch();
      for (const [p, v] of entries.slice(i, i + 400)) b.set(db.doc(p), v);
      await b.commit();
    }
    return { fx, cycleId, now };
  }

  async function runFlow(action, request, uid = 'CF_ADMIN', hooks = {}) {
    return execute({
      db,
      auth: makeAuth(uid),
      appCheck,
      token: 'synthetic-emulator-token',
      appCheckToken: 'synthetic-appcheck-token',
      origin: 'https://geapa-convergencia-dev.web.app',
      body: { action, request },
      hooks
    });
  }

  try {
    await t.test('All 3 batches complete atomically in Firestore Emulator with receipts and ledger', async () => {
      const { fx, cycleId, now } = await seed();
      const configRef = ref('config', fx.configId, cycleId);
      const moves = [
        { unitRef: ref('unit', 'UNIT_DENSE_7'), sessionRef: ref('session', 'SESS_DENSE_17') },
        { unitRef: ref('unit', 'UNIT_DENSE_8'), sessionRef: ref('session', 'SESS_DENSE_18') }
      ];

      // Lote 4A-1a: CALENDAR_CHANGE_PROPOSE -> CALENDAR_CHANGE_CONFIRM (2 dense moves)
      const propPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_CHANGE_PROPOSE',
        payload: {
          cycleRef: ref('cycle', cycleId),
          moves,
          mode: 'ADMINISTRATIVE',
          deadline: now + 86400000,
          reason: 'Reorganizacao emulador 2 moves'
        }
      });
      assert.ok(propPrep.request.target.expected.length <= 48);
      const propExec = await runFlow('execute', propPrep.request);
      assert.equal(propExec.result.state, 'COMPLETED', JSON.stringify(propExec.result));
      const flowCaseRef = propExec.result.domainResult.result.flowCaseRef;
      assert.equal((await db.doc('commandReceipts/' + propExec.key.operationId).get()).exists, true);
      assert.equal((await db.doc('commandLedger/' + propExec.key.operationId).get()).exists, true);

      const moveAssessRef = await sealMovesAssessment(db, cycleId, configRef, 'ASSESS_EMU_MOVES', moves, now);
      const confPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_CHANGE_CONFIRM',
        payload: {
          flowCaseRef,
          assessmentRef: moveAssessRef,
          reason: 'Confirmacao emulador'
        }
      });
      assert.ok(confPrep.request.target.expected.length <= 48);
      const confExec = await runFlow('execute', confPrep.request);
      assert.equal(confExec.result.state, 'COMPLETED', JSON.stringify(confExec.result));
      assert.equal((await db.doc('calendarAssignments/ASG_DENSE_7').get()).data().sessionRef.id, 'SESS_DENSE_17');
      assert.equal((await db.doc('calendarAssignments/ASG_DENSE_8').get()).data().sessionRef.id, 'SESS_DENSE_18');

      // Lote 4A-1b: JOINT_PROPOSE -> JOINT_CONSENT (CF_ADMIN & UID_PARTNER) -> COMPOSITION_CONFIRM -> COMPATIBILITY_DECIDE
      const jpPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.JOINT_PROPOSE',
        payload: {
          unitRefs: [ref('unit', 'UNIT_DENSE_5'), ref('unit', 'UNIT_DENSE_6')],
          sessionRef: ref('session', 'SESS_DENSE_16'),
          terms: 'Apresentacao conjunta emulador',
          deadlineRef: ref('policy', 'POL_JOINT_DEADLINE')
        }
      });
      const jpExec = await runFlow('execute', jpPrep.request);
      assert.equal(jpExec.result.state, 'COMPLETED', JSON.stringify(jpExec.result));
      const jointCaseRef = jpExec.result.domainResult.result.flowCaseRef;

      for (const uid of ['CF_ADMIN', 'UID_PARTNER']) {
        const cPrep = await runFlow('flowPrepare', {
          operationId: opId(),
          commandType: 'ACT.JOINT_CONSENT',
          payload: { flowCaseRef: jointCaseRef, proposalRevisionRef: { number: 1 }, choice: 'ACCEPT' }
        }, uid);
        const cExec = await runFlow('execute', cPrep.request, uid);
        assert.equal(cExec.result.state, 'COMPLETED', JSON.stringify(cExec.result));
      }

      const jointItems = [
        { unitRef: ref('unit', 'UNIT_DENSE_5'), destinationSessionRef: ref('session', 'SESS_DENSE_16') },
        { unitRef: ref('unit', 'UNIT_DENSE_6'), destinationSessionRef: ref('session', 'SESS_DENSE_16') }
      ];
      const fJointDoc = (await db.doc('presentationFlowCases/' + jointCaseRef.id).get()).data();
      const s16Before = (await db.doc('presentationSessions/SESS_DENSE_16').get()).data();
      const u5Before = (await db.doc('presentationUnitHeads/UNIT_DENSE_5').get()).data();
      const u6Before = (await db.doc('presentationUnitHeads/UNIT_DENSE_6').get()).data();
      await db.doc('presentationCapacityAssessments/MANIFEST_JOINT_EMU').set({
        id: 'MANIFEST_JOINT_EMU',
        revision: 1,
        recordMode: 'NEW_V2',
        kind: 'PORTAL_JOINT_MOVES',
        state: 'SEALED',
        complete: true,
        items: jointItems,
        digest: domainHash(jointItems),
        cycleRef: ref('cycle', cycleId),
        flowCaseRef: jointCaseRef,
        basisRevisionVector: [
          { ref: jointCaseRef, revision: fJointDoc.revision },
          { ref: ref('session', 'SESS_DENSE_16'), revision: s16Before.revision },
          { ref: ref('unit', 'UNIT_DENSE_5'), revision: u5Before.revision },
          { ref: ref('unit', 'UNIT_DENSE_6'), revision: u6Before.revision }
        ]
      });
      const jointAssessRef = await sealMovesAssessment(db, cycleId, configRef, 'ASSESS_JOINT_EMU', [
        { unitRef: ref('unit', 'UNIT_DENSE_5'), sessionRef: ref('session', 'SESS_DENSE_16') },
        { unitRef: ref('unit', 'UNIT_DENSE_6'), sessionRef: ref('session', 'SESS_DENSE_16') }
      ], now);
      const compPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.COMPOSITION_CONFIRM',
        payload: {
          flowCaseRef: jointCaseRef,
          sealedChangeManifestRef: ref('assessment', 'MANIFEST_JOINT_EMU'),
          assessmentRef: jointAssessRef
        }
      });
      const compExec = await runFlow('execute', compPrep.request);
      assert.equal(compExec.result.state, 'COMPLETED', JSON.stringify(compExec.result));

      const sess16 = (await db.doc('presentationSessions/SESS_DENSE_16').get()).data();
      const thm5 = (await db.doc('presentationThematicRequests/THM_DENSE_5').get()).data();
      const thm6 = (await db.doc('presentationThematicRequests/THM_DENSE_6').get()).data();
      const asg5 = (await db.doc('calendarAssignments/ASG_DENSE_5').get()).data();
      const asg6 = (await db.doc('calendarAssignments/ASG_DENSE_6').get()).data();
      const u5 = (await db.doc('presentationUnitHeads/UNIT_DENSE_5').get()).data();
      const u6 = (await db.doc('presentationUnitHeads/UNIT_DENSE_6').get()).data();
      const cycPre = (await db.doc('presentationCycles/' + cycleId).get()).data();
      const cfgPre = (await db.doc(`presentationCycles/${cycleId}/configRevisions/${fx.configId}`).get()).data();
      const guidePre = (await db.doc('presentationPolicyReferences/POL_COMPAT_GUIDE').get()).data();
      const basisDomain = createDomain(() => { throw Error('UNEXPECTED_IO'); });
      const digest = JSON.parse(basisDomain.run((arg) => {
        const docsMap = Object.fromEntries(arg.entries.map(([p, d]) => [p, codec.decode(d)]));
        const b = f4ActivitiesCompatibilityBasis_(docsMap['presentationSessions/SESS_DENSE_16'], (p) => docsMap[p]);
        return { digest: f4ActivitiesCompatibilityDigest_(b), units: b.units.map((u) => u.unitRef), revs: b.units.map((u) => u.thematicRevision) };
      }, {
        entries: [
          ['presentationSessions/SESS_DENSE_16', encode(sess16)],
          ['presentationUnitHeads/UNIT_DENSE_5', encode(u5)],
          ['presentationUnitHeads/UNIT_DENSE_6', encode(u6)],
          ['calendarAssignments/ASG_DENSE_5', encode(asg5)],
          ['calendarAssignments/ASG_DENSE_6', encode(asg6)],
          ['presentationThematicRequests/THM_DENSE_5', encode(thm5)],
          ['presentationThematicRequests/THM_DENSE_6', encode(thm6)],
          ['presentationCycles/' + cycleId, encode(cycPre)],
          [`presentationCycles/${cycleId}/configRevisions/${fx.configId}`, encode(cfgPre)],
          ['presentationPolicyReferences/POL_COMPAT_GUIDE', encode(guidePre)]
        ]
      }));

      const compatPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.COMPATIBILITY_DECIDE',
        payload: {
          sessionRef: ref('session', 'SESS_DENSE_16'),
          twoUnitRefs: digest.units,
          thematicRevisionRefs: digest.revs,
          outcome: 'COMPATIBLE',
          reason: 'Compativel no emulador',
          basisDigest: digest.digest
        }
      });
      const compatExec = await runFlow('execute', compatPrep.request);
      assert.equal(compatExec.result.state, 'COMPLETED', JSON.stringify(compatExec.result));
      const s16After = (await db.doc('presentationSessions/SESS_DENSE_16').get()).data();
      assert.ok(s16After.compatibilityRef?.id);
      assert.equal((await db.doc('presentationCompatibilityAssessments/' + s16After.compatibilityRef.id).get()).data().result, 'COMPATIBLE');
      const adminViewAfterCompat = (await db.doc('presentationMemberViews/' + fx.actorPersonId).get()).data();
      assert.equal(adminViewAfterCompat.state, 'INVALIDATED');
      assert.equal(adminViewAfterCompat.viewEpoch, 3);

      // Lote 4A-1c: PUBLICATION_APPROVE for APR_DENSE_5 & APR_DENSE_6
      const cycDoc = (await db.doc('presentationCycles/' + cycleId).get()).data();
      const cfgDoc = (await db.doc(`presentationCycles/${cycleId}/configRevisions/${fx.configId}`).get()).data();
      const pr5 = (await db.doc('canonicalPresentations/APR_DENSE_5').get()).data();
      const chkId = 'CHK_EMU_56';
      await db.doc('presentationFlowCases/' + chkId).set({
        id: chkId, kind: 'OPERATIONAL_CHECK', state: 'APPROVED', revision: 1,
        cycleRef: ref('cycle', cycleId), presentationRef: ref('presentation', 'APR_DENSE_5'),
        presentationRefs: [ref('presentation', 'APR_DENSE_5'), ref('presentation', 'APR_DENSE_6')],
        basisRevisionVector: [
          { ref: ref('presentation', 'APR_DENSE_5'), revision: pr5.revision },
          { ref: ref('session', 'SESS_DENSE_16'), revision: s16After.revision },
          { ref: ref('thematic', 'THM_DENSE_5'), revision: thm5.revision },
          { ref: ref('assignment', 'ASG_DENSE_5'), revision: asg5.revision },
          { ref: ref('cycle', cycleId), revision: cycDoc.revision },
          { ref: ref('config', fx.configId, cycleId), revision: cfgDoc.revision }
        ],
        checks: { all: true }
      });

      const pubPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.PUBLICATION_APPROVE',
        payload: {
          presentationRefs: [ref('presentation', 'APR_DENSE_5'), ref('presentation', 'APR_DENSE_6')],
          operationalCheckRef: ref('flow', chkId),
          approvedPublicScope: 'PUBLIC',
          publicFieldSelection: ['title', 'civilDate', 'approvedFormat', 'authorizedAxis', 'permittedDisplay']
        }
      });
      assert.ok(pubPrep.request.target.expected.length <= 48);
      const pubExec = await runFlow('execute', pubPrep.request);
      assert.equal(pubExec.result.state, 'COMPLETED', JSON.stringify(pubExec.result));
      const pub5 = (await db.doc('publicPresentations/APR_DENSE_5').get()).data();
      assert.equal(pub5.published, true);
      assert.equal(pub5.sanitized, true);
      assert.equal((await db.doc('publicPresentations/APR_DENSE_6').get()).data().published, true);
      assert.equal((await db.doc('commandReceipts/' + pubExec.key.operationId).get()).exists, true);
    });

    await t.test('Lost response recovery & idempotent replay preserve single terminal mutation', async () => {
      const { cycleId, now } = await seed();
      const prep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_CHANGE_PROPOSE',
        payload: {
          cycleRef: ref('cycle', cycleId),
          moves: [{ unitRef: ref('unit', 'UNIT_DENSE_7'), sessionRef: ref('session', 'SESS_DENSE_17') }],
          mode: 'ADMINISTRATIVE',
          deadline: now + 86400000,
          reason: 'Teste lost response'
        }
      });
      await assert.rejects(
        runFlow('execute', prep.request, 'CF_ADMIN', {
          afterCommit: () => { throw Error('LOST_RESPONSE'); }
        }),
        /LOST_RESPONSE/
      );
      const key = {
        operationId: prep.request.operationId,
        commandType: prep.request.commandType,
        digest: (await db.doc('commandRequests/' + prep.request.operationId).get()).data().digest
      };
      const recovered = await runFlow('recover', key);
      assert.equal(recovered.result.state, 'RECOVERED', JSON.stringify(recovered.result));
      const recReceipt = recovered.result.result || recovered.result;
      const flowCaseId = recReceipt.domainResult.result.flowCaseRef.id;
      const replayed = await runFlow('execute', prep.request);
      assert.equal(replayed.result.state, 'RECOVERED', JSON.stringify(replayed.result));
      const repReceipt = replayed.result.result || replayed.result;
      assert.equal(repReceipt.domainResult.result.flowCaseRef.id, flowCaseId);
    });

    await t.test('Concurrent mutation between prepare and execute aborts via CAS/expected revisions', async () => {
      const { cycleId, now } = await seed();
      const prep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_CHANGE_PROPOSE',
        payload: {
          cycleRef: ref('cycle', cycleId),
          moves: [{ unitRef: ref('unit', 'UNIT_DENSE_7'), sessionRef: ref('session', 'SESS_DENSE_17') }],
          mode: 'ADMINISTRATIVE',
          deadline: now + 86400000,
          reason: 'Teste CAS concorrente'
        }
      });
      await db.doc('presentationUnitHeads/UNIT_DENSE_7').update({ revision: 99 });
      let casResult = null;
      let casErr = null;
      try {
        casResult = await runFlow('execute', prep.request);
      } catch (e) {
        casErr = e;
      }
      if (casErr) {
        assert.match(String(casErr.code || casErr.message || casErr), /STALE_REVISION|M13_READ_SET_CHANGED|CONFLICT|REVISION_CONFLICT/);
      } else {
        assert.equal(casResult.result.state, 'FAILED', JSON.stringify(casResult.result));
        assert.match(JSON.stringify(casResult.result), /STALE_REVISION|M13_READ_SET_CHANGED|CONFLICT|REVISION_CONFLICT/);
      }
      assert.equal((await db.doc('presentationUnitHeads/UNIT_DENSE_7').get()).data().revision, 99);
    });

    await t.test('Revoked M13 policy fails closed before committing any mutation', async () => {
      const { cycleId, now } = await seed();
      const prep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_CHANGE_PROPOSE',
        payload: {
          cycleRef: ref('cycle', cycleId),
          moves: [{ unitRef: ref('unit', 'UNIT_DENSE_7'), sessionRef: ref('session', 'SESS_DENSE_17') }],
          mode: 'ADMINISTRATIVE',
          deadline: now + 86400000,
          reason: 'Teste revogacao'
        }
      });
      await db.doc('memberAuthzPolicies/POL_ACT_ADMIN_PRES').update({ active: false });
      await db.doc('memberAuthzPolicies/POL_ACT_PRES_PRES').update({ active: false });
      await assert.rejects(
        runFlow('execute', prep.request),
        /AUTHORIZATION_DENIED|M13_AUTHZ_DENIED|ACCESS_REVOKED/
      );
      assert.equal((await db.doc('commandReceipts/' + prep.request.operationId).get()).exists, false);
    });
  } finally {
    await db.terminate();
  }
});
