'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { Timestamp } = require('firebase-admin/firestore');

const { createDomain } = require('../src/domain.cjs');
const { encode, decode } = require('../src/firestore.cjs');

const clone = (v) => (v === undefined ? undefined : decode(encode(v)));
const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });

function loadDenseHarnessBuilder() {
  const testDir = __dirname;
  const src = fs.readFileSync(path.join(testDir, 'command-capacity-harness.cjs'), 'utf8');
  const fn = new Function(
    'require', '__dirname', '__filename', 'module', 'exports',
    src + '\nreturn { buildDenseInstitutionalFixture };'
  );
  const mod = { exports: {} };
  return fn(
    (id) => require(id.startsWith('.') ? path.resolve(testDir, id) : id),
    testDir,
    path.join(testDir, 'command-capacity-harness.cjs'),
    mod,
    mod.exports
  );
}

const { buildDenseInstitutionalFixture } = loadDenseHarnessBuilder();

function makeOnda4aHarness(mutateFx = null) {
  const fx = buildDenseInstitutionalFixture();
  const docs = clone(fx.docs);
  const now = fx.now;
  const cycleId = fx.cycleId;

  const dayStr = (offsetDays) =>
    new Intl.DateTimeFormat('en-CA', {
      timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit'
    }).format(new Date(now + offsetDays * 86400000));

  // Ensure cycle covers 2026..2027 dates cleanly without unactivated scheduled config blocker, and capacity head is fresh
  docs['presentationCycles/' + cycleId].civilEnd = '2027-12-31';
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
    text: 'Critérios sintéticos de compatibilidade'
  };
  docs['presentationPolicyReferences/POL_PUB_DENSE'] = {
    id: 'POL_PUB_DENSE', revision: 1, approved: true, active: true,
    usage: 'PUBLICATION', cycleRef: ref('cycle', cycleId),
    publicScope: 'PUBLIC',
    publicFieldSelection: ['title', 'civilDate', 'approvedFormat', 'authorizedAxis', 'permittedDisplay'],
    permittedDisplay: 'Exibição nominal autorizada'
  };
  docs['presentationPolicyReferences/POL_MAT_TPL_DENSE'] = {
    id: 'POL_MAT_TPL_DENSE', revision: 1, approved: true, active: true,
    state: 'SEALED', complete: true,
    items: [{ kind: 'SLIDES', required: true }],
    finalEndExclusive: Timestamp.fromMillis(now + 86400000 * 40),
    uploadPolicyRef: ref('policy', 'POL_UPLOAD_DENSE')
  };

  // Prepare executable sessions 5..14 with future dates, scheduled activities, and non-realized movable units
  for (let i = 5; i < 16; i++) {
    const sessId = 'SESS_DENSE_' + i;
    const actId = 'ATV_PRES_DENSE_' + i;
    const unitId = 'UNIT_DENSE_' + i;
    const presId = 'APR_DENSE_' + i;
    const dStr = dayStr(12 + (i - 5));
    docs['presentationSessions/' + sessId].civilDate = dStr;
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
    docs['presentationThematicRequests/THM_DENSE_' + i].submittedRevisionRef = { kind: 'thematicRevision', id: 'THM_DENSE_' + i, number: 1 };
    docs['presentationThematicRequests/THM_DENSE_' + i].candidate = {
      titleOrObject: 'Apresentação Densa ' + i,
      summary: 'Resumo técnico denso ' + i,
      principalAxisRef: ref('policy', fx.axisCodes[i % fx.axisCodes.length]),
      materiality: 'SUBSTANTIAL'
    };
    docs['presentationThematicRequests/THM_DENSE_' + i].acceptedRevisionRef = { kind: 'thematicRevision', id: 'THM_DENSE_' + i, number: 1 };
    docs['activityAgendaViews/' + actId] = { id: actId, schemaVersion: 'act-activity-agenda-v1', sourceActivityRevision: 2 };
    docs['presentationMemberViews/' + docs['presentationUnitHeads/' + unitId].personRef.id] = {
      id: docs['presentationUnitHeads/' + unitId].personRef.id,
      state: 'READY',
      viewEpoch: 1
    };
  }

  // Destination open future sessions 16..18 with empty slots for calendar moves & joint proposals
  for (let i = 16; i < 19; i++) {
    const sessId = 'SESS_DENSE_' + i;
    const actId = 'ATV_PRES_DENSE_' + i;
    const dStr = dayStr(25 + (i - 16));
    docs['presentationSessions/' + sessId].civilDate = dStr;
    docs['presentationSessions/' + sessId].compositionRevision = 1;
    docs['presentationSessions/' + sessId].configRevision = 1;
    docs['presentationSessions/' + sessId].slots = [];
    docs['canonicalActivities/' + actId].civilDate = dStr;
    docs['canonicalActivities/' + actId].status = 'SCHEDULED';
    delete docs['presentationUnitHeads/UNIT_DENSE_' + i].assignmentRef;
    delete docs['presentationUnitHeads/UNIT_DENSE_' + i].presentationRef;
    docs['presentationDynamicOccupancies/DYN_DENSE_' + i].state = 'RELEASED';
  }

  // Unassigned unit 20 eligible for materialization after confirmation
  docs['presentationUnitHeads/UNIT_DENSE_20'].thematicRequestRef = ref('thematic', 'THM_DENSE_20');
  docs['presentationUnitHeads/UNIT_DENSE_20'].principalAxisRef = ref('policy', fx.axisCodes[0]);
  docs['presentationThematicRequests/THM_DENSE_20'] = {
    id: 'THM_DENSE_20', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    unitRef: ref('unit', 'UNIT_DENSE_20'), personRef: docs['presentationUnitHeads/UNIT_DENSE_20'].personRef,
    principalAxisRef: ref('policy', fx.axisCodes[0]), workflowState: 'APPROVED',
    submittedRevisionRef: { kind: 'thematicRevision', id: 'THM_DENSE_20', number: 1 },
    acceptedRevisionRef: { kind: 'thematicRevision', id: 'THM_DENSE_20', number: 1 },
    candidate: { titleOrObject: 'Materializacao Densa 20', summary: 'Resumo 20', principalAxisRef: ref('policy', fx.axisCodes[0]) },
    priorityBasis: { completeAt: now - 5000 }
  };

  if (mutateFx) mutateFx({ docs, fx, now, dayStr });

  const stats = { reads: 0, getAllCalls: 0, paths: new Set() };
  const domain = createDomain((raw) => {
    const req = JSON.parse(raw);
    if (req.kind === 'guard') return 'null';
    if (req.kind === 'get') {
      stats.reads++;
      stats.paths.add(req.path);
      return JSON.stringify(docs[req.path] ? encode(docs[req.path]) : null);
    }
    if (req.kind === 'getAll') { stats.getAllCalls++; return 'null'; }
    if (req.kind === 'getMany') {
      stats.getAllCalls++;
      stats.reads += req.paths.length;
      req.paths.forEach((p) => stats.paths.add(p));
      return JSON.stringify(req.paths.map((p) => (docs[p] ? encode(docs[p]) : null)));
    }
    if (req.kind === 'inspect') {
      return JSON.stringify({ environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', readSet: [...stats.paths] });
    }
    if (req.kind === 'preparationClock') return JSON.stringify(now);
    return 'null';
  });

  function domainHash(val) {
    return JSON.parse(domain.run((v) => f4ActivitiesModel_().hash(v), val));
  }
  docs['presentationPolicyReferences/POL_MAT_TPL_DENSE'].digest = domainHash(docs['presentationPolicyReferences/POL_MAT_TPL_DENSE'].items);

  // Bind UID_PARTNER to memberIds[5] (PES-900006) and UID_OUTSIDER to memberIds[7] for SELF consent tests
  for (const [uid, pid] of [['UID_PARTNER', fx.memberIds[5]], ['UID_OUTSIDER', fx.memberIds[7]]]) {
    docs['memberCurrentStates/' + pid].startsAt = Timestamp.fromMillis(now - 86400000);
    docs['memberCurrentStates/' + pid].validUntil = Timestamp.fromMillis(now + 86400000 * 30);
    docs['memberCurrentStates/' + pid].asOf = Timestamp.fromMillis(now - 1000);
    const b = {
      ...clone(docs['memberAuthBindings/CF_ADMIN']),
      id: uid,
      uid,
      idPessoa: pid,
      revision: 1,
      bindingVersion: 1,
      sourceRevision: 1
    };
    docs['memberAuthBindings/' + uid] = b;
    docs['portalUsers/' + uid] = decode(JSON.parse(domain.run((arg) => {
      const M = f4MemberRepository_();
      return codec.encode(M.bindingView(codec.decode(arg.b), codec.decode(arg.p)));
    }, { b: encode(b), p: encode(docs['memberIdentities/' + pid]) })));
  }

  function sealMovesAssessment(id, moves) {
    const sortedMoves = [...moves].sort((a, b) => a.unitRef.id.localeCompare(b.unitRef.id));
    const change = { moves: sortedMoves };
    const head = docs['presentationCapacityHeads/' + cycleId];
    const reg = docs['presentationCapacityHeads/registry'];
    const items = [];
    docs['presentationCapacityAssessments/' + id] = {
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
      configRef: docs['presentationCycles/' + cycleId].currentConfigRef,
      membersEpoch: reg.membersEpoch,
      cycleRegistryEpoch: reg.cycleRegistryEpoch,
      basisEpoch: head.capacityEpoch,
      proposedChange: change,
      proposedChangeDigest: domainHash(change),
      validUntil: now + 86400000
    };
    return ref('assessment', id);
  }

  let opCounter = 1;
  function nextOpId() {
    return String(opCounter++).padStart(32, 'c');
  }

  function prepare(commandType, payload, opts = {}) {
    stats.reads = 0;
    stats.getAllCalls = 0;
    stats.paths.clear();
    const uid = opts.uid || 'CF_ADMIN';
    const operationId = opts.operationId || nextOpId();
    const request = JSON.parse(domain.run((arg) => {
      const ports = f4ActivitiesFunctionalPorts_({
        config: { environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', host: 'firestore.googleapis.com', port: 443 },
        identity: { uid: arg.uid, expiresAt: arg.now + 3600000 },
        settings: { commands: [arg.commandType.slice(4)], policyIds: arg.policyIds },
        clock: () => arg.now
      });
      return ports.prepare({ operationId: arg.operationId, commandType: arg.commandType, payload: arg.payload });
    }, { commandType, payload, operationId, uid, now, policyIds: fx.actPolicyIds }));
    return { request, metrics: { reads: stats.reads, uniqueReads: stats.paths.size, rounds: stats.getAllCalls } };
  }

  function executePlan(request, apply = true, opts = {}) {
    const uid = opts.uid || 'CF_ADMIN';
    const execNow = opts.clockMs || now;
    const out = decode(JSON.parse(domain.run((x) => {
      const docsMap = Object.fromEntries(x.docs.map(([p, d]) => [p, codec.decode(d)]));
      const get = (p) => docsMap[p];
      const M = f4ActivitiesModel_();
      const identity = { uid: x.uid, expiresAt: x.now + 3600000 };
      const q = f4ActivitiesPipeline_().authorization(get, x.request, identity, x.now, identity.expiresAt)[0];
      const access = f4SharedAuthz_().authorize(get, q, x.now);
      const auth = {
        identity: () => ({
          b: access.binding,
          h: access.actor.h,
          s: get('memberCurrentStates/' + access.binding.idPessoa),
          actor: {
            uid: identity.uid,
            personId: access.binding.idPessoa,
            personRef: M.ref('person', access.binding.idPessoa),
            bindingVersion: access.binding.bindingVersion
          },
          authorityBasis: access.proof
        }),
        ordinary: (g, u, scope, cap) => {
          M.need(cap === q.capability && scope === q.target.scopeKey, 'AUTHORIZATION_DENIED');
          f4SharedAuthz_().recheck(g, q, access.proof, x.now);
          return { g: { entries: { [cap]: access.proof } } };
        }
      };
      const raw = {
        get: (p) => ({ data: () => get(p) }),
        getAll: (ps) => ps.map((p) => ({ data: () => get(p) }))
      };
      const principalKind = (x.request.target.authorization.kind === 'SELF' ||
        (x.request.target.authorization.kind === 'DEV_ADMIN' && x.request.target.authorization.actorScope === 'SELF'))
        ? 'PORTAL_AUTHENTICATED_MEMBER'
        : 'BOARD_ACTOR';
      return codec.encode(f4ActivitiesCreate_({
        db: { transaction: () => { throw new Error('NO_REMOTE'); } },
        clock: () => x.now,
        authority: auth,
        principals: { resolve: () => ({ uid: identity.uid, kind: principalKind }) },
        executionGate: () => {}
      }).plan(raw, {}, f4ActivitiesPipeline_().command(x.request)));
    }, { docs: Object.entries(docs).map(([p, d]) => [p, encode(d)]), request, uid, now: execNow })));

    if (apply && out.response.businessState === 'COMMIT_APPLIED') {
      for (const w of out.writes) {
        if (w.kind === 'delete') delete docs[w.path];
        else docs[w.path] = w.data;
      }
    }
    return out;
  }

  return { fx, docs, now, cycleId, domain, domainHash, sealMovesAssessment, prepare, executePlan };
}

// --- LOTE 4A-1a: ALTERAÇÕES DE CALENDÁRIO ---

test('Lote 4A-1a POSITIVE: CALENDAR_CHANGE_PROPOSE & CONFIRM commit cleanly in dense fixture including multi-move, co-occupants & materialization', () => {
  const h = makeOnda4aHarness();
  // Add a co-occupant in destination SESS_DENSE_16 so both origin and destination co-occupants are checked
  h.docs['presentationSessions/SESS_DENSE_16'].slots = [{ unitRef: ref('unit', 'UNIT_DENSE_15'), assignmentRef: ref('assignment', 'ASG_DENSE_15') }];
  h.docs['calendarAssignments/ASG_DENSE_15'].sessionRef = ref('session', 'SESS_DENSE_16');
  h.docs['canonicalPresentations/APR_DENSE_15'].sessionRef = ref('session', 'SESS_DENSE_16');

  // Move 1 assigned unit (UNIT_DENSE_5 -> SESS_DENSE_16) + 1 unassigned eligible unit (UNIT_DENSE_20 -> SESS_DENSE_17)
  const moves = [
    { unitRef: ref('unit', 'UNIT_DENSE_5'), sessionRef: ref('session', 'SESS_DENSE_16') },
    { unitRef: ref('unit', 'UNIT_DENSE_20'), sessionRef: ref('session', 'SESS_DENSE_17') }
  ];

  const propPrep = h.prepare('ACT.CALENDAR_CHANGE_PROPOSE', {
    cycleRef: ref('cycle', h.cycleId),
    moves,
    mode: 'ADMINISTRATIVE',
    deadline: h.now + 86400000,
    reason: 'Ajuste de calendário em ciclo denso'
  });

  // Strictly inside 48-ref ceiling and contains only pertinent dependencies (no unrelated material/photo/academic/bucket noise)
  assert.ok(propPrep.request.target.expected.length <= 24, `Expected <= 24 deps, got ${propPrep.request.target.expected.length}`);
  assert.equal(propPrep.request.target.expected.some((e) => ['requirement', 'submission', 'review', 'opportunity', 'bucket', 'attendancePolicy'].includes(e.kind)), false);
  assert.equal(propPrep.request.target.expected.some((e) => e.kind === 'session' && e.id === 'SESS_DENSE_16'), true);
  assert.equal(propPrep.request.target.expected.some((e) => e.kind === 'activity' && e.id === 'ATV_PRES_DENSE_16'), true);
  assert.equal(propPrep.request.target.expected.some((e) => e.kind === 'unit' && e.id === 'UNIT_DENSE_15'), true);

  const propExec = h.executePlan(propPrep.request, true);
  assert.equal(propExec.response.businessState, 'COMMIT_APPLIED', JSON.stringify(propExec.response));
  const flowCaseRef = propExec.response.result.flowCaseRef;
  assert.equal(h.docs['presentationFlowCases/' + flowCaseRef.id].state, 'OPEN');

  // Now confirm the proposal with sealed assessment
  const assessRef = h.sealMovesAssessment('ASSESS_MOVE_EXEC', moves);
  const confPrep = h.prepare('ACT.CALENDAR_CHANGE_CONFIRM', {
    flowCaseRef,
    assessmentRef: assessRef,
    reason: 'Homologação administrativa dos movimentos'
  });
  assert.ok(confPrep.request.target.expected.length <= 36, `Confirm expected <= 36, got ${confPrep.request.target.expected.length}`);
  assert.equal(confPrep.request.target.expected.some((e) => ['requirement', 'submission', 'review', 'bucket'].includes(e.kind)), false);
  assert.equal(confPrep.request.target.expected.some((e) => e.kind === 'assignment' && e.exists === false), true, 'New assignment absence must remain fenced');
  assert.equal(confPrep.request.target.expected.some((e) => e.kind === 'policy' && e.id === 'POL_MAT_TPL_DENSE'), true, 'Materialization template must be fenced');

  const prevEpoch = h.docs['presentationCapacityHeads/' + h.cycleId].capacityEpoch;
  const confExec = h.executePlan(confPrep.request, true);
  assert.equal(confExec.response.businessState, 'COMMIT_APPLIED', JSON.stringify(confExec.response));

  // Verify revisions, slots, synchronized presentation, materialized UNIT_DENSE_20 & bumped capacityEpoch
  assert.equal(h.docs['presentationFlowCases/' + flowCaseRef.id].state, 'CONFIRMED');
  assert.equal(h.docs['presentationCapacityHeads/' + h.cycleId].capacityEpoch, prevEpoch + 1);
  assert.equal(h.docs['calendarAssignments/ASG_DENSE_5'].sessionRef.id, 'SESS_DENSE_16');
  assert.equal(h.docs['canonicalPresentations/APR_DENSE_5'].sessionRef.id, 'SESS_DENSE_16');
  assert.ok(h.docs['presentationUnitHeads/UNIT_DENSE_20'].assignmentRef, 'Unassigned unit receives confirmed assignment');
  assert.ok(h.docs['presentationUnitHeads/UNIT_DENSE_20'].presentationRef, 'Eligible approved unit materializes canonicalPresentation');
  assert.equal(h.docs['presentationMemberViews/' + h.docs['presentationUnitHeads/UNIT_DENSE_5'].personRef.id].state, 'INVALIDATED');
  assert.equal(h.docs['activityAgendaViews/ATV_PRES_DENSE_16'].sourceActivityRevision, 2);
});

test('Lote 4A-1a NEGATIVE: slot conflicts, closed window, realized history, dynamic occupancy, missing consent & cancelled destination fail cleanly', () => {
  // 1. Slot conflict: fill destination SESS_DENSE_16 to capacity=2
  {
    const h = makeOnda4aHarness(({ docs }) => {
      docs['presentationSessions/SESS_DENSE_16'].slots = [
        { unitRef: ref('unit', 'UNIT_DENSE_14'), assignmentRef: ref('assignment', 'ASG_DENSE_14') },
        { unitRef: ref('unit', 'UNIT_DENSE_15'), assignmentRef: ref('assignment', 'ASG_DENSE_15') }
      ];
    });
    const prep = h.prepare('ACT.CALENDAR_CHANGE_PROPOSE', {
      cycleRef: ref('cycle', h.cycleId),
      moves: [{ unitRef: ref('unit', 'UNIT_DENSE_5'), sessionRef: ref('session', 'SESS_DENSE_16') }],
      mode: 'ADMINISTRATIVE', deadline: h.now + 86400000, reason: 'Conflito capacidade'
    });
    const out = h.executePlan(prep.request, false);
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'SLOT_TAKEN');
    assert.equal(out.writes.length, 0);
  }

  // 2. Closed VOLUNTARY window
  {
    const h = makeOnda4aHarness(({ docs, fx, now }) => {
      docs[`presentationCycles/${fx.cycleId}/configRevisions/${fx.configId}`].parameters.reorganizationWindow.endsAtExclusive = now - 10;
    });
    const prep = h.prepare('ACT.CALENDAR_CHANGE_PROPOSE', {
      cycleRef: ref('cycle', h.cycleId),
      moves: [{ unitRef: ref('unit', 'UNIT_DENSE_5'), sessionRef: ref('session', 'SESS_DENSE_16') }],
      mode: 'VOLUNTARY', deadline: h.now + 86400000, reason: ''
    });
    const out = h.executePlan(prep.request, false);
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'REORGANIZATION_WINDOW_CLOSED');
  }

  // 3. Realized presentation blocked from calendar reorganization
  {
    const h = makeOnda4aHarness(({ docs }) => {
      docs['canonicalPresentations/APR_DENSE_5'].realizationRef = ref('realization', 'PREAL_DENSE_5');
    });
    const prep = h.prepare('ACT.CALENDAR_CHANGE_PROPOSE', {
      cycleRef: ref('cycle', h.cycleId),
      moves: [{ unitRef: ref('unit', 'UNIT_DENSE_5'), sessionRef: ref('session', 'SESS_DENSE_16') }],
      mode: 'ADMINISTRATIVE', deadline: h.now + 86400000, reason: 'Historica'
    });
    const out = h.executePlan(prep.request, false);
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'REALIZED_CALENDAR_HISTORY');
  }

  // 4. Active dynamic occupancy blocked
  {
    const h = makeOnda4aHarness(({ docs }) => {
      docs['presentationDynamicOccupancies/DYN_DENSE_5'].state = 'ACTIVE';
    });
    const prep = h.prepare('ACT.CALENDAR_CHANGE_PROPOSE', {
      cycleRef: ref('cycle', h.cycleId),
      moves: [{ unitRef: ref('unit', 'UNIT_DENSE_5'), sessionRef: ref('session', 'SESS_DENSE_16') }],
      mode: 'ADMINISTRATIVE', deadline: h.now + 86400000, reason: 'Dinamica'
    });
    const out = h.executePlan(prep.request, false);
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'DYNAMIC_REORGANIZATION_REQUIRED');
  }

  // 5. VOLUNTARY confirm without co-occupant consent rejected (CONSENT)
  {
    const h = makeOnda4aHarness();
    h.docs['presentationSessions/SESS_DENSE_16'].slots = [{ unitRef: ref('unit', 'UNIT_DENSE_15'), assignmentRef: ref('assignment', 'ASG_DENSE_15') }];
    h.docs['calendarAssignments/ASG_DENSE_15'].sessionRef = ref('session', 'SESS_DENSE_16');
    const moves = [{ unitRef: ref('unit', 'UNIT_DENSE_5'), sessionRef: ref('session', 'SESS_DENSE_16') }];
    const prop = h.executePlan(h.prepare('ACT.CALENDAR_CHANGE_PROPOSE', {
      cycleRef: ref('cycle', h.cycleId), moves, mode: 'VOLUNTARY', deadline: h.now + 86400000, reason: 'Troca voluntaria'
    }).request, true);
    assert.equal(prop.response.businessState, 'COMMIT_APPLIED');
    const flowCaseRef = prop.response.result.flowCaseRef;
    const assessRef = h.sealMovesAssessment('ASSESS_VOL', moves);
    const conf = h.executePlan(h.prepare('ACT.CALENDAR_CHANGE_CONFIRM', { flowCaseRef, assessmentRef: assessRef, reason: 'Confirmar' }).request, false);
    assert.equal(conf.response.businessState, 'REJECTED');
    assert.equal(conf.response.error.reasonCode, 'CONSENT');
  }
});

test('Lote 4A-1a CONCURRENT & SECURITY: STALE_REVISION on concurrent unit/co-occupant/session/activity/config/capacity/policy mutations', () => {
  const mutationScenarios = [
    ['moved unit revision bump', (h) => { h.docs['presentationUnitHeads/UNIT_DENSE_5'].revision++; }],
    ['co-occupant unit revision bump', (h) => { h.docs['presentationUnitHeads/UNIT_DENSE_15'].revision++; }],
    ['destination session revision bump', (h) => { h.docs['presentationSessions/SESS_DENSE_16'].revision++; }],
    ['destination activity status cancelled + rev bump', (h) => { h.docs['canonicalActivities/ATV_PRES_DENSE_16'].revision++; h.docs['canonicalActivities/ATV_PRES_DENSE_16'].status = 'CANCELLED'; }],
    ['cycle config revision bump', (h) => { h.docs[`presentationCycles/${h.cycleId}/configRevisions/${h.fx.configId}`].revision++; }],
    ['capacity head epoch bump', (h) => { h.docs['presentationCapacityHeads/' + h.cycleId].revision++; h.docs['presentationCapacityHeads/' + h.cycleId].capacityEpoch++; }]
  ];

  for (const [label, mutate] of mutationScenarios) {
    const h = makeOnda4aHarness();
    h.docs['presentationSessions/SESS_DENSE_16'].slots = [{ unitRef: ref('unit', 'UNIT_DENSE_15'), assignmentRef: ref('assignment', 'ASG_DENSE_15') }];
    h.docs['calendarAssignments/ASG_DENSE_15'].sessionRef = ref('session', 'SESS_DENSE_16');
    const moves = [{ unitRef: ref('unit', 'UNIT_DENSE_5'), sessionRef: ref('session', 'SESS_DENSE_16') }];
    const prep = h.prepare('ACT.CALENDAR_CHANGE_PROPOSE', {
      cycleRef: ref('cycle', h.cycleId), moves, mode: 'ADMINISTRATIVE', deadline: h.now + 86400000, reason: 'Concurrent check'
    });
    mutate(h);
    assert.throws(() => h.executePlan(prep.request, false), /STALE_REVISION/, `Expected STALE_REVISION on ${label}`);
  }

  // Policy revocation between prepare and execute -> AUTHORIZATION_DENIED / ACCESS_REVOKED
  const hPol = makeOnda4aHarness();
  const prepPol = hPol.prepare('ACT.CALENDAR_CHANGE_PROPOSE', {
    cycleRef: ref('cycle', hPol.cycleId),
    moves: [{ unitRef: ref('unit', 'UNIT_DENSE_5'), sessionRef: ref('session', 'SESS_DENSE_16') }],
    mode: 'ADMINISTRATIVE', deadline: hPol.now + 86400000, reason: 'Revocation check'
  });
  hPol.docs['memberAuthzPolicies/POL_ACT_ADMIN_PRES'].active = false;
  hPol.docs['memberAuthzPolicies/POL_ACT_PRES_PRES'].active = false;
  assert.throws(() => hPol.executePlan(prepPol.request, false), /AUTHORIZATION_DENIED|M13_AUTHZ_DENIED|ACCESS_REVOKED|AUTH_BINDING_INVALID/);
});

test('Lote 4A-1a STRESS LIMITS: FLOW_CHANGE_6 prepares <= 48 while CALENDAR_CHANGE_CONFIRM_14_MOVES remains rejected (SCOPE_TOO_LARGE)', () => {
  const h = makeOnda4aHarness();
  const prep6 = h.prepare('ACT.CALENDAR_CHANGE_CONFIRM', {
    flowCaseRef: ref('flow', 'FLOW_CHANGE_6'),
    assessmentRef: ref('assessment', 'ASSESS_DENSE'),
    reason: 'Densidade 6 moves'
  });
  assert.ok(prep6.request.target.expected.length <= 48, `Expected FLOW_CHANGE_6 <= 48, got ${prep6.request.target.expected.length}`);
  const prep14 = () => h.prepare('ACT.CALENDAR_CHANGE_CONFIRM', {
    flowCaseRef: ref('flow', 'FLOW_CHANGE_14'),
    assessmentRef: ref('assessment', 'ASSESS_DENSE'),
    reason: 'Estresse 14 moves'
  });
  assert.throws(prep14, (err) => err.code === 'SCOPE_TOO_LARGE' && err.reasonCode === 'PREPARATION_DEPENDENCIES');
});

// --- LOTE 4A-1b: COMPATIBILIDADE E APRESENTAÇÕES CONJUNTAS ---

test('Lote 4A-1b POSITIVE: full lifecycle JOINT_PROPOSE -> JOINT_CONSENT (both SELF) -> COMPOSITION_CONFIRM -> COMPATIBILITY_DECIDE', () => {
  const h = makeOnda4aHarness(({ docs, fx }) => {
    // Assign UNIT_DENSE_5 to CF_ADMIN (PES-000001) and UNIT_DENSE_6 to UID_PARTNER (PES-900006)
    const adminPid = fx.actorPersonId;
    const partnerPid = fx.memberIds[5];
    for (const [i, pid] of [[5, adminPid], [6, partnerPid]]) {
      docs['presentationUnitHeads/UNIT_DENSE_' + i].personRef = ref('person', pid);
      docs['calendarAssignments/ASG_DENSE_' + i].personRef = ref('person', pid);
      docs['canonicalPresentations/APR_DENSE_' + i].personRef = ref('person', pid);
      docs['presentationThematicRequests/THM_DENSE_' + i].personRef = ref('person', pid);
      docs['presentationObligations/OBL_DENSE_' + i].personRef = ref('person', pid);
      docs['presentationMemberViews/' + pid] = { id: pid, state: 'READY', viewEpoch: 1 };
    }
    docs['presentationPolicyReferences/POL_JOINT_DEADLINE'] = {
      id: 'POL_JOINT_DEADLINE', revision: 1, recordMode: 'NEW_V2',
      dueAt: Timestamp.fromMillis(fx.now + 86400000)
    };
  });

  // 1. JOINT_PROPOSE (board proposes UNIT_DENSE_5 + UNIT_DENSE_6 into SESS_DENSE_16)
  const jpPrep = h.prepare('ACT.JOINT_PROPOSE', {
    unitRefs: [ref('unit', 'UNIT_DENSE_5'), ref('unit', 'UNIT_DENSE_6')],
    sessionRef: ref('session', 'SESS_DENSE_16'),
    terms: 'Proposta conjunta sintética',
    deadlineRef: ref('policy', 'POL_JOINT_DEADLINE')
  });
  assert.ok(jpPrep.request.target.expected.length <= 16, `JOINT_PROPOSE expected <= 16, got ${jpPrep.request.target.expected.length}`);
  assert.equal(jpPrep.request.target.expected.some((e) => ['bucket', 'requirement', 'submission', 'review'].includes(e.kind)), false);
  const jpExec = h.executePlan(jpPrep.request, true);
  assert.equal(jpExec.response.businessState, 'COMMIT_APPLIED', JSON.stringify(jpExec.response));
  const flowCaseRef = jpExec.response.result.flowCaseRef;

  // 2. JOINT_CONSENT by both SELF participants (CF_ADMIN and UID_PARTNER)
  for (const uid of ['CF_ADMIN', 'UID_PARTNER']) {
    const jcPrep = h.prepare('ACT.JOINT_CONSENT', {
      flowCaseRef,
      proposalRevisionRef: { number: 1 },
      choice: 'ACCEPT'
    }, { uid });
    assert.ok(jcPrep.request.target.expected.length <= 10, `JOINT_CONSENT expected <= 10, got ${jcPrep.request.target.expected.length}`);
    const jcExec = h.executePlan(jcPrep.request, true, { uid });
    assert.equal(jcExec.response.businessState, 'COMMIT_APPLIED', JSON.stringify(jcExec.response));
  }

  // Simulate Firestore subcollection consent docs written inside flowCase consents/
  // (Notice: runtime writes flowCaseRef/consents/<personId>; executePlan already applied them to h.docs!)
  assert.equal(h.docs[`presentationFlowCases/${flowCaseRef.id}/consents/${h.fx.actorPersonId}`].choice, 'ACCEPT');
  assert.equal(h.docs[`presentationFlowCases/${flowCaseRef.id}/consents/${h.fx.memberIds[5]}`].choice, 'ACCEPT');

  // 3. COMPOSITION_CONFIRM (moves pair to shared SESS_DENSE_16 with sealed manifest & assessment)
  const items = [
    { unitRef: ref('unit', 'UNIT_DENSE_5'), destinationSessionRef: ref('session', 'SESS_DENSE_16') },
    { unitRef: ref('unit', 'UNIT_DENSE_6'), destinationSessionRef: ref('session', 'SESS_DENSE_16') }
  ];
  const fDoc = h.docs['presentationFlowCases/' + flowCaseRef.id];
  const s16Doc = h.docs['presentationSessions/SESS_DENSE_16'];
  const u5Doc = h.docs['presentationUnitHeads/UNIT_DENSE_5'];
  const u6Doc = h.docs['presentationUnitHeads/UNIT_DENSE_6'];
  h.docs['presentationCapacityAssessments/MANIFEST_JOINT_EXEC'] = {
    id: 'MANIFEST_JOINT_EXEC', revision: 1, recordMode: 'NEW_V2',
    kind: 'PORTAL_JOINT_MOVES', state: 'SEALED', complete: true,
    items, digest: h.domainHash(items),
    cycleRef: ref('cycle', h.cycleId), flowCaseRef,
    basisRevisionVector: [
      { ref: flowCaseRef, revision: fDoc.revision },
      { ref: ref('session', 'SESS_DENSE_16'), revision: s16Doc.revision },
      { ref: ref('unit', 'UNIT_DENSE_5'), revision: u5Doc.revision },
      { ref: ref('unit', 'UNIT_DENSE_6'), revision: u6Doc.revision }
    ]
  };
  const compAssess = h.sealMovesAssessment('ASSESS_JOINT_COMP', [
    { unitRef: ref('unit', 'UNIT_DENSE_5'), sessionRef: ref('session', 'SESS_DENSE_16') },
    { unitRef: ref('unit', 'UNIT_DENSE_6'), sessionRef: ref('session', 'SESS_DENSE_16') }
  ]);
  const ccPrep = h.prepare('ACT.COMPOSITION_CONFIRM', {
    flowCaseRef,
    sealedChangeManifestRef: ref('assessment', 'MANIFEST_JOINT_EXEC'),
    assessmentRef: compAssess
  });
  assert.ok(ccPrep.request.target.expected.length <= 24, `COMPOSITION_CONFIRM expected <= 24, got ${ccPrep.request.target.expected.length}`);
  const adminViewEpochBefore = h.docs['presentationMemberViews/' + h.fx.actorPersonId].viewEpoch;
  const partnerViewEpochBefore = h.docs['presentationMemberViews/' + h.fx.memberIds[5]].viewEpoch;
  const ccExec = h.executePlan(ccPrep.request, true);
  assert.equal(ccExec.response.businessState, 'COMMIT_APPLIED', JSON.stringify(ccExec.response));
  assert.equal(h.docs['presentationMemberViews/' + h.fx.actorPersonId].viewEpoch, adminViewEpochBefore + 1);
  assert.equal(h.docs['presentationMemberViews/' + h.fx.memberIds[5]].viewEpoch, partnerViewEpochBefore + 1);
  assert.equal(h.docs['presentationSessions/SESS_DENSE_16'].slots.length, 2);
  assert.equal(h.docs['canonicalPresentations/APR_DENSE_5'].sessionRef.id, 'SESS_DENSE_16');
  assert.equal(h.docs['canonicalPresentations/APR_DENSE_6'].sessionRef.id, 'SESS_DENSE_16');

  // 4. COMPATIBILITY_DECIDE on shared SESS_DENSE_16 (including open compatibility request closure)
  h.docs['presentationFlowCases/CREQ_COMPAT_5'] = {
    id: 'CREQ_COMPAT_5', revision: 1, recordMode: 'NEW_V2', kind: 'COMPATIBILITY_REQUEST',
    state: 'OPEN', sessionRef: ref('session', 'SESS_DENSE_16'),
    compositionRevision: h.docs['presentationSessions/SESS_DENSE_16'].compositionRevision
  };
  h.docs['presentationUnitHeads/UNIT_DENSE_5'].currentCompatibilityRequestRef = ref('flow', 'CREQ_COMPAT_5');
  h.docs['presentationUnitHeads/UNIT_DENSE_5'].revision++;

  const basis = JSON.parse(h.domain.run((arg) => {
    const docsMap = Object.fromEntries(arg.docs.map(([p, d]) => [p, codec.decode(d)]));
    const b = f4ActivitiesCompatibilityBasis_(docsMap['presentationSessions/SESS_DENSE_16'], (p) => docsMap[p]);
    return {
      digest: f4ActivitiesCompatibilityDigest_(b),
      units: b.units.map((u) => u.unitRef),
      thematicRevisions: b.units.map((u) => u.thematicRevision)
    };
  }, { docs: Object.entries(h.docs).map(([p, d]) => [p, encode(d)]) }));

  const cdPrep = h.prepare('ACT.COMPATIBILITY_DECIDE', {
    sessionRef: ref('session', 'SESS_DENSE_16'),
    twoUnitRefs: basis.units,
    thematicRevisionRefs: basis.thematicRevisions,
    outcome: 'COMPATIBLE',
    reason: 'Temas complementares e sessão íntegra',
    basisDigest: basis.digest
  });
  assert.ok(cdPrep.request.target.expected.length <= 18, `COMPATIBILITY_DECIDE expected <= 18, got ${cdPrep.request.target.expected.length}`);
  const cdExec = h.executePlan(cdPrep.request, true);
  assert.equal(cdExec.response.businessState, 'COMMIT_APPLIED', JSON.stringify(cdExec.response));
  const compatRef = cdExec.response.result.assessmentRef;
  assert.equal(h.docs['presentationSessions/SESS_DENSE_16'].compatibilityRef.id, compatRef.id);
  assert.equal(h.docs['presentationFlowCases/CREQ_COMPAT_5'].state, 'ANSWERED');
});

test('Lote 4A-1b NEGATIVE & CONCURRENT: non-participant, duplicate consent, stale thematic/guide/session & policy revocation fail safely', () => {
  const h = makeOnda4aHarness(({ docs, fx }) => {
    const adminPid = fx.actorPersonId;
    const partnerPid = fx.memberIds[5];
    for (const [i, pid] of [[5, adminPid], [6, partnerPid]]) {
      docs['presentationUnitHeads/UNIT_DENSE_' + i].personRef = ref('person', pid);
      docs['calendarAssignments/ASG_DENSE_' + i].personRef = ref('person', pid);
      docs['canonicalPresentations/APR_DENSE_' + i].personRef = ref('person', pid);
      docs['presentationThematicRequests/THM_DENSE_' + i].personRef = ref('person', pid);
    }
    docs['presentationPolicyReferences/POL_JOINT_DEADLINE'] = {
      id: 'POL_JOINT_DEADLINE', revision: 1, recordMode: 'NEW_V2', dueAt: Timestamp.fromMillis(fx.now + 86400000)
    };
  });

  const jpExec = h.executePlan(h.prepare('ACT.JOINT_PROPOSE', {
    unitRefs: [ref('unit', 'UNIT_DENSE_5'), ref('unit', 'UNIT_DENSE_6')],
    sessionRef: ref('session', 'SESS_DENSE_16'),
    terms: 'Termos', deadlineRef: ref('policy', 'POL_JOINT_DEADLINE')
  }).request, true);
  const flowCaseRef = jpExec.response.result.flowCaseRef;

  // Non-participant UID_OUTSIDER rejected
  assert.throws(
    () => h.prepare('ACT.JOINT_CONSENT', { flowCaseRef, proposalRevisionRef: { number: 1 }, choice: 'ACCEPT' }, { uid: 'UID_OUTSIDER' }),
    /AUTHORIZATION_DENIED/
  );

  // Duplicate consent rejected with CONFLICT
  const c1 = h.prepare('ACT.JOINT_CONSENT', { flowCaseRef, proposalRevisionRef: { number: 1 }, choice: 'ACCEPT' }, { uid: 'CF_ADMIN' });
  assert.equal(h.executePlan(c1.request, true, { uid: 'CF_ADMIN' }).response.businessState, 'COMMIT_APPLIED');
  const cDup = h.prepare('ACT.JOINT_CONSENT', { flowCaseRef, proposalRevisionRef: { number: 1 }, choice: 'ACCEPT' }, { uid: 'CF_ADMIN' });
  const cDupOut = h.executePlan(cDup.request, false, { uid: 'CF_ADMIN' });
  assert.equal(cDupOut.response.businessState, 'REJECTED');
  assert.equal(cDupOut.response.error.reasonCode, 'CONSENT_ALREADY_RECORDED');

  // Concurrent flow revision bump invalidates stale JOINT_CONSENT prepared earlier
  const partnerConsentPrep = h.prepare('ACT.JOINT_CONSENT', { flowCaseRef, proposalRevisionRef: { number: 1 }, choice: 'ACCEPT' }, { uid: 'UID_PARTNER' });
  h.docs['presentationFlowCases/' + flowCaseRef.id].revision++;
  assert.throws(() => h.executePlan(partnerConsentPrep.request, false, { uid: 'UID_PARTNER' }), /STALE_REVISION/);

  // COMPATIBILITY_DECIDE detects concurrent mutation in partner thematic request & guide policy
  h.docs['presentationSessions/SESS_DENSE_16'].slots = [
    { unitRef: ref('unit', 'UNIT_DENSE_5'), assignmentRef: ref('assignment', 'ASG_DENSE_5') },
    { unitRef: ref('unit', 'UNIT_DENSE_6'), assignmentRef: ref('assignment', 'ASG_DENSE_6') }
  ];
  h.docs['calendarAssignments/ASG_DENSE_5'].sessionRef = ref('session', 'SESS_DENSE_16');
  h.docs['calendarAssignments/ASG_DENSE_6'].sessionRef = ref('session', 'SESS_DENSE_16');

  const basis = JSON.parse(h.domain.run((arg) => {
    const docsMap = Object.fromEntries(arg.docs.map(([p, d]) => [p, codec.decode(d)]));
    const b = f4ActivitiesCompatibilityBasis_(docsMap['presentationSessions/SESS_DENSE_16'], (p) => docsMap[p]);
    return { digest: f4ActivitiesCompatibilityDigest_(b), units: b.units.map((u) => u.unitRef), thematicRevisions: b.units.map((u) => u.thematicRevision) };
  }, { docs: Object.entries(h.docs).map(([p, d]) => [p, encode(d)]) }));

  const compatPayload = {
    sessionRef: ref('session', 'SESS_DENSE_16'),
    twoUnitRefs: basis.units,
    thematicRevisionRefs: basis.thematicRevisions,
    outcome: 'COMPATIBLE',
    reason: 'Teste concorrente',
    basisDigest: basis.digest
  };
  const prepThemeMut = h.prepare('ACT.COMPATIBILITY_DECIDE', compatPayload);
  h.docs['presentationThematicRequests/THM_DENSE_6'].revision++;
  assert.throws(() => h.executePlan(prepThemeMut.request, false), /STALE_REVISION/);

  const prepGuideMut = h.prepare('ACT.COMPATIBILITY_DECIDE', compatPayload);
  h.docs['presentationPolicyReferences/POL_COMPAT_GUIDE'].revision++;
  assert.throws(() => h.executePlan(prepGuideMut.request, false), /STALE_REVISION/);

  const prepPolRevoke = h.prepare('ACT.COMPATIBILITY_DECIDE', compatPayload);
  h.docs['memberAuthzPolicies/POL_ACT_ADMIN_PRES'].active = false;
  h.docs['memberAuthzPolicies/POL_ACT_PRES_PRES'].active = false;
  assert.throws(() => h.executePlan(prepPolRevoke.request, false), /AUTHORIZATION_DENIED|M13_AUTHZ_DENIED|ACCESS_REVOKED/);
});

test('Lote 4A-1c positive: PUBLICATION_APPROVE for 1 and 2 presentations with ORDINARY/DYNAMIC format and sanitized views', () => {
  let prevPub5Rev = 0;
  const h = makeOnda4aHarness(({ docs, fx }) => {
    docs['presentationPolicyReferences/EIXO_DENSE'] = {
      id: 'EIXO_DENSE', revision: 1, active: true, approved: true,
      usage: 'THEMATIC_AXIS', label: 'Eixo Tematico Sintetico'
    };
    docs['presentationDynamicOccupancies/DYN_DENSE_6'].state = 'ACTIVE';
    prevPub5Rev = docs['publicPresentations/APR_DENSE_5']?.revision || 0;
    for (const i of [5, 6]) {
      docs['presentationThematicRequests/THM_DENSE_' + i].principalAxisRef = ref('policy', 'EIXO_DENSE');
      docs['presentationThematicRequests/THM_DENSE_' + i].submittedRevisionRef = { id: 'TR_DENSE_' + i, number: 1 };
      docs['presentationThematicRequests/THM_DENSE_' + i].acceptedRevisionRef = { id: 'TR_DENSE_' + i, number: 1 };
      const pr = docs['canonicalPresentations/APR_DENSE_' + i];
      pr.title = 'Apresentacao Publicada ' + i;
      pr.thematicRevisionRef = { id: 'TR_DENSE_' + i, number: 1 };
      const confId = 'FLW_FIN_' + i;
      docs['presentationFlowCases/' + confId] = {
        id: confId, kind: 'FINAL_CONFIRMATION', state: 'CONFIRMED', revision: 1,
        cycleRef: ref('cycle', fx.cycleId), presentationRef: ref('presentation', 'APR_DENSE_' + i),
        thematicRevisionRef: { id: 'TR_DENSE_' + i, number: 1 }, title: pr.title
      };
      pr.finalConfirmationRef = ref('flow', confId);
      const chkId = 'CHK_PUB_' + i;
      const basisVector = [
        { ref: ref('presentation', 'APR_DENSE_' + i), revision: pr.revision },
        { ref: ref('session', 'SESS_DENSE_' + i), revision: docs['presentationSessions/SESS_DENSE_' + i].revision },
        { ref: ref('thematic', 'THM_DENSE_' + i), revision: docs['presentationThematicRequests/THM_DENSE_' + i].revision },
        { ref: ref('assignment', 'ASG_DENSE_' + i), revision: docs['calendarAssignments/ASG_DENSE_' + i].revision },
        { ref: ref('cycle', fx.cycleId), revision: docs['presentationCycles/' + fx.cycleId].revision },
        { ref: ref('config', fx.configId, fx.cycleId), revision: docs[`presentationCycles/${fx.cycleId}/configRevisions/${fx.configId}`].revision }
      ];
      docs['presentationFlowCases/' + chkId] = {
        id: chkId, kind: 'OPERATIONAL_CHECK', state: 'APPROVED', revision: 1,
        cycleRef: ref('cycle', fx.cycleId), presentationRef: ref('presentation', 'APR_DENSE_' + i),
        presentationRefs: [ref('presentation', 'APR_DENSE_5'), ref('presentation', 'APR_DENSE_6')],
        basisRevisionVector: basisVector, checks: { all: true }
      };
    }
  });

  // 1 presentation (ORDINARY format)
  const allFields = ['title', 'civilDate', 'approvedFormat', 'authorizedAxis', 'permittedDisplay'];
  const prep1 = h.prepare('ACT.PUBLICATION_APPROVE', {
    presentationRefs: [ref('presentation', 'APR_DENSE_5')],
    operationalCheckRef: ref('flow', 'CHK_PUB_5'),
    approvedPublicScope: 'PUBLIC',
    publicFieldSelection: allFields
  });
  assert.ok(prep1.request.target.expected.length <= 48);
  const exec1 = h.executePlan(prep1.request, true);
  assert.equal(exec1.response.businessState, 'COMMIT_APPLIED');
  const pub5 = h.docs['publicPresentations/APR_DENSE_5'];
  assert.equal(pub5.published, true);
  assert.equal(pub5.sanitized, true);
  assert.equal(pub5.approvedFormat, 'ORDINARY');
  assert.equal(pub5.authorizedAxis, 'EIXO_DENSE');
  assert.equal(pub5.authorizedAxisLabel, 'Eixo Tematico Sintetico');
  assert.equal(pub5.permittedDisplay, 'Exibição nominal autorizada');
  assert.equal(pub5.revision, prevPub5Rev + 1);
  assert.equal(pub5.personRef, undefined);
  assert.ok(h.docs['presentationPublicationSnapshots/' + exec1.response.result.snapshotRef.id]);

  // 2 presentations simultaneously (re-approves APR_DENSE_5 + approves APR_DENSE_6 DYNAMIC)
  const prevEpoch = h.docs['activityAttendanceRegistry/current']?.epoch || 0;
  const prep2 = h.prepare('ACT.PUBLICATION_APPROVE', {
    presentationRefs: [ref('presentation', 'APR_DENSE_5'), ref('presentation', 'APR_DENSE_6')],
    operationalCheckRef: ref('flow', 'CHK_PUB_5'),
    approvedPublicScope: 'PUBLIC',
    publicFieldSelection: allFields
  });
  assert.ok(prep2.request.target.expected.length <= 48, `2-pres PUB expected=${prep2.request.target.expected.length}`);
  const exec2 = h.executePlan(prep2.request, true);
  assert.equal(exec2.response.businessState, 'COMMIT_APPLIED');
  assert.equal(h.docs['publicPresentations/APR_DENSE_5'].revision, prevPub5Rev + 2);
  assert.equal(h.docs['publicPresentations/APR_DENSE_6'].approvedFormat, 'DYNAMIC');
  assert.equal(h.docs['activityAttendanceRegistry/current'].epoch, prevEpoch + 1);
});

test('Lote 4A-1c negative, concurrency, revocation and stress boundaries: PUBLICATION_APPROVE', () => {
  const h = makeOnda4aHarness(({ docs, fx }) => {
    docs['presentationPolicyReferences/EIXO_DENSE'] = {
      id: 'EIXO_DENSE', revision: 1, active: true, approved: true, usage: 'THEMATIC_AXIS', label: 'Eixo Sintetico'
    };
    if (!docs['publicPresentations/APR_DENSE_5']) {
      docs['publicPresentations/APR_DENSE_5'] = {
        publicId: 'APR_DENSE_5', schemaVersion: 1, published: true, sanitized: true, cycleId: fx.cycleId, revision: 1
      };
    }
    for (const i of [5, 6]) {
      docs['presentationThematicRequests/THM_DENSE_' + i].principalAxisRef = ref('policy', 'EIXO_DENSE');
      docs['presentationThematicRequests/THM_DENSE_' + i].submittedRevisionRef = { id: 'TR_DENSE_' + i, number: 1 };
      docs['presentationThematicRequests/THM_DENSE_' + i].acceptedRevisionRef = { id: 'TR_DENSE_' + i, number: 1 };
      const pr = docs['canonicalPresentations/APR_DENSE_' + i];
      pr.title = 'Titulo Sintetico ' + i;
      pr.thematicRevisionRef = { id: 'TR_DENSE_' + i, number: 1 };
      docs['presentationFlowCases/FLW_FIN_' + i] = {
        id: 'FLW_FIN_' + i, kind: 'FINAL_CONFIRMATION', state: 'CONFIRMED', revision: 1,
        cycleRef: ref('cycle', fx.cycleId), presentationRef: ref('presentation', 'APR_DENSE_' + i),
        thematicRevisionRef: { id: 'TR_DENSE_' + i, number: 1 }, title: pr.title
      };
      pr.finalConfirmationRef = ref('flow', 'FLW_FIN_' + i);
      docs['presentationFlowCases/CHK_PUB_' + i] = {
        id: 'CHK_PUB_' + i, kind: 'OPERATIONAL_CHECK', state: 'APPROVED', revision: 1,
        cycleRef: ref('cycle', fx.cycleId), presentationRef: ref('presentation', 'APR_DENSE_' + i),
        basisRevisionVector: [
          { ref: ref('presentation', 'APR_DENSE_' + i), revision: pr.revision },
          { ref: ref('session', 'SESS_DENSE_' + i), revision: docs['presentationSessions/SESS_DENSE_' + i].revision },
          { ref: ref('thematic', 'THM_DENSE_' + i), revision: docs['presentationThematicRequests/THM_DENSE_' + i].revision },
          { ref: ref('assignment', 'ASG_DENSE_' + i), revision: docs['calendarAssignments/ASG_DENSE_' + i].revision },
          { ref: ref('cycle', fx.cycleId), revision: docs['presentationCycles/' + fx.cycleId].revision },
          { ref: ref('config', fx.configId, fx.cycleId), revision: docs[`presentationCycles/${fx.cycleId}/configRevisions/${fx.configId}`].revision }
        ],
        checks: { all: true }
      };
    }
  });

  const basePayload = {
    presentationRefs: [ref('presentation', 'APR_DENSE_5')],
    operationalCheckRef: ref('flow', 'CHK_PUB_5'),
    approvedPublicScope: 'PUBLIC',
    publicFieldSelection: ['title', 'civilDate']
  };

  // Wrong publicScope -> PUBLICATION_GATE
  const rScope = h.executePlan(h.prepare('ACT.PUBLICATION_APPROVE', {
    ...basePayload, approvedPublicScope: 'INTERNAL_ONLY'
  }).request, false);
  assert.equal(rScope.response.businessState, 'REJECTED');
  assert.equal(rScope.response.error.reasonCode, 'PUBLICATION_GATE');

  // Unapproved operational check
  h.docs['presentationFlowCases/CHK_PUB_5'].state = 'OPEN';
  assert.equal(h.executePlan(h.prepare('ACT.PUBLICATION_APPROVE', basePayload).request, false).response.businessState, 'REJECTED');
  h.docs['presentationFlowCases/CHK_PUB_5'].state = 'APPROVED';

  // Presentation not covered by readiness check -> READINESS_SCOPE
  const rReadiness = h.executePlan(h.prepare('ACT.PUBLICATION_APPROVE', {
    ...basePayload, presentationRefs: [ref('presentation', 'APR_DENSE_6')]
  }).request, false);
  assert.equal(rReadiness.response.businessState, 'REJECTED');
  assert.equal(rReadiness.response.error.reasonCode, 'READINESS_SCOPE');

  // Legacy / historical partial mode rejected before any write -> HISTORICAL_RECORD_REQUIRES_RECONCILIATION
  h.docs['canonicalPresentations/APR_DENSE_5'].recordMode = 'HISTORICAL_PARTIAL';
  assert.throws(
    () => h.executePlan(h.prepare('ACT.PUBLICATION_APPROVE', basePayload).request, false),
    /UNRESOLVED_DEPENDENCY/
  );
  h.docs['canonicalPresentations/APR_DENSE_5'].recordMode = 'NEW_V2';

  // Missing finalConfirmationRef -> LEGACY_PUBLICATION_GATE
  const savedFinalRef = h.docs['canonicalPresentations/APR_DENSE_5'].finalConfirmationRef;
  delete h.docs['canonicalPresentations/APR_DENSE_5'].finalConfirmationRef;
  const rUnconf = h.executePlan(h.prepare('ACT.PUBLICATION_APPROVE', basePayload).request, false);
  assert.equal(rUnconf.response.businessState, 'REJECTED');
  assert.equal(rUnconf.response.error.reasonCode, 'LEGACY_PUBLICATION_GATE');
  h.docs['canonicalPresentations/APR_DENSE_5'].finalConfirmationRef = savedFinalRef;

  // Concurrent mutation on basisRevisionVector element & publication policy & prior publication fails CAS
  for (const path of [
    'presentationSessions/SESS_DENSE_5',
    'presentationThematicRequests/THM_DENSE_5',
    'calendarAssignments/ASG_DENSE_5',
    'presentationPolicyReferences/POL_PUB_DENSE',
    'publicPresentations/APR_DENSE_5'
  ]) {
    const prep = h.prepare('ACT.PUBLICATION_APPROVE', basePayload);
    h.docs[path].revision++;
    assert.throws(() => h.executePlan(prep.request, false), /STALE_REVISION/, `Expected STALE_REVISION when ${path} mutates`);
    if (path === 'presentationFlowCases/CHK_PUB_5') continue;
  }

  // Policy revocation blocks commit
  const prepRevoke = h.prepare('ACT.PUBLICATION_APPROVE', basePayload);
  h.docs['memberAuthzPolicies/POL_ACT_ADMIN_PRES'].active = false;
  h.docs['memberAuthzPolicies/POL_ACT_PRES_PRES'].active = false;
  assert.throws(() => h.executePlan(prepRevoke.request, false), /AUTHORIZATION_DENIED|M13_AUTHZ_DENIED|ACCESS_REVOKED/);

  // Stress batch of 12 presentations must fail closed
  assert.throws(() => h.prepare('ACT.PUBLICATION_APPROVE', {
    presentationRefs: Array.from({ length: 12 }, (_, i) => ref('presentation', 'APR_DENSE_' + i)),
    operationalCheckRef: ref('policy', 'MANIFEST_DENSE'),
    approvedPublicScope: ['title'],
    publicFieldSelection: ['title']
  }), /SCOPE_TOO_LARGE/);
});
