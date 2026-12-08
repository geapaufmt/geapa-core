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
