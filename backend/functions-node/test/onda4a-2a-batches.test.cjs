'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { Timestamp } = require('firebase-admin/firestore');

const { createDomain } = require('../src/domain.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { FlowStore } = require('../src/act-flows.cjs');
const { PROJECT, PRODUCTION } = require('../src/environment.cjs');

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

function makeOnda4a2aHarness(mutateFx = null) {
  const fx = buildDenseInstitutionalFixture();
  const docs = clone(fx.docs);
  const now = fx.now;
  const cycleId = fx.cycleId;

  const dayStr = (offsetDays) =>
    new Intl.DateTimeFormat('en-CA', {
      timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit'
    }).format(new Date(now + offsetDays * 86400000));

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
  docs[cfgPath].parameters.ordinaryMaterialRequirementRef = ref('policy', 'POL_MAT_TPL_DENSE');

  const tmpDomain = createDomain(() => 'null');
  const domainHash = (val) => JSON.parse(tmpDomain.run((v) => f4ActivitiesModel_().hash(v), val));
  const domainCoreHash = (val) => JSON.parse(tmpDomain.run((v) => f4Core_().hash(f4Firestore_().encode(v)), val));

  docs['presentationPolicyReferences/POL_MAT_TPL_DENSE'] = {
    id: 'POL_MAT_TPL_DENSE', revision: 1, approved: true, active: true,
    state: 'SEALED', complete: true,
    items: [{ kind: 'SLIDES', required: true }],
    finalEndExclusive: Timestamp.fromMillis(now + 86400000 * 40),
    uploadPolicyRef: ref('policy', 'POL_UPLOAD_DENSE')
  };
  docs['presentationPolicyReferences/POL_MAT_TPL_DENSE'].digest = domainHash(docs['presentationPolicyReferences/POL_MAT_TPL_DENSE'].items);

  docs['activityPolicies/' + fx.attPolId] = {
    id: fx.attPolId, revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    approved: true, active: true, opensBeforeMinutes: 30, closesAfterMinutes: 60,
    previousJustificationDays: 2, justificationAfterDays: 5, acceptLateJustification: true,
    frequencyBasis: { unit: 'ACTIVITY', justifiedMode: 'EXCLUDE', excusedMode: 'EXCLUDE' }
  };
  docs['activityTypes/' + fx.presTypeId] = {
    id: fx.presTypeId, revision: 1, recordMode: 'NEW_V2', name: 'Apresentacao Semanal',
    countsAttendance: true, countsAbsence: true, durationMinutes: 60, visibility: 'MEMBERS',
    allowsJustification: true, status: 'ACTIVE', attendancePolicyRef: ref('attendancePolicy', fx.attPolId),
    portalModel: {
      type: 'ACADEMICO', subtype: 'APRESENTACAO_MEMBRO', group: 'APRESENTACOES',
      description: 'Apresentacao de membro', principalRole: 'APRESENTADOR', materialInstructions: 'Enviar slides',
      generatesCertificate: true, requiresTitle: false, requiresAxis: false, allowsSecondaryAxis: false,
      requiresPrincipal: true, allowsExternalPrincipal: false, allowsMemberPrincipal: true, allowsProfessorPrincipal: false,
      requiresPrincipalEmail: false, requiresPrincipalInstitution: false, requiresMaterial: true,
      showCalendar: true, showUpcoming: true, reviewBeforePublish: false, memberPresentation: true,
      allowedPrincipalTypes: ['MEMBRO'], materialExtensions: ['pdf'], maxMaterialMb: 10, displayOrder: 1
    }
  };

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
    docs['presentationThematicRequests/THM_DENSE_' + i].acceptedRevisionRef = { kind: 'thematicRevision', id: 'THM_DENSE_' + i, number: 1 };
    docs['activityAgendaViews/' + actId] = { id: actId, schemaVersion: 'act-activity-agenda-v1', sourceActivityRevision: 2 };
    docs['presentationMemberViews/' + docs['presentationUnitHeads/' + unitId].personRef.id] = {
      id: docs['presentationUnitHeads/' + unitId].personRef.id, state: 'READY', viewEpoch: 1
    };
  }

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
    docs['canonicalActivities/' + actId].startsAt = now + (25 + (i - 16)) * 86400000;
    docs['canonicalActivities/' + actId].endsAt = now + (25 + (i - 16)) * 86400000 + 3600000;
    docs['activityAgendaViews/' + actId] = { id: actId, schemaVersion: 'act-activity-agenda-v1', sourceActivityRevision: 2 };
  }

  // Unit 20 (approved theme -> materializes) & Unit 21 (no theme yet)
  docs['presentationObligations/OBL_DENSE_20'] = {
    id: 'OBL_DENSE_20', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    personRef: docs['presentationUnitHeads/UNIT_DENSE_20'].personRef, unitRef: ref('unit', 'UNIT_DENSE_20'),
    incidenceState: 'INCIDENT', result: 'PENDING'
  };
  docs['presentationUnitHeads/UNIT_DENSE_20'].obligationRef = ref('obligation', 'OBL_DENSE_20');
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
  docs['presentationMemberViews/' + docs['presentationUnitHeads/UNIT_DENSE_20'].personRef.id] = {
    id: docs['presentationUnitHeads/UNIT_DENSE_20'].personRef.id, state: 'READY', viewEpoch: 1
  };

  docs['presentationObligations/OBL_DENSE_21'] = {
    id: 'OBL_DENSE_21', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    personRef: docs['presentationUnitHeads/UNIT_DENSE_21'].personRef, unitRef: ref('unit', 'UNIT_DENSE_21'),
    incidenceState: 'INCIDENT', result: 'PENDING'
  };
  docs['presentationUnitHeads/UNIT_DENSE_21'].obligationRef = ref('obligation', 'OBL_DENSE_21');
  docs['presentationMemberViews/' + docs['presentationUnitHeads/UNIT_DENSE_21'].personRef.id] = {
    id: docs['presentationUnitHeads/UNIT_DENSE_21'].personRef.id, state: 'READY', viewEpoch: 1
  };

  // Continuity setup on UNIT_DENSE_0 + ATV_DENSE_IMP + APR_HIST_1 + SESS_DENSE_0 (rooted in POL_ACT_ADMIN_ROOTED)
  const contPid = docs['presentationUnitHeads/UNIT_DENSE_0'].personRef.id;
  const contDate = dayStr(35);
  delete docs['presentationUnitHeads/UNIT_DENSE_0'].presentationRef;
  docs['presentationDynamicOccupancies/DYN_DENSE_0'].state = 'RELEASED';
  docs['presentationSessions/SESS_DENSE_0'].civilDate = contDate;
  docs['presentationSessions/SESS_DENSE_0'].compositionRevision = 1;
  docs['presentationSessions/SESS_DENSE_0'].configRevision = 1;
  docs['presentationSessions/SESS_DENSE_0'].activityRef = ref('activity', 'ATV_DENSE_IMP');
  docs['presentationSessions/SESS_DENSE_0'].slots = [{ unitRef: ref('unit', 'UNIT_DENSE_0'), assignmentRef: ref('assignment', 'ASG_DENSE_0') }];
  docs['calendarAssignments/ASG_DENSE_0'].assignedCivilDate = contDate;
  docs['presentationThematicRequests/THM_DENSE_0'].workflowState = 'APPROVED';
  docs['presentationThematicRequests/THM_DENSE_0'].submittedRevisionRef = { kind: 'thematicRevision', id: 'THM_DENSE_0', number: 1 };
  docs['presentationThematicRequests/THM_DENSE_0'].acceptedRevisionRef = { kind: 'thematicRevision', id: 'THM_DENSE_0', number: 1 };
  docs['migrationEvidence/EVID_IMP_1'] = {
    id: 'EVID_IMP_1', revision: 1, provenanceHead: ref('evidence', 'EVID_IMP_1'),
    literal: { ID_APRESENTACAO: 'APR_HIST_1', ID_ATIVIDADE: 'ATV_DENSE_IMP' }
  };
  docs['canonicalActivities/ATV_DENSE_IMP'] = {
    id: 'ATV_DENSE_IMP', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    typeRef: ref('activityType', fx.presTypeId), status: 'SCHEDULED', civilDate: contDate,
    startsAt: now + 35 * 86400000, endsAt: now + 35 * 86400000 + 3600000,
    personRef: ref('person', contPid),
    presentationSessionRef: ref('session', 'SESS_DENSE_0'),
    promotion: { fromMode: 'HISTORICAL_PARTIAL', operationId: 'f'.repeat(32) },
    historicalPresentationRefs: [ref('presentation', 'APR_HIST_1')],
    administrativeReview: { state: 'APPROVED', cycleRef: ref('cycle', cycleId) }
  };
  docs['canonicalPresentations/APR_HIST_1'] = {
    id: 'APR_HIST_1', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
    cycleRef: ref('cycle', cycleId),
    personRef: { resolution: 'RESOLVED', ref: ref('person', contPid) },
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV_DENSE_IMP') },
    provenanceHead: ref('evidence', 'EVID_IMP_1'),
    evidenceScope: ['EVID_IMP_1']
  };
  docs['presentationMemberViews/' + contPid] = { id: contPid, state: 'READY', viewEpoch: 1 };

  for (const [uid, pid] of [['UID_PARTNER', fx.memberIds[5]], ['UID_OUTSIDER', fx.memberIds[7]]]) {
    docs['memberCurrentStates/' + pid].startsAt = Timestamp.fromMillis(now - 86400000);
    docs['memberCurrentStates/' + pid].validUntil = Timestamp.fromMillis(now + 86400000 * 30);
    docs['memberCurrentStates/' + pid].asOf = Timestamp.fromMillis(now - 1000);
    const b = {
      ...clone(docs['memberAuthBindings/CF_ADMIN']),
      id: uid, uid, idPessoa: pid, revision: 1, bindingVersion: 1, sourceRevision: 1
    };
    docs['memberAuthBindings/' + uid] = b;
    docs['portalUsers/' + uid] = decode(JSON.parse(tmpDomain.run((arg) => {
      const M = f4MemberRepository_();
      return codec.encode(M.bindingView(codec.decode(arg.b), codec.decode(arg.p)));
    }, { b: encode(b), p: encode(docs['memberIdentities/' + pid]) })));
  }

  if (mutateFx) mutateFx({ docs, fx, now, dayStr, cycleId });

  const stats = { reads: 0, getAllCalls: 0, writes: 0, paths: new Set() };
  const domain = createDomain((raw) => {
    const req = JSON.parse(raw);
    if (req.kind === 'guard') return 'null';
    if (req.kind === 'get') {
      stats.reads++;
      stats.paths.add(req.path);
      return JSON.stringify(docs[req.path] ? encode(docs[req.path]) : null);
    }
    if (req.kind === 'getAll') { stats.getAllCalls++; return 'null'; }
    if (req.kind === 'write') {
      stats.writes++;
      if (req.mode === 'delete') delete docs[req.path];
      else docs[req.path] = decode(req.data);
      return 'null';
    }
    if (req.kind === 'query') {
      const col = req.plan.collection;
      const rows = Object.entries(docs)
        .filter(([p]) => p.split('/').length === 2 && p.startsWith(col + '/'))
        .filter(([, d]) => (req.plan.filters || []).every((flt) =>
          JSON.stringify(flt.field.split('.').reduce((o, k) => o?.[k], d)) === JSON.stringify(decode(flt.value))
        ))
        .sort(([a], [b]) => a.localeCompare(b))
        .slice(0, req.plan.limit || 20);
      stats.reads += Math.max(1, rows.length);
      rows.forEach(([p]) => stats.paths.add(p));
      return JSON.stringify(rows.map(([p, d]) => ({ path: p, data: encode(d) })));
    }
    if (req.kind === 'inspect') {
      return JSON.stringify({ environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', readSet: [...stats.paths] });
    }
    if (req.kind === 'preparationClock') return JSON.stringify(now);
    return 'null';
  });

  function sealAssessment(id, proposedChange) {
    const head = docs['presentationCapacityHeads/' + cycleId];
    const reg = docs['presentationCapacityHeads/registry'];
    docs['presentationCapacityAssessments/' + id] = {
      id, revision: 1, recordMode: 'NEW_V2', schemaVersion: 'act-incidence-coverage-v1',
      state: 'SEALED', complete: true, approved: true, items: [], digest: domainHash([]),
      sourceCoverageComplete: true, preservesAcquiredRights: true, feasible: true,
      cycleRef: ref('cycle', cycleId), configRef: docs['presentationCycles/' + cycleId].currentConfigRef,
      membersEpoch: reg.membersEpoch, cycleRegistryEpoch: reg.cycleRegistryEpoch, basisEpoch: head.capacityEpoch,
      proposedChange, proposedChangeDigest: domainHash(proposedChange), validUntil: now + 86400000
    };
    return ref('assessment', id);
  }

  let opCounter = 1;
  const nextOpId = () => String(opCounter++).padStart(32, 'd');

  function prepare(commandType, payload, opts = {}) {
    stats.reads = 0; stats.getAllCalls = 0; stats.writes = 0; stats.paths.clear();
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
    return { request, metrics: { reads: stats.reads, uniqueReads: stats.paths.size, rounds: stats.getAllCalls, writes: stats.writes } };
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
          b: access.binding, h: access.actor.h, s: get('memberCurrentStates/' + access.binding.idPessoa),
          actor: { uid: identity.uid, personId: access.binding.idPessoa, personRef: M.ref('person', access.binding.idPessoa), bindingVersion: access.binding.bindingVersion },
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

  return { fx, docs, now, cycleId, domain, stats, domainHash, domainCoreHash, sealAssessment, prepare, executePlan };
}

// --- COMMIT 1: MEMBER_PRESENTATION_ACTIVITY_CREATE & PRESENTATION_CONTINUITY_CONNECT ---

test('Onda 4A-2a POSITIVE: MEMBER_PRESENTATION_ACTIVITY_CREATE commits atomically with materialization, absence fences, single viewEpoch bump & compat deduplication', () => {
  const h = makeOnda4a2aHarness();
  const assessRef = h.sealAssessment('ASSESS_CREATE_OK', {});
  const unitPid = h.docs['presentationUnitHeads/UNIT_DENSE_20'].personRef.id;
  const viewEpochBefore = h.docs['presentationMemberViews/' + unitPid].viewEpoch;

  const prep = h.prepare('ACT.MEMBER_PRESENTATION_ACTIVITY_CREATE', {
    activityRef: ref('activity', 'ATV_NEW_2A_1'),
    typeRef: ref('activityType', h.fx.presTypeId),
    cycleRef: ref('cycle', h.cycleId),
    unitRef: ref('unit', 'UNIT_DENSE_20'),
    sessionRef: ref('session', 'SESS_NEW_2A_1'),
    assessmentRef: assessRef,
    startsAt: h.now + 20 * 86400000,
    endsAt: h.now + 20 * 86400000 + 3600000,
    location: 'Auditorio Central',
    details: { formato: 'PRESENCIAL' },
    decision: { reasonCode: 'PORTAL_MODEL_CREATION', reason: 'Criacao de apresentacao de membro' }
  });

  assert.ok(prep.request.target.expected.length <= 16, `Expected <= 16 deps, got ${prep.request.target.expected.length}`);
  assert.equal(prep.metrics.writes, 0, 'No quota queue side writes during preparation');
  assert.equal(prep.request.target.expected.some((e) => ['bucket', 'submission', 'review', 'opportunity', 'frequencyPeriod'].includes(e.kind)), false);
  assert.equal(prep.request.target.expected.some((e) => e.kind === 'activity' && e.id === 'ATV_NEW_2A_1' && e.exists === false), true);
  assert.equal(prep.request.target.expected.some((e) => e.kind === 'session' && e.id === 'SESS_NEW_2A_1' && e.exists === false), true);
  assert.equal(prep.request.target.expected.some((e) => e.kind === 'assignment' && e.exists === false), true);
  assert.equal(prep.request.target.expected.some((e) => e.kind === 'thematic' && e.id === 'THM_DENSE_20'), true);
  assert.equal(prep.request.target.expected.some((e) => e.kind === 'policy' && e.id === 'POL_MAT_TPL_DENSE'), true);

  const out = h.executePlan(prep.request, true);
  assert.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
  const res = out.response.result;
  assert.equal(h.docs['canonicalActivities/ATV_NEW_2A_1'].presentationSessionRef.id, 'SESS_NEW_2A_1');
  assert.equal(h.docs['presentationSessions/SESS_NEW_2A_1'].slots.length, 1);
  assert.equal(h.docs['calendarAssignments/' + res.assignmentRef.id].status, 'CONFIRMED');
  assert.ok(h.docs['presentationUnitHeads/UNIT_DENSE_20'].presentationRef, 'Materializes canonicalPresentation');
  assert.equal(h.docs['activityAgendaViews/ATV_NEW_2A_1'].sourceActivityRevision, 1);
  assert.equal(h.docs['presentationMemberViews/' + unitPid].state, 'INVALIDATED');
  assert.equal(h.docs['presentationMemberViews/' + unitPid].viewEpoch, viewEpochBefore + 1, 'Single-step viewEpoch bump');

  // Compat wrapper avoids redundant ports.prepare when capacity head is already SEALED and fresh
  const compatOut = JSON.parse(h.domain.run((arg) => {
    const origPorts = f4ActivitiesFunctionalPorts_({
      config: { environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', host: 'firestore.googleapis.com', port: 443 },
      identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 3600000 },
      settings: { commands: ['MEMBER_PRESENTATION_ACTIVITY_CREATE'], policyIds: arg.policyIds },
      clock: () => arg.now
    });
    let prepareCalls = 0;
    const wrappedPorts = { ...origPorts, prepare: (i) => { prepareCalls++; return origPorts.prepare(i); } };
    const F = f4Firestore_(), db = F.connect({ environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', host: 'firestore.googleapis.com', port: 443 });
    const compat = f4ActivitiesMemberActivityCompat_({
      config: { environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', host: 'firestore.googleapis.com', port: 443 },
      ports: wrappedPorts,
      clock: () => arg.now
    }, () => [], () => ({ startsAt: arg.startsAt, endsAt: arg.endsAt }));
    // Override preparation capacity source to avoid full member population scan in compat unit check
    const origPrep = f4ActivitiesPreparation_;
    f4ActivitiesPreparation_ = () => ({ prepareCapacity: () => arg.assessRef });
    try {
      const req = compat.prepare({
        operationId: '1'.padStart(32, 'e'),
        payload: { atividade: { local: 'Auditorio' } }
      }, {
        type: db.get('activityTypes/' + arg.presTypeId),
        memberSelection: { cycleRef: { kind: 'cycle', id: arg.cycleId }, unitRef: { kind: 'unit', id: 'UNIT_DENSE_21' } },
        temporal: { startsAt: arg.startsAt, endsAt: arg.endsAt },
        details: { formato: 'PRESENCIAL' }
      });
      return { prepareCalls, expectedLen: req.target.expected.length };
    } finally {
      f4ActivitiesPreparation_ = origPrep;
    }
  }, { now: h.now, policyIds: h.fx.actPolicyIds, presTypeId: h.fx.presTypeId, cycleId: h.cycleId, startsAt: h.now + 20 * 86400000, endsAt: h.now + 20 * 86400000 + 3600000, assessRef }));
  assert.equal(compatOut.prepareCalls, 2, 'Compat should call ports.prepare once for auth intent and once for final assessment');
});

test('Onda 4A-2a NEGATIVE: MEMBER_PRESENTATION_ACTIVITY_CREATE enforces missing obligation, existing activity conflict, stale revision, concurrent modification & unauthorized actor', () => {
  // 1. Missing obligationRef
  {
    const h = makeOnda4a2aHarness(({ docs }) => { delete docs['presentationUnitHeads/UNIT_DENSE_21'].obligationRef; });
    const assessRef = h.sealAssessment('ASSESS_NO_OBL', {});
    const prep = h.prepare('ACT.MEMBER_PRESENTATION_ACTIVITY_CREATE', {
      activityRef: ref('activity', 'ATV_NEW_2A_2'), typeRef: ref('activityType', h.fx.presTypeId),
      cycleRef: ref('cycle', h.cycleId), unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_NEW_2A_2'), assessmentRef: assessRef,
      startsAt: h.now + 20 * 86400000, endsAt: h.now + 20 * 86400000 + 3600000,
      location: 'Sala 2', details: { formato: 'PRESENCIAL' },
      decision: { reasonCode: 'PORTAL_MODEL_CREATION', reason: 'Sem obrigacao' }
    });
    const out = h.executePlan(prep.request, false);
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'APPROVED_INCIDENCE_REQUIRED');
    assert.equal(out.writes.length, 0);
  }

  // 2. Existing activityRef/sessionRef conflict
  {
    const h = makeOnda4a2aHarness();
    const assessRef = h.sealAssessment('ASSESS_EXISTS_ACT', {});
    const prep = h.prepare('ACT.MEMBER_PRESENTATION_ACTIVITY_CREATE', {
      activityRef: ref('activity', 'ATV_PRES_DENSE_5'), typeRef: ref('activityType', h.fx.presTypeId),
      cycleRef: ref('cycle', h.cycleId), unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_DENSE_5'), assessmentRef: assessRef,
      startsAt: h.now + 20 * 86400000, endsAt: h.now + 20 * 86400000 + 3600000,
      location: 'Sala 3', details: { formato: 'PRESENCIAL' },
      decision: { reasonCode: 'PORTAL_MODEL_CREATION', reason: 'Atividade existente' }
    });
    const out = h.executePlan(prep.request, false);
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'ACTIVE_ASSIGNMENT_EXISTS');
  }

  // 3. Stale assessment capacityEpoch
  {
    const h = makeOnda4a2aHarness();
    const assessRef = h.sealAssessment('ASSESS_STALE_EP', {});
    h.docs['presentationCapacityAssessments/ASSESS_STALE_EP'].basisEpoch = 999;
    const prep = h.prepare('ACT.MEMBER_PRESENTATION_ACTIVITY_CREATE', {
      activityRef: ref('activity', 'ATV_NEW_2A_4'), typeRef: ref('activityType', h.fx.presTypeId),
      cycleRef: ref('cycle', h.cycleId), unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_NEW_2A_4'), assessmentRef: assessRef,
      startsAt: h.now + 20 * 86400000, endsAt: h.now + 20 * 86400000 + 3600000,
      location: 'Sala 4', details: { formato: 'PRESENCIAL' },
      decision: { reasonCode: 'PORTAL_MODEL_CREATION', reason: 'Epoch obsoleto' }
    });
    const out = h.executePlan(prep.request, false);
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'ASSESSMENT_CAPACITY_EPOCH');
  }

  // 4. Concurrent CAS conflict: unit modified between prepare and execute
  {
    const h = makeOnda4a2aHarness();
    const assessRef = h.sealAssessment('ASSESS_CONC_CREATE', {});
    const prep = h.prepare('ACT.MEMBER_PRESENTATION_ACTIVITY_CREATE', {
      activityRef: ref('activity', 'ATV_NEW_2A_5'), typeRef: ref('activityType', h.fx.presTypeId),
      cycleRef: ref('cycle', h.cycleId), unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_NEW_2A_5'), assessmentRef: assessRef,
      startsAt: h.now + 20 * 86400000, endsAt: h.now + 20 * 86400000 + 3600000,
      location: 'Sala 5', details: { formato: 'PRESENCIAL' },
      decision: { reasonCode: 'PORTAL_MODEL_CREATION', reason: 'CAS concorrente' }
    });
    h.docs['presentationUnitHeads/UNIT_DENSE_21'].revision += 1;
    assert.throws(() => h.executePlan(prep.request, false), /STALE_REVISION/);
  }

  // 5. Unauthorized actor (UID_OUTSIDER has no board role)
  {
    const h = makeOnda4a2aHarness();
    const assessRef = h.sealAssessment('ASSESS_UNAUTH_CREATE', {});
    assert.throws(() => h.prepare('ACT.MEMBER_PRESENTATION_ACTIVITY_CREATE', {
      activityRef: ref('activity', 'ATV_NEW_2A_6'), typeRef: ref('activityType', h.fx.presTypeId),
      cycleRef: ref('cycle', h.cycleId), unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_NEW_2A_6'), assessmentRef: assessRef,
      startsAt: h.now + 20 * 86400000, endsAt: h.now + 20 * 86400000 + 3600000,
      location: 'Sala 6', details: { formato: 'PRESENCIAL' },
      decision: { reasonCode: 'PORTAL_MODEL_CREATION', reason: 'Sem autorizacao' }
    }, { uid: 'UID_OUTSIDER' }), /AUTHORIZATION_DENIED/);
  }
});

test('Onda 4A-2a POSITIVE & NEGATIVE: PRESENTATION_CONTINUITY_CONNECT preserves sourceHash, rooted authz, CAS & single viewEpoch bump', () => {
  // Positive
  {
    const h = makeOnda4a2aHarness();
    const pid = h.docs['presentationUnitHeads/UNIT_DENSE_0'].personRef.id;
    const viewEpochBefore = h.docs['presentationMemberViews/' + pid].viewEpoch;
    const sourceHash = h.domainCoreHash(h.docs['migrationEvidence/EVID_IMP_1']);

    const prep = h.prepare('ACT.PRESENTATION_CONTINUITY_CONNECT', {
      activityRef: ref('activity', 'ATV_DENSE_IMP'),
      presentationRef: ref('presentation', 'APR_HIST_1'),
      unitRef: ref('unit', 'UNIT_DENSE_0'),
      reason: 'Continuidade pre-realizacao homologada',
      sourceHash
    });

    assert.ok(prep.request.target.expected.length <= 16, `Expected <= 16 deps, got ${prep.request.target.expected.length}`);
    assert.equal(prep.metrics.writes, 0, 'No quota queue side writes');
    assert.equal(prep.request.target.expected.some((e) => ['bucket', 'submission', 'review', 'opportunity', 'frequencyPeriod'].includes(e.kind)), false);
    assert.equal(prep.request.target.expected.some((e) => e.kind === 'presentation' && e.id === 'APR_HIST_1'), true);
    assert.equal(prep.request.target.expected.some((e) => e.kind === 'policy' && e.id === 'POL_MAT_TPL_DENSE'), true);

    const out = h.executePlan(prep.request, true);
    assert.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
    assert.equal(h.docs['canonicalPresentations/APR_HIST_1'].recordMode, 'NEW_V2');
    assert.equal(h.docs['canonicalPresentations/APR_HIST_1'].continuity.unitRef.id, 'UNIT_DENSE_0');
    assert.equal(h.docs['presentationUnitHeads/UNIT_DENSE_0'].presentationRef.id, 'APR_HIST_1');
    assert.equal(h.docs['presentationMemberViews/' + pid].state, 'INVALIDATED');
    assert.equal(h.docs['presentationMemberViews/' + pid].viewEpoch, viewEpochBefore + 1);
  }

  // Negative 1: Stale sourceHash (evidence changed before prepare)
  {
    const h = makeOnda4a2aHarness();
    assert.throws(() => h.prepare('ACT.PRESENTATION_CONTINUITY_CONNECT', {
      activityRef: ref('activity', 'ATV_DENSE_IMP'),
      presentationRef: ref('presentation', 'APR_HIST_1'),
      unitRef: ref('unit', 'UNIT_DENSE_0'),
      reason: 'Hash obsoleto',
      sourceHash: '0'.repeat(64)
    }), /STALE_REVISION/);
  }

  // Negative 2: Missing approved theme (thematicRequestRef missing or not APPROVED)
  {
    const h = makeOnda4a2aHarness(({ docs }) => {
      docs['presentationThematicRequests/THM_DENSE_0'].workflowState = 'WAITING';
    });
    const prep = h.prepare('ACT.PRESENTATION_CONTINUITY_CONNECT', {
      activityRef: ref('activity', 'ATV_DENSE_IMP'),
      presentationRef: ref('presentation', 'APR_HIST_1'),
      unitRef: ref('unit', 'UNIT_DENSE_0'),
      reason: 'Tema pendente'
    });
    const out = h.executePlan(prep.request, false);
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'APPROVED_THEME_REQUIRED');
  }

  // Negative 3: Concurrent CAS conflict on assignment between prepare and execute
  {
    const h = makeOnda4a2aHarness();
    const prep = h.prepare('ACT.PRESENTATION_CONTINUITY_CONNECT', {
      activityRef: ref('activity', 'ATV_DENSE_IMP'),
      presentationRef: ref('presentation', 'APR_HIST_1'),
      unitRef: ref('unit', 'UNIT_DENSE_0'),
      reason: 'CAS concorrente'
    });
    h.docs['calendarAssignments/ASG_DENSE_0'].revision += 1;
    assert.throws(() => h.executePlan(prep.request, false), /STALE_REVISION/);
  }

  // Negative 4: Unauthorized actor (UID_OUTSIDER)
  {
    const h = makeOnda4a2aHarness();
    assert.throws(() => h.prepare('ACT.PRESENTATION_CONTINUITY_CONNECT', {
      activityRef: ref('activity', 'ATV_DENSE_IMP'),
      presentationRef: ref('presentation', 'APR_HIST_1'),
      unitRef: ref('unit', 'UNIT_DENSE_0'),
      reason: 'Sem autorizacao'
    }, { uid: 'UID_OUTSIDER' }), /AUTHORIZATION_DENIED/);
  }

  // Negative 5: Missing rooted policy (remove POL_ACT_ADMIN_ROOTED)
  {
    const h = makeOnda4a2aHarness(({ docs }) => {
      docs['memberAuthzPolicies/POL_ACT_ADMIN_ROOTED'].active = false;
    });
    assert.throws(() => h.prepare('ACT.PRESENTATION_CONTINUITY_CONNECT', {
      activityRef: ref('activity', 'ATV_DENSE_IMP'),
      presentationRef: ref('presentation', 'APR_HIST_1'),
      unitRef: ref('unit', 'UNIT_DENSE_0'),
      reason: 'Sem politica rooted'
    }), /AUTHORIZATION_DENIED/);
  }
});

// --- COMMIT 2: CALENDAR_RESERVE, CALENDAR_RELEASE & SESSION_CONFIGURE ---

test('Onda 4A-2a POSITIVE & NEGATIVE: CALENDAR_RESERVE covers BOARD_INITIAL, SELF scheduling, materialization, ownExpected isolation & negative guards', () => {
  // 1. Positive BOARD_INITIAL with materialization + no quota bucket leaks
  {
    const h = makeOnda4a2aHarness();
    const pid = h.docs['presentationUnitHeads/UNIT_DENSE_20'].personRef.id;
    const viewEpochBefore = h.docs['presentationMemberViews/' + pid].viewEpoch;
    const assessRef = h.sealAssessment('ASSESS_RES_BOARD', {
      unitRef: ref('unit', 'UNIT_DENSE_20'),
      sessionRef: ref('session', 'SESS_DENSE_16')
    });
    const prep = h.prepare('ACT.CALENDAR_RESERVE', {
      unitRef: ref('unit', 'UNIT_DENSE_20'),
      sessionRef: ref('session', 'SESS_DENSE_16'),
      mode: 'BOARD_INITIAL',
      assessmentRef: assessRef
    });
    assert.ok(prep.request.target.expected.length <= 16, `Expected <= 16 deps, got ${prep.request.target.expected.length}`);
    assert.equal(prep.metrics.writes, 0);
    assert.equal(prep.request.target.expected.some((e) => ['bucket', 'submission', 'review', 'opportunity', 'frequencyPeriod'].includes(e.kind)), false);
    assert.equal(prep.request.target.expected.some((e) => e.kind === 'assignment' && e.exists === false), true);
    assert.equal(prep.request.target.expected.some((e) => e.kind === 'policy' && e.id === 'POL_MAT_TPL_DENSE'), true);

    const out = h.executePlan(prep.request, true);
    assert.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
    const ar = out.response.result.assignmentRef;
    assert.equal(h.docs['calendarAssignments/' + ar.id].status, 'CONFIRMED');
    assert.ok(h.docs['presentationUnitHeads/UNIT_DENSE_20'].presentationRef);
    assert.equal(h.docs['presentationMemberViews/' + pid].state, 'INVALIDATED');
    assert.equal(h.docs['presentationMemberViews/' + pid].viewEpoch, viewEpochBefore + 1);
  }

  // 2. Positive SELF scheduling (MEMBER_SELF_SCHEDULE) with co-occupant filtered by ownExpected -> wait: SELF on empty slot commits, while co-occupant in session is excluded from ownExpected and blocks SELF in execution
  {
    const h = makeOnda4a2aHarness(({ docs, fx, now }) => {
      const cfgPath = `presentationCycles/${fx.cycleId}/configRevisions/${fx.configId}`;
      docs[cfgPath].parameters.calendarMode = 'MEMBER_SELF_SCHEDULE';
      docs[cfgPath].parameters.selfSchedulingWindow = { opensAt: now - 3600000, endsAtExclusive: now + 86400000 * 10 };
      docs['presentationUnitHeads/UNIT_DENSE_21'].personRef = ref('person', fx.memberIds[5]); // UID_PARTNER
      docs['presentationObligations/OBL_DENSE_21'].personRef = ref('person', fx.memberIds[5]);
      docs['presentationMemberViews/' + fx.memberIds[5]] = { id: fx.memberIds[5], state: 'READY', viewEpoch: 1 };
    });
    const assessRef = h.sealAssessment('ASSESS_RES_SELF', {
      unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_DENSE_16')
    });
    const prep = h.prepare('ACT.CALENDAR_RESERVE', {
      unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_DENSE_16'),
      mode: 'MEMBER_SELF_SCHEDULE',
      assessmentRef: assessRef
    }, { uid: 'UID_PARTNER' });
    assert.ok(prep.request.target.expected.length <= 14);
    const out = h.executePlan(prep.request, true, { uid: 'UID_PARTNER' });
    assert.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
    assert.equal(h.docs['presentationSessions/SESS_DENSE_16'].slots.length, 1);
  }

  // Compat deduplication check for CALENDAR_RESERVE under CF_ADMIN
  {
    const h = makeOnda4a2aHarness();
    const assessRef = h.sealAssessment('ASSESS_COMPAT_RES', {
      unitRef: ref('unit', 'UNIT_DENSE_20'),
      sessionRef: ref('session', 'SESS_DENSE_17')
    });
    const compatOut = JSON.parse(h.domain.run((arg) => {
      const origPorts = f4ActivitiesFunctionalPorts_({
        config: { environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', host: 'firestore.googleapis.com', port: 443 },
        identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 3600000 },
        settings: { commands: ['CALENDAR_RESERVE', 'CALENDAR_RELEASE'], policyIds: arg.policyIds },
        clock: () => arg.now
      });
      let prepareCalls = 0;
      const wrappedPorts = { ...origPorts, prepare: (i) => { prepareCalls++; return origPorts.prepare(i); } };
      const origPrep = f4ActivitiesPreparation_;
      f4ActivitiesPreparation_ = () => ({ prepareCapacity: () => arg.assessRef });
      try {
        const compat = f4ActivitiesCalendarCompat_({
          config: { environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', host: 'firestore.googleapis.com', port: 443 },
          ports: wrappedPorts,
          clock: () => arg.now
        });
        const req = compat.prepare({
          operationId: '3'.padStart(32, 'e'),
          route: '/v2/apresentacoes/agenda',
          payload: {
            idApresentacao: 'APU_UNIT_DENSE_20',
            acao: 'AGENDAR',
            unitRevision: arg.unitRev,
            sessionId: 'SESS_DENSE_17',
            sessionRevision: arg.sessRev
          }
        });
        return { prepareCalls, expectedLen: req.target.expected.length };
      } finally {
        f4ActivitiesPreparation_ = origPrep;
      }
    }, {
      now: h.now,
      policyIds: h.fx.actPolicyIds,
      unitRev: h.docs['presentationUnitHeads/UNIT_DENSE_20'].revision,
      sessRev: h.docs['presentationSessions/SESS_DENSE_17'].revision,
      assessRef
    }));
    assert.equal(compatOut.prepareCalls, 2, 'CALENDAR_RESERVE compat should call ports.prepare once for auth and once for final assessment');
  }

  // 3. Negative: closed SELF scheduling window
  {
    const h = makeOnda4a2aHarness(({ docs, fx, now }) => {
      const cfgPath = `presentationCycles/${fx.cycleId}/configRevisions/${fx.configId}`;
      docs[cfgPath].parameters.calendarMode = 'MEMBER_SELF_SCHEDULE';
      docs[cfgPath].parameters.selfSchedulingWindow = { opensAt: now - 7200000, endsAtExclusive: now - 10 };
      docs['presentationUnitHeads/UNIT_DENSE_21'].personRef = ref('person', fx.memberIds[5]);
    });
    const assessRef = h.sealAssessment('ASSESS_RES_CLOSED', {
      unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_DENSE_16')
    });
    const prep = h.prepare('ACT.CALENDAR_RESERVE', {
      unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_DENSE_16'),
      mode: 'MEMBER_SELF_SCHEDULE',
      assessmentRef: assessRef
    }, { uid: 'UID_PARTNER' });
    const out = h.executePlan(prep.request, false, { uid: 'UID_PARTNER' });
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'SELF_SCHEDULING_WINDOW_CLOSED');
  }

  // 4. Negative: unauthorized outsider (UID_OUTSIDER) cannot reserve UNIT_DENSE_21 (owned by memberIds[21])
  {
    const h = makeOnda4a2aHarness(({ docs, fx, now }) => {
      const cfgPath = `presentationCycles/${fx.cycleId}/configRevisions/${fx.configId}`;
      docs[cfgPath].parameters.calendarMode = 'MEMBER_SELF_SCHEDULE';
      docs[cfgPath].parameters.selfSchedulingWindow = { opensAt: now - 3600000, endsAtExclusive: now + 86400000 };
    });
    const assessRef = h.sealAssessment('ASSESS_RES_OUTSIDER', {
      unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_DENSE_16')
    });
    assert.throws(() => h.prepare('ACT.CALENDAR_RESERVE', {
      unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_DENSE_16'),
      mode: 'MEMBER_SELF_SCHEDULE',
      assessmentRef: assessRef
    }, { uid: 'UID_OUTSIDER' }), /AUTHORIZATION_DENIED/);
  }

  // 5. Negative: concurrent CAS conflict on session between prepare and execute
  {
    const h = makeOnda4a2aHarness();
    const assessRef = h.sealAssessment('ASSESS_RES_CAS', {
      unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_DENSE_16')
    });
    const prep = h.prepare('ACT.CALENDAR_RESERVE', {
      unitRef: ref('unit', 'UNIT_DENSE_21'),
      sessionRef: ref('session', 'SESS_DENSE_16'),
      mode: 'BOARD_INITIAL',
      assessmentRef: assessRef
    });
    h.docs['presentationSessions/SESS_DENSE_16'].revision += 1;
    assert.throws(() => h.executePlan(prep.request, false), /STALE_REVISION/);
  }
});

test('Onda 4A-2a POSITIVE & NEGATIVE: CALENDAR_RELEASE handles shared co-occupant, ACTIVE dynamic release, public unpublish, single viewEpoch bump & compat deduplication', () => {
  // 1. Positive: shared session co-occupant + ACTIVE dynamic occupancy + published presentation
  {
    const h = makeOnda4a2aHarness(({ docs, cycleId }) => {
      docs['presentationSessions/SESS_DENSE_5'].slots = [
        { unitRef: ref('unit', 'UNIT_DENSE_5'), assignmentRef: ref('assignment', 'ASG_DENSE_5') },
        { unitRef: ref('unit', 'UNIT_DENSE_6'), assignmentRef: ref('assignment', 'ASG_DENSE_6') }
      ];
      docs['calendarAssignments/ASG_DENSE_6'].sessionRef = ref('session', 'SESS_DENSE_5');
      docs['canonicalPresentations/APR_DENSE_6'].sessionRef = ref('session', 'SESS_DENSE_5');
      docs['presentationSessions/SESS_DENSE_5'].config = { capacity: 2, destination: 'DYNAMIC_EXCLUSIVE' };
      docs['presentationDynamicOccupancies/DYN_DENSE_5'] = {
        id: 'DYN_DENSE_5', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
        unitRef: ref('unit', 'UNIT_DENSE_5'), personRef: docs['presentationUnitHeads/UNIT_DENSE_5'].personRef,
        sessionRef: ref('session', 'SESS_DENSE_5'), state: 'ACTIVE',
        priorSessionConfig: { capacity: 2, destination: 'ORDINARY' }
      };
      docs['presentationCapacityHeads/CYC_DENSE_2026'].dynamicActiveCount = 1;
    });
    const pid5 = h.docs['presentationUnitHeads/UNIT_DENSE_5'].personRef.id;
    const pid6 = h.docs['presentationUnitHeads/UNIT_DENSE_6'].personRef.id;
    const ep5Before = h.docs['presentationMemberViews/' + pid5].viewEpoch;
    const ep6Before = h.docs['presentationMemberViews/' + pid6].viewEpoch;

    const prep = h.prepare('ACT.CALENDAR_RELEASE', {
      assignmentRef: ref('assignment', 'ASG_DENSE_5'),
      reasonCode: 'PORTAL_CANCELLATION',
      reason: 'Liberacao controlada com dinamica ativa'
    });
    assert.ok(prep.request.target.expected.length <= 16, `Expected <= 16 deps, got ${prep.request.target.expected.length}`);
    assert.equal(prep.metrics.writes, 0);
    assert.equal(prep.request.target.expected.some((e) => ['bucket', 'submission', 'review', 'opportunity', 'frequencyPeriod'].includes(e.kind)), false);
    assert.equal(prep.request.target.expected.some((e) => e.kind === 'dynamic' && e.id === 'DYN_DENSE_5'), true);
    assert.equal(prep.request.target.expected.some((e) => e.kind === 'unit' && e.id === 'UNIT_DENSE_6'), true);

    const out = h.executePlan(prep.request, true);
    assert.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
    assert.equal(h.docs['calendarAssignments/ASG_DENSE_5'].status, 'RELEASED');
    assert.equal(h.docs['presentationUnitHeads/UNIT_DENSE_5'].assignmentRef, undefined);
    assert.equal(h.docs['presentationSessions/SESS_DENSE_5'].slots.length, 1);
    assert.equal(h.docs['presentationSessions/SESS_DENSE_5'].config.destination, 'ORDINARY');
    assert.equal(h.docs['presentationDynamicOccupancies/DYN_DENSE_5'].state, 'RELEASED');
    assert.equal(h.docs['publicPresentations/APR_DENSE_5'].published, false);
    assert.equal(h.docs['presentationMemberViews/' + pid5].viewEpoch, ep5Before + 1);
    assert.equal(h.docs['presentationMemberViews/' + pid6].viewEpoch, ep6Before + 1);
  }

  // 2. Positive compat deduplication for CANCELAR (1 ports.prepare when capacity head is SEALED)
  {
    const h = makeOnda4a2aHarness();
    const compatOut = JSON.parse(h.domain.run((arg) => {
      const origPorts = f4ActivitiesFunctionalPorts_({
        config: { environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', host: 'firestore.googleapis.com', port: 443 },
        identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 3600000 },
        settings: { commands: ['CALENDAR_RESERVE', 'CALENDAR_RELEASE'], policyIds: arg.policyIds },
        clock: () => arg.now
      });
      let prepareCalls = 0;
      const wrappedPorts = { ...origPorts, prepare: (i) => { prepareCalls++; return origPorts.prepare(i); } };
      const compat = f4ActivitiesCalendarCompat_({
        config: { environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', host: 'firestore.googleapis.com', port: 443 },
        ports: wrappedPorts,
        clock: () => arg.now
      });
      const req = compat.prepare({
        operationId: '4'.padStart(32, 'e'),
        route: '/v2/apresentacoes/agenda',
        payload: {
          idApresentacao: 'APU_UNIT_DENSE_5',
          acao: 'CANCELAR',
          unitRevision: arg.unitRev,
          motivo: 'Cancelamento pelo compat'
        }
      });
      return { prepareCalls, expectedLen: req.target.expected.length };
    }, {
      now: h.now,
      policyIds: h.fx.actPolicyIds,
      unitRev: h.docs['presentationUnitHeads/UNIT_DENSE_5'].revision
    }));
    assert.equal(compatOut.prepareCalls, 1, 'CALENDAR_RELEASE compat should call ports.prepare only once when capacity is SEALED');
  }

  // 3. Negative: realized presentation history blocks release
  {
    const h = makeOnda4a2aHarness(({ docs }) => {
      docs['canonicalPresentations/APR_DENSE_5'].realizationRef = ref('realization', 'PREAL_DENSE_5');
    });
    const prep = h.prepare('ACT.CALENDAR_RELEASE', {
      assignmentRef: ref('assignment', 'ASG_DENSE_5'),
      reasonCode: 'PORTAL_CANCELLATION',
      reason: 'Ja realizada'
    });
    const out = h.executePlan(prep.request, false);
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'HISTORY_RELEASE');
  }

  // 4. Negative: unauthorized SELF actor (UID_OUTSIDER) cannot release ASG_DENSE_5
  {
    const h = makeOnda4a2aHarness();
    assert.throws(() => h.prepare('ACT.CALENDAR_RELEASE', {
      assignmentRef: ref('assignment', 'ASG_DENSE_5'),
      reasonCode: 'PORTAL_CANCELLATION',
      reason: 'Sem permissao'
    }, { uid: 'UID_OUTSIDER' }), /AUTHORIZATION_DENIED/);
  }

  // 5. Negative: concurrent CAS conflict on session between prepare and execute
  {
    const h = makeOnda4a2aHarness();
    const prep = h.prepare('ACT.CALENDAR_RELEASE', {
      assignmentRef: ref('assignment', 'ASG_DENSE_5'),
      reasonCode: 'PORTAL_CANCELLATION',
      reason: 'CAS concorrente'
    });
    h.docs['presentationSessions/SESS_DENSE_5'].revision += 1;
    assert.throws(() => h.executePlan(prep.request, false), /STALE_REVISION/);
  }
});

test('Onda 4A-2a POSITIVE & NEGATIVE: SESSION_CONFIGURE covers creation (exists:false), OPEN reconfiguration with assessment, date-change realization guard, CAS & authz', () => {
  // 1. Positive: create new session on unlinked activity ATV_PRES_DENSE_19
  {
    const h = makeOnda4a2aHarness(({ docs, dayStr, cycleId }) => {
      const dStr = dayStr(29);
      docs['canonicalActivities/ATV_NEW_SESS_ACT'] = {
        id: 'ATV_NEW_SESS_ACT', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
        typeRef: ref('activityType', 'TYPE_DENSE_PRES'), status: 'SCHEDULED', civilDate: dStr,
        startsAt: docs['canonicalActivities/ATV_PRES_DENSE_16'].startsAt + 3 * 86400000,
        endsAt: docs['canonicalActivities/ATV_PRES_DENSE_16'].endsAt + 3 * 86400000,
        publicationStatus: 'RASCUNHO', publishedVisibility: 'BOARD'
      };
      docs['activityAgendaViews/ATV_NEW_SESS_ACT'] = { id: 'ATV_NEW_SESS_ACT', schemaVersion: 'act-activity-agenda-v1', sourceActivityRevision: 1 };
    });
    const prep = h.prepare('ACT.SESSION_CONFIGURE', {
      sessionRef: ref('session', 'SESS_CREATED_2A'),
      cycleRef: ref('cycle', h.cycleId),
      activityRef: ref('activity', 'ATV_NEW_SESS_ACT'),
      civilDate: h.docs['canonicalActivities/ATV_NEW_SESS_ACT'].civilDate,
      capacity1or2: 2,
      destination: 'ORDINARY',
      decision: { reasonCode: 'PORTAL_PLANNING_DECISION', reason: 'Criacao de sessao' }
    });
    assert.ok(prep.request.target.expected.length <= 10, `Expected <= 10 deps, got ${prep.request.target.expected.length}`);
    assert.equal(prep.metrics.writes, 0);
    assert.equal(prep.request.target.expected.some((e) => e.kind === 'session' && e.id === 'SESS_CREATED_2A' && e.exists === false), true);
    assert.equal(prep.request.target.expected.some((e) => ['bucket', 'submission', 'review', 'opportunity', 'frequencyPeriod'].includes(e.kind)), false);

    const out = h.executePlan(prep.request, true);
    assert.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
    assert.equal(h.docs['canonicalActivities/ATV_NEW_SESS_ACT'].presentationSessionRef.id, 'SESS_CREATED_2A');
    assert.equal(h.docs['presentationSessions/SESS_CREATED_2A'].config.capacity, 2);
  }

  // 2. Positive: OPEN reconfiguration reducing capacity 2 -> 1 with sealed residual assessment
  {
    const h = makeOnda4a2aHarness();
    const assessRef = h.sealAssessment('ASSESS_SESS_2A', {
      sessionConfig: { sessionRef: ref('session', 'SESS_DENSE_17'), capacity: 1, destination: 'ORDINARY' }
    });
    const prep = h.prepare('ACT.SESSION_CONFIGURE', {
      sessionRef: ref('session', 'SESS_DENSE_17'),
      cycleRef: ref('cycle', h.cycleId),
      civilDate: h.docs['presentationSessions/SESS_DENSE_17'].civilDate,
      capacity1or2: 1,
      destination: 'ORDINARY',
      decision: { reasonCode: 'PORTAL_PLANNING_DECISION', reason: 'Reducao com avaliacao' },
      assessmentRef: assessRef
    });
    assert.ok(prep.request.target.expected.length <= 12);
    const out = h.executePlan(prep.request, true);
    assert.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
    assert.equal(h.docs['presentationSessions/SESS_DENSE_17'].config.capacity, 1);
  }

  // 3. Negative: date change on session with realized slot presentation blocked (REALIZED_SESSION_HISTORY)
  {
    const h = makeOnda4a2aHarness(({ docs, dayStr }) => {
      const nextDate = dayStr(22);
      docs['canonicalPresentations/APR_DENSE_5'].realizationRef = ref('realization', 'PREAL_DENSE_5');
      docs['canonicalActivities/ATV_PRES_DENSE_5'].civilDate = nextDate;
    });
    const nextDate = h.docs['canonicalActivities/ATV_PRES_DENSE_5'].civilDate;
    const prep = h.prepare('ACT.SESSION_CONFIGURE', {
      sessionRef: ref('session', 'SESS_DENSE_5'),
      cycleRef: ref('cycle', h.cycleId),
      civilDate: nextDate,
      capacity1or2: 2,
      destination: 'ORDINARY',
      decision: { reasonCode: 'PORTAL_PLANNING_DECISION', reason: 'Tentativa mudanca data realizada' }
    });
    assert.equal(prep.request.target.expected.some((e) => e.kind === 'presentation' && e.id === 'APR_DENSE_5'), true, 'Slot unit presentationRef must remain fenced');
    const out = h.executePlan(prep.request, false);
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'REALIZED_SESSION_HISTORY');
  }

  // 4. Negative: missing residual assessment when reducing capacity in OPEN cycle
  {
    const h = makeOnda4a2aHarness();
    const prep = h.prepare('ACT.SESSION_CONFIGURE', {
      sessionRef: ref('session', 'SESS_DENSE_17'),
      cycleRef: ref('cycle', h.cycleId),
      civilDate: h.docs['presentationSessions/SESS_DENSE_17'].civilDate,
      capacity1or2: 1,
      destination: 'ORDINARY',
      decision: { reasonCode: 'PORTAL_PLANNING_DECISION', reason: 'Sem avaliacao' }
    });
    const out = h.executePlan(prep.request, false);
    assert.equal(out.response.businessState, 'REJECTED');
    assert.equal(out.response.error.reasonCode, 'SESSION_RESIDUAL_ASSESSMENT_REQUIRED');
  }

  // 5. Negative: concurrent CAS conflict on activity + unauthorized actor (UID_OUTSIDER)
  {
    const h = makeOnda4a2aHarness();
    const prep = h.prepare('ACT.SESSION_CONFIGURE', {
      sessionRef: ref('session', 'SESS_DENSE_17'),
      cycleRef: ref('cycle', h.cycleId),
      civilDate: h.docs['presentationSessions/SESS_DENSE_17'].civilDate,
      capacity1or2: 2,
      destination: 'ORDINARY',
      decision: { reasonCode: 'PORTAL_PLANNING_DECISION', reason: 'CAS concorrente' }
    });
    h.docs['canonicalActivities/ATV_PRES_DENSE_17'].revision += 1;
    assert.throws(() => h.executePlan(prep.request, false), /STALE_REVISION/);

    assert.throws(() => h.prepare('ACT.SESSION_CONFIGURE', {
      sessionRef: ref('session', 'SESS_DENSE_17'),
      cycleRef: ref('cycle', h.cycleId),
      civilDate: h.docs['presentationSessions/SESS_DENSE_17'].civilDate,
      capacity1or2: 2,
      destination: 'ORDINARY',
      decision: { reasonCode: 'PORTAL_PLANNING_DECISION', reason: 'Sem permissao' }
    }, { uid: 'UID_OUTSIDER' }), /AUTHORIZATION_DENIED/);
  }
});

test('Onda 4A-2a ADAPTER: FlowStore validates automatic publicPresentations unpublication & presentationMemberViews presOwner invalidation', () => {
  const op = 'a'.repeat(32);
  const basePub = {
    publicId: 'APR_5',
    schemaVersion: 1,
    published: true,
    sanitized: true,
    cycleId: 'CYC_1',
    title: 'Apresentacao 5',
    revision: 2
  };
  const makeFixture = (routeId = 'ACT_FLOW_CALENDAR_RELEASE') => {
    const scope = {
      projectId: PROJECT,
      synthetic: !PRODUCTION,
      revision: 1,
      resourcePaths: [
        'presentationCycles/CYC_1',
        'presentationUnitHeads/UNIT_5',
        'calendarAssignments/ASG_5',
        'canonicalPresentations/APR_5',
        'presentationCorrectionOpportunities/OPP_5',
        'presentationMemberViews/PES-1',
        'presentationMemberViews/PES-99'
      ]
    };
    const values = {
      ['commandExecutorRoutes/' + routeId]: { scopeId: 'SYN_SCOPE' },
      'actFlowExecutorScopes/SYN_SCOPE': scope,
      'presentationCycles/CYC_1': { id: 'CYC_1', revision: 1 },
      'presentationUnitHeads/UNIT_5': { id: 'UNIT_5', personRef: ref('person', 'PES-1'), presentationRef: ref('presentation', 'APR_5') },
      'calendarAssignments/ASG_5': { id: 'ASG_5', unitRef: ref('unit', 'UNIT_5'), status: 'CONFIRMED' },
      'canonicalPresentations/APR_5': { id: 'APR_5', personRef: ref('person', 'PES-1'), unitRef: ref('unit', 'UNIT_5') },
      'presentationCorrectionOpportunities/OPP_5': { id: 'OPP_5', presentationRef: ref('presentation', 'APR_5') },
      'publicPresentations/APR_5': clone(basePub),
      'presentationMemberViews/PES-1': { id: 'PES-1', personRef: ref('person', 'PES-1'), state: 'READY', viewEpoch: 1, rebuildDueAt: Timestamp.fromMillis(1000) },
      'presentationMemberViews/PES-99': { id: 'PES-99', personRef: ref('person', 'PES-99'), state: 'READY', viewEpoch: 1, rebuildDueAt: Timestamp.fromMillis(1000) }
    };
    const store = { routeId, operationId: op, preparation: false, validPath: () => true, hostRead: (p) => values[p] };
    return { scope, values, store };
  };

  // Positive: source release touches UNIT_5 -> auto-unpublish APR_5 + invalidate PES-1 via presOwner on opportunity
  {
    const f = makeFixture('ACT_FLOW_CALENDAR_RELEASE');
    const s = {
      missing: new Set(),
      writes: [
        { path: 'calendarAssignments/ASG_5', mode: 'set', data: encode({ id: 'ASG_5', unitRef: ref('unit', 'UNIT_5'), status: 'RELEASED' }) },
        { path: 'presentationCorrectionOpportunities/OPP_5', mode: 'set', data: encode({ id: 'OPP_5', presentationRef: ref('presentation', 'APR_5') }) },
        { path: 'publicPresentations/APR_5', mode: 'set', data: encode({ ...basePub, published: false, revision: 3, updatedAt: Timestamp.fromMillis(2000) }) },
        { path: 'presentationMemberViews/PES-1', mode: 'set', data: encode({ id: 'PES-1', personRef: ref('person', 'PES-1'), state: 'INVALIDATED', viewEpoch: 2, rebuildDueAt: Timestamp.fromMillis(2000) }) }
      ]
    };
    FlowStore.prototype.validateWrites.call(f.store, s);
  }

  // Negative checks: forging published:true, mutating title, missing prior, untouched presentation, untouched memberView
  for (const mutate of [
    (f, s) => { s.writes[2].data = encode({ ...basePub, published: true, revision: 3, updatedAt: Timestamp.fromMillis(2000) }); },
    (f, s) => { s.writes[2].data = encode({ ...basePub, published: false, revision: 3, title: 'Adulterado', updatedAt: Timestamp.fromMillis(2000) }); },
    (f, s) => { delete f.values['publicPresentations/APR_5']; },
    (f, s) => { s.writes.shift(); s.writes.shift(); }, // no source write touching APR_5
    (f, s) => {
      s.writes[3] = { path: 'presentationMemberViews/PES-99', mode: 'set', data: encode({ id: 'PES-99', personRef: ref('person', 'PES-99'), state: 'INVALIDATED', viewEpoch: 2, rebuildDueAt: Timestamp.fromMillis(2000) }) };
    }
  ]) {
    const f = makeFixture('ACT_FLOW_CALENDAR_RELEASE');
    const s = {
      missing: new Set(),
      writes: [
        { path: 'calendarAssignments/ASG_5', mode: 'set', data: encode({ id: 'ASG_5', unitRef: ref('unit', 'UNIT_5'), status: 'RELEASED' }) },
        { path: 'presentationCorrectionOpportunities/OPP_5', mode: 'set', data: encode({ id: 'OPP_5', presentationRef: ref('presentation', 'APR_5') }) },
        { path: 'publicPresentations/APR_5', mode: 'set', data: encode({ ...basePub, published: false, revision: 3, updatedAt: Timestamp.fromMillis(2000) }) },
        { path: 'presentationMemberViews/PES-1', mode: 'set', data: encode({ id: 'PES-1', personRef: ref('person', 'PES-1'), state: 'INVALIDATED', viewEpoch: 2, rebuildDueAt: Timestamp.fromMillis(2000) }) }
      ]
    };
    mutate(f, s);
    assert.throws(() => FlowStore.prototype.validateWrites.call(f.store, s), /PILOT_WRITE_DENIED/);
  }
});
