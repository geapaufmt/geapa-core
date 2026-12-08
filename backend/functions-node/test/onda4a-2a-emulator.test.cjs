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
const { execFileSync } = require('node:child_process');
const { Firestore, Timestamp } = require('@google-cloud/firestore');

const { execute } = require('../src/executor.cjs');
const { createDomain } = require('../src/domain.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { PROJECT, DEMO, EXECUTOR } = require('../src/environment.cjs');

const clone = (v) => (v === undefined ? undefined : decode(encode(v)));
const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const opId = () => crypto.randomBytes(16).toString('hex');

const helperDomain = createDomain(() => { throw Error('UNEXPECTED_IO'); });
function domainHash(value) {
  return JSON.parse(helperDomain.run((v) => f4ActivitiesModel_().hash(v), value));
}
function domainCoreHash(value) {
  return JSON.parse(helperDomain.run((v) => f4Core_().hash(f4Firestore_().encode(v)), value));
}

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
  const outsiderPid = fx.memberIds[7];
  const unit20Pid = fx.memberIds[20];
  const unit22Pid = fx.memberIds[22];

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
  docs[cfgPath].parameters.reorganizationWindow = { opensAt: now - 3600000, endsAtExclusive: now + 86400000 * 30 };
  docs[cfgPath].parameters.ordinaryMaterialRequirementRef = ref('policy', 'POL_MAT_TPL_DENSE');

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
  docs['presentationPolicyReferences/EIXO_DENSE'] = {
    id: 'EIXO_DENSE', revision: 1, active: true, approved: true,
    usage: 'THEMATIC_AXIS', label: 'Eixo Sintetico Emulador'
  };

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

  if (docs['activityAttendanceRegistry/current'] && !docs['activityAttendanceRegistry/current'].createdAt) {
    docs['activityAttendanceRegistry/current'].createdAt = Timestamp.fromMillis(now - 86400000);
  }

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
    docs['activityAgendaViews/' + actId] = { id: actId, schemaVersion: 'act-activity-agenda-v1', sourceActivityRevision: 2 };
  }

  // Pair 5 (admin) & 6 (partner) co-occupants on SESS_DENSE_16 with ACTIVE dynamic on UNIT_DENSE_5 for CALENDAR_RELEASE
  docs['presentationSessions/SESS_DENSE_16'].civilDate = dayStr(25);
  docs['presentationSessions/SESS_DENSE_16'].activityRef = ref('activity', 'ATV_PRES_DENSE_16');
  docs['presentationSessions/SESS_DENSE_16'].config = { capacity: 2, destination: 'DYNAMIC_EXCLUSIVE' };
  docs['presentationSessions/SESS_DENSE_16'].slots = [
    { unitRef: ref('unit', 'UNIT_DENSE_5'), assignmentRef: ref('assignment', 'ASG_DENSE_5') },
    { unitRef: ref('unit', 'UNIT_DENSE_6'), assignmentRef: ref('assignment', 'ASG_DENSE_6') }
  ];
  docs['presentationSessions/SESS_DENSE_16'].compositionRevision = 1;
  docs['presentationSessions/SESS_DENSE_16'].configRevision = 1;
  docs['canonicalActivities/ATV_PRES_DENSE_16'].civilDate = dayStr(25);
  docs['canonicalActivities/ATV_PRES_DENSE_16'].status = 'SCHEDULED';
  docs['activityAgendaViews/ATV_PRES_DENSE_16'] = { id: 'ATV_PRES_DENSE_16', schemaVersion: 'act-activity-agenda-v1', sourceActivityRevision: 2 };
  for (const [i, pid] of [[5, adminPid], [6, partnerPid]]) {
    docs['presentationUnitHeads/UNIT_DENSE_' + i].personRef = ref('person', pid);
    docs['calendarAssignments/ASG_DENSE_' + i].personRef = ref('person', pid);
    docs['calendarAssignments/ASG_DENSE_' + i].sessionRef = ref('session', 'SESS_DENSE_16');
    docs['canonicalPresentations/APR_DENSE_' + i].personRef = ref('person', pid);
    docs['canonicalPresentations/APR_DENSE_' + i].sessionRef = ref('session', 'SESS_DENSE_16');
    docs['presentationThematicRequests/THM_DENSE_' + i].personRef = ref('person', pid);
    docs['presentationObligations/OBL_DENSE_' + i].personRef = ref('person', pid);
  }
  docs['presentationDynamicOccupancies/DYN_DENSE_5'] = {
    id: 'DYN_DENSE_5', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    unitRef: ref('unit', 'UNIT_DENSE_5'), personRef: ref('person', adminPid),
    sessionRef: ref('session', 'SESS_DENSE_16'), state: 'ACTIVE',
    priorSessionConfig: { capacity: 2, destination: 'ORDINARY' }
  };
  docs['presentationCapacityHeads/' + cycleId].dynamicActiveCount = 1;

  for (let i = 17; i <= 19; i++) {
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
    docs['activityAgendaViews/' + actId] = { id: actId, schemaVersion: 'act-activity-agenda-v1', sourceActivityRevision: 2 };
  }

  // Unlinked scheduled activity for SESSION_CONFIGURE new session creation
  const newSessDate = dayStr(35);
  docs['canonicalActivities/ATV_EMU_NEW_SESS'] = {
    id: 'ATV_EMU_NEW_SESS', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    typeRef: ref('activityType', fx.presTypeId), status: 'SCHEDULED', civilDate: newSessDate,
    startsAt: now + 35 * 86400000, endsAt: now + 35 * 86400000 + 3600000,
    publicationStatus: 'RASCUNHO', publishedVisibility: 'BOARD'
  };
  docs['activityAgendaViews/ATV_EMU_NEW_SESS'] = { id: 'ATV_EMU_NEW_SESS', schemaVersion: 'act-activity-agenda-v1', sourceActivityRevision: 1 };

  // Units 20, 21 (UID_PARTNER), 22 for BOARD RESERVE, SELF RESERVE & MEMBER_PRESENTATION_ACTIVITY_CREATE
  docs['presentationObligations/OBL_DENSE_20'] = {
    id: 'OBL_DENSE_20', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    personRef: ref('person', unit20Pid), unitRef: ref('unit', 'UNIT_DENSE_20'),
    incidenceState: 'INCIDENT', result: 'PENDING'
  };
  docs['presentationUnitHeads/UNIT_DENSE_20'].obligationRef = ref('obligation', 'OBL_DENSE_20');
  docs['presentationUnitHeads/UNIT_DENSE_20'].thematicRequestRef = ref('thematic', 'THM_DENSE_20');
  docs['presentationThematicRequests/THM_DENSE_20'] = {
    id: 'THM_DENSE_20', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    unitRef: ref('unit', 'UNIT_DENSE_20'), personRef: ref('person', unit20Pid),
    principalAxisRef: ref('policy', 'EIXO_DENSE'), workflowState: 'APPROVED',
    submittedRevisionRef: { kind: 'thematicRevision', id: 'THM_DENSE_20', number: 1 },
    acceptedRevisionRef: { kind: 'thematicRevision', id: 'THM_DENSE_20', number: 1 },
    priorityBasis: { completeAt: now - 5000 }
  };

  docs['presentationObligations/OBL_DENSE_21'] = {
    id: 'OBL_DENSE_21', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    personRef: ref('person', partnerPid), unitRef: ref('unit', 'UNIT_DENSE_21'),
    incidenceState: 'INCIDENT', result: 'PENDING'
  };
  docs['presentationUnitHeads/UNIT_DENSE_21'].personRef = ref('person', partnerPid);
  docs['presentationUnitHeads/UNIT_DENSE_21'].obligationRef = ref('obligation', 'OBL_DENSE_21');

  docs['presentationObligations/OBL_DENSE_22'] = {
    id: 'OBL_DENSE_22', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    personRef: ref('person', unit22Pid), unitRef: ref('unit', 'UNIT_DENSE_22'),
    incidenceState: 'INCIDENT', result: 'PENDING'
  };
  docs['presentationUnitHeads/UNIT_DENSE_22'].obligationRef = ref('obligation', 'OBL_DENSE_22');
  docs['presentationUnitHeads/UNIT_DENSE_22'].thematicRequestRef = ref('thematic', 'THM_DENSE_22');
  docs['presentationThematicRequests/THM_DENSE_22'] = {
    id: 'THM_DENSE_22', revision: 1, recordMode: 'NEW_V2', cycleRef: ref('cycle', cycleId),
    unitRef: ref('unit', 'UNIT_DENSE_22'), personRef: ref('person', unit22Pid),
    principalAxisRef: ref('policy', 'EIXO_DENSE'), workflowState: 'APPROVED',
    submittedRevisionRef: { kind: 'thematicRevision', id: 'THM_DENSE_22', number: 1 },
    acceptedRevisionRef: { kind: 'thematicRevision', id: 'THM_DENSE_22', number: 1 },
    priorityBasis: { completeAt: now - 5000 }
  };

  // Continuity setup on UNIT_DENSE_0 + ATV_DENSE_IMP + APR_HIST_1 + SESS_DENSE_0
  const contDate = dayStr(40);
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
    startsAt: now + 40 * 86400000, endsAt: now + 40 * 86400000 + 3600000,
    personRef: ref('person', adminPid),
    presentationSessionRef: ref('session', 'SESS_DENSE_0'),
    promotion: { fromMode: 'HISTORICAL_PARTIAL', operationId: 'f'.repeat(32) },
    historicalPresentationRefs: [ref('presentation', 'APR_HIST_1')],
    administrativeReview: { state: 'APPROVED', cycleRef: ref('cycle', cycleId) }
  };
  docs['canonicalPresentations/APR_HIST_1'] = {
    id: 'APR_HIST_1', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
    cycleRef: ref('cycle', cycleId),
    personRef: { resolution: 'RESOLVED', ref: ref('person', adminPid) },
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV_DENSE_IMP') },
    provenanceHead: ref('evidence', 'EVID_IMP_1'),
    evidenceScope: ['EVID_IMP_1']
  };

  // Authz & identities for UID_PARTNER and UID_OUTSIDER + member views
  const startMs = now - 86400000 * 30;
  const endMs = now + 86400000 * 180;
  for (const pid of [adminPid, partnerPid, outsiderPid, unit20Pid, unit22Pid]) {
    docs['memberCurrentStates/' + pid].startsAt = Timestamp.fromMillis(startMs);
    docs['memberCurrentStates/' + pid].validUntil = Timestamp.fromMillis(endMs);
    docs['memberCurrentStates/' + pid].asOf = Timestamp.fromMillis(now - 1000);
    docs['presentationMemberViews/' + pid] = {
      id: pid, personRef: ref('person', pid), cycleRef: ref('cycle', cycleId),
      state: 'READY', viewEpoch: 1, sourceMemberRevision: 1, revision: 1
    };
  }
  for (const [uid, pid] of [['UID_PARTNER', partnerPid], ['UID_OUTSIDER', outsiderPid]]) {
    docs['memberAuthBindings/' + uid] = {
      ...clone(docs['memberAuthBindings/CF_ADMIN']),
      id: uid, uid, idPessoa: pid, revision: 1, bindingVersion: 1, sourceRevision: 1
    };
    docs['portalUsers/' + uid] = decode(JSON.parse(helperDomain.run((arg) => {
      const M = f4MemberRepository_();
      return codec.encode(M.bindingView(codec.decode(arg.b), codec.decode(arg.p)));
    }, { b: encode(docs['memberAuthBindings/' + uid]), p: encode(docs['memberIdentities/' + pid]) })));
  }

  docs['memberFunctions/VIG-001'].startDate = dayStr(-30);
  docs['memberFunctions/VIG-001'].endDatePlanned = dayStr(365);
  docs['memberFunctions/VIG-PRES'].startDate = dayStr(-30);
  docs['memberFunctions/VIG-PRES'].endDatePlanned = dayStr(365);
  for (const key of ['POL_ACT_ADMIN_PRES', 'POL_ACT_PRES_PRES', 'POL_ACT_ADMIN_ROOTED', 'POL_ACT_SELF_PRES']) {
    docs['memberAuthzPolicies/' + key].issuedAt = Timestamp.fromMillis(startMs);
    docs['memberAuthzPolicies/' + key].expiresAt = Timestamp.fromMillis(endMs);
  }
  for (const key of ['POL_ACT_ADMIN_PRES', 'POL_ACT_PRES_PRES']) {
    docs['memberAuthzPolicies/' + key].targets.allowedPersons = Array.from(
      new Set([...(docs['memberAuthzPolicies/' + key].targets.allowedPersons || []), adminPid, partnerPid, unit20Pid, unit22Pid])
    );
  }

  const flowCommands = [
    'MEMBER_PRESENTATION_ACTIVITY_CREATE',
    'PRESENTATION_CONTINUITY_CONNECT',
    'CALENDAR_RESERVE',
    'CALENDAR_RELEASE',
    'SESSION_CONFIGURE'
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
    actorUids: ['CF_ADMIN', 'UID_PARTNER', 'UID_OUTSIDER'],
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
    actorUids: ['CF_ADMIN', 'UID_PARTNER', 'UID_OUTSIDER'],
    scopeIds: ['SYN_ONDA4A2A'],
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
      scopeId: 'SYN_ONDA4A2A',
      executor: EXECUTOR,
      state: 'ACTIVE',
      epoch: 1,
      revision: 1,
      actorUids: ['CF_ADMIN', 'UID_PARTNER', 'UID_OUTSIDER'],
      operationIds: [],
      maxOperations: 80,
      startsAt: now - 1000,
      expiresAt: now + 3600000
    };
  }

  docs['actFlowExecutorScopes/SYN_ONDA4A2A'] = {
    schemaVersion: 'act-flow-executor-scope-v1',
    id: 'SYN_ONDA4A2A',
    projectId: PROJECT,
    synthetic: true,
    revision: 1,
    operational: {
      schemaVersion: 'act-cycle-boundary-v1',
      cycleIds: [cycleId],
      readOnlyPaths: [
        'presentationPolicyReferences/POL_CYCLE_DENSE',
        'presentationPolicyReferences/POL_MAT_TPL_DENSE',
        'presentationPolicyReferences/POL_UPLOAD_DENSE',
        'presentationPolicyReferences/EIXO_DENSE',
        'activityTypes/' + fx.presTypeId,
        'activityPolicies/' + fx.attPolId,
        'presentationCapacityHeads/registry',
        'activityAttendanceRegistry/current'
      ],
      commands: flowCommands.map((c) => 'ACT.' + c)
    },
    resourcePaths: [
      'presentationCycles/' + cycleId,
      'canonicalActivities/ATV_DENSE_IMP',
      'canonicalPresentations/APR_HIST_1',
      'presentationUnitHeads/UNIT_DENSE_0',
      'presentationUnitHeads/UNIT_DENSE_5',
      'presentationUnitHeads/UNIT_DENSE_6',
      'presentationUnitHeads/UNIT_DENSE_20',
      'presentationUnitHeads/UNIT_DENSE_21',
      'presentationUnitHeads/UNIT_DENSE_22',
      'presentationMemberViews/' + adminPid,
      'presentationMemberViews/' + partnerPid,
      'presentationMemberViews/' + unit20Pid,
      'presentationMemberViews/' + unit22Pid
    ]
  };

  return { fx, docs, cycleId, now, adminPid, partnerPid, unit20Pid, unit22Pid };
}

async function sealAssessment(db, cycleId, configRef, id, proposedChange, now) {
  const head = (await db.doc('presentationCapacityHeads/' + cycleId).get()).data();
  const reg = (await db.doc('presentationCapacityHeads/registry').get()).data();
  await db.doc('presentationCapacityAssessments/' + id).set({
    id,
    revision: 1,
    recordMode: 'NEW_V2',
    schemaVersion: 'act-incidence-coverage-v1',
    state: 'SEALED',
    complete: true,
    approved: true,
    items: [],
    digest: domainHash([]),
    sourceCoverageComplete: true,
    preservesAcquiredRights: true,
    feasible: true,
    cycleRef: ref('cycle', cycleId),
    configRef,
    membersEpoch: reg.membersEpoch,
    cycleRegistryEpoch: reg.cycleRegistryEpoch,
    basisEpoch: head.capacityEpoch,
    proposedChange,
    proposedChangeDigest: domainHash(proposedChange),
    validUntil: now + 86400000
  });
  return ref('assessment', id);
}

test('Onda 4A-2a Firestore Emulator: all 5 commands end-to-end, viewEpoch dedup, LOST_RESPONSE, replay, CAS & M13 revocation', {
  skip: process.env.GEAPA_ONDA4A_EMULATOR_TEST !== '1'
}, async (t) => {
  const db = new Firestore({ projectId: DEMO });
  let revokedUids = new Set();
  const makeAuth = (uid) => ({
    verifyIdToken: async () => {
      if (revokedUids.has(uid)) throw Object.assign(Error('Firebase ID token has been revoked.'), { code: 'auth/id-token-revoked' });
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
    const built = buildEmulatorDocs();
    const entries = Object.entries(built.docs);
    for (let i = 0; i < entries.length; i += 400) {
      const b = db.batch();
      for (const [p, v] of entries.slice(i, i + 400)) b.set(db.doc(p), v);
      await b.commit();
    }
    return built;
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
    await t.test('All 5 commands commit atomically with single-step viewEpoch invalidations, receipts & ledger', async () => {
      const { fx, cycleId, now, adminPid, partnerPid, unit20Pid, unit22Pid } = await seed();
      const configRef = ref('config', fx.configId, cycleId);

      // 1. SESSION_CONFIGURE (create new session on ATV_EMU_NEW_SESS + reconfigure SESS_DENSE_17 with assessment)
      const sessCreatePrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.SESSION_CONFIGURE',
        payload: {
          sessionRef: ref('session', 'SESS_EMU_CREATED'),
          cycleRef: ref('cycle', cycleId),
          activityRef: ref('activity', 'ATV_EMU_NEW_SESS'),
          civilDate: (await db.doc('canonicalActivities/ATV_EMU_NEW_SESS').get()).data().civilDate,
          capacity1or2: 2,
          destination: 'ORDINARY',
          decision: { reasonCode: 'PORTAL_PLANNING_DECISION', reason: 'Criacao sessao emulador' }
        }
      });
      assert.ok(sessCreatePrep.request.target.expected.length <= 16);
      const sessCreateExec = await runFlow('execute', sessCreatePrep.request);
      assert.equal(sessCreateExec.result.state, 'COMPLETED', JSON.stringify(sessCreateExec.result));
      assert.equal((await db.doc('canonicalActivities/ATV_EMU_NEW_SESS').get()).data().presentationSessionRef.id, 'SESS_EMU_CREATED');

      const assessSessRef = await sealAssessment(db, cycleId, configRef, 'ASSESS_EMU_SESS', {
        sessionConfig: { sessionRef: ref('session', 'SESS_DENSE_17'), capacity: 1, destination: 'ORDINARY' }
      }, now);
      const sessReconfPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.SESSION_CONFIGURE',
        payload: {
          sessionRef: ref('session', 'SESS_DENSE_17'),
          cycleRef: ref('cycle', cycleId),
          civilDate: (await db.doc('presentationSessions/SESS_DENSE_17').get()).data().civilDate,
          capacity1or2: 1,
          destination: 'ORDINARY',
          decision: { reasonCode: 'PORTAL_PLANNING_DECISION', reason: 'Reducao sessao emulador' },
          assessmentRef: assessSessRef
        }
      });
      assert.ok(sessReconfPrep.request.target.expected.length <= 16);
      const sessReconfExec = await runFlow('execute', sessReconfPrep.request);
      assert.equal(sessReconfExec.result.state, 'COMPLETED', JSON.stringify(sessReconfExec.result));
      assert.equal((await db.doc('presentationSessions/SESS_DENSE_17').get()).data().config.capacity, 1);

      // 2. CALENDAR_RESERVE (BOARD_INITIAL with materialization on UNIT_DENSE_20 -> SESS_DENSE_17)
      const assessResBoard = await sealAssessment(db, cycleId, configRef, 'ASSESS_EMU_RES_B', {
        unitRef: ref('unit', 'UNIT_DENSE_20'),
        sessionRef: ref('session', 'SESS_DENSE_17')
      }, now);
      const resBoardPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_RESERVE',
        payload: {
          unitRef: ref('unit', 'UNIT_DENSE_20'),
          sessionRef: ref('session', 'SESS_DENSE_17'),
          mode: 'BOARD_INITIAL',
          assessmentRef: assessResBoard
        }
      });
      assert.ok(resBoardPrep.request.target.expected.length <= 16);
      const resBoardExec = await runFlow('execute', resBoardPrep.request);
      assert.equal(resBoardExec.result.state, 'COMPLETED', JSON.stringify(resBoardExec.result));
      assert.ok((await db.doc('presentationUnitHeads/UNIT_DENSE_20').get()).data().presentationRef);
      const v20 = (await db.doc('presentationMemberViews/' + unit20Pid).get()).data();
      assert.equal(v20.state, 'INVALIDATED');
      assert.equal(v20.viewEpoch, 2);

      // 3. CALENDAR_RESERVE (SELF mode as UID_PARTNER on UNIT_DENSE_21 -> SESS_DENSE_18)
      const cfgDoc = (await db.doc(`presentationCycles/${cycleId}/configRevisions/${fx.configId}`).get()).data();
      await db.doc(`presentationCycles/${cycleId}/configRevisions/${fx.configId}`).update({
        'parameters.calendarMode': 'MEMBER_SELF_SCHEDULE',
        'parameters.selfSchedulingWindow': { opensAt: now - 3600000, endsAtExclusive: now + 86400000 * 10 }
      });
      const assessResSelf = await sealAssessment(db, cycleId, configRef, 'ASSESS_EMU_RES_S', {
        unitRef: ref('unit', 'UNIT_DENSE_21'),
        sessionRef: ref('session', 'SESS_DENSE_18')
      }, now);
      const resSelfPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_RESERVE',
        payload: {
          unitRef: ref('unit', 'UNIT_DENSE_21'),
          sessionRef: ref('session', 'SESS_DENSE_18'),
          mode: 'MEMBER_SELF_SCHEDULE',
          assessmentRef: assessResSelf
        }
      }, 'UID_PARTNER');
      assert.ok(resSelfPrep.request.target.expected.length <= 16);
      const resSelfExec = await runFlow('execute', resSelfPrep.request, 'UID_PARTNER');
      assert.equal(resSelfExec.result.state, 'COMPLETED', JSON.stringify(resSelfExec.result));
      const vPartnerAfterRes = (await db.doc('presentationMemberViews/' + partnerPid).get()).data();
      assert.equal(vPartnerAfterRes.viewEpoch, 2);

      // Restore BOARD_INITIAL for MEMBER_PRESENTATION_ACTIVITY_CREATE
      await db.doc(`presentationCycles/${cycleId}/configRevisions/${fx.configId}`).update({
        'parameters.calendarMode': cfgDoc.parameters.calendarMode
      });

      // 4. CALENDAR_RELEASE (shared SESS_DENSE_16 + ACTIVE dynamic release on UNIT_DENSE_5, co-occupant UNIT_DENSE_6)
      const relPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_RELEASE',
        payload: {
          assignmentRef: ref('assignment', 'ASG_DENSE_5'),
          reasonCode: 'PORTAL_CANCELLATION',
          reason: 'Liberacao com dinamica no emulador'
        }
      });
      assert.ok(relPrep.request.target.expected.length <= 16);
      const relExec = await runFlow('execute', relPrep.request);
      assert.equal(relExec.result.state, 'COMPLETED', JSON.stringify(relExec.result));
      assert.equal((await db.doc('calendarAssignments/ASG_DENSE_5').get()).data().status, 'RELEASED');
      assert.equal((await db.doc('presentationDynamicOccupancies/DYN_DENSE_5').get()).data().state, 'RELEASED');
      assert.equal((await db.doc('presentationSessions/SESS_DENSE_16').get()).data().config.destination, 'ORDINARY');
      assert.equal((await db.doc('presentationMemberViews/' + adminPid).get()).data().viewEpoch, 2);
      assert.equal((await db.doc('presentationMemberViews/' + partnerPid).get()).data().viewEpoch, 3);
      assert.equal((await db.doc('publicPresentations/APR_DENSE_5').get()).data().published, false);
      assert.equal((await db.doc('publicPresentations/APR_DENSE_6').get()).data().published, false);

      // 5. MEMBER_PRESENTATION_ACTIVITY_CREATE (UNIT_DENSE_22 -> atomic activity, collection, agendaView, session, assignment, presentation, requirement + viewEpoch + 1)
      const assessCreate = await sealAssessment(db, cycleId, configRef, 'ASSESS_EMU_CREATE', {}, now);
      const createPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.MEMBER_PRESENTATION_ACTIVITY_CREATE',
        payload: {
          activityRef: ref('activity', 'ATV_EMU_MEM_1'),
          typeRef: ref('activityType', fx.presTypeId),
          cycleRef: ref('cycle', cycleId),
          unitRef: ref('unit', 'UNIT_DENSE_22'),
          sessionRef: ref('session', 'SESS_EMU_MEM_1'),
          assessmentRef: assessCreate,
          startsAt: now + 22 * 86400000,
          endsAt: now + 22 * 86400000 + 3600000,
          location: 'Auditorio Emulador',
          details: { formato: 'PRESENCIAL' },
          decision: { reasonCode: 'PORTAL_MODEL_CREATION', reason: 'Criacao membro emulador' }
        }
      });
      assert.ok(createPrep.request.target.expected.length <= 16);
      const createExec = await runFlow('execute', createPrep.request);
      assert.equal(createExec.result.state, 'COMPLETED', JSON.stringify(createExec.result));
      assert.ok((await db.doc('presentationUnitHeads/UNIT_DENSE_22').get()).data().presentationRef);
      assert.equal((await db.doc('activityAgendaViews/ATV_EMU_MEM_1').get()).data().sourceActivityRevision, 1);
      const v22 = (await db.doc('presentationMemberViews/' + unit22Pid).get()).data();
      assert.equal(v22.state, 'INVALIDATED');
      assert.equal(v22.viewEpoch, 2, 'Multiple writes in single transaction must increment viewEpoch exactly +1');

      // 6. PRESENTATION_CONTINUITY_CONNECT (ATV_DENSE_IMP + APR_HIST_1 + UNIT_DENSE_0)
      const evid = (await db.doc('migrationEvidence/EVID_IMP_1').get()).data();
      const sourceHash = domainCoreHash(evid);
      const contPrep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.PRESENTATION_CONTINUITY_CONNECT',
        payload: {
          activityRef: ref('activity', 'ATV_DENSE_IMP'),
          presentationRef: ref('presentation', 'APR_HIST_1'),
          unitRef: ref('unit', 'UNIT_DENSE_0'),
          reason: 'Continuidade pre-realizacao emulador',
          sourceHash
        }
      });
      assert.ok(contPrep.request.target.expected.length <= 16);
      const contExec = await runFlow('execute', contPrep.request);
      assert.equal(contExec.result.state, 'COMPLETED', JSON.stringify(contExec.result));
      assert.equal((await db.doc('canonicalPresentations/APR_HIST_1').get()).data().recordMode, 'NEW_V2');
      assert.equal((await db.doc('presentationUnitHeads/UNIT_DENSE_0').get()).data().presentationRef.id, 'APR_HIST_1');
      assert.equal((await db.doc('presentationMemberViews/' + adminPid).get()).data().viewEpoch, 3);
      assert.equal((await db.doc('commandReceipts/' + contExec.key.operationId).get()).exists, true);
      assert.equal((await db.doc('commandLedger/' + contExec.key.operationId).get()).exists, true);
    });

    await t.test('Lost response recovery & idempotent replay preserve single terminal mutation and viewEpoch', async () => {
      const { cycleId, now, unit20Pid } = await seed();
      const assessRef = await sealAssessment(db, cycleId, ref('config', 'CFG_DENSE_1', cycleId), 'ASSESS_EMU_LOST', {
        unitRef: ref('unit', 'UNIT_DENSE_20'),
        sessionRef: ref('session', 'SESS_DENSE_17')
      }, now);
      const prep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_RESERVE',
        payload: {
          unitRef: ref('unit', 'UNIT_DENSE_20'),
          sessionRef: ref('session', 'SESS_DENSE_17'),
          mode: 'BOARD_INITIAL',
          assessmentRef: assessRef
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
      const replayed = await runFlow('execute', prep.request);
      assert.equal(replayed.result.state, 'RECOVERED', JSON.stringify(replayed.result));
      const v20 = (await db.doc('presentationMemberViews/' + unit20Pid).get()).data();
      assert.equal(v20.viewEpoch, 2, 'Replay/recover must never re-increment viewEpoch');
    });

    await t.test('Concurrent CAS mutation during afterClaim aborts cleanly without partial writes', async () => {
      const { cycleId, now } = await seed();
      const assessRef = await sealAssessment(db, cycleId, ref('config', 'CFG_DENSE_1', cycleId), 'ASSESS_EMU_CAS', {
        unitRef: ref('unit', 'UNIT_DENSE_20'),
        sessionRef: ref('session', 'SESS_DENSE_17')
      }, now);
      const prep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_RESERVE',
        payload: {
          unitRef: ref('unit', 'UNIT_DENSE_20'),
          sessionRef: ref('session', 'SESS_DENSE_17'),
          mode: 'BOARD_INITIAL',
          assessmentRef: assessRef
        }
      });

      let casResult = null;
      let casErr = null;
      try {
        casResult = await runFlow('execute', prep.request, 'CF_ADMIN', {
          afterClaim: async () => {
            await db.doc('presentationSessions/SESS_DENSE_17').update({ revision: 99 });
          }
        });
      } catch (e) {
        casErr = e;
      }
      if (casErr) {
        assert.match(String(casErr.code || casErr.message || casErr), /STALE_REVISION|M13_READ_SET_CHANGED|CONFLICT|REVISION_CONFLICT/);
      } else {
        assert.equal(casResult.result.state, 'FAILED', JSON.stringify(casResult.result));
        assert.match(JSON.stringify(casResult.result), /STALE_REVISION|M13_READ_SET_CHANGED|CONFLICT|REVISION_CONFLICT/);
      }
      assert.equal((await db.doc('presentationUnitHeads/UNIT_DENSE_20').get()).data().assignmentRef, undefined);
      assert.equal((await db.doc('presentationSessions/SESS_DENSE_17').get()).data().revision, 99);
    });

    await t.test('M13 revocation (afterClaim token & policy revocation & subject epoch) and outsider isolation fail closed', async () => {
      const { cycleId, now, partnerPid } = await seed();
      const assessRef = await sealAssessment(db, cycleId, ref('config', 'CFG_DENSE_1', cycleId), 'ASSESS_EMU_REV', {
        unitRef: ref('unit', 'UNIT_DENSE_20'),
        sessionRef: ref('session', 'SESS_DENSE_17')
      }, now);
      const prep = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_RESERVE',
        payload: {
          unitRef: ref('unit', 'UNIT_DENSE_20'),
          sessionRef: ref('session', 'SESS_DENSE_17'),
          mode: 'BOARD_INITIAL',
          assessmentRef: assessRef
        }
      });

      await assert.rejects(
        runFlow('execute', prep.request, 'CF_ADMIN', {
          afterClaim: async () => {
            revokedUids.add('CF_ADMIN');
          }
        }),
        /AUTH_BINDING_INVALID|ACCESS_REVOKED|revoked/
      );
      assert.equal((await db.doc('commandReceipts/' + prep.request.operationId).get()).exists, false);

      // M13 policy revocation during afterClaim fails closed at finalize recheck without domain writes,
      // and pre-execute M13 policy revocation rejects at admission before creating any receipt
      revokedUids.clear();
      const assessPolRef = await sealAssessment(db, cycleId, ref('config', 'CFG_DENSE_1', cycleId), 'ASSESS_EMU_REV_POL', {
        unitRef: ref('unit', 'UNIT_DENSE_20'),
        sessionRef: ref('session', 'SESS_DENSE_17')
      }, now);
      const prepPol = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_RESERVE',
        payload: {
          unitRef: ref('unit', 'UNIT_DENSE_20'),
          sessionRef: ref('session', 'SESS_DENSE_17'),
          mode: 'BOARD_INITIAL',
          assessmentRef: assessPolRef
        }
      });
      const prepPreRev = await runFlow('flowPrepare', {
        operationId: opId(),
        commandType: 'ACT.CALENDAR_RESERVE',
        payload: {
          unitRef: ref('unit', 'UNIT_DENSE_20'),
          sessionRef: ref('session', 'SESS_DENSE_17'),
          mode: 'BOARD_INITIAL',
          assessmentRef: assessPolRef
        }
      });
      const polExec = await runFlow('execute', prepPol.request, 'CF_ADMIN', {
        afterClaim: async () => {
          await db.doc('memberAuthzPolicies/POL_ACT_ADMIN_PRES').update({ active: false });
          await db.doc('memberAuthzPolicies/POL_ACT_PRES_PRES').update({ active: false });
        }
      });
      assert.equal(polExec.result.state, 'FAILED', JSON.stringify(polExec.result));
      assert.equal(polExec.result.code, 'DENIED', JSON.stringify(polExec.result));
      assert.equal((await db.doc('presentationUnitHeads/UNIT_DENSE_20').get()).data().assignmentRef, undefined);
      assert.equal((await db.doc('presentationSessions/SESS_DENSE_17').get()).data().slots.length, 0);

      await assert.rejects(
        runFlow('execute', prepPreRev.request, 'CF_ADMIN'),
        /AUTHORIZATION_DENIED|M13_AUTHZ_DENIED|ACCESS_REVOKED/
      );
      assert.equal((await db.doc('commandReceipts/' + prepPreRev.request.operationId).get()).exists, false);

      // Subject revocation + outsider rejection
      await db.doc('memberAuthzSubjects/' + partnerPid).update({ active: false, authzEpoch: 9 });
      await assert.rejects(
        runFlow('flowPrepare', {
          operationId: opId(),
          commandType: 'ACT.CALENDAR_RESERVE',
          payload: {
            unitRef: ref('unit', 'UNIT_DENSE_21'),
            sessionRef: ref('session', 'SESS_DENSE_18'),
            mode: 'BOARD_INITIAL',
            assessmentRef: assessRef
          }
        }, 'UID_PARTNER'),
        /AUTHORIZATION_DENIED|M13_AUTHZ_DENIED|ACCESS_REVOKED|AUTH_BINDING_INVALID/
      );

      await assert.rejects(
        runFlow('flowPrepare', {
          operationId: opId(),
          commandType: 'ACT.CALENDAR_RELEASE',
          payload: {
            assignmentRef: ref('assignment', 'ASG_DENSE_5'),
            reasonCode: 'PORTAL_CANCELLATION',
            reason: 'Outsider'
          }
        }, 'UID_OUTSIDER'),
        /AUTHORIZATION_DENIED/
      );
    });
  } finally {
    await db.terminate();
  }
});
