'use strict';
require('../src/local-network.cjs');
const { test } = require('node:test');
const a = require('node:assert/strict');
Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GEAPA_ACTIVITY_COMMANDS_ENABLED: 'true',
  GEAPA_ACT_FLOWS_ENABLED: 'true',
  GEAPA_ACT_EXTENSIONS_ENABLED: 'true',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});

const { Timestamp } = require('@google-cloud/firestore');
const { createDomain } = require('../src/domain.cjs');
const { windowLive } = require('../src/execution-window.cjs');
const { validateControl } = require('../src/projection-recovery.cjs');
const { control: actReaderControl } = require('../src/act-readers.cjs');
const { control: activityExecutorControl } = require('../src/activity-commands.cjs');
const { PROJECT, ROOT } = require('../src/environment.cjs');
const {
  DEV_PROJECT,
  renewAvailabilityWindow,
  validatePlannedWrites
} = require('../scripts/reconcile-dev-homologation-authz.cjs');

const domain = createDomain(() => {
  throw Error('TEST_UNEXPECTED_IO');
});

function baseRecoveryControl(now) {
  return {
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: PROJECT,
    namespace: ROOT,
    enabled: true,
    revision: 160,
    mode: 'DEV_READERS_OPERATIONAL',
    availabilityMode: 'TIMEBOXED',
    startsAt: now - 86400000 * 1.1,
    expiresAt: now + 90 * 86400000,
    actorUids: ['SYN_ACTOR_A'],
    policyIds: ['ACT_REAL_BOARD'],
    readModelCommands: ['ACTIVITY_SAVE'],
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['1:1:web:app'] },
    specializedReaders: {
      enabled: true,
      actorUids: ['SYN_ACTOR_A'],
      routes: ['/act/context', '/atividades/listar'],
      temporaryInstitutionalActors: []
    }
  };
}

test('reproduces the three regression root causes: >30d TIMEBOXED control, PERMANENT portalReaderControl with non-null expiresAt, and >30d route', () => {
  const now = Date.now();

  // 1. 91.1d TIMEBOXED projectionRecoveryControl fails validateControl & act-readers.control with PILOT_DISABLED
  const brokenRecovery = baseRecoveryControl(now);
  a.throws(() => validateControl(brokenRecovery), /PILOT_DISABLED/);
  a.throws(() => actReaderControl(brokenRecovery, 'SYN_ACTOR_A', '/act/context', false), /PILOT_DISABLED/);

  // 2. PERMANENT portalReaderControl with non-null expiresAt fails Core f4ServiceAvailability_().live
  const brokenPortalGate = {
    schemaVersion: 'portal-reader-control-v1',
    projectId: DEV_PROJECT,
    enabled: true,
    operationalWrites: true,
    generation: 79,
    availabilityMode: 'PERMANENT',
    startsAt: now - 86400000,
    expiresAt: now + 90 * 86400000
  };
  a.equal(
    JSON.parse(domain.run('(x)=>f4ServiceAvailability_().live(x.v, x.now)', { v: brokenPortalGate, now })),
    false
  );

  // 3. >30d TIMEBOXED ACT_FLOW route fails windowLive
  const brokenRoute = {
    schemaVersion: 'geapa-act-flow-route-v1',
    projectId: DEV_PROJECT,
    routeId: 'ACT_FLOW_ACTIVITY_SAVE',
    commandType: 'ACT.ACTIVITY_SAVE',
    scopeId: 'SYN_SCOPE',
    executor: 'APPS_SCRIPT_DEV',
    state: 'ACTIVE',
    mode: 'DEV_SCOPED_OPERATIONAL',
    availabilityMode: 'TIMEBOXED',
    epoch: 1,
    revision: 26,
    actorUids: ['SYN_ACTOR_A'],
    operationIds: [],
    maxOperations: 20,
    startsAt: now - 86400000 * 2,
    expiresAt: now + 90 * 86400000
  };
  a.equal(windowLive(brokenRoute, now), false);
});

test('renewAvailabilityWindow preserves PERMANENT null expiry and keeps TIMEBOXED <= 28d', () => {
  const now = Date.now();

  // PERMANENT with corrupted non-null Timestamp expiresAt -> restored to expiresAt: null
  const permGate = {
    availabilityMode: 'PERMANENT',
    startsAt: Timestamp.fromMillis(now - 3600000),
    expiresAt: Timestamp.fromMillis(now + 90 * 86400000)
  };
  const fixedGate = renewAvailabilityWindow(permGate, now);
  a.equal(fixedGate.availabilityMode, 'PERMANENT');
  a.equal(fixedGate.expiresAt, null);
  a.equal(typeof fixedGate.startsAt.toMillis, 'function');
  a(fixedGate.startsAt.toMillis() <= now);

  // Corrupted TIMEBOXED (91d) switched to PERMANENT via forcePermanent
  const fixedPr = renewAvailabilityWindow(baseRecoveryControl(now), now, { forcePermanent: true });
  a.equal(fixedPr.availabilityMode, 'PERMANENT');
  a.equal(fixedPr.expiresAt, null);
  a.equal(typeof fixedPr.startsAt, 'number');
  a(fixedPr.startsAt <= now);

  // TIMEBOXED route capped cleanly within 28d (< 30d Core ceiling)
  const fixedRoute = renewAvailabilityWindow(
    { mode: 'DEV_SCOPED_OPERATIONAL', availabilityMode: 'TIMEBOXED', startsAt: now - 40 * 86400000, expiresAt: now - 86400000 },
    now
  );
  a.equal(fixedRoute.availabilityMode, 'TIMEBOXED');
  a(fixedRoute.startsAt <= now);
  a(fixedRoute.expiresAt > now);
  a(fixedRoute.expiresAt - fixedRoute.startsAt <= 29 * 86400000);

  // Legacy route with undefined mode stays within 24h ceiling (23h)
  const legacyNoMode = renewAvailabilityWindow(
    { schemaVersion: 'geapa-act-flow-route-v1', availabilityMode: 'TIMEBOXED', startsAt: now - 2 * 86400000, expiresAt: now - 86400000 },
    now
  );
  a(legacyNoMode.expiresAt - legacyNoMode.startsAt <= 86400000);
});

test('reconciled DEV controls pass Core validateControl, actReaderControl, and validatePlannedWrites', () => {
  const now = Date.now();
  const recoveryFixed = {
    ...baseRecoveryControl(now),
    ...renewAvailabilityWindow(baseRecoveryControl(now), now, { forcePermanent: true })
  };
  a(validateControl(recoveryFixed));
  a(actReaderControl(recoveryFixed, 'SYN_ACTOR_A', '/act/context', false));

  const validWrites = {
    'portalReaderControl/current': {
      schemaVersion: 'portal-reader-control-v1',
      projectId: DEV_PROJECT,
      enabled: true,
      operationalWrites: true,
      generation: 80,
      availabilityMode: 'PERMANENT',
      startsAt: Timestamp.fromMillis(now - 60000),
      expiresAt: null
    },
    'projectionRecoveryControl/current': {
      ...recoveryFixed,
      projectId: DEV_PROJECT,
      namespace: ''
    },
    'institutionalParameterControl/current': {
      schemaVersion: 'institutional-parameter-control-v1',
      projectId: DEV_PROJECT,
      enabled: true,
      publicationEnabled: false,
      executor: 'CF_GEN2_DEV_EDIT_V1',
      commandType: 'institutional.parameter.change',
      appCheck: { mode: 'REQUIRED', appIds: ['1:1:web:app'] },
      revision: 17,
      epoch: 3,
      actorUids: ['SYN_ACTOR_A'],
      policyIds: ['SYN_PORTAOB_PARAM_ADMIN'],
      parameterIds: ['ATIVIDADES_ITENS_POR_PAGINA', 'APRESENTACOES_ITENS_POR_PAGINA'],
      ...renewAvailabilityWindow({ availabilityMode: 'TIMEBOXED', startsAt: now, expiresAt: now }, now)
    },
    'commandExecutorRoutes/ACT_FLOW_ACTIVITY_SAVE': {
      schemaVersion: 'geapa-act-flow-route-v1',
      projectId: DEV_PROJECT,
      routeId: 'ACT_FLOW_ACTIVITY_SAVE',
      commandType: 'ACT.ACTIVITY_SAVE',
      scopeId: 'SYN_SCOPE',
      executor: 'APPS_SCRIPT_DEV',
      state: 'ACTIVE',
      mode: 'DEV_SCOPED_OPERATIONAL',
      availabilityMode: 'TIMEBOXED',
      epoch: 1,
      revision: 27,
      actorUids: ['SYN_ACTOR_A'],
      operationIds: [],
      maxOperations: 20,
      ...renewAvailabilityWindow({ mode: 'DEV_SCOPED_OPERATIONAL', availabilityMode: 'TIMEBOXED', startsAt: 0, expiresAt: 0 }, now)
    }
  };

  validatePlannedWrites(validWrites, now, { domain });

  // Guardrails: refuse coreDevAdmins writes, CLOSED routes, non-null PERMANENT gate expiry, and >30d routes
  a.throws(
    () => validatePlannedWrites({ 'coreDevAdmins/ANY_UID': { active: true } }, now, { domain }),
    /FORBIDDEN_DEV_ADMIN_BYPASS_WRITE/
  );
  a.throws(
    () => validatePlannedWrites({
      'commandExecutorRoutes/ACT_FLOW_ACTIVITY_ADMIN_REVIEW': { ...validWrites['commandExecutorRoutes/ACT_FLOW_ACTIVITY_SAVE'], state: 'CLOSED' }
    }, now, { domain }),
    /CLOSED/
  );
  a.throws(
    () => validatePlannedWrites({
      'portalReaderControl/current': { ...validWrites['portalReaderControl/current'], expiresAt: Timestamp.fromMillis(now + 10000) }
    }, now, { domain }),
    /expiresAt === null/
  );
  a.throws(
    () => validatePlannedWrites({
      'commandExecutorRoutes/ACT_FLOW_ACTIVITY_SAVE': {
        ...validWrites['commandExecutorRoutes/ACT_FLOW_ACTIVITY_SAVE'],
        startsAt: now - 5 * 86400000,
        expiresAt: now + 40 * 86400000
      }
    }, now, { domain }),
    /commandExecutorRoute failed/
  );
});

test('reproduces activityExecutorControl >16 policyIds PILOT_DISABLED in activity-commands.cjs and passes with <=16', () => {
  const now = Date.now();
  const baseActCtrl = {
    schemaVersion: 'activity-executor-control-v1',
    projectId: PROJECT,
    enabled: true,
    revision: 82,
    mode: 'DEV_SCOPED_OPERATIONAL',
    availabilityMode: 'PERMANENT',
    startsAt: now - 86400000,
    expiresAt: null,
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['1:1:web:app'] },
    actorUids: ['SYN_ACTOR_A'],
    commands: ['ACTIVITY_SAVE'],
    policyIds: Array.from({ length: 18 }, (_, i) => 'POL_' + i)
  };
  a.throws(() => activityExecutorControl(baseActCtrl, 'SYN_ACTOR_A'), /PILOT_DISABLED/);

  const validActCtrl = { ...baseActCtrl, policyIds: Array.from({ length: 15 }, (_, i) => 'POL_' + i) };
  a(activityExecutorControl(validActCtrl, 'SYN_ACTOR_A'));

  validatePlannedWrites({
    'activityExecutorControl/current': { ...validActCtrl, projectId: DEV_PROJECT }
  }, now, { domain });

  a.throws(
    () => validatePlannedWrites({
      'activityExecutorControl/current': { ...baseActCtrl, projectId: DEV_PROJECT }
    }, now, { domain }),
    /policyIds out of bounds/
  );
});

test('validates actFlowExecutorScopes cycleIds<=8, resourcePaths<=480, ACTIVITY_* routes, and activityExecutorScopes', () => {
  const now = Date.now();
  const baseActRoute = {
    schemaVersion: 'geapa-activity-executor-route-v2',
    projectId: DEV_PROJECT,
    routeId: 'ACTIVITY_EDIT',
    operation: 'EDIT',
    executor: 'CF_GEN2_DEV_EDIT_V1',
    state: 'ACTIVE',
    mode: 'DEV_SCOPED_OPERATIONAL',
    availabilityMode: 'TIMEBOXED',
    epoch: 1,
    revision: 12,
    actorUids: ['SYN_ACTOR_A'],
    cycleIds: ['SYN_ACT_RESTRUCT_CYCLE_20261204', 'SYN_ACT_RESTRUCT_CYCLE_20261204_B'],
    typeIds: ['SYN_ACT_TYP_REUNIAO', 'SYN_ACT_TYP_WORKSHOP'],
    resourceIds: [],
    operationIds: [],
    maxOperations: 20,
    ...renewAvailabilityWindow({ mode: 'DEV_SCOPED_OPERATIONAL', availabilityMode: 'TIMEBOXED', startsAt: 0, expiresAt: 0 }, now)
  };
  const validFlowScope = {
    projectId: DEV_PROJECT,
    synthetic: true,
    revision: 5,
    resourcePaths: ['canonicalActivities/SYN_CPI_BDS_ACT'],
    operational: {
      schemaVersion: 'act-cycle-boundary-v1',
      cycleIds: ['DEV_EXTRA_CYCLE_20261113', 'SYN_CPI_BOARD_20261113', 'SYN_ACT_RESTRUCT_CYCLE_20261204'],
      readOnlyPaths: ['activityTypes/SYN_ACT_TYP_REUNIAO'],
      commands: ['ACT.ACTIVITY_REALIZE']
    }
  };
  validatePlannedWrites({
    'commandExecutorRoutes/ACTIVITY_EDIT': baseActRoute,
    'actFlowExecutorScopes/CF_ACT_FLOWS_20261018': validFlowScope,
    'activityExecutorScopes/SYN_ACT_RESTRUCT_CYCLE_20261204': {
      projectId: DEV_PROJECT,
      synthetic: true,
      cycleId: 'SYN_ACT_RESTRUCT_CYCLE_20261204'
    }
  }, now, { domain });

  a.throws(
    () => validatePlannedWrites({
      'actFlowExecutorScopes/CF_ACT_FLOWS_20261018': {
        ...validFlowScope,
        operational: {
          ...validFlowScope.operational,
          cycleIds: Array.from({ length: 9 }, (_, i) => 'CYCLE_' + i)
        }
      }
    }, now, { domain }),
    /cycleIds \(<= 8\) exceeded/
  );
  a.throws(
    () => validatePlannedWrites({
      'commandExecutorRoutes/ACTIVITY_EDIT': {
        ...baseActRoute,
        cycleIds: Array.from({ length: 9 }, (_, i) => 'C_' + i)
      }
    }, now, { domain }),
    /cycleIds out of bounds/
  );
  a.throws(
    () => validatePlannedWrites({
      'activityExecutorScopes/SYN_ACT_RESTRUCT_CYCLE_20261204': {
        projectId: DEV_PROJECT,
        synthetic: true,
        cycleId: 'OTHER_CYCLE'
      }
    }, now, { domain }),
    /cycleId mismatch/
  );
});


test('executor flowRoute routes non-presentation /admin/atividades/realizacao with finalizarChamada=true to CF_GEN2_DEV_EDIT_V1 while keeping plain realize on APPS_SCRIPT_DEV', async () => {
  process.env.GEAPA_ACT_FLOWS_ENABLED = 'true';
  process.env.GEAPA_ACT_EXTENSIONS_ENABLED = 'true';
  const { execute } = require('../src/executor.cjs');
  const now = Date.now();
  const memDocs = {
    'activityExecutorControl/current': {
      schemaVersion: 'activity-executor-control-v1',
      projectId: PROJECT,
      namespace: ROOT,
      enabled: true,
      revision: 1,
      mode: 'DEV_SCOPED_OPERATIONAL',
      availabilityMode: 'PERMANENT',
      startsAt: now - 60000,
      expiresAt: null,
      browserEnabled: true,
      appCheck: { mode: 'REQUIRED', appIds: ['app1'] },
      actorUids: ['CF_PRES'],
      commands: ['ACTIVITY_REALIZE'],
      policyIds: ['ACT_REAL_BOARD']
    },
    'canonicalActivities/ATV_JOINT': {
      id: 'ATV_JOINT',
      schemaVersion: 'act-v2-candidate',
      recordMode: 'NEW_V2',
      status: 'SCHEDULED',
      cycleId: 'CYC_1',
      cycleRef: { kind: 'cycle', id: 'CYC_1' },
      revision: 1
    },
    'actFlowExecutorScopes/SYN_SCOPE': {
      id: 'SYN_SCOPE',
      projectId: PROJECT,
      synthetic: true,
      revision: 1,
      resourcePaths: ['canonicalActivities/ATV_JOINT']
    },
    'commandExecutorRoutes/ACT_FLOW_ACTIVITY_REALIZE': {
      schemaVersion: 'geapa-act-flow-route-v1',
      projectId: PROJECT,
      routeId: 'ACT_FLOW_ACTIVITY_REALIZE',
      commandType: 'ACT.ACTIVITY_REALIZE',
      scopeId: 'SYN_SCOPE',
      syntheticOnly: true,
      executor: 'CF_GEN2_DEV_EDIT_V1',
      state: 'ACTIVE',
      epoch: 1,
      revision: 1,
      actorUids: ['CF_PRES'],
      operationIds: [],
      maxOperations: 20,
      availabilityMode: 'TIMEBOXED',
      startsAt: now - 60000,
      expiresAt: now + 600000
    }
  };
  const tsNow = Timestamp.fromMillis(now);
  const db = {
    projectId: 'demo-geapa-functions-local',
    doc: path => ({
      path,
      get: async () => ({ exists: path in memDocs, id: path.split('/').pop(), updateTime: tsNow, data: () => memDocs[path] })
    }),
    getAll: async (...refs) => refs.map(r => ({ exists: r.path in memDocs, id: r.path.split('/').pop(), updateTime: tsNow, data: () => memDocs[r.path] })),
    collection: () => ({ limit: () => ({ get: async () => ({ docs: [] }) }) })
  };
  const sec = Math.floor(now / 1000);
  const auth = { verifyIdToken: async () => ({ uid: 'CF_PRES', sub: 'CF_PRES', aud: 'demo-geapa-functions-local', iss: 'https://securetoken.google.com/demo-geapa-functions-local', iat: sec - 10, auth_time: sec - 10, exp: sec + 3600 }) };
  const appCheck = { verifyToken: async () => ({ appId: 'app1' }) };
  const joint = await execute({
    db, auth, token: 't', appCheck, appCheckToken: 'ac', origin: 'http://localhost', flow: true,
    body: { action: 'flowRoute', request: { route: '/admin/atividades/realizacao', payload: { idAtividade: 'ATV_JOINT', revision: 1, ocorreu: true, dataOcorrencia: '2026-12-03', finalizarChamada: true, collectionRevision: 1 } } }
  });
  a.equal(joint.executor, 'CF_GEN2_DEV_EDIT_V1');
  a.equal(joint.routeId, 'ACT_FLOW_ACTIVITY_REALIZE');

  const plain = await execute({
    db, auth, token: 't', appCheck, appCheckToken: 'ac', origin: 'http://localhost', flow: true,
    body: { action: 'flowRoute', request: { route: '/admin/atividades/realizacao', payload: { idAtividade: 'ATV_JOINT', revision: 1, ocorreu: true, dataOcorrencia: '2026-12-03' } } }
  });
  a.equal(plain.executor, 'APPS_SCRIPT_DEV');

  const execHit = await execute({
    db, auth, token: 't', appCheck, appCheckToken: 'ac', origin: 'http://localhost',
    body: {
      action: 'execute',
      request: {
        schemaVersion: 'member-command-v13',
        operationId: '11111111111111111111111111111111',
        commandType: 'ACT.ACTIVITY_REALIZE',
        target: {
          expected: [{ kind: 'activity', id: 'ATV_JOINT', exists: true, revision: 1 }],
          scope: { kind: 'ACT_FLOW', targetRefs: [{ kind: 'activity', id: 'ATV_JOINT' }] }
        },
        payload: {
          activityRef: { kind: 'activity', id: 'ATV_JOINT' },
          occurred: true,
          occurrenceTemporalObject: { precision: 'DAY', civilDate: '2026-12-03' },
          basis: { reasonCode: 'PORTAL_REALIZATION_RECOGNITION', reason: 'Teste conjunto' },
          predecessorRef: { kind: 'NONE' },
          finalizeAttendance: true,
          collectionRevision: 1,
          attendanceRecords: {}
        },
        evidenceRefs: [],
        decisionRef: { kind: 'NONE' }
      }
    }
  }).catch(err => err);
  a.notEqual(execHit?.code, 'ACCESS_REVOKED');
});
