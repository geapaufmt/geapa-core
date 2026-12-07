'use strict';
/**
 * Permanent, idempotent DEV-only homologation authorization reconciler.
 *
 * Strictly bound to Firebase project `geapa-convergencia-dev`.
 * Discovers active canonical roles dynamically from Firestore (no hardcoded personal
 * UIDs or PII in Git), preserves `coreDevAdmins/*` disabled/expired (never grants
 * unrestricted bypass), aligns DEV ROLE policies/routes/controls with PROD role
 * parity, ensures pagination parameters are registered, and bumps `portalReaderControl`
 * generation so stale contexts/projections invalidate atomically.
 *
 * Usage:
 *   node scripts/reconcile-dev-homologation-authz.cjs           (dry-run)
 *   node scripts/reconcile-dev-homologation-authz.cjs --apply   (apply to DEV)
 */
const cp = require('node:child_process');
const path = require('node:path');
const assert = require('node:assert/strict');
const { GoogleAuth, OAuth2Client } = require(path.join(__dirname, '../node_modules/google-auth-library'));
const { Firestore, Timestamp } = require(path.join(__dirname, '../node_modules/@google-cloud/firestore'));
const { createDomain } = require('../src/domain.cjs');
const { windowLive } = require('../src/execution-window.cjs');
const { MAX_READ_POLICIES } = require('../src/projection-recovery.cjs');

const DEV_PROJECT = 'geapa-convergencia-dev';
const APPROVAL_REF = 'DEV_HOMOLOGATION_AUTHZ_PARITY';
const MAX_TIMEBOXED_WINDOW_DAYS = 28; // Core f4ExecutorWindow_ enforces <= 30d for operational controls
const ROUTE_TIMEBOXED_NO_MODE_MS = 23 * 3600000; // Core enforces <= 24h when mode is undefined

const PRESENTATION_ROUTE_KEYS = [
  'ACT_FLOW_MEMBER_PRESENTATION_ACTIVITY_CREATE',
  'ACT_FLOW_SESSION_CONFIGURE',
  'ACT_FLOW_THEME_SUBMIT',
  'ACT_FLOW_THEME_VALIDATE',
  'ACT_FLOW_THEME_COMPLEMENT',
  'ACT_FLOW_THEME_MATERIALITY_DECIDE',
  'ACT_FLOW_THEME_WITHDRAW',
  'ACT_FLOW_THEME_REGULARIZE',
  'ACT_FLOW_THEME_EXTRAORDINARY_AUTHORIZE',
  'ACT_FLOW_THEME_EXTRAORDINARY_REVOKE',
  'ACT_FLOW_CALENDAR_RESERVE',
  'ACT_FLOW_CALENDAR_RELEASE',
  'ACT_FLOW_CALENDAR_CHANGE_PROPOSE',
  'ACT_FLOW_CALENDAR_CHANGE_CONFIRM',
  'ACT_FLOW_COMPATIBILITY_REQUEST',
  'ACT_FLOW_COMPATIBILITY_DECIDE',
  'ACT_FLOW_COMPOSITION_CONFIRM',
  'ACT_FLOW_FINAL_TITLE_CONFIRM',
  'ACT_FLOW_JOINT_PROPOSE',
  'ACT_FLOW_JOINT_CONSENT',
  'ACT_FLOW_OPERATIONAL_CHECK',
  'ACT_FLOW_REALIZATION_RECOGNIZE',
  'ACT_FLOW_MATERIAL_SUBMIT',
  'ACT_FLOW_MATERIAL_RECEIVE',
  'ACT_FLOW_MATERIAL_REVIEW',
  'ACT_FLOW_MATERIAL_CORRECTION_REQUEST',
  'ACT_FLOW_MATERIAL_CORRECTION_SUBMIT',
  'ACT_FLOW_MATERIAL_FINAL_EVALUATE',
  'ACT_FLOW_CORRECTION_OPPORTUNITY_OPEN',
  'ACT_FLOW_PHOTO_UPLOAD_REQUEST',
  'ACT_FLOW_PHOTO_SUBMIT',
  'ACT_FLOW_PHOTO_REVIEW',
  'ACT_FLOW_ATTENDANCE_JUSTIFICATION_REQUEST',
  'ACT_FLOW_ATTENDANCE_JUSTIFICATION_DECIDE',
  'ACT_FLOW_ATTENDANCE_PROOF_UPLOAD_REQUEST'
];

function accessTokenForDev() {
  const pre = (process.env.GEAPA_DEV_ACCESS_TOKEN || '').trim();
  if (pre) return pre;
  const acct = (process.env.GEAPA_DEV_GCLOUD_ACCOUNT || '').trim();
  const args = ['auth', 'print-access-token', ...(acct ? ['--account', acct] : [])];
  return cp.execFileSync('gcloud.cmd', args, { encoding: 'utf8', shell: true }).trim();
}

function cuiabaDay(ms) {
  return new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(ms));
}

function uniqueSorted(xs) {
  return [...new Set(xs.filter(Boolean))].sort();
}

function tsMillis(existing, fallback) {
  if (typeof existing === 'number' && Number.isFinite(existing)) return existing;
  if (existing && typeof existing.toMillis === 'function') return existing.toMillis();
  return fallback;
}

function preserveTs(existing, ms) {
  return typeof existing === 'number' ? ms : Timestamp.fromMillis(ms);
}

function toPlainForDomain(v) {
  if (v === null || v === undefined) return v;
  if (typeof v.toMillis === 'function') return { __tsMillis: v.toMillis() };
  if (Array.isArray(v)) return v.map(toPlainForDomain);
  if (typeof v === 'object') {
    const out = {};
    for (const [k, val] of Object.entries(v)) out[k] = toPlainForDomain(val);
    return out;
  }
  return v;
}

/**
 * Renews startsAt/expiresAt respecting Core f4ServiceAvailability_ and f4ExecutorWindow_.
 * Never converts PERMANENT (expiresAt: null) into a timestamped expiry, and keeps
 * TIMEBOXED operational windows strictly within <= 28 days (< 30d Core ceiling).
 */
function renewAvailabilityWindow(doc, now, { maxDays = MAX_TIMEBOXED_WINDOW_DAYS, forcePermanent = false } = {}) {
  assert.ok(doc && typeof doc === 'object', 'Document required for window renewal');
  assert.ok(Number.isSafeInteger(now) && now > 0, 'Valid timestamp required');
  assert.ok(maxDays > 0 && maxDays <= 29, 'TIMEBOXED window must not exceed 29 days (Core limit: 30d)');

  const isPermanent = forcePermanent || doc.availabilityMode === 'PERMANENT';
  if (isPermanent) {
    const currentStart = tsMillis(doc.startsAt, now - 60000);
    return {
      availabilityMode: 'PERMANENT',
      startsAt: preserveTs(doc.startsAt, Math.min(currentStart, now - 60000)),
      expiresAt: null
    };
  }

  const isRouteWithoutMode = doc.mode === undefined && typeof doc.schemaVersion === 'string' && doc.schemaVersion.includes('route');
  const durationMs = isRouteWithoutMode ? ROUTE_TIMEBOXED_NO_MODE_MS : maxDays * 86400000;
  const startsAtSample = doc.startsAt !== undefined ? doc.startsAt : 0;
  const expiresAtSample = typeof doc.expiresAt === 'number' || doc.expiresAt === null || doc.expiresAt === undefined
    ? (typeof doc.startsAt === 'number' || doc.startsAt === undefined ? 0 : doc.startsAt)
    : doc.expiresAt;

  return {
    ...(doc.availabilityMode !== undefined ? { availabilityMode: 'TIMEBOXED' } : {}),
    startsAt: preserveTs(startsAtSample, now - 60000),
    expiresAt: preserveTs(expiresAtSample, now + durationMs)
  };
}

/**
 * Validates every planned Firestore write against Core domain contracts before committing.
 * Aborts immediately on any schema, policy, window, budget, or safety violation.
 */
function validatePlannedWrites(writes, now, options = {}) {
  const domain = options.domain || createDomain(() => { throw Error('VALIDATION_UNEXPECTED_IO'); });
  const run = (fn, arg) => JSON.parse(domain.run(fn, arg));

  const hydrateTimestamps = `const hydrate = v => {
    const F = f4Firestore_();
    if (Array.isArray(v)) return v.map(hydrate);
    if (v && typeof v === 'object') {
      if (Object.hasOwn(v, '__tsMillis')) return F.Timestamp.fromMillis(v.__tsMillis);
      const out = {};
      for (const [k, val] of Object.entries(v)) out[k] = hydrate(val);
      return out;
    }
    return v;
  };`;

  for (const [docPath, rawDoc] of Object.entries(writes)) {
    assert.ok(!docPath.startsWith('coreDevAdmins/'), 'FORBIDDEN_DEV_ADMIN_BYPASS_WRITE: ' + docPath);
    const plain = toPlainForDomain(rawDoc);

    if (docPath.startsWith('memberAuthzPolicies/')) {
      if (rawDoc.schemaVersion === 'member-authz-policy-v13') {
        const ok = run(`(x)=>{ ${hydrateTimestamps} f4MemberAuthzContracts_().policy(hydrate(x)); return true; }`, plain);
        assert.equal(ok, true, 'Policy contract failed: ' + docPath);
      } else {
        const ok = run(`(x)=>{ ${hydrateTimestamps} f4ActivitiesAuthzDomain_().contracts().policy(hydrate(x)); return true; }`, plain);
        assert.equal(ok, true, 'ACT policy contract failed: ' + docPath);
      }
    } else if (docPath === 'portalReaderControl/current') {
      assert.equal(rawDoc.enabled, true, 'portalReaderControl must stay enabled');
      if (rawDoc.availabilityMode === 'PERMANENT') {
        assert.equal(rawDoc.expiresAt, null, 'PERMANENT portalReaderControl requires expiresAt === null');
      }
      const live = run(`(x)=>{ ${hydrateTimestamps} const v = hydrate(x.v); return f4ServiceAvailability_().live(v, x.now); }`, { v: plain, now });
      assert.equal(live, true, 'portalReaderControl/current failed f4ServiceAvailability_().live');
    } else if (docPath === 'projectionRecoveryControl/current') {
      assert.equal(rawDoc.schemaVersion, 'activity-projection-recovery-v1', 'Invalid projectionRecoveryControl schemaVersion');
      assert.equal(rawDoc.projectId, DEV_PROJECT, 'Invalid projectionRecoveryControl projectId');
      assert.equal(rawDoc.enabled, true, 'projectionRecoveryControl must be enabled');
      assert.equal(rawDoc.browserEnabled, true, 'projectionRecoveryControl browserEnabled must be true');
      assert.equal(rawDoc.appCheck?.mode, 'REQUIRED', 'projectionRecoveryControl appCheck.mode must be REQUIRED');
      assert.ok(Array.isArray(rawDoc.actorUids) && rawDoc.actorUids.length > 0 && rawDoc.actorUids.length <= 16, 'projectionRecoveryControl actorUids out of bounds');
      assert.ok(Array.isArray(rawDoc.policyIds) && rawDoc.policyIds.length > 0 && rawDoc.policyIds.length <= MAX_READ_POLICIES, 'projectionRecoveryControl policyIds out of bounds');
      assert.ok(Array.isArray(rawDoc.specializedReaders?.actorUids) && rawDoc.specializedReaders.actorUids.length <= 16, 'specializedReaders actorUids out of bounds');
      assert.equal(rawDoc.specializedReaders?.enabled, true, 'specializedReaders must be enabled');
      const live = run(`(x)=>{ ${hydrateTimestamps} const v = hydrate(x.v); return f4ServiceAvailability_().live(v, x.now) && f4ExecutorWindow_().live({...v, mode: 'DEV_SCOPED_OPERATIONAL'}, x.now); }`, { v: plain, now });
      assert.equal(live, true, 'projectionRecoveryControl/current failed Core window/availability validation');
      const cmdsOk = run(`(cmds)=>cmds.every(c=>Object.prototype.hasOwnProperty.call(f4ActivitiesContracts_(), c))`, rawDoc.readModelCommands || []);
      assert.equal(cmdsOk, true, 'projectionRecoveryControl readModelCommands invalid');
    } else if (docPath === 'activityExecutorControl/current') {
      assert.equal(rawDoc.enabled, true, 'activityExecutorControl must be enabled');
      assert.equal(rawDoc.browserEnabled, true, 'activityExecutorControl browserEnabled must be true');
      assert.equal(rawDoc.appCheck?.mode, 'REQUIRED', 'activityExecutorControl appCheck.mode must be REQUIRED');
      assert.ok(Array.isArray(rawDoc.actorUids) && rawDoc.actorUids.length > 0 && rawDoc.actorUids.length <= 16, 'activityExecutorControl actorUids out of bounds');
      assert.ok(Array.isArray(rawDoc.policyIds) && rawDoc.policyIds.length > 0 && rawDoc.policyIds.length <= 16, 'activityExecutorControl policyIds out of bounds (<= 16 required by activity-commands.cjs)');
      assert.equal(windowLive(plain, now), true, 'activityExecutorControl failed windowLive');
    } else if (docPath === 'institutionalParameterControl/current') {
      assert.equal(rawDoc.enabled, true, 'institutionalParameterControl must be enabled');
      const live = run(`(x)=>{ ${hydrateTimestamps} return f4ServiceAvailability_().live(hydrate(x.v), x.now); }`, { v: plain, now });
      assert.equal(live, true, 'institutionalParameterControl failed f4ServiceAvailability_().live');
    } else if (docPath === 'institutionalDirectoryControl/current') {
      assert.equal(rawDoc.enabled, true, 'institutionalDirectoryControl must be enabled');
      if (rawDoc.startsAt !== undefined || rawDoc.expiresAt !== undefined) {
        const live = run(`(x)=>{ ${hydrateTimestamps} return f4ServiceAvailability_().live(hydrate(x.v), x.now); }`, { v: plain, now });
        assert.equal(live, true, 'institutionalDirectoryControl failed f4ServiceAvailability_().live');
      }
    } else if (docPath.startsWith('commandExecutorRoutes/')) {
      assert.notEqual(rawDoc.state, 'CLOSED', 'Refused to write CLOSED route: ' + docPath);
      if (['ACTIVITY_CREATE', 'ACTIVITY_EDIT', 'ACTIVITY_PUBLISH', 'ACTIVITY_HIDE', 'ACTIVITY_CANCEL', 'ACTIVITY_REOPEN', 'ACTIVITY_REALIZE'].includes(docPath.split('/')[1])) {
        assert.ok(Array.isArray(rawDoc.cycleIds) && rawDoc.cycleIds.length > 0 && rawDoc.cycleIds.length <= 8, 'ACTIVITY route cycleIds out of bounds (<= 8): ' + docPath);
        assert.ok(Array.isArray(rawDoc.typeIds) && rawDoc.typeIds.length > 0 && rawDoc.typeIds.length <= 16, 'ACTIVITY route typeIds out of bounds (<= 16): ' + docPath);
      }
      const ok = run(`(x)=>{ ${hydrateTimestamps} const v = hydrate(x.v); return f4ExecutorWindow_().live(v, x.now) && f4ExecutorBudget_().valid(v); }`, { v: plain, now });
      assert.equal(ok, true, 'commandExecutorRoute failed window or budget validation: ' + docPath);
    } else if (docPath.startsWith('actFlowExecutorScopes/')) {
      assert.equal(rawDoc.projectId, DEV_PROJECT, 'Invalid actFlowExecutorScope projectId: ' + docPath);
      assert.equal(rawDoc.synthetic, true, 'actFlowExecutorScope must be synthetic in DEV: ' + docPath);
      assert.ok(Array.isArray(rawDoc.resourcePaths) && rawDoc.resourcePaths.length <= 480, 'actFlowExecutorScope resourcePaths (<= 480) exceeded: ' + docPath);
      if (rawDoc.operational) {
        assert.ok(Array.isArray(rawDoc.operational.cycleIds) && rawDoc.operational.cycleIds.length <= 8, 'actFlowExecutorScope cycleIds (<= 8) exceeded: ' + docPath);
        const ok = run(`(x)=>{ f4ActCycleBoundary_().validate(x); return true; }`, plain.operational);
        assert.equal(ok, true, 'actFlowExecutorScope operational boundary contract failed: ' + docPath);
      }
    } else if (docPath.startsWith('activityExecutorScopes/')) {
      const cycleId = docPath.split('/')[1];
      assert.equal(rawDoc.cycleId, cycleId, 'activityExecutorScope cycleId mismatch: ' + docPath);
      const ok = run(`(x)=>f4ExecutionEnvironment_().scope(x)`, plain);
      assert.equal(ok, true, 'activityExecutorScope failed environment validation: ' + docPath);
    }
  }
}

async function discoverActiveBoardActors(db, today) {
  const [bindingsSnap, statesSnap, rolesSnap] = await Promise.all([
    db.collection('memberAuthBindings').get(),
    db.collection('memberCurrentStates').get(),
    db.collection('memberRoleCatalog').get()
  ]);
  const stateByPerson = new Map(statesSnap.docs.map(d => [d.id, d.data()]));
  const roleMap = new Map(rolesSnap.docs.map(d => [d.id, d.data()]));

  const activeBindings = bindingsSnap.docs
    .map(d => ({ uid: d.id, ...d.data() }))
    .filter(b => b.active === true && b.domainVersion === 'm11' && b.idPessoa);

  const heads = activeBindings.length
    ? await db.getAll(...activeBindings.map(b => db.doc('memberAggregateHeads/' + b.idPessoa)))
    : [];

  const fnPaths = new Set();
  const fnPathsByPerson = new Map();
  heads.forEach((snap, idx) => {
    const pid = activeBindings[idx].idPessoa;
    const paths = (snap.exists ? (snap.data().paths || []) : []).filter(p => p.startsWith('memberFunctions/'));
    fnPathsByPerson.set(pid, paths);
    paths.forEach(p => fnPaths.add(p));
  });

  const fnSnaps = fnPaths.size ? await db.getAll(...[...fnPaths].map(p => db.doc(p))) : [];
  const fnMap = new Map([...fnPaths].map((p, i) => [p, fnSnaps[i].exists ? fnSnaps[i].data() : null]));

  const ROLE_SCOPE = {
    DIRETOR_ADMINISTRATIVO: 'ADMINISTRACAO',
    PRESIDENTE: 'PRESIDENCIA',
    VICE_PRESIDENTE: 'PRESIDENCIA',
    DIRETOR_RECURSOS_HUMANOS: 'RECURSOS_HUMANOS',
    DIRETOR_COMUNICACAO: 'COMUNICACAO'
  };
  const byRole = {
    DIRETOR_ADMINISTRATIVO: [],
    PRESIDENTE: [],
    VICE_PRESIDENTE: [],
    DIRETOR_RECURSOS_HUMANOS: [],
    DIRETOR_COMUNICACAO: []
  };
  const allBoardUids = new Set();

  for (const b of activeBindings) {
    const st = stateByPerson.get(b.idPessoa);
    if (!st || st.state !== 'MEMBRO_EFETIVO' || st.blocked || st.stale || st.technicalAccount) continue;
    for (const p of fnPathsByPerson.get(b.idPessoa) || []) {
      const f = fnMap.get(p);
      const role = f?.idCargo && roleMap.get(f.idCargo);
      if (!f || !role || role.active === false) continue;
      const start = f.startDate || '';
      const end = f.endDateReal || f.endDatePlanned || '';
      if ((start && today < start) || f.endDateReal || (end && today > end)) continue;
      const expectedScope = ROLE_SCOPE[role.roleKey];
      if (byRole[role.roleKey] && expectedScope && (!f.scopeKey || f.scopeKey === expectedScope)) {
        if (!byRole[role.roleKey].some(x => x.personId === b.idPessoa && x.uid === b.uid)) {
          byRole[role.roleKey].push({ uid: b.uid, personId: b.idPessoa, functionId: f.id });
          allBoardUids.add(b.uid);
        }
      }
    }
  }
  return { byRole, allBoardUids: [...allBoardUids].sort() };
}

function buildRolePolicy({ id, existing, now, expMs, roleKey, actorScope, capabilities, allowedPersons, targetsPatch = {} }) {
  return {
    ...(existing || {}),
    schemaVersion: 'act-authz-policy-v13',
    id,
    revision: (existing?.revision || 0) + 1,
    active: true,
    origin: existing?.origin || 'ACT_CANONICAL_APPROVAL',
    approvalRef: existing?.approvalRef || APPROVAL_REF,
    issuedAt: Timestamp.fromMillis(now - 60000),
    expiresAt: Timestamp.fromMillis(expMs),
    proofKind: 'ROLE',
    actorSelector: { kind: 'ROLE', roleKey, group: 'DIRETORIA', actorScope },
    capabilities: [...new Set(capabilities)],
    fieldMasks: Object.fromEntries([...new Set(capabilities)].map(c => [c, existing?.fieldMasks?.[c] || []])),
    targets: {
      ownPerson: false,
      allowedTargetScopes: targetsPatch.allowedTargetScopes ?? existing?.targets?.allowedTargetScopes ?? ['ACTIVITIES'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: uniqueSorted(allowedPersons),
      allowedResources: targetsPatch.allowedResources ?? existing?.targets?.allowedResources ?? [],
      ...(targetsPatch.resourceScope !== undefined ? (targetsPatch.resourceScope ? { resourceScope: targetsPatch.resourceScope } : {}) : (existing?.targets?.resourceScope ? { resourceScope: existing.targets.resourceScope } : {}))
    }
  };
}

async function main() {
  const apply = process.argv.includes('--apply');
  const now = Date.now();
  const exp180d = now + 180 * 86400000;
  const today = cuiabaDay(now);

  const client = new OAuth2Client();
  client.setCredentials({ access_token: accessTokenForDev() });
  const db = new Firestore({
    projectId: DEV_PROJECT,
    auth: new GoogleAuth({ authClient: client, projectId: DEV_PROJECT, quotaProjectId: DEV_PROJECT })
  });
  assert.equal(db.projectId, DEV_PROJECT, 'REFUSED_NON_DEV_PROJECT');

  try {
    const { byRole, allBoardUids } = await discoverActiveBoardActors(db, today);
    const daPersons = uniqueSorted(byRole.DIRETOR_ADMINISTRATIVO.map(x => x.personId));
    const presPersons = uniqueSorted(byRole.PRESIDENTE.map(x => x.personId));
    const vicePersons = uniqueSorted(byRole.VICE_PRESIDENTE.map(x => x.personId));
    const daUids = uniqueSorted(byRole.DIRETOR_ADMINISTRATIVO.map(x => x.uid));
    const presUids = uniqueSorted(byRole.PRESIDENTE.map(x => x.uid));
    const viceUids = uniqueSorted(byRole.VICE_PRESIDENTE.map(x => x.uid));

    assert.ok(daPersons.length >= 1, 'Expected at least 1 active DEV DIRETOR_ADMINISTRATIVO');
    assert.ok(presPersons.length >= 1, 'Expected at least 1 active DEV PRESIDENTE');

    const paths = [
      'activityExecutorControl/current',
      'projectionRecoveryControl/current',
      'institutionalParameterControl/current',
      'institutionalDirectoryControl/current',
      'portalReaderControl/current',
      'institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA',
      'institutionalOperationalParameters/APRESENTACOES_ITENS_POR_PAGINA',
      'actFlowExecutorScopes/CF_ACT_FLOWS_20261018',
      'actFlowExecutorScopes/SYN_ACT_RESTRUCT_20261204',
      'activityExecutorScopes/SYN_ACT_RESTRUCT_CYCLE_20261204',
      'activityExecutorScopes/SYN_ACT_RESTRUCT_CYCLE_20261204_B',
      'memberAuthzPolicies/ACT_OPERATIONAL_ADMIN',
      'memberAuthzPolicies/SYN_ACT_ADMIN_DEV_20261204',
      'memberAuthzPolicies/ACT_PRESENTATION_ADMIN',
      'memberAuthzPolicies/ACT_REAL_BOARD',
      'memberAuthzPolicies/DEV_EXTRA_CALL_AUTH_20261113',
      'memberAuthzPolicies/CF_ACT_FLOWS_20261018_ROLE_ACT',
      'memberAuthzPolicies/CF_ACT_FLOWS_20261018_ROLE_PRESENTATION',
      'memberAuthzPolicies/SYN_ACT_VICE_DEV_20261204',
      'memberAuthzPolicies/SYN_PORTAOB_PARAM_ADMIN',
      'memberAuthzPolicies/SYN_PORTAOB_PARAM_PRES',
      'memberAuthzPolicies/SYN_PORTAOB_DIR_READ_ADMIN',
      'memberAuthzPolicies/SYN_PORTAOB_DIR_READ_PRES',
      'memberAuthzPolicies/SYN_PORTAOB_THEX_ADMIN',
      'commandExecutorRoutes/ACT_FLOW_ACTIVITY_CREATE',
      'commandExecutorRoutes/ACT_FLOW_ACTIVITY_SAVE',
      'commandExecutorRoutes/ACT_FLOW_ACTIVITY_PUBLICATION_SET',
      'commandExecutorRoutes/ACT_FLOW_ACTIVITY_REALIZE',
      'commandExecutorRoutes/ACT_FLOW_ACTIVITY_RECTIFICATION_PROPOSE',
      'commandExecutorRoutes/ACT_FLOW_ACTIVITY_RECTIFICATION_DECIDE',
      'commandExecutorRoutes/ACT_FLOW_ACTIVITY_RECTIFICATION_REVOKE',
      'commandExecutorRoutes/ACT_FLOW_ATTENDANCE_FINALIZE',
      'commandExecutorRoutes/ACT_FLOW_ATTENDANCE_SAVE_DRAFT',
      'commandExecutorRoutes/ACT_FLOW_ATTENDANCE_ROSTER_APPLY',
      'commandExecutorRoutes/ACT_FLOW_ATTENDANCE_REOPEN',
      'commandExecutorRoutes/ACT_FLOW_ATTENDANCE_RECORD',
      'commandExecutorRoutes/ACT_FLOW_ATTENDANCE_CORRECT',
      'commandExecutorRoutes/ACT_FLOW_ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN',
      'commandExecutorRoutes/ACT_FLOW_ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE',
      'commandExecutorRoutes/ACT_FLOW_ATTENDANCE_EXTRAORDINARY_AUTHORIZE',
      'commandExecutorRoutes/ACT_FLOW_ATTENDANCE_EXTRAORDINARY_REVOKE',
      'commandExecutorRoutes/ACT_FLOW_THEME_REGULARIZE_ADMIN',
      'commandExecutorRoutes/ACTIVITY_CREATE',
      'commandExecutorRoutes/ACTIVITY_EDIT',
      'commandExecutorRoutes/ACTIVITY_PUBLISH',
      'commandExecutorRoutes/ACTIVITY_HIDE',
      'commandExecutorRoutes/ACTIVITY_CANCEL',
      'commandExecutorRoutes/ACTIVITY_REOPEN',
      'commandExecutorRoutes/ACTIVITY_REALIZE',
      ...PRESENTATION_ROUTE_KEYS.map(k => 'commandExecutorRoutes/' + k),
      'commandExecutorRoutes/ACT_FLOW_ACTIVITY_ADMIN_REVIEW',
      'commandExecutorRoutes/ACT_FLOW_PRESENTATION_CONTINUITY_CONNECT'
    ];
    const snaps = await db.getAll(...uniqueSorted(paths).map(p => db.doc(p)));
    const cur = Object.fromEntries(uniqueSorted(paths).map((p, i) => [p, snaps[i].exists ? snaps[i].data() : null]));

    assert.equal(cur['commandExecutorRoutes/ACT_FLOW_ACTIVITY_ADMIN_REVIEW']?.state, 'CLOSED');
    assert.equal(cur['commandExecutorRoutes/ACT_FLOW_PRESENTATION_CONTINUITY_CONNECT']?.state, 'CLOSED');

    const writes = {};

    // 1. Align DEV ACT/Presentation ROLE policies with PROD parity for ALL active DEV role holders (never coreDevAdmins bypass)
    const daActCaps = ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE', 'ACTIVITY_CONFIG_MANAGE', 'ACTIVITY_MODEL_AUTHOR', 'ACTIVITY_MODEL_APPROVE', 'ACTIVITY_MODEL_USAGE_MANAGE'];
    writes['memberAuthzPolicies/ACT_OPERATIONAL_ADMIN'] = buildRolePolicy({
      id: 'ACT_OPERATIONAL_ADMIN', existing: cur['memberAuthzPolicies/ACT_OPERATIONAL_ADMIN'],
      now, expMs: exp180d, roleKey: 'DIRETOR_ADMINISTRATIVO', actorScope: 'ADMINISTRACAO',
      capabilities: daActCaps, allowedPersons: daPersons,
      targetsPatch: { allowedTargetScopes: ['ACTIVITIES'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
    });
    writes['memberAuthzPolicies/SYN_ACT_ADMIN_DEV_20261204'] = buildRolePolicy({
      id: 'SYN_ACT_ADMIN_DEV_20261204', existing: cur['memberAuthzPolicies/SYN_ACT_ADMIN_DEV_20261204'],
      now, expMs: exp180d, roleKey: 'DIRETOR_ADMINISTRATIVO', actorScope: 'ADMINISTRACAO',
      capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE', 'PRESENTATION_BOARD_READ'],
      allowedPersons: daPersons,
      targetsPatch: { allowedTargetScopes: ['ACTIVITIES'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
    });
    writes['memberAuthzPolicies/ACT_REAL_BOARD'] = buildRolePolicy({
      id: 'ACT_REAL_BOARD', existing: cur['memberAuthzPolicies/ACT_REAL_BOARD'],
      now, expMs: exp180d, roleKey: 'DIRETOR_ADMINISTRATIVO', actorScope: 'ADMINISTRACAO',
      capabilities: ['ACTIVITY_BOARD_READ'], allowedPersons: daPersons,
      targetsPatch: { allowedTargetScopes: ['ACTIVITIES'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
    });
    const daPresCaps = ['PRESENTATION_BOARD_READ', 'PRESENTATION_PLAN_MANAGE', 'PRESENTATION_ACTIVITY_CREATE', 'PRESENTATION_COMPOSITION_MANAGE', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_COMPATIBILITY_REVIEW', 'PRESENTATION_DYNAMIC_DECIDE', 'PRESENTATION_REALIZATION_RECOGNIZE', 'PRESENTATION_MATERIAL_REVIEW'];
    writes['memberAuthzPolicies/ACT_PRESENTATION_ADMIN'] = buildRolePolicy({
      id: 'ACT_PRESENTATION_ADMIN', existing: cur['memberAuthzPolicies/ACT_PRESENTATION_ADMIN'],
      now, expMs: exp180d, roleKey: 'DIRETOR_ADMINISTRATIVO', actorScope: 'ADMINISTRACAO',
      capabilities: daPresCaps, allowedPersons: daPersons,
      targetsPatch: { allowedTargetScopes: ['PRESENTATIONS_PLAN'], allowedResources: [], resourceScope: { kind: 'PRESENTATIONS', cycleAccess: 'ALL' } }
    });
    writes['memberAuthzPolicies/SYN_PORTAOB_THEX_ADMIN'] = buildRolePolicy({
      id: 'SYN_PORTAOB_THEX_ADMIN', existing: cur['memberAuthzPolicies/SYN_PORTAOB_THEX_ADMIN'],
      now, expMs: exp180d, roleKey: 'DIRETOR_ADMINISTRATIVO', actorScope: 'ADMINISTRACAO',
      capabilities: ['PRESENTATION_BOARD_READ', 'PRESENTATION_PLAN_MANAGE', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_MATERIAL_REVIEW'],
      allowedPersons: daPersons,
      targetsPatch: { allowedTargetScopes: ['PRESENTATIONS_PLAN'], allowedResources: [], resourceScope: { kind: 'PRESENTATIONS', cycleAccess: 'ALL' } }
    });
    writes['memberAuthzPolicies/DEV_EXTRA_CALL_AUTH_20261113'] = buildRolePolicy({
      id: 'DEV_EXTRA_CALL_AUTH_20261113', existing: cur['memberAuthzPolicies/DEV_EXTRA_CALL_AUTH_20261113'],
      now, expMs: exp180d, roleKey: 'DIRETOR_ADMINISTRATIVO', actorScope: 'ADMINISTRACAO',
      capabilities: ['ACTIVITY_ATTENDANCE_EXCEPTION_AUTHORIZE'], allowedPersons: daPersons,
      targetsPatch: { allowedTargetScopes: ['ACTIVITIES'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
    });

    // Presidente policies
    writes['memberAuthzPolicies/CF_ACT_FLOWS_20261018_ROLE_ACT'] = buildRolePolicy({
      id: 'CF_ACT_FLOWS_20261018_ROLE_ACT', existing: cur['memberAuthzPolicies/CF_ACT_FLOWS_20261018_ROLE_ACT'],
      now, expMs: exp180d, roleKey: 'PRESIDENTE', actorScope: 'PRESIDENCIA',
      capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE', 'ACTIVITY_ATTENDANCE_MANAGE', 'ACTIVITY_CONFIG_MANAGE', 'ACTIVITY_RECTIFICATION_AUTHORIZE'],
      allowedPersons: presPersons,
      targetsPatch: { allowedTargetScopes: ['ACTIVITIES'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
    });
    writes['memberAuthzPolicies/CF_ACT_FLOWS_20261018_ROLE_PRESENTATION'] = buildRolePolicy({
      id: 'CF_ACT_FLOWS_20261018_ROLE_PRESENTATION', existing: cur['memberAuthzPolicies/CF_ACT_FLOWS_20261018_ROLE_PRESENTATION'],
      now, expMs: exp180d, roleKey: 'PRESIDENTE', actorScope: 'PRESIDENCIA',
      capabilities: ['PRESENTATION_BOARD_READ', 'PRESENTATION_PLAN_MANAGE', 'PRESENTATION_ACTIVITY_CREATE', 'PRESENTATION_COMPOSITION_MANAGE', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_COMPATIBILITY_REVIEW', 'PRESENTATION_DYNAMIC_DECIDE', 'PRESENTATION_REALIZATION_RECOGNIZE', 'PRESENTATION_MATERIAL_REVIEW', 'PRESENTATION_PHOTO_MANAGE', 'PRESENTATION_PUBLICATION_MANAGE', 'PRESENTATION_MATERIAL_EXCEPTION'],
      allowedPersons: presPersons,
      targetsPatch: { allowedTargetScopes: ['PRESENTATIONS_PLAN'], allowedResources: [], resourceScope: { kind: 'PRESENTATIONS', cycleAccess: 'ALL' } }
    });

    // Vice-Presidente policy
    writes['memberAuthzPolicies/SYN_ACT_VICE_DEV_20261204'] = buildRolePolicy({
      id: 'SYN_ACT_VICE_DEV_20261204', existing: cur['memberAuthzPolicies/SYN_ACT_VICE_DEV_20261204'],
      now, expMs: exp180d, roleKey: 'VICE_PRESIDENTE', actorScope: 'PRESIDENCIA',
      capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE', 'ACTIVITY_ATTENDANCE_MANAGE', 'ACTIVITY_CONFIG_MANAGE', 'ACTIVITY_RECTIFICATION_AUTHORIZE'],
      allowedPersons: vicePersons,
      targetsPatch: { allowedTargetScopes: ['ACTIVITIES'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
    });

    // 2. Operational Parameters + Directory Read policies for ALL active DA + Presidente (no bypass)
    const dirResources = ['institutionalDirectory/identity', 'institutionalDirectory/parameters', 'institutionalDirectory/norms', 'institutionalDirectory/governance'];
    const paramResources = [
      'institutionalOperationalParameters/ATIVIDADES_DESTACAR_PROXIMA',
      'institutionalOperationalParameters/ATIVIDADES_ITENS_POR_PAGINA',
      'institutionalOperationalParameters/APRESENTACOES_ITENS_POR_PAGINA'
    ];
    const paramCaps = ['INSTITUTIONAL_PARAMETER_PROPOSE', 'INSTITUTIONAL_PARAMETER_ACKNOWLEDGE', 'INSTITUTIONAL_PARAMETER_DECIDE'];

    const paramAdminPol = {
      schemaVersion: 'member-authz-policy-v13',
      id: 'SYN_PORTAOB_PARAM_ADMIN',
      revision: (cur['memberAuthzPolicies/SYN_PORTAOB_PARAM_ADMIN']?.revision || 0) + 1,
      active: true,
      origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: APPROVAL_REF,
      issuedAt: Timestamp.fromMillis(now - 60000),
      expiresAt: Timestamp.fromMillis(exp180d),
      proofKind: 'ROLE',
      capabilities: paramCaps,
      actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: daPersons, allowedResources: paramResources },
      fieldMasks: Object.fromEntries(paramCaps.map(c => [c, ['value']]))
    };
    const paramPresPol = {
      ...paramAdminPol,
      id: 'SYN_PORTAOB_PARAM_PRES',
      revision: (cur['memberAuthzPolicies/SYN_PORTAOB_PARAM_PRES']?.revision || 0) + 1,
      actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
      targets: { ...paramAdminPol.targets, allowedPersons: presPersons }
    };
    writes['memberAuthzPolicies/SYN_PORTAOB_PARAM_ADMIN'] = paramAdminPol;
    writes['memberAuthzPolicies/SYN_PORTAOB_PARAM_PRES'] = paramPresPol;

    const dirReadAdmin = {
      schemaVersion: 'member-authz-policy-v13',
      id: 'SYN_PORTAOB_DIR_READ_ADMIN',
      revision: (cur['memberAuthzPolicies/SYN_PORTAOB_DIR_READ_ADMIN']?.revision || 0) + 1,
      active: true,
      origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: APPROVAL_REF,
      issuedAt: Timestamp.fromMillis(now - 60000),
      expiresAt: Timestamp.fromMillis(exp180d),
      proofKind: 'ROLE',
      capabilities: ['INSTITUTIONAL_DIRECTORY_READ'],
      actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: daPersons, allowedResources: dirResources },
      fieldMasks: { INSTITUTIONAL_DIRECTORY_READ: ['summary', 'fields', 'provenance', 'issues', 'canonical'] }
    };
    writes['memberAuthzPolicies/SYN_PORTAOB_DIR_READ_ADMIN'] = dirReadAdmin;
    writes['memberAuthzPolicies/SYN_PORTAOB_DIR_READ_PRES'] = {
      ...dirReadAdmin,
      id: 'SYN_PORTAOB_DIR_READ_PRES',
      revision: (cur['memberAuthzPolicies/SYN_PORTAOB_DIR_READ_PRES']?.revision || 0) + 1,
      actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
      targets: { ...dirReadAdmin.targets, allowedPersons: presPersons }
    };

    // 3. Operational parameters and control
    if (!cur['institutionalOperationalParameters/APRESENTACOES_ITENS_POR_PAGINA']) {
      writes['institutionalOperationalParameters/APRESENTACOES_ITENS_POR_PAGINA'] = {
        schemaVersion: 'institutional-operational-parameter-v1',
        id: 'APRESENTACOES_ITENS_POR_PAGINA',
        revision: 1,
        value: 15,
        mode: 'DIRECT',
        provenance: { kind: 'DEV_HOMOLOGATION_SYNC', at: now }
      };
    }
    const paramCtrl = cur['institutionalParameterControl/current'];
    assert.ok(paramCtrl, 'institutionalParameterControl/current missing');
    const paramActors = uniqueSorted([...daUids, ...presUids]);
    assert.ok(paramActors.length <= 16, 'Parameter actorUids limit exceeded');
    writes['institutionalParameterControl/current'] = {
      ...paramCtrl,
      revision: (paramCtrl.revision || 0) + 1,
      enabled: true,
      publicationEnabled: false,
      actorUids: paramActors,
      policyIds: uniqueSorted([...(paramCtrl.policyIds || []), 'SYN_PORTAOB_PARAM_ADMIN', 'SYN_PORTAOB_PARAM_PRES']),
      parameterIds: ['ATIVIDADES_DESTACAR_PROXIMA', 'ATIVIDADES_ITENS_POR_PAGINA', 'APRESENTACOES_ITENS_POR_PAGINA'],
      ...renewAvailabilityWindow(paramCtrl, now)
    };

    const dirCtrl = cur['institutionalDirectoryControl/current'];
    if (dirCtrl) {
      const nextDirPolicies = uniqueSorted([...(dirCtrl.policyIds || []), 'SYN_PORTAOB_DIR_READ_ADMIN', 'SYN_PORTAOB_DIR_READ_PRES']);
      const nextDirActors = Array.isArray(dirCtrl.actorUids)
        ? uniqueSorted([...(dirCtrl.actorUids || []), ...daUids, ...presUids, ...viceUids])
        : undefined;
      if (nextDirActors) assert.ok(nextDirActors.length <= 16, 'Directory actorUids <= 16 exceeded');
      writes['institutionalDirectoryControl/current'] = {
        ...dirCtrl,
        revision: (dirCtrl.revision || 0) + 1,
        enabled: true,
        policyIds: nextDirPolicies,
        ...(nextDirActors ? { actorUids: nextDirActors } : {}),
        ...(dirCtrl.startsAt !== undefined || dirCtrl.expiresAt !== undefined ? renewAvailabilityWindow(dirCtrl, now) : {})
      };
    }

    // 4. Executor & Reader controls
    const actCtrl = cur['activityExecutorControl/current'];
    assert.ok(actCtrl, 'activityExecutorControl/current missing');
    const ensuredActPolicies = [
      'ACT_OPERATIONAL_ADMIN', 'ACT_PRESENTATION_ADMIN', 'ACT_REAL_BOARD',
      'DEV_EXTRA_CALL_AUTH_20261113', 'CF_ACT_FLOWS_20261018_ROLE_ACT',
      'CF_ACT_FLOWS_20261018_ROLE_PRESENTATION', 'SYN_ACT_ADMIN_DEV_20261204',
      'SYN_ACT_VICE_DEV_20261204', 'SYN_PORTAOB_THEX_ADMIN'
    ];
    // activity-commands.cjs caps DEV activityExecutorControl.policyIds at 16.
    // Omit strict DA subset duplicates and read-only MEMBERS_SELF_READ from executor control
    // while preserving all 21/32 policies in projectionRecoveryControl.
    const redundantExecutorPolicies = new Set([
      'SYN_ACT_ADMIN_DEV_20261204',
      'SYN_PORTAOB_THEX_ADMIN',
      'ACT_REAL_MEMBERS_SELF'
    ]);
    const nextActPolicies = [...new Set([
      ...(actCtrl.policyIds || []),
      ...ensuredActPolicies
    ].filter(id => !redundantExecutorPolicies.has(id)))];
    assert.ok(nextActPolicies.length <= 16, 'activityExecutorControl policyIds (16) exceeded in DEV: ' + nextActPolicies.length);
    const nextActCommands = [...new Set([
      ...(actCtrl.commands || []),
      'ACTIVITY_SAVE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE',
      'ACTIVITY_RECTIFICATION_PROPOSE', 'ACTIVITY_RECTIFICATION_DECIDE', 'ACTIVITY_RECTIFICATION_REVOKE',
      'ATTENDANCE_FINALIZE', 'ATTENDANCE_SAVE_DRAFT', 'ATTENDANCE_ROSTER_APPLY', 'ATTENDANCE_REOPEN',
      'ATTENDANCE_RECORD', 'ATTENDANCE_CORRECT', 'ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN',
      'ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE', 'ATTENDANCE_EXTRAORDINARY_AUTHORIZE',
      'ATTENDANCE_EXTRAORDINARY_REVOKE', 'THEME_REGULARIZE_ADMIN'
    ])];
    writes['activityExecutorControl/current'] = {
      ...actCtrl,
      revision: (actCtrl.revision || 0) + 1,
      enabled: true,
      policyIds: nextActPolicies,
      commands: nextActCommands,
      ...renewAvailabilityWindow(actCtrl, now)
    };

    const prCtrl = cur['projectionRecoveryControl/current'];
    assert.ok(prCtrl, 'projectionRecoveryControl/current missing');
    const nextPrPolicies = [...new Set([...(prCtrl.policyIds || []), ...ensuredActPolicies])];
    assert.ok(nextPrPolicies.length <= MAX_READ_POLICIES, `MAX_READ_POLICIES (${MAX_READ_POLICIES}) exceeded in DEV`);
    const nextPrActors = uniqueSorted([...(prCtrl.actorUids || []), ...daUids, ...presUids, ...viceUids]);
    assert.ok(nextPrActors.length <= 16, 'DEV actorUids <= 16 exceeded');
    writes['projectionRecoveryControl/current'] = {
      ...prCtrl,
      revision: (prCtrl.revision || 0) + 1,
      actorUids: nextPrActors,
      policyIds: nextPrPolicies,
      ...renewAvailabilityWindow(prCtrl, now, { forcePermanent: true }),
      specializedReaders: {
        ...prCtrl.specializedReaders,
        actorUids: nextPrActors
      }
    };

    // 5. Renew active ACT_FLOW_* and ACTIVITY_* execution routes & flow scopes (never reopen CLOSED routes)
    const routeKeysToRenew = [
      'ACT_FLOW_ACTIVITY_CREATE',
      'ACT_FLOW_ACTIVITY_SAVE',
      'ACT_FLOW_ACTIVITY_PUBLICATION_SET',
      'ACT_FLOW_ACTIVITY_REALIZE',
      'ACT_FLOW_ACTIVITY_RECTIFICATION_PROPOSE',
      'ACT_FLOW_ACTIVITY_RECTIFICATION_DECIDE',
      'ACT_FLOW_ACTIVITY_RECTIFICATION_REVOKE',
      'ACT_FLOW_ATTENDANCE_FINALIZE',
      'ACT_FLOW_ATTENDANCE_SAVE_DRAFT',
      'ACT_FLOW_ATTENDANCE_ROSTER_APPLY',
      'ACT_FLOW_ATTENDANCE_REOPEN',
      'ACT_FLOW_ATTENDANCE_RECORD',
      'ACT_FLOW_ATTENDANCE_CORRECT',
      'ACT_FLOW_ATTENDANCE_EXCEPTIONAL_WINDOW_OPEN',
      'ACT_FLOW_ATTENDANCE_EXCEPTIONAL_WINDOW_CLOSE',
      'ACT_FLOW_ATTENDANCE_EXTRAORDINARY_AUTHORIZE',
      'ACT_FLOW_ATTENDANCE_EXTRAORDINARY_REVOKE',
      'ACT_FLOW_THEME_REGULARIZE_ADMIN',
      'ACTIVITY_CREATE',
      'ACTIVITY_EDIT',
      'ACTIVITY_PUBLISH',
      'ACTIVITY_HIDE',
      'ACTIVITY_CANCEL',
      'ACTIVITY_REOPEN',
      'ACTIVITY_REALIZE'
    ];
    for (const rKey of routeKeysToRenew) {
      const p = 'commandExecutorRoutes/' + rKey;
      const rDoc = cur[p];
      if (!rDoc || rDoc.state === 'CLOSED') continue;
      const mergedActors = uniqueSorted([...(rDoc.actorUids || []), ...daUids, ...presUids, ...viceUids]);
      assert.ok(mergedActors.length <= 16, 'Route actorUids <= 16 exceeded on ' + rKey);
      const isActivityRoute = ['ACTIVITY_CREATE', 'ACTIVITY_EDIT', 'ACTIVITY_PUBLISH', 'ACTIVITY_HIDE', 'ACTIVITY_CANCEL', 'ACTIVITY_REOPEN', 'ACTIVITY_REALIZE'].includes(rKey);
      const mergedCycleIds = isActivityRoute
        ? uniqueSorted([...(rDoc.cycleIds || []), 'SYN_ACT_RESTRUCT_CYCLE_20261204', 'SYN_ACT_RESTRUCT_CYCLE_20261204_B'])
        : undefined;
      const mergedTypeIds = isActivityRoute
        ? uniqueSorted([...(rDoc.typeIds || []), 'SYN_ACT_TYP_REUNIAO', 'SYN_ACT_TYP_WORKSHOP'])
        : undefined;
      if (isActivityRoute) {
        assert.ok(mergedCycleIds.length <= 8, 'Route cycleIds <= 8 exceeded on ' + rKey);
        assert.ok(mergedTypeIds.length <= 16, 'Route typeIds <= 16 exceeded on ' + rKey);
      }
      writes[p] = {
        ...rDoc,
        revision: (rDoc.revision || 0) + 1,
        state: 'ACTIVE',
        ...(rKey === 'ACT_FLOW_ACTIVITY_REALIZE' ? { scopeId: 'SYN_ACT_RESTRUCT_20261204' } : {}),
        actorUids: mergedActors,
        ...(isActivityRoute ? { cycleIds: mergedCycleIds, typeIds: mergedTypeIds } : {}),
        ...renewAvailabilityWindow(rDoc, now)
      };
    }

    for (const cycleId of ['SYN_ACT_RESTRUCT_CYCLE_20261204', 'SYN_ACT_RESTRUCT_CYCLE_20261204_B']) {
      const sp = 'activityExecutorScopes/' + cycleId;
      writes[sp] = {
        ...(cur[sp] || {}),
        projectId: DEV_PROJECT,
        synthetic: true,
        cycleId
      };
    }

    for (const rKey of PRESENTATION_ROUTE_KEYS) {
      const p = 'commandExecutorRoutes/' + rKey;
      const rDoc = cur[p];
      if (!rDoc || rDoc.state !== 'ACTIVE') continue;
      if (windowLive(toPlainForDomain(rDoc), now)) continue;
      writes[p] = {
        ...rDoc,
        revision: (rDoc.revision || 0) + 1,
        ...renewAvailabilityWindow(rDoc, now)
      };
    }

    const flowScopesRenewed = [];
    const cfCommands = cur['actFlowExecutorScopes/CF_ACT_FLOWS_20261018']?.operational?.commands || [];
    const cfReadOnly = cur['actFlowExecutorScopes/CF_ACT_FLOWS_20261018']?.operational?.readOnlyPaths || [];
    const sharedOperationalCycles = [
      'DEV_EXTRA_CYCLE_20261113',
      'SYN_CPI_BOARD_20261113',
      'SYN_ACT_RESTRUCT_CYCLE_20261204',
      'SYN_ACT_RESTRUCT_CYCLE_20261204_B'
    ];
    for (const scopePath of ['actFlowExecutorScopes/CF_ACT_FLOWS_20261018', 'actFlowExecutorScopes/SYN_ACT_RESTRUCT_20261204']) {
      const sDoc = cur[scopePath];
      if (!sDoc) continue;
      const isRestruct = scopePath === 'actFlowExecutorScopes/SYN_ACT_RESTRUCT_20261204';
      const nextCycleIds = uniqueSorted([...(sDoc.operational?.cycleIds || []), ...sharedOperationalCycles]);
      assert.ok(nextCycleIds.length <= 8, 'actFlowExecutorScope operational.cycleIds <= 8 exceeded on ' + scopePath);
      const nextOperational = sDoc.operational
        ? {
            ...sDoc.operational,
            cycleIds: nextCycleIds,
            ...(isRestruct
              ? {
                  commands: uniqueSorted([...(sDoc.operational.commands || []), ...cfCommands]),
                  readOnlyPaths: uniqueSorted([...(sDoc.operational.readOnlyPaths || []), ...cfReadOnly])
                }
              : {})
          }
        : undefined;
      const nextResourcePaths = isRestruct
        ? uniqueSorted([
            ...(sDoc.resourcePaths || []),
            'canonicalActivities/SYN_CPI_BDS_ACT',
            'presentationCycles/SYN_CPI_BOARD_20261113',
            'activityFrequencyPeriods/SYN_PER_ACT_2026',
            'activityRealizations/SYN_RZ_REALIZED_20261204',
            'presentationCycles/SYN_ACT_RESTRUCT_CYCLE_20261204/configRevisions/CFG_SYN_RESTRUCT',
            'presentationCycles/SYN_ACT_RESTRUCT_CYCLE_20261204_B/configRevisions/CFG_SYN_RESTRUCT_B'
          ])
        : sDoc.resourcePaths;
      writes[scopePath] = {
        ...sDoc,
        ...(nextOperational ? { operational: nextOperational } : {}),
        ...(nextResourcePaths ? { resourcePaths: nextResourcePaths } : {}),
        ...(typeof sDoc.revision === 'number' ? { revision: sDoc.revision + 1 } : {}),
        ...(sDoc.startsAt !== undefined || sDoc.expiresAt !== undefined ? renewAvailabilityWindow(sDoc, now) : {})
      };
      flowScopesRenewed.push(scopePath.split('/')[1]);
    }

    // 6. Bump portalReaderControl/current.generation preserving PERMANENT + expiresAt: null
    const gate = cur['portalReaderControl/current'];
    assert.ok(gate?.enabled, 'portalReaderControl/current missing or disabled');
    writes['portalReaderControl/current'] = {
      ...gate,
      generation: (gate.generation || 1) + 1,
      ...renewAvailabilityWindow(gate, now, { forcePermanent: gate.availabilityMode === 'PERMANENT' })
    };

    // Mandatory pre-commit Core contract verification on every planned write
    validatePlannedWrites(writes, now);

    const summary = {
      projectId: DEV_PROJECT,
      mode: apply ? 'APPLY' : 'DRY_RUN',
      today,
      discoveredRoles: {
        DIRETOR_ADMINISTRATIVO: byRole.DIRETOR_ADMINISTRATIVO.length,
        PRESIDENTE: byRole.PRESIDENTE.length,
        VICE_PRESIDENTE: byRole.VICE_PRESIDENTE.length,
        DIRETOR_RECURSOS_HUMANOS: byRole.DIRETOR_RECURSOS_HUMANOS.length,
        DIRETOR_COMUNICACAO: byRole.DIRETOR_COMUNICACAO.length
      },
      writesCount: Object.keys(writes).length,
      policyIdsCount: nextPrPolicies.length,
      directoryAligned: !!dirCtrl,
      flowScopesRenewed,
      readerGenerationNext: writes['portalReaderControl/current'].generation,
      coreDevAdminsTouched: false
    };

    if (apply) {
      const batch = db.batch();
      for (const [docPath, data] of Object.entries(writes)) {
        assert.ok(!docPath.startsWith('coreDevAdmins/'), 'FORBIDDEN_DEV_ADMIN_BYPASS_WRITE');
        batch.set(db.doc(docPath), data);
      }
      await batch.commit();
      console.log('DEV_AUTHZ_RECONCILED', JSON.stringify(summary, null, 2));
    } else {
      console.log('DEV_AUTHZ_DRY_RUN', JSON.stringify(summary, null, 2));
    }
  } finally {
    await db.terminate();
  }
}

if (require.main === module) {
  main().catch(err => {
    console.error(err);
    process.exitCode = 1;
  });
}

module.exports = {
  DEV_PROJECT,
  MAX_TIMEBOXED_WINDOW_DAYS,
  PRESENTATION_ROUTE_KEYS,
  renewAvailabilityWindow,
  validatePlannedWrites
};
