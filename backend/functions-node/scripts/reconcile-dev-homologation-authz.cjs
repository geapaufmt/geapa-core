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

const DEV_PROJECT = 'geapa-convergencia-dev';
const APPROVAL_REF = 'DEV_HOMOLOGATION_AUTHZ_PARITY';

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
  const exp90d = now + 90 * 86400000;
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
      'commandExecutorRoutes/ACT_FLOW_ACTIVITY_ADMIN_REVIEW',
      'commandExecutorRoutes/ACT_FLOW_PRESENTATION_CONTINUITY_CONNECT'
    ];
    const snaps = await db.getAll(...paths.map(p => db.doc(p)));
    const cur = Object.fromEntries(paths.map((p, i) => [p, snaps[i].exists ? snaps[i].data() : null]));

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
      ...(cur['memberAuthzPolicies/SYN_PORTAOB_PARAM_ADMIN'] || {}),
      schemaVersion: 'act-authz-policy-v13',
      id: 'SYN_PORTAOB_PARAM_ADMIN',
      revision: (cur['memberAuthzPolicies/SYN_PORTAOB_PARAM_ADMIN']?.revision || 0) + 1,
      active: true,
      origin: 'ACT_CANONICAL_APPROVAL',
      approvalRef: APPROVAL_REF,
      issuedAt: Timestamp.fromMillis(now - 60000),
      expiresAt: Timestamp.fromMillis(exp180d),
      proofKind: 'ROLE',
      actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
      capabilities: paramCaps,
      fieldMasks: Object.fromEntries(paramCaps.map(c => [c, ['value']])),
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: daPersons, allowedResources: paramResources }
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
      ...(cur['memberAuthzPolicies/SYN_PORTAOB_DIR_READ_ADMIN'] || {}),
      schemaVersion: 'act-authz-policy-v13',
      id: 'SYN_PORTAOB_DIR_READ_ADMIN',
      revision: (cur['memberAuthzPolicies/SYN_PORTAOB_DIR_READ_ADMIN']?.revision || 0) + 1,
      active: true,
      origin: 'ACT_CANONICAL_APPROVAL',
      approvalRef: APPROVAL_REF,
      issuedAt: Timestamp.fromMillis(now - 60000),
      expiresAt: Timestamp.fromMillis(exp180d),
      proofKind: 'ROLE',
      actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
      capabilities: ['INSTITUTIONAL_DIRECTORY_READ'],
      fieldMasks: { INSTITUTIONAL_DIRECTORY_READ: ['summary', 'fields', 'provenance', 'issues', 'canonical'] },
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: daPersons, allowedResources: dirResources }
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
      startsAt: preserveTs(paramCtrl.startsAt, Math.min(tsMillis(paramCtrl.startsAt, now - 60000), now - 60000)),
      expiresAt: preserveTs(paramCtrl.expiresAt, exp90d)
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
        ...(dirCtrl.startsAt !== undefined ? { startsAt: preserveTs(dirCtrl.startsAt, Math.min(tsMillis(dirCtrl.startsAt, now - 60000), now - 60000)) } : {}),
        ...(dirCtrl.expiresAt !== undefined ? { expiresAt: preserveTs(dirCtrl.expiresAt, exp90d) } : {})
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
    const nextActPolicies = [...new Set([...(actCtrl.policyIds || []), ...ensuredActPolicies])];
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
      commands: nextActCommands
    };

    const prCtrl = cur['projectionRecoveryControl/current'];
    assert.ok(prCtrl, 'projectionRecoveryControl/current missing');
    const nextPrPolicies = [...new Set([...(prCtrl.policyIds || []), ...ensuredActPolicies])];
    assert.ok(nextPrPolicies.length <= 32, 'MAX_READ_POLICIES (32) exceeded in DEV');
    const nextPrActors = uniqueSorted([...(prCtrl.actorUids || []), ...daUids, ...presUids, ...viceUids]);
    assert.ok(nextPrActors.length <= 16, 'DEV actorUids <= 16 exceeded');
    writes['projectionRecoveryControl/current'] = {
      ...prCtrl,
      revision: (prCtrl.revision || 0) + 1,
      actorUids: nextPrActors,
      policyIds: nextPrPolicies,
      startsAt: preserveTs(prCtrl.startsAt, Math.min(tsMillis(prCtrl.startsAt, now - 60000), now - 60000)),
      expiresAt: preserveTs(prCtrl.expiresAt, exp90d),
      specializedReaders: {
        ...prCtrl.specializedReaders,
        actorUids: nextPrActors
      }
    };

    // 5. Renew active ACT_FLOW_* execution routes & flow scopes (never reopen ACT_FLOW_ACTIVITY_ADMIN_REVIEW or PRESENTATION_CONTINUITY_CONNECT)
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
      'ACT_FLOW_THEME_REGULARIZE_ADMIN'
    ];
    for (const rKey of routeKeysToRenew) {
      const p = 'commandExecutorRoutes/' + rKey;
      const rDoc = cur[p];
      if (!rDoc) continue;
      const mergedActors = uniqueSorted([...(rDoc.actorUids || []), ...daUids, ...presUids, ...viceUids]);
      assert.ok(mergedActors.length <= 16, 'Route actorUids <= 16 exceeded on ' + rKey);
      writes[p] = {
        ...rDoc,
        revision: (rDoc.revision || 0) + 1,
        state: 'ACTIVE',
        actorUids: mergedActors,
        startsAt: preserveTs(rDoc.startsAt, Math.min(tsMillis(rDoc.startsAt, now - 60000), now - 60000)),
        expiresAt: preserveTs(rDoc.expiresAt, exp90d)
      };
    }

    const flowScopesRenewed = [];
    for (const scopePath of ['actFlowExecutorScopes/CF_ACT_FLOWS_20261018', 'actFlowExecutorScopes/SYN_ACT_RESTRUCT_20261204']) {
      const sDoc = cur[scopePath];
      if (!sDoc) continue;
      const nextExpiresMs = Math.max(tsMillis(sDoc.expiresAt, 0), exp90d);
      writes[scopePath] = {
        ...sDoc,
        ...(typeof sDoc.revision === 'number' ? { revision: sDoc.revision + 1 } : {}),
        ...(sDoc.startsAt !== undefined ? { startsAt: preserveTs(sDoc.startsAt, Math.min(tsMillis(sDoc.startsAt, now - 60000), now - 60000)) } : {}),
        ...(sDoc.expiresAt !== undefined ? { expiresAt: preserveTs(sDoc.expiresAt, nextExpiresMs) } : {})
      };
      flowScopesRenewed.push(scopePath.split('/')[1]);
    }

    // 6. Bump portalReaderControl/current.generation to invalidate stale contexts/projections in DEV
    const gate = cur['portalReaderControl/current'];
    assert.ok(gate?.enabled, 'portalReaderControl/current missing or disabled');
    writes['portalReaderControl/current'] = {
      ...gate,
      generation: (gate.generation || 1) + 1,
      ...(gate.startsAt !== undefined ? { startsAt: preserveTs(gate.startsAt, Math.min(tsMillis(gate.startsAt, now - 60000), now - 60000)) } : {}),
      ...(gate.expiresAt !== undefined ? { expiresAt: preserveTs(gate.expiresAt, Math.max(tsMillis(gate.expiresAt, 0), exp90d)) } : {})
    };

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

main().catch(err => {
  console.error(err);
  process.exitCode = 1;
});
