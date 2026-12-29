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
const { Timestamp } = require('firebase-admin/firestore');
const { createDomain } = require('../src/domain.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { PROJECT, EXECUTOR } = require('../src/environment.cjs');
const { fixture } = require('./institutional-fixture.cjs');

const HOUR = 3600000;

function makeCoreEnv(docs) {
  const domain = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] !== undefined ? encode(docs[x.path]) : null);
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
    if (['inspect', 'getAll', 'guard'].includes(x.kind)) return 'null';
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({ root: '', shared: true, executor: EXECUTOR, settings: { commands: [], policyIds: ['SELF_SYN'], jobs: [] } });
    }
    throw Error('UNEXPECTED_IO_' + x.kind);
  });
  return (code, arg) => {
    const r = domain.run(code, arg);
    return r === undefined ? undefined : JSON.parse(r);
  };
}

function makeScenario(now) {
  const h = fixture('DIRETOR_ADMINISTRATIVO');
  const docs = { ...h.docs };
  const sp = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  docs['memberAuthzPolicies/SELF_SYN'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'SELF_SYN', revision: 1, active: true,
    origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN_APPROVAL',
    issuedAt: sp.issuedAt, expiresAt: sp.expiresAt,
    proofKind: 'SELF', capabilities: ['MEMBERS_SELF_READ'], actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: sp.fieldMasks
  };
  docs['memberAuthorityControl/MEMBERS'].selfReadPolicy = { ...sp, policyId: 'SELF_SYN', policyRevision: 1 };
  docs['memberGovernanceBoards/DIR-001'].endDate = '2027-05-31';

  const addPerson = (pid, uid, fnId, cargoId, roleKey, group, scopeKey) => {
    docs['memberIdentities/' + pid] = { ...docs['memberIdentities/PES-000001'], id: pid, idPessoa: pid, displayName: 'Pessoa ' + pid, active: true, technicalAccount: false };
    docs['memberLinks/L_' + pid] = { ...docs['memberLinks/VINC-001'], id: 'L_' + pid, idPessoa: pid, type: 'MEMBRO_EFETIVO', startDate: '2026-01-01', endDate: '2027-12-31', exitDate: null };
    docs['memberRoleCatalog/' + cargoId] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: cargoId, revision: 1, origin: 'FIX', roleKey, group, active: true };
    docs['memberFunctions/' + fnId] = {
      schemaVersion: 'm1-memberFunctions-v4', id: fnId, revision: 1, origin: 'FIX',
      idPessoa: pid, idVinculo: 'L_' + pid, idCargo: cargoId, scopeKey,
      idDiretoria: 'DIR-001', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31',
      endDateReal: null, occupationId: fnId, cancelled: false
    };
    docs['memberAggregateHeads/' + pid] = { schemaVersion: 'm11-head-v1', id: pid, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + pid, 'memberLinks/L_' + pid, 'memberFunctions/' + fnId] };
    docs['memberCurrentStates/' + pid] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: pid, state: 'MEMBRO_EFETIVO', blocked: false };
    docs['memberAuthBindings/' + uid] = { ...docs['memberAuthBindings/CF_ADMIN'], id: uid, uid, idPessoa: pid, bindingVersion: 1, revision: 1, sourceRevision: 1 };
    docs['memberAuthzSubjects/' + pid] = { ...docs['memberAuthzSubjects/PES-000001'], idPessoa: pid, revision: 1, authzEpoch: 1, active: true };
    docs['portalUsers/' + uid] = JSON.parse(h.domain.run('(x)=>f4MemberRepository_().bindingView(x.binding,x.person)', { binding: docs['memberAuthBindings/' + uid], person: docs['memberIdentities/' + pid] }));
  };

  addPerson('PES_DIR_COM', 'UID_DIR_COM', 'FN_DIR_COM', 'C_DIR_COM', 'DIRETOR_COMUNICACAO', 'DIRETORIA', 'COMUNICACAO');
  addPerson('PES_ASS_COM', 'UID_ASS_COM', 'FN_ASS_COM', 'C_ASS_COM', 'ASSESSOR_COMUNICACAO', 'ASSESSORIA', 'COMUNICACAO');
  addPerson('PES_OUTSIDER', 'UID_OUTSIDER', 'FN_OUTSIDER', 'C_OUTSIDER', 'DIRETOR_FINANCEIRO', 'DIRETORIA', 'FINANCAS');

  docs['editorialControl/current'] = {
    schemaVersion: 'editorial-control-v1',
    projectId: PROJECT,
    commandType: 'editorial.public.manage',
    enabled: true,
    executor: EXECUTOR,
    epoch: 1,
    revision: 1,
    actorUids: ['UID_DIR_COM'], // Advisor deliberately NOT in actorUids!
    policyIds: ['PEOPLE_POLICY'],
    availabilityMode: 'TIMEBOXED',
    startsAt: now - 60000,
    expiresAt: now + 72 * HOUR,
    rateLimit: { windowMs: 3600000, maxAdmissions: 120 },
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    delegatedGrantsEnabled: true,
    requireDraftApprovalForDelegated: true,
    blockAdvisorDirectPublish: true
  };
  docs['memberPermissionsControl/current'] = {
    schemaVersion: 'member-permissions-control-v1',
    projectId: PROJECT,
    executor: EXECUTOR,
    enabled: true,
    revision: 1,
    epoch: 1,
    availabilityMode: 'TIMEBOXED',
    startsAt: now - 60000,
    expiresAt: now + 72 * HOUR,
    browserEnabled: true,
    rateLimit: { windowMs: 3600000, maxAdmissions: 120 },
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    pilotScope: {
      pilotId: 'PILOT_COM_72H',
      actorUids: ['UID_DIR_COM', 'UID_ASS_COM'],
      targetPersonIds: ['PES_ASS_COM'],
      allowedActions: ['GRANT_ISSUE', 'GRANT_REVOKE'],
      allowedCapabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'],
      allowedResources: ['canonicalEditorial/about'],
      allowedBoardIds: ['DIR-001']
    }
  };
  // Disable directory control to prove institutionalOnly bootstrap works strictly via delegated editorial grant.
  docs['institutionalDirectoryControl/current'] = { schemaVersion: 'institutional-directory-control-v1', enabled: false, policyIds: [] };

  const grantId = 'GR_CONTEXT_ABOUT';
  docs['memberExplicitGrantIndexes/PES_ASS_COM'] = {
    schemaVersion: 'member-explicit-grant-index-v14',
    id: 'PES_ASS_COM',
    personId: 'PES_ASS_COM',
    revision: 1,
    grantIds: [grantId]
  };
  docs['memberExplicitGrants/' + grantId] = {
    schemaVersion: 'member-explicit-grant-v14',
    id: grantId,
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    grantKind: 'ADVISOR_DELEGATION',
    boardId: 'DIR-001',
    approvalRef: 'APV_CTX_1',
    grantorPersonId: 'PES_DIR_COM',
    grantorFunctionId: 'FN_DIR_COM',
    grantorRoleKey: 'DIRETOR_COMUNICACAO',
    granteeUid: 'UID_ASS_COM',
    granteePersonId: 'PES_ASS_COM',
    granteeFunctionId: 'FN_ASS_COM',
    granteeBindingVersion: 1,
    granteeSubjectEpoch: 1,
    eligibleMemberStates: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE'],
    scopeKeys: ['COMUNICACAO'],
    capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'],
    subdelegable: false,
    sourceGrantId: null,
    issuedAt: now - 60000,
    expiresAt: now + 2 * HOUR,
    revokedAt: null,
    revokedReason: null,
    advisorConfirmationState: null,
    grantScopeMode: 'DOCUMENT',
    scopeRef: null,
    targetAreaScopeKey: 'COMUNICACAO',
    targets: { allowedResources: ['canonicalEditorial/about'], allowedPersons: [], allowedBoards: [], targetScopeKeys: ['COMUNICACAO'] },
    allowedActions: null,
    fieldMasks: null,
    suspended: false,
    suspendedAt: null,
    suspendedByPersonId: null,
    suspendedReason: null,
    suspensionReturnConditions: null,
    singleUse: false,
    singleUseConsumedAt: null,
    singleUseOperationId: null,
    presidentialIntervention: null,
    subdelegationDepth: 0,
    temporaryBoardActRef: null,
    reauthorizedFromGrantId: null,
    pilotFence: { pilotId: 'PILOT_COM_72H', controlEpoch: 1, controlRevision: 1, expiresAt: now + 2 * HOUR }
  };
  return { docs, grantId };
}

test('/act/context advertises admin-conteudo-publico for delegated advisor outside actorUids and fails closed on revoke/expiry/epoch/404/flag-off', () => {
  const now = Date.now();
  const { docs, grantId } = makeScenario(now);
  const run = makeCoreEnv(docs);
  const identity = { uid: 'UID_ASS_COM', expiresAt: now + 6 * HOUR };

  // 1. Active delegated grant enables ONLY admin-conteudo-publico in bootstrap & nav hints (never director, never actorUids expansion).
  const ctx = run('(x)=>f4InstitutionalBootstrapContext_({get:p=>nodeTx.get(p).data(),identity:x.id,now:x.now})', { id: identity, now });
  a.equal(ctx.institutionalOnly, true);
  a.equal(ctx.navigation.director, false);
  a.equal(ctx.navigation.routes['admin-conteudo-publico'], true);
  a.equal(ctx.navigation.routes['admin-atividades'], false);
  a.equal(ctx.navigation.routes['diretoria-competencias'], false);
  a.ok(ctx.validUntil <= now + 60000);
  a.equal(docs['editorialControl/current'].actorUids.includes('UID_ASS_COM'), false);

  const hints = run('(x)=>f4AdministrativeNavigationHints_({get:p=>nodeTx.get(p).data(),identity:x.id,now:x.now,board:false,probe:()=>{throw Error("DENY")}})', { id: identity, now });
  a.equal(hints.routes['admin-conteudo-publico'], true);
  a.equal(hints.director, false);

  // 2. Outsider without grant fails closed.
  a.throws(
    () => run('(x)=>f4InstitutionalBootstrapContext_({get:p=>nodeTx.get(p).data(),identity:x.id,now:x.now})', { id: { uid: 'UID_OUTSIDER', expiresAt: now + HOUR }, now }),
    /AUTHORIZATION_DENIED/
  );
  const outHints = run('(x)=>f4AdministrativeNavigationHints_({get:p=>nodeTx.get(p).data(),identity:x.id,now:x.now,board:false,probe:()=>{throw Error("DENY")}})', { id: { uid: 'UID_OUTSIDER', expiresAt: now + HOUR }, now });
  a.equal(outHints.routes['admin-conteudo-publico'], undefined);

  // 3. delegatedGrantsEnabled = false fails closed immediately.
  docs['editorialControl/current'].delegatedGrantsEnabled = false;
  a.throws(
    () => run('(x)=>f4InstitutionalBootstrapContext_({get:p=>nodeTx.get(p).data(),identity:x.id,now:x.now})', { id: identity, now }),
    /AUTHORIZATION_DENIED/
  );
  docs['editorialControl/current'].delegatedGrantsEnabled = true;

  // 4. Revoked grant fails closed immediately.
  docs['memberExplicitGrants/' + grantId].active = false;
  docs['memberExplicitGrants/' + grantId].revokedAt = now;
  docs['memberExplicitGrants/' + grantId].revokedReason = 'Revogado';
  a.throws(
    () => run('(x)=>f4InstitutionalBootstrapContext_({get:p=>nodeTx.get(p).data(),identity:x.id,now:x.now})', { id: identity, now }),
    /AUTHORIZATION_DENIED/
  );
  const revHints = run('(x)=>f4AdministrativeNavigationHints_({get:p=>nodeTx.get(p).data(),identity:x.id,now:x.now,board:false,probe:()=>{throw Error("DENY")}})', { id: identity, now });
  a.equal(revHints.routes['admin-conteudo-publico'], undefined);
  docs['memberExplicitGrants/' + grantId].active = true;
  docs['memberExplicitGrants/' + grantId].revokedAt = null;
  docs['memberExplicitGrants/' + grantId].revokedReason = null;

  // 5. Expired grant fails closed immediately.
  docs['memberExplicitGrants/' + grantId].expiresAt = now - 1000;
  a.throws(
    () => run('(x)=>f4InstitutionalBootstrapContext_({get:p=>nodeTx.get(p).data(),identity:x.id,now:x.now})', { id: identity, now }),
    /AUTHORIZATION_DENIED/
  );
  docs['memberExplicitGrants/' + grantId].expiresAt = now + 2 * HOUR;

  // 6. Expired memberPermissionsControl/current window fails closed immediately.
  const origPerm = { ...docs['memberPermissionsControl/current'] };
  docs['memberPermissionsControl/current'] = { ...origPerm, expiresAt: now - 1000 };
  a.throws(
    () => run('(x)=>f4InstitutionalBootstrapContext_({get:p=>nodeTx.get(p).data(),identity:x.id,now:x.now})', { id: identity, now }),
    /AUTHORIZATION_DENIED/
  );

  // 7. Epoch bump invalidates grant route hint immediately.
  docs['memberPermissionsControl/current'] = { ...origPerm, epoch: 2 };
  a.throws(
    () => run('(x)=>f4InstitutionalBootstrapContext_({get:p=>nodeTx.get(p).data(),identity:x.id,now:x.now})', { id: identity, now }),
    /AUTHORIZATION_DENIED/
  );

  // 8. Deleted memberPermissionsControl/current (404) fails closed immediately.
  delete docs['memberPermissionsControl/current'];
  a.throws(
    () => run('(x)=>f4InstitutionalBootstrapContext_({get:p=>nodeTx.get(p).data(),identity:x.id,now:x.now})', { id: identity, now }),
    /AUTHORIZATION_DENIED/
  );
});
