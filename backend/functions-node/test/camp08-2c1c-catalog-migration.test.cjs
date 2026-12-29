'use strict';
// CAMP-08 · Onda 2C.1-C — Unit tests for:
//  - PERM-13: collegial versioned catalog proposal, enactment, diff, rollback without reactivating delegations
//  - PERM-01: legacy ASSESSOR_COMUNICACAO_1/2 audit + draftApproval invalidation contract
//  - PERM-06: simulateNominalMigration (no summing old+new, SELF preserved, <=16 cap, rollback plan)
//  - PERM-18: institutionalAdminRoleEnabled binding rules (non-delegable, no self-binding, Presidency co-sign on director account)
//  - Decisão 14: mask-only DEV cadastral alignment package (18 exact fields, excludes cpfReveal/rga/academicReference)
//  - PERM_OPERATION_MATRIX completeness (PERM-01..PERM-22)
const { test } = require('node:test');
const a = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');
const { seed } = require('./fixtures.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');

function makeHarness(mutator) {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];
  const now = Date.parse('2026-12-28T15:00:00Z');
  if (mutator) mutator(docs, now);
  const io = (raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'guard') return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: [], jobs: [] } });
    if (x.kind === 'auditClock') return JSON.stringify(now);
    if (x.kind === 'get') {
      const v = docs[x.path];
      return v === undefined ? 'null' : JSON.stringify(encode(v));
    }
    if (x.kind === 'write') {
      if (x.mode === 'delete') delete docs[x.path];
      else docs[x.path] = decode(x.data);
      return 'null';
    }
    if (x.kind === 'query') return '[]';
    return 'null';
  };
  const domain = createDomain(io);
  const run = (code, input) => JSON.parse(domain.run(code, input) ?? 'null');
  return { docs, domain, run, now };
}

test('2C.1-C PERM-13: collegial catalog proposal does not enter into force alone, enact produces diff, rollback creates new revision without reactivating delegations', () => {
  const h = makeHarness();
  const catV1 = h.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
    versionId: 'CAT_V1', revision: 1, includeP7a: false,
    issuedAt: h.now - 86400000, expiresAt: h.now + 86400000 * 90
  });
  const proposedRoles = JSON.parse(JSON.stringify(catV1.roles));
  proposedRoles.DIRETOR_RECURSOS_HUMANOS.p7aAllowed = true;
  proposedRoles.DIRETOR_RECURSOS_HUMANOS.directoryActiveMask = [...proposedRoles.DIRETOR_RECURSOS_HUMANOS.directoryActiveMask, 'academicSummary', 'rga'];

  const proposal = {
    schemaVersion: 'role-competency-proposal-v1',
    proposalId: 'PROP_2C1C_1',
    status: 'PROPOSED',
    proposedByPersonId: 'PES_DA',
    boardDecisionRef: null,
    normativeBasis: 'Regimento Interno GEAPA Art. 20',
    effectiveFrom: '2026-12-29',
    reason: 'Habilitar P7-A para Diretoria de Recursos Humanos',
    targetVersionId: 'CAT_V2',
    proposedRoles,
    expiresAt: h.now + 86400000 * 120
  };
  const checked = h.run('(x)=>f4RoleCompetencyCatalog_().validateCollegialProposal(x.p,x.c,x.now)', { p: proposal, c: catV1, now: h.now });
  a.equal(checked.entersIntoForceAlone, false);
  a.equal(checked.requiresBoardDecision, true);
  a.equal(checked.impactSummary.changedCount, 1);
  a.equal(checked.impactSummary.reactivatesExpiredDelegations, false);

  // Enact WITHOUT board approval fails closed
  a.throws(
    () => h.run('(x)=>f4RoleCompetencyCatalog_().buildEnactedCatalogVersion(x.p,x.c,x.act,x.now)', {
      p: proposal, c: catV1, act: { enactedByPersonId: 'PES_PRES', approvalRef: 'ACT_1', normativeRef: 'REG_2026' }, now: h.now
    }),
    /PROCEDURE_NOT_APPROVED/
  );

  // Enact WITH board decision creates revision 2 with diff
  const enacted = h.run('(x)=>f4RoleCompetencyCatalog_().buildEnactedCatalogVersion(x.p,x.c,x.act,x.now)', {
    p: { ...proposal, status: 'APPROVED_BY_BOARD', boardDecisionRef: 'DEC_BOARD_2026' },
    c: catV1, act: { enactedByPersonId: 'PES_PRES', approvalRef: 'DEC_BOARD_2026', normativeRef: 'REG_2026' }, now: h.now
  });
  a.equal(enacted.catalog.versionId, 'CAT_V2');
  a.equal(enacted.catalog.revision, 2);
  a.equal(enacted.audit.reactivatesExpiredDelegations, false);

  // Rollback creates revision 3 restoring V1 roles without reactivating expired delegations
  const rolled = h.run('(x)=>f4RoleCompetencyCatalog_().buildRollbackCatalogVersion(x.prior,x.cur,x.act,x.now)', {
    prior: catV1, cur: enacted.catalog,
    act: { newVersionId: 'CAT_V3_RB', enactedByPersonId: 'PES_PRES', boardDecisionRef: 'DEC_RB_2026', normativeRef: 'REG_2026', reason: 'Reversão rastreável da versão V2' },
    now: h.now
  });
  a.equal(rolled.catalog.revision, 3);
  a.equal(rolled.rollbackMetadata.rolledBackFromVersionId, 'CAT_V2');
  a.equal(rolled.rollbackMetadata.rolledBackToVersionId, 'CAT_V1');
  a.equal(rolled.rollbackMetadata.reactivatesExpiredDelegations, false);
  a.equal(rolled.catalog.roles.DIRETOR_RECURSOS_HUMANOS.p7aAllowed, false);

  // Layer 1 violation in proposal fails closed
  const badRoles = JSON.parse(JSON.stringify(catV1.roles));
  badRoles.DIRETOR_RECURSOS_HUMANOS.historicalMinimumEnabled = true;
  badRoles.DIRETOR_RECURSOS_HUMANOS.historicalMinimumMask = ['idPessoa', 'displayLabel', 'state'];
  a.throws(
    () => h.run('(x)=>f4RoleCompetencyCatalog_().validateCollegialProposal(x.p,x.c,x.now)', { p: { ...proposal, proposedRoles: badRoles }, c: catV1, now: h.now }),
    /ACCESS_REVOKED/
  );
});

test('2C.1-C: PERM-01..PERM-22 matrix complete, legacy audit flags ASSESSOR_COMUNICACAO & VICE, PERM-06 migration simulation & Decisão 14 package', () => {
  const h = makeHarness();
  const matrix = h.run('()=>f4PermissionsCatalogAudit_().PERM_OPERATION_MATRIX');
  a.equal(matrix.length, 22);
  for (let i = 1; i <= 22; i++) {
    const id = 'PERM-' + String(i).padStart(2, '0');
    a.ok(matrix.some(m => m.id === id), `Missing ${id}`);
  }

  // Legacy audit catches ASSESSOR_COMUNICACAO_1 publishing and nominal MEMBERS_BINDING_MANAGE
  const audit = h.run('(x)=>f4PermissionsCatalogAudit_().auditLegacyOverbroadAccess(x.snap)', {
    snap: {
      policies: [
        { id: 'POL_LEG_COM', active: true, actorSelector: { group: 'ASSESSORIA', roleKey: 'ASSESSOR_COMUNICACAO_1' }, capabilities: ['PUBLIC_CONTENT_MANAGE'] },
        { id: 'GR_BIND', active: true, capabilities: ['MEMBERS_BINDING_MANAGE'] }
      ],
      controls: {
        projectionRecoveryControl: { actorUids: ['U1'] },
        institutionalGovernanceControl: { actorUids: ['U1', 'U2'] }
      }
    }
  });
  a.ok(audit.findings.some(f => f.code === 'LEGACY_ADVISOR_PUBLIC_PUBLISH' && f.severity === 'HIGH'));
  a.ok(audit.findings.some(f => f.code === 'NOMINAL_BINDING_GRANT_ACTIVE'));
  a.ok(audit.findings.some(f => f.code === 'VICE_PRESIDENTE_ACT_AUDIT'));
  a.equal(audit.actorUidsInventory.find(x => x.control === 'projectionRecoveryControl').purpose, 'TECHNICAL_ENVIRONMENT_ADMISSION');
  a.equal(audit.actorUidsInventory.find(x => x.control === 'institutionalGovernanceControl').purpose, 'BUSINESS_AND_PILOT_ADMISSION');

  // PERM-06 simulation on DEV 13/16 shape
  const sim = h.run('(x)=>f4PermissionsCatalogAudit_().simulateNominalMigration(x.snap)', {
    snap: {
      now: h.now,
      portalPolicyIds: ['SELF_1', 'EXP_1', 'OVERLAP_6', 'DIR_ADMIN_7', 'DIR_RH_7', 'BIND_NOM'],
      policiesById: {
        SELF_1: { id: 'SELF_1', active: true, proofKind: 'SELF', capabilities: ['MEMBERS_SELF_READ'], expiresAt: h.now + 86400000 },
        EXP_1: { id: 'EXP_1', active: true, proofKind: 'ROLE', capabilities: ['MEMBERS_INGRESS_EXECUTE'], expiresAt: h.now - 1000 },
        OVERLAP_6: { id: 'OVERLAP_6', active: true, proofKind: 'ROLE', actorSelector: { roleKey: 'DIRETOR_ADMINISTRATIVO' }, capabilities: ['PEOPLE_DIRECTORY_READ'], fieldMasks: { PEOPLE_DIRECTORY_READ: ['a', 'b', 'c', 'd', 'e', 'f'] }, expiresAt: h.now + 86400000 },
        DIR_ADMIN_7: { id: 'DIR_ADMIN_7', active: true, proofKind: 'ROLE', actorSelector: { roleKey: 'DIRETOR_ADMINISTRATIVO' }, capabilities: ['PEOPLE_DIRECTORY_READ'], fieldMasks: { PEOPLE_DIRECTORY_READ: ['a', 'b', 'c', 'd', 'e', 'f', 'g'] }, expiresAt: h.now + 86400000 },
        DIR_RH_7: { id: 'DIR_RH_7', active: true, proofKind: 'ROLE', actorSelector: { roleKey: 'DIRETOR_RECURSOS_HUMANOS' }, capabilities: ['PEOPLE_DIRECTORY_READ'], fieldMasks: { PEOPLE_DIRECTORY_READ: ['a', 'b', 'c', 'd', 'e', 'f', 'g'] }, expiresAt: h.now + 86400000 },
        BIND_NOM: { id: 'BIND_NOM', active: true, proofKind: 'EXPLICIT', capabilities: ['MEMBERS_BINDING_MANAGE'], expiresAt: h.now + 86400000 }
      }
    }
  });
  a.equal(sim.withinCap16, true);
  a.equal(sim.selfPreserved, true);
  a.equal(sim.summedOldAndNew, false);
  a.deepEqual(sim.keptSelf, ['SELF_1']);
  a.equal(sim.expired.length, 1);
  a.deepEqual(sim.overlapping, [{ id: 'OVERLAP_6', supersededBy: 'DIR_ADMIN_7' }]);
  a.deepEqual(sim.preservedNominal.map(x => x.id), ['BIND_NOM']);
  a.equal(sim.rollbackPlan.restorePortalPolicyIds.length, 6);

  // Decisão 14 DEV cadastral alignment package (mask-only, 18 exact fields, excludes cpfReveal/rga/academicReference)
  const pkg = h.run('(x)=>f4PermissionsCatalogAudit_().buildDevCadastralAlignmentPackage(x.snap)', {
    snap: {
      cadastralPolicies: [
        {
          id: 'PEOPLE_CADASTRAL_ADMIN_DEV_20261211',
          actorSelector: { roleKey: 'DIRETOR_ADMINISTRATIVO' },
          fieldMasks: { PEOPLE_CADASTRAL_READ: ['displayName', 'givenNames', 'familyNames', 'preferredName', 'nickname', 'socialName', 'contactEmail', 'phone', 'cpfReveal', 'rga', 'academicReference'] }
        },
        {
          id: 'PEOPLE_CADASTRAL_RH_DEV_20261211',
          actorSelector: { roleKey: 'DIRETOR_RECURSOS_HUMANOS' },
          fieldMasks: { PEOPLE_CADASTRAL_READ: ['displayName', 'givenNames', 'familyNames', 'preferredName', 'nickname', 'socialName', 'contactEmail', 'phone', 'rga', 'academicReference'] }
        }
      ]
    }
  });
  a.equal(pkg.exactTargetFields.length, 18);
  a.equal(pkg.prodP7bReapplied, false);
  a.equal(pkg.diffs[0].afterCount, 18);
  a.deepEqual(pkg.diffs[0].removesForbidden3.sort(), ['academicReference', 'cpfReveal', 'rga']);
  a.deepEqual(pkg.diffs[1].removesForbidden3.sort(), ['academicReference', 'rga']);
  a.equal(pkg.diffs[0].valuesInspected, false);
  a.equal(pkg.diffs[0].cpfMaskedOnly, true);
});

test('2C.1-C PERM-18: institutionalAdminRoleEnabled returns real ROLE auth request for prepare(), fails closed without policyIds, blocks self-binding and requires Presidency co-sign for director target', () => {
  const testNow = Date.now();
  const h = makeHarness((docs) => {
    docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
    docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
    docs['memberBindingAdminControl/current'] = {
      schemaVersion: 'member-binding-admin-control-v1',
      enabled: true,
      projectId: 'geapa-convergencia-dev',
      revision: 1,
      grantIds: [],
      institutionalAdminRoleEnabled: true,
      policyIds: ['BIND_ROLE_POL']
    };
    docs['memberAuthzPolicies/BIND_ROLE_POL'] = {
      schemaVersion: 'member-authz-policy-v13',
      id: 'BIND_ROLE_POL',
      revision: 1,
      active: true,
      origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'SYN_BIND_ROLE',
      issuedAt: Timestamp.fromMillis(testNow - 60000),
      expiresAt: Timestamp.fromMillis(testNow + 3600000),
      proofKind: 'ROLE',
      capabilities: ['MEMBERS_BINDING_MANAGE'],
      actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
      targets: {
        ownPerson: false,
        allowedTargetScopes: ['ADMINISTRACAO'],
        allowedBoards: [],
        allowedRoles: [],
        allowedPersons: ['PES-000002'],
        allowedResources: [],
        commandScopes: ['ACCOUNT_BINDING']
      },
      fieldMasks: { MEMBERS_BINDING_MANAGE: [] }
    };
  });

  const op = 'a'.repeat(32);
  h.docs['memberBindingVerifications/' + op] = {
    schemaVersion: 'member-binding-verification-v1',
    operationId: op,
    ownerUid: 'CF_ADMIN',
    projectId: 'geapa-convergencia-dev',
    personId: 'PES-000002',
    personRevision: h.docs['memberAggregateHeads/PES-000002'].revision,
    account: { uid: 'SYN_TARGET_UID', email: 'target@example.invalid', emailVerified: true, provider: 'google.com' },
    evidence: { kind: 'RGA', identifierId: 'I_SYN', identifierRevision: 1, reference: 'REF_SYN', confirmedBy: 'CF_ADMIN' },
    createdAt: Timestamp.fromMillis(testNow - 1000),
    expiresAt: Timestamp.fromMillis(testNow + 300000)
  };
  const res = h.run('(x)=>f4MemberBindingAdmin_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+600000},clock:()=>x.now}).access(nodeRead,"PES-000002",x.op,"SYN_TARGET_UID")', { now: testNow, op });
  a.ok(res.q !== null, 'Institutional binding must return a real auth request, never null');
  a.equal(res.q.kind, 'ROLE');
  a.equal(res.q.sourceId, 'BIND_ROLE_POL');
  a.equal(res.q.capability, 'MEMBERS_BINDING_MANAGE');
  a.equal(res.institutionalRole, true);
  a.equal(res.executorRoleKey, 'DIRETOR_ADMINISTRATIVO');

  // Verify prepare() succeeds with the returned ROLE auth request (does not throw reading q.admissionExpiresAt)
  const prepared = h.run('(x)=>f4MemberBindingAdmin_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+600000},clock:()=>x.now}).prepare(nodeTx,{operationId:x.op,personId:"PES-000002",confirmed:true})', { now: testNow, op });
  a.equal(prepared.commandType, 'members.binding.associate');
  a.equal(h.docs['devProtectedInputs/' + op].authRequests[0].kind, 'ROLE');

  // Self-binding forbidden
  a.throws(
    () => h.run('(x)=>f4MemberBindingAdmin_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+600000},clock:()=>x.now}).access(nodeRead,"PES-000001",x.op,"SYN_SELF_UID")', { now: testNow, op }),
    /SELF_GRANT_FORBIDDEN/
  );

  // Target DIRETOR_ADMINISTRATIVO without Presidential co-sign fails closed
  h.docs['memberRoleCatalog/C_DIR_2'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'C_DIR_2', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
  h.docs['memberFunctions/FN_DIR_2'] = { ...h.docs['memberFunctions/VIG-001'], id: 'FN_DIR_2', idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'C_DIR_2', cancelled: false, endDateReal: null };
  h.docs['memberAggregateHeads/PES-000002'] = { ...h.docs['memberAggregateHeads/PES-000002'], paths: [...h.docs['memberAggregateHeads/PES-000002'].paths, 'memberFunctions/FN_DIR_2'] };
  a.throws(
    () => h.run('(x)=>f4MemberBindingAdmin_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+600000},clock:()=>x.now}).access(nodeRead,"PES-000002",x.op,"SYN_TARGET_UID")', { now: testNow, op }),
    /PRESIDENT_REQUIRED/
  );

  // Missing matching ROLE policy fails closed (ACCESS_REVOKED), never returning q: null
  h.docs['memberBindingAdminControl/current'] = { ...h.docs['memberBindingAdminControl/current'], policyIds: [] };
  h.docs['memberAggregateHeads/PES-000002'].paths = h.docs['memberAggregateHeads/PES-000002'].paths.filter((p) => p !== 'memberFunctions/FN_DIR_2');
  a.throws(
    () => h.run('(x)=>f4MemberBindingAdmin_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+600000},clock:()=>x.now}).access(nodeRead,"PES-000002",x.op,"SYN_TARGET_UID")', { now: testNow, op }),
    /ACCESS_REVOKED/
  );
});
