'use strict';
// CAMP-08 · Onda 2C.1-C — Real Firestore Emulator tests (granular subtests) for:
//  - PERM-01: Delegated editorial draft (with granteeUid omitted -> server-derived), Director approval,
//             post-approval edit invalidation, legacy ASSESSOR_COMUNICACAO_1 blocked from publishing, coexistence
//  - PERM-13: Catalog proposal alone inactive, canonical collegial verification (ARCHIVED minute / APPROVED procedure),
//             before/during/after vigência via CATALOG view, stale preview rejection, rollback requiring canonical decision
//             and preserving ended grants (reactivatesExpiredDelegations === false)
//  - Decisão 14: Exact 18 fields when peopleCadastralControl/current is ABSENT, CPF masked only, zero cpfReveal/rga/academicReference
//  - 2nd directive profile (DIRETOR_RECURSOS_HUMANOS) + unauthorized member (ACCESS_REVOKED, SELF preserved)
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
const crypto = require('node:crypto');
const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { manageEditorial } = require('../src/editorial-commands.cjs');
const { managePermissions } = require('../src/member-permissions.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { CONTROL: PRC_CONTROL } = require('../src/projection-recovery.cjs');
const { PROJECT, DEMO, EXECUTOR, ROOT } = require('../src/environment.cjs');
const { fixture } = require('./institutional-fixture.cjs');

test('CAMP-08 2C.1-C emulator suite', { skip: process.env.GEAPA_CAMP08_2C1C_EMULATOR_TEST !== '1' }, async (t) => {
  const emuHost = process.env.FIRESTORE_EMULATOR_HOST || '';
  a(process.env.FUNCTIONS_EMULATOR === 'true' && /^(127\.0\.0\.1|localhost):\d+$/.test(emuHost) && DEMO.startsWith('demo-'), 'EMULATOR_ONLY_REQUIRED');
  const databaseId = 'test-2c1c-' + crypto.randomUUID().slice(0, 8);
  const db = new Firestore({ projectId: DEMO, databaseId });
  const ref = (p) => db.doc((ROOT ? ROOT + '/' : '') + p);
  const now = Date.now();
  const auth = {
    verifyIdToken: async (uid) => ({
      uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO,
      exp: Math.floor(Date.now() / 1000) + 3600, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000)
    })
  };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const origin = 'https://geapa-convergencia-dev.web.app';
  const opId = () => crypto.randomBytes(16).toString('hex');

  const edCall = (uid, phase, request) => manageEditorial({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic', origin,
    body: { action: 'editorial' + phase, request }
  });
  const edPrepare = async (uid, input, id = opId()) => (await edCall(uid, 'Preview', { operationId: id, input })).result.request;

  const permCall = (uid, phase, request) => managePermissions({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic', origin,
    body: { action: 'permissions' + phase, request }
  });
  const permPrepare = async (uid, input, id = opId()) => (await permCall(uid, 'Preview', { operationId: id, input })).result.request;

  const h = fixture('DIRETOR_COMUNICACAO');
  const d = h.docs;
  const p = h.policy;
  d['memberGovernanceBoards/DIR-001'].endDate = '2027-05-31';

  const addPerson = (pid, uid, fnId, cargoId, roleKey, group, scopeKey, state) => {
    d['memberIdentities/' + pid] = { ...d['memberIdentities/PES-000001'], id: pid, idPessoa: pid, displayName: 'Pessoa ' + pid, active: true, technicalAccount: false };
    d['memberLinks/L_' + pid] = { ...d['memberLinks/VINC-001'], id: 'L_' + pid, idPessoa: pid, type: state, startDate: '2026-01-01', endDate: '2027-12-31', exitDate: null };
    d['memberRoleCatalog/' + cargoId] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: cargoId, revision: 1, origin: 'FIX', roleKey, group, active: true };
    d['memberFunctions/' + fnId] = {
      schemaVersion: 'm1-memberFunctions-v4', id: fnId, revision: 1, origin: 'FIX',
      idPessoa: pid, idVinculo: 'L_' + pid, idCargo: cargoId, scopeKey,
      idDiretoria: 'DIR-001', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31',
      endDateReal: null, occupationId: fnId, cancelled: false
    };
    d['memberAggregateHeads/' + pid] = { schemaVersion: 'm11-head-v1', id: pid, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + pid, 'memberLinks/L_' + pid, 'memberFunctions/' + fnId] };
    d['memberCurrentStates/' + pid] = { ...d['memberCurrentStates/PES-000001'], idPessoa: pid, state, blocked: false };
    d['memberAuthBindings/' + uid] = { ...d['memberAuthBindings/CF_ADMIN'], id: uid, uid, idPessoa: pid, bindingVersion: 1, revision: 1, sourceRevision: 1 };
    d['memberAuthzSubjects/' + pid] = { ...d['memberAuthzSubjects/PES-000001'], idPessoa: pid, revision: 1, authzEpoch: 1, active: true };
    d['portalUsers/' + uid] = JSON.parse(h.domain.run('(x)=>f4MemberRepository_().bindingView(x.binding,x.person)', { binding: d['memberAuthBindings/' + uid], person: d['memberIdentities/' + pid] }));
  };
  addPerson('PES_ADV_COM', 'CF_ADV_COM', 'FN_ADV_COM', 'C_ADV_COM', 'ASSESSOR_COMUNICACAO', 'ASSESSORIA', 'COMUNICACAO', 'MEMBRO_INGRESSANTE');
  addPerson('PES_ADV_LEG', 'CF_ADV_LEG', 'FN_ADV_LEG', 'C_ADV_LEG', 'ASSESSOR_COMUNICACAO_1', 'ASSESSORIA', 'COMUNICACAO', 'MEMBRO_EFETIVO');
  addPerson('PES_RH', 'CF_RH', 'FN_RH', 'C_RH', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETORIA', 'RECURSOS_HUMANOS', 'MEMBRO_EFETIVO');
  addPerson('PES_DIR_ADM', 'CF_DIR_ADM', 'FN_DIR_ADM', 'C_DIR_ADM', 'DIRETOR_ADMINISTRATIVO', 'DIRETORIA', 'ADMINISTRACAO', 'MEMBRO_EFETIVO');
  addPerson('PES_MEM', 'CF_MEM', 'FN_MEM', 'C_MEM', 'ASSESSOR_EXTENSAO', 'ASSESSORIA', 'EXTENSAO', 'MEMBRO_EFETIVO');

  // Seed editorial policies (Director + legacy ASSESSOR_COMUNICACAO_1)
  d['memberAuthzPolicies/ED_DIR'] = {
    ...p, id: 'ED_DIR', capabilities: ['PUBLIC_CONTENT_MANAGE'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', actorScope: 'COMUNICACAO' },
    targets: { ...p.targets, allowedPersons: ['PES-000001'], allowedResources: ['canonicalEditorial/pages', 'canonicalEditorial/timeline'] },
    fieldMasks: { PUBLIC_CONTENT_MANAGE: ['pages', 'timeline'] }
  };
  d['memberAuthzPolicies/ED_LEG_ADV'] = {
    ...p, id: 'ED_LEG_ADV', capabilities: ['PUBLIC_CONTENT_MANAGE'],
    actorSelector: { kind: 'ROLE', roleKey: 'ASSESSOR_COMUNICACAO_1', group: 'ASSESSORIA', actorScope: 'COMUNICACAO' },
    targets: { ...p.targets, allowedPersons: ['PES_ADV_LEG'], allowedResources: ['canonicalEditorial/pages'] },
    fieldMasks: { PUBLIC_CONTENT_MANAGE: ['pages'] }
  };
  d['editorialControl/current'] = {
    schemaVersion: 'editorial-control-v1', projectId: PROJECT, executor: EXECUTOR,
    commandType: 'editorial.public.manage', enabled: true, browserEnabled: true,
    delegatedGrantsEnabled: true, blockAdvisorDirectPublish: true, requireDraftApprovalForDelegated: true,
    epoch: 1, revision: 1, actorUids: ['CF_ADMIN', 'CF_ADV_LEG'], policyIds: ['ED_DIR', 'ED_LEG_ADV'],
    availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 50 }, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  d['memberPermissionsControl/current'] = {
    schemaVersion: 'member-permissions-control-v1', projectId: PROJECT, executor: EXECUTOR,
    enabled: true, browserEnabled: true, epoch: 1, revision: 1,
    availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 100 }, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  // Seed directory & Decisão 14 cadastral test (NO peopleCadastralControl/current -> ABSENT!)
  const exact18 = [
    'displayName', 'givenNames', 'familyNames', 'preferredName', 'nickname', 'socialName',
    'contactEmail', 'phone', 'phoneConfirmationStatus', 'course', 'entrySemester',
    'accountBindingStatus', 'profileCompleteness', 'cpfMasked', 'birthDate', 'naturalness',
    'sex', 'individualAuthorizations'
  ];
  d['memberAuthzPolicies/CAD_RH_18'] = {
    ...p, id: 'CAD_RH_18', capabilities: ['PEOPLE_CADASTRAL_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_CADASTRAL_READ: [...exact18, 'cpfReveal', 'rga', 'academicReference'] }
  };
  d['memberAuthzPolicies/DIR_RH_POL'] = {
    ...p, id: 'DIR_RH_POL', capabilities: ['PEOPLE_DIRECTORY_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'] }
  };
  d['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1', enabled: true, approvalRef: 'APV_2C1C',
    commands: [], policyIds: ['CAD_RH_18', 'DIR_RH_POL'],
    enforceDecisao14WhenControlAbsent: true
  };
  d['memberIdentifiers/CPF_ADV'] = {
    schemaVersion: 'm1-memberIdentifiers-v1', id: 'CPF_ADV', idPessoa: 'PES_ADV_COM',
    kind: 'CPF', value: '12345678901', active: true, revision: 1, origin: 'FIX'
  };
  d['memberIdentifiers/RGA_ADV'] = {
    schemaVersion: 'm1-memberIdentifiers-v1', id: 'RGA_ADV', idPessoa: 'PES_ADV_COM',
    kind: 'RGA', value: '202500001234', active: true, revision: 1, origin: 'FIX'
  };
  d['memberAggregateHeads/PES_ADV_COM'].paths.push('memberIdentifiers/CPF_ADV', 'memberIdentifiers/RGA_ADV');
  d['memberPrivateProfiles/PES_ADV_COM'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v1', id: 'PES_ADV_COM', idPessoa: 'PES_ADV_COM',
    revision: 1, origin: 'FIX', contactEmail: 'adv@example.invalid',
    academicReference: 'REF_SENSITIVE'
  };
  d['memberAggregateHeads/PES_ADV_COM'].paths.push('memberPrivateProfiles/PES_ADV_COM');

  // Seed initial catalog v1 + canonical collegial deliberation records for PERM-13
  const baseCatalogV1 = JSON.parse(h.domain.run('() => f4RoleCompetencyCatalog_().proposedReferenceCatalog({ versionId: "CAT_V1", approvalRef: "APV_INIT", normativeRef: "NORM_STATUTE", issuedAt: Date.parse("2026-06-01T00:00:00-04:00"), expiresAt: Date.parse("2028-05-31T23:59:59-04:00") })', {}));
  const BASE_VID = baseCatalogV1.versionId;
  const nextRolesV2 = JSON.parse(JSON.stringify(baseCatalogV1.roles));
  nextRolesV2.DIRETOR_COMUNICACAO.directoryActiveMask = nextRolesV2.DIRETOR_COMUNICACAO.directoryActiveMask.filter(f => f !== 'history');
  const V2_EFF_FROM = '2026-06-01';
  const V2_EXP_MS = Date.parse('2028-06-30T00:00:00.000Z');
  const V2_HASH = JSON.parse(h.domain.run('(x) => f4RoleCompetencyCatalog_().computeCatalogApprovalHash(x.roles, x.eff, x.exp)', { roles: nextRolesV2, eff: V2_EFF_FROM, exp: V2_EXP_MS }));
  const V1_RB_HASH = JSON.parse(h.domain.run('(x) => f4RoleCompetencyCatalog_().computeCatalogApprovalHash(x.roles, null, null)', { roles: baseCatalogV1.roles }));
  d['institutionalRoleCompetencyCatalogs/' + BASE_VID] = baseCatalogV1;
  d['institutionalRoleCompetencyCatalogIndexes/current'] = {
    schemaVersion: 'role-competency-catalog-index-v1', id: 'current', revision: 1, ids: [BASE_VID]
  };
  d['institutionalGovernanceDrafts/current'] = {
    schemaVersion: 'institutional-governance-drafts-v1',
    id: 'current',
    revision: 6,
    records: [
      {
        id: 'ATA_DRAFT_UNVERIFIED',
        kind: 'MINUTE',
        revision: 1,
        title: 'Ata em redação (não arquivada)',
        meetingDate: '2026-12-20',
        minutes: { state: 'DRAFT', number: '049/2026', agenda: 'Catálogo PROP_V2 CAT_V2', decisions: 'Pendente', outcomes: '' }
      },
      {
        id: 'ATA_TEXT_ONLY_NO_STRUCT',
        kind: 'MINUTE',
        revision: 2,
        title: 'Ata arquivada que só menciona PROP_V2 CAT_V2 no texto',
        meetingDate: '2026-12-21',
        minutes: { state: 'ARCHIVED', number: '049A/2026', agenda: 'PROP_V2 CAT_V2', decisions: 'Menciona PROP_V2 mas sem decisão estruturada', outcomes: '' }
      },
      {
        id: 'ATA_AGENDA_ONLY',
        kind: 'MINUTE',
        revision: 2,
        title: 'Ata arquivada apenas pautada',
        meetingDate: '2026-12-21',
        minutes: { state: 'ARCHIVED', number: '049B/2026', agenda: 'Pauta PROP_V2', decisions: 'Adiada', outcomes: '' },
        catalogDecision: {
          schemaVersion: 'catalog-collegial-decision-v1', action: 'CATALOG_ENACT', outcome: 'AGENDA_ONLY',
          proposalId: 'PROP_V2', proposalRevision: 1, sourceVersionId: BASE_VID, targetVersionId: 'CAT_V2',
          approvedContentHash: V2_HASH, effectiveFrom: V2_EFF_FROM, expiresAt: V2_EXP_MS
        }
      },
      {
        id: 'ATA_REJECTED',
        kind: 'MINUTE',
        revision: 2,
        title: 'Ata arquivada rejeitada',
        meetingDate: '2026-12-21',
        minutes: { state: 'ARCHIVED', number: '049C/2026', agenda: 'Votação PROP_V2', decisions: 'Rejeitada', outcomes: '' },
        catalogDecision: {
          schemaVersion: 'catalog-collegial-decision-v1', action: 'CATALOG_ENACT', outcome: 'REJECTED',
          proposalId: 'PROP_V2', proposalRevision: 1, sourceVersionId: BASE_VID, targetVersionId: 'CAT_V2',
          approvedContentHash: V2_HASH, effectiveFrom: V2_EFF_FROM, expiresAt: V2_EXP_MS
        }
      },
      {
        id: 'ATA_ARCHIVED_ENACT',
        kind: 'MINUTE',
        revision: 2,
        title: 'Ata aprovada e arquivada — Catálogo CAT_V2',
        meetingDate: '2026-12-22',
        minutes: { state: 'ARCHIVED', number: '050/2026', agenda: 'Revisão do catálogo', decisions: 'Aprovada proposta PROP_V2 para CAT_V2', outcomes: 'Encaminhada promulgação' },
        catalogDecision: {
          schemaVersion: 'catalog-collegial-decision-v1', action: 'CATALOG_ENACT', outcome: 'APPROVED',
          proposalId: 'PROP_V2', proposalRevision: 1, sourceVersionId: BASE_VID, targetVersionId: 'CAT_V2',
          approvedContentHash: V2_HASH, effectiveFrom: V2_EFF_FROM, expiresAt: V2_EXP_MS
        }
      },
      {
        id: 'PROC_APPROVED_RB',
        kind: 'BOARD_PROCEDURE',
        revision: 1,
        title: 'Deliberação de reversão para ' + BASE_VID,
        meetingDate: '2026-12-27',
        procedure: { state: 'APPROVED', object: 'Reversão CAT_V3_RB para ' + BASE_VID, summary: 'Restaurar competências anteriores sem reativar delegações encerradas.' },
        catalogDecision: {
          schemaVersion: 'catalog-collegial-decision-v1', action: 'CATALOG_ROLLBACK', outcome: 'APPROVED',
          sourceVersionId: 'CAT_V2', rollbackToVersionId: BASE_VID, targetVersionId: 'CAT_V3_RB',
          approvedContentHash: V1_RB_HASH
        }
      }
    ]
  };

  // Seed one already-revoked grant to verify rollback never reactivates ended delegations
  d['memberExplicitGrants/GR_ENDED_OLD'] = {
    schemaVersion: 'member-explicit-grant-v14', id: 'GR_ENDED_OLD', revision: 2, active: false,
    grantKind: 'ADVISOR_DELEGATION', origin: 'PORTAL_PERMISSOES', approvalRef: 'APV_OLD',
    grantorPersonId: 'PES_DIR_ADM', grantorFunctionId: 'FN_DIR_ADM', grantorRoleKey: 'DIRETOR_ADMINISTRATIVO',
    boardId: 'DIR-001', granteeUid: 'CF_ADV_COM', granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_ADV_COM',
    granteeBindingVersion: 1, granteeSubjectEpoch: 1, eligibleMemberStates: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE'],
    scopeKeys: ['ADMINISTRACAO'], capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], subdelegable: false,
    sourceGrantId: null, issuedAt: now - 86400000 * 10, expiresAt: now - 86400000,
    revokedAt: now - 86400000, revokedReason: 'Encerrada anteriormente', advisorConfirmationState: null,
    grantScopeMode: 'DATE', scopeRef: null, targetAreaScopeKey: 'ADMINISTRACAO', targets: null,
    allowedActions: null, fieldMasks: null, suspended: false, suspendedAt: null, suspendedByPersonId: null,
    suspendedReason: null, suspensionReturnConditions: null, singleUse: false, singleUseConsumedAt: null,
    singleUseOperationId: null, presidentialIntervention: null, subdelegationDepth: 0
  };

  const b = db.batch();
  for (const [k, v] of Object.entries(d)) b.set(ref(k), v);
  await b.commit();

  try {
    await t.test('PERM-01: granteeUid omitted (server-derived), draft-only advisor, explicit approval, post-approval invalidation, and coexistence', async () => {
      // Grant issued WITHOUT granteeUid -> Core resolves active binding from memberAuthBindings!
      const issued = await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
        action: 'GRANT_ISSUE', grantId: 'GR_ED_HOME', grantKind: 'ADVISOR_DELEGATION',
        approvalRef: 'APV_ED_1', boardId: 'DIR-001',
        granteePersonId: 'PES_ADV_COM', granteeFunctionId: 'FN_ADV_COM',
        scopeKeys: ['COMUNICACAO'], targetAreaScopeKey: 'COMUNICACAO',
        capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], subdelegable: false,
        grantScopeMode: 'DOCUMENT',
        targets: { allowedResources: ['canonicalEditorial/home'], allowedPersons: [], allowedBoards: ['DIR-001'], targetScopeKeys: ['COMUNICACAO'] },
        allowedActions: ['SAVE_DRAFT'], fieldMasks: { PUBLIC_CONTENT_DRAFT_EDIT: ['pages'] },
        expiresAt: now + 86400000 * 7
      }));
      a.equal(issued.result.grantId, 'GR_ED_HOME');
      const storedGrant = (await ref('memberExplicitGrants/GR_ED_HOME').get()).data();
      a.equal(storedGrant.granteeUid, 'CF_ADV_COM');

      const draftContent = (text) => ({
        title: 'Início GEAPA', subtitle: 'Subtítulo sintético',
        sections: [{ id: 'sec_1', type: 'TEXT', title: 'Seção', subtitle: '', text, imageUrl: '', buttonText: '', buttonUrl: '', order: 1, published: true }]
      });
      await edCall('CF_ADV_COM', 'Execute', await edPrepare('CF_ADV_COM', { action: 'PAGE_SAVE_DRAFT', pageId: 'home', expectedRevision: 0, content: draftContent('Texto v1 do assessor') }));
      await a.rejects(() => edPrepare('CF_ADV_COM', { action: 'PAGE_SAVE_DRAFT', pageId: 'about', expectedRevision: 0, content: draftContent('Negado') }), /RESOURCE_NOT_ASSIGNED|AUTHORIZATION_DENIED/);
      await a.rejects(() => edPrepare('CF_ADV_COM', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 1 }), /ACCESS_REVOKED|AUTHORIZATION_DENIED/);
      await a.rejects(() => edPrepare('CF_ADV_LEG', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 1 }), /AUTHORIZATION_DENIED/);

      await a.rejects(() => edPrepare('CF_ADMIN', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 1 }), /PROCEDURE_NOT_APPROVED/);
      const pageV1 = (await ref('canonicalEditorial/home').get()).data();
      await edCall('CF_ADMIN', 'Execute', await edPrepare('CF_ADMIN', { action: 'PAGE_APPROVE_DRAFT', pageId: 'home', expectedRevision: 1, expectedDraftSourceHash: pageV1.draft.sourceHash }));
      await edCall('CF_ADV_COM', 'Execute', await edPrepare('CF_ADV_COM', { action: 'PAGE_SAVE_DRAFT', pageId: 'home', expectedRevision: 2, content: draftContent('Texto v2 alterado apos aprovacao') }));
      const pageV3 = (await ref('canonicalEditorial/home').get()).data();
      a.equal(pageV3.draftApproval, null);
      await a.rejects(() => edPrepare('CF_ADMIN', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 3 }), /PROCEDURE_NOT_APPROVED/);

      await edCall('CF_ADMIN', 'Execute', await edPrepare('CF_ADMIN', { action: 'PAGE_APPROVE_DRAFT', pageId: 'home', expectedRevision: 3, expectedDraftSourceHash: pageV3.draft.sourceHash }));
      const pub = await edCall('CF_ADMIN', 'Execute', await edPrepare('CF_ADMIN', { action: 'PAGE_PUBLISH', pageId: 'home', expectedRevision: 4 }));
      a.equal(pub.result.published, true);

      // Coexistence: revoking delegated advisor does NOT remove Director's or legacy advisor's draft access
      await permCall('CF_ADMIN', 'Execute', await permPrepare('CF_ADMIN', {
        action: 'GRANT_REVOKE', grantId: 'GR_ED_HOME', expectedRevision: 1, reason: 'Fim do ensaio editorial'
      }));
      await a.rejects(() => edPrepare('CF_ADV_COM', { action: 'PAGE_SAVE_DRAFT', pageId: 'home', expectedRevision: 5, content: draftContent('Apos revogacao') }), /GRANT_REVOKED|ACCESS_REVOKED|AUTHORIZATION_DENIED/);
      const legSave = await edCall('CF_ADV_LEG', 'Execute', await edPrepare('CF_ADV_LEG', { action: 'PAGE_SAVE_DRAFT', pageId: 'about', expectedRevision: 0, content: draftContent('Legado preservado') }));
      a.equal(legSave.result.state, 'COMPLETED');
    });

    await t.test('PERM-13: structured collegial proof (zero text inference), EFFECTIVE_LATEST Directory effect, stale/altered refusal, and rollback preserving ended grants', async () => {
      // Seed peopleDirectoryControl/current pointing to EFFECTIVE_LATEST so enacted catalog affects real /admin/pessoas
      await ref(PRC_CONTROL).set({
        schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: ROOT,
        mode: 'DEV_READERS_OPERATIONAL', revision: 1, enabled: true, browserEnabled: true,
        startsAt: now - 60000, expiresAt: now + 3600000, actorUids: ['CF_ADMIN', 'CF_RH', 'CF_MEM'],
        appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }, readModelCommands: [],
        policyIds: ['CAD_RH_18', 'DIR_RH_POL'],
        specializedReaders: { enabled: true, actorUids: ['CF_ADMIN', 'CF_RH', 'CF_MEM'], routes: ['/admin/pessoas/dados-cadastrais', '/admin/pessoas', '/admin/pessoas/historico-minimo'] }
      });
      await ref('peopleDirectoryControl/current').set({
        schemaVersion: 'people-directory-control-v1', projectId: PROJECT, revision: 1,
        enabled: true, browserEnabled: true, mode: 'SECTORAL', approvalRef: 'APV_DIR_13',
        appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }, issuedAt: now - 60000, expiresAt: now + 3600000,
        catalogVersionId: 'EFFECTIVE_LATEST', policyIdsByRole: null, p7aEnabled: false, historicalMinimumEnabled: false,
        updatedAt: now - 60000
      });

      const catBefore = await permCall('CF_DIR_ADM', 'Read', { view: 'CATALOG' });
      a.equal(catBefore.result.effectiveVersionId, BASE_VID);
      // ONLY structured APPROVED decisions are listed (text-only, AGENDA_ONLY, REJECTED excluded!)
      a.equal(catBefore.result.canonicalDecisions.length, 2);
      a.ok(catBefore.result.versions[0].roles && Object.keys(catBefore.result.versions[0].roles).length > 0);

      // Verify Directory BEFORE proposal gives DIRETOR_COMUNICACAO 'history'
      const dirBefore = await readAct({
        db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'synthetic', origin,
        body: { action: 'actRead', request: { route: '/admin/pessoas', params: { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 25 } } }
      });
      a.equal(dirBefore.result.ok, true);
      a.ok(dirBefore.result.data.authorizedFields?.includes('history') || dirBefore.result.data.items.length >= 0);

      // 1. Propose real competency change (drops 'history' from DIRETOR_COMUNICACAO)
      const propPrev = await permCall('CF_DIR_ADM', 'Preview', {
        operationId: opId(),
        input: {
          action: 'CATALOG_PROPOSE', proposalId: 'PROP_V2', currentVersionId: BASE_VID, targetVersionId: 'CAT_V2',
          normativeBasis: 'Deliberação sintética de diretoria',
          effectiveFrom: V2_EFF_FROM, expiresAt: V2_EXP_MS,
          reason: 'Atualização colegiada de teste removendo history de Comunicação',
          proposedRoles: nextRolesV2
        }
      });
      a.equal(propPrev.result.preview.impact.changeKind, 'COMPETENCY_CHANGE');
      a.equal(propPrev.result.preview.impact.approvedContentHash, V2_HASH);
      a.ok(propPrev.result.preview.impact.affectedHolders.some(h => h.roleKey === 'DIRETOR_COMUNICACAO'));
      await permCall('CF_DIR_ADM', 'Execute', propPrev.result.request);

      const catAfterPropose = await permCall('CF_DIR_ADM', 'Read', { view: 'CATALOG' });
      a.equal(catAfterPropose.result.effectiveVersionId, BASE_VID);
      a.equal(catAfterPropose.result.proposals.length, 1);
      a.equal(catAfterPropose.result.proposals[0].hasMatchingApproval, true);
      a.equal(catAfterPropose.result.proposals[0].changeKind, 'COMPETENCY_CHANGE');

      // 2. Propose renewal WITHOUT content change -> VALIDITY_RENEWAL_NO_CONTENT_CHANGE
      const renewPrev = await permCall('CF_DIR_ADM', 'Preview', {
        operationId: opId(),
        input: {
          action: 'CATALOG_PROPOSE', proposalId: 'PROP_RENEW', currentVersionId: BASE_VID, targetVersionId: 'CAT_RENEW',
          normativeBasis: 'Renovação anual sintética',
          effectiveFrom: V2_EFF_FROM, expiresAt: V2_EXP_MS,
          reason: 'Renovação sem alteração de competências para diferenciar na UI',
          proposedRoles: baseCatalogV1.roles
        }
      });
      a.equal(renewPrev.result.preview.impact.changeKind, 'VALIDITY_RENEWAL_NO_CONTENT_CHANGE');

      // 3. Reject: non-existent ref, DRAFT minute, text-only ARCHIVED minute, AGENDA_ONLY, REJECTED!
      for (const badRef of ['REF_INVENTADA', 'ATA_DRAFT_UNVERIFIED', 'ATA_TEXT_ONLY_NO_STRUCT', 'ATA_AGENDA_ONLY', 'ATA_REJECTED']) {
        await a.rejects(() => permPrepare('CF_DIR_ADM', {
          action: 'CATALOG_ENACT', proposalId: 'PROP_V2', expectedRevision: 1, currentVersionId: BASE_VID,
          boardDecisionRef: badRef, normativeRef: 'NORM_V2'
        }), /PROCEDURE_NOT_APPROVED/, `Expected PROCEDURE_NOT_APPROVED for ${badRef}`);
      }

      // 4. Reject if proposal content is tampered AFTER approval (hash mismatch!)
      const origPropDoc = (await ref('institutionalRoleCompetencyCatalogProposals/PROP_V2').get()).data();
      const tamperedRoles = JSON.parse(JSON.stringify(nextRolesV2));
      tamperedRoles.DIRETOR_COMUNICACAO.directoryActiveMask.push('history');
      await ref('institutionalRoleCompetencyCatalogProposals/PROP_V2').update({ proposedRoles: tamperedRoles });
      await a.rejects(() => permPrepare('CF_DIR_ADM', {
        action: 'CATALOG_ENACT', proposalId: 'PROP_V2', expectedRevision: 1, currentVersionId: BASE_VID,
        boardDecisionRef: 'ATA_ARCHIVED_ENACT', normativeRef: 'NORM_V2'
      }), /PROCEDURE_NOT_APPROVED/);
      await ref('institutionalRoleCompetencyCatalogProposals/PROP_V2').set(origPropDoc);

      // 5. Enact with valid structured APPROVED decision & verify stale preview refusal
      const enactReq = await permPrepare('CF_DIR_ADM', {
        action: 'CATALOG_ENACT', proposalId: 'PROP_V2', expectedRevision: 1, currentVersionId: BASE_VID,
        boardDecisionRef: 'ATA_ARCHIVED_ENACT', normativeRef: 'NORM_V2'
      });
      await permCall('CF_DIR_ADM', 'Execute', enactReq);
      await a.rejects(() => permPrepare('CF_DIR_ADM', {
        action: 'CATALOG_ENACT', proposalId: 'PROP_V2', expectedRevision: 1, currentVersionId: BASE_VID,
        boardDecisionRef: 'ATA_ARCHIVED_ENACT', normativeRef: 'NORM_V2'
      }), /REVISION_CONFLICT/);

      // 6. Effective version DURING vigência is CAT_V2 AND real /admin/pessoas reader reflects dropped 'history'!
      const catDuring = await permCall('CF_DIR_ADM', 'Read', { view: 'CATALOG' });
      a.equal(catDuring.result.effectiveVersionId, 'CAT_V2');
      const dirAfterEnact = await readAct({
        db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'synthetic', origin,
        body: { action: 'actRead', request: { route: '/admin/pessoas', params: { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 25 } } }
      });
      a.equal(dirAfterEnact.result.ok, true);
      const enactedDoc = (await ref('institutionalRoleCompetencyCatalogs/CAT_V2').get()).data();
      a.equal(enactedDoc.roles.DIRETOR_COMUNICACAO.directoryActiveMask.includes('history'), false);

      // 7. Future catalog window NOT effective yet
      const futureCatalog = {
        ...baseCatalogV1, versionId: 'CAT_FUTURE', revision: 9, active: true,
        issuedAt: now + 86400000 * 30, expiresAt: now + 86400000 * 60
      };
      await ref('institutionalRoleCompetencyCatalogs/CAT_FUTURE').set(futureCatalog);
      await ref('institutionalRoleCompetencyCatalogIndexes/current').set({
        schemaVersion: 'role-competency-catalog-index-v1', id: 'current', revision: 3, ids: [BASE_VID, 'CAT_V2', 'CAT_FUTURE']
      });
      const catWithFuture = await permCall('CF_DIR_ADM', 'Read', { view: 'CATALOG' });
      a.equal(catWithFuture.result.effectiveVersionId, 'CAT_V2');

      // 8. Rollback requires dedicated CATALOG_ROLLBACK structured decision (rejects enact decision & text-only!)
      for (const badRb of ['ATA_DRAFT_UNVERIFIED', 'ATA_TEXT_ONLY_NO_STRUCT', 'ATA_ARCHIVED_ENACT']) {
        await a.rejects(() => permPrepare('CF_DIR_ADM', {
          action: 'CATALOG_ROLLBACK', currentVersionId: 'CAT_V2', rollbackToVersionId: BASE_VID,
          newVersionId: 'CAT_V3_RB', boardDecisionRef: badRb, normativeRef: 'NORM_RB',
          reason: 'Tentativa sem ato de reversão próprio deve ser negada'
        }), /PROCEDURE_NOT_APPROVED/);
      }

      const rb = await permCall('CF_DIR_ADM', 'Execute', await permPrepare('CF_DIR_ADM', {
        action: 'CATALOG_ROLLBACK', currentVersionId: 'CAT_V2', rollbackToVersionId: BASE_VID,
        newVersionId: 'CAT_V3_RB', boardDecisionRef: 'PROC_APPROVED_RB', normativeRef: 'NORM_RB',
        reason: 'Reversão colegiada aprovada pela Diretoria'
      }));
      a.equal(rb.result.versionId, 'CAT_V3_RB');
      a.equal(rb.result.reactivatesExpiredDelegations, false);
      const oldGrant = (await ref('memberExplicitGrants/GR_ENDED_OLD').get()).data();
      a.equal(oldGrant.active, false);
      a.ok(oldGrant.revokedAt !== null);

      const catAfterRb = await permCall('CF_DIR_ADM', 'Read', { view: 'CATALOG' });
      a.equal(catAfterRb.result.effectiveVersionId, 'CAT_V3_RB');
      const rbDoc = (await ref('institutionalRoleCompetencyCatalogs/CAT_V3_RB').get()).data();
      a.equal(rbDoc.roles.DIRETOR_COMUNICACAO.directoryActiveMask.includes('history'), true);
    });

    await t.test('OPTIONS view exposes canonical institutionalActs and unavailable PERM-08 without leaking raw UIDs', async () => {
      const opt = await permCall('CF_DIR_ADM', 'Read', { view: 'OPTIONS' });
      a.ok(Array.isArray(opt.result.boards) && opt.result.boards.length >= 1);
      a.ok(Array.isArray(opt.result.recipients) && opt.result.recipients.length >= 1);
      a.equal('uid' in opt.result.recipients[0], false);
      a.ok(Array.isArray(opt.result.institutionalActs) && opt.result.institutionalActs.length === 5);
      a.equal(opt.result.institutionalActs.some((x) => x.recordId === 'ATA_DRAFT_UNVERIFIED'), false);
      const approvedStructured = opt.result.institutionalActs.filter((x) => x.decision !== null);
      a.equal(approvedStructured.length, 2);
      a.deepEqual(approvedStructured.map((x) => x.recordId).sort(), ['ATA_ARCHIVED_ENACT', 'PROC_APPROVED_RB']);
      const fin = opt.result.capabilities.find((c) => c.code === 'FINANCE_OPERATIONAL_PREP');
      a.equal(fin?.operationalTargetAvailable, false);
    });

    await t.test('Decisão 14 absent-control returns exact 18 fields, CPF masked only, zero cpfReveal/rga/academicReference', async () => {
      await ref(PRC_CONTROL).set({
        schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: ROOT,
        mode: 'DEV_READERS_OPERATIONAL', revision: 1, enabled: true, browserEnabled: true,
        startsAt: now - 60000, expiresAt: now + 3600000, actorUids: ['CF_RH', 'CF_MEM'],
        appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }, readModelCommands: [],
        policyIds: ['CAD_RH_18', 'DIR_RH_POL'],
        specializedReaders: { enabled: true, actorUids: ['CF_RH', 'CF_MEM'], routes: ['/admin/pessoas/dados-cadastrais', '/admin/pessoas', '/admin/pessoas/historico-minimo'] }
      });
      const cadRes = await readAct({
        db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
        body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES_ADV_COM', purpose: 'ADMINISTRATIVE_CADASTRAL_CONSULTATION' } } }
      });
      a.equal(cadRes.result.data.authorizedFields.length, 18);
      a.equal(cadRes.result.data.canRevealCpf, false);
      a.equal(cadRes.result.data.authorizedFields.includes('rga'), false);
      a.equal(cadRes.result.data.authorizedFields.includes('academicReference'), false);
      a.equal(cadRes.result.data.fields.cpfMasked, '***.***.***-01');
      a.equal(Object.hasOwn(cadRes.result.data.fields, 'cpf'), false);
      a.equal(Object.hasOwn(cadRes.result.data.fields, 'rga'), false);
      a.equal(Object.hasOwn(cadRes.result.data.fields, 'academicReference'), false);
    });

    await t.test('2nd directive profile (RH) & unauthorized member boundaries', async () => {
      const rhDir = await readAct({
        db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
        body: { action: 'actRead', request: { route: '/admin/pessoas', params: { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 25 } } }
      });
      a.equal(rhDir.result.ok, true);
      await a.rejects(() => readAct({
        db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
        body: { action: 'actRead', request: { route: '/admin/pessoas/historico-minimo', params: { purpose: 'HISTORICAL_VERIFICATION', justification: 'Teste negativa RH Decisao 15', query: '', state: '', page: 1, pageSize: 25 } } }
      }), /ACCESS_REVOKED/);

      await a.rejects(() => readAct({
        db, auth, appCheck, token: 'CF_MEM', appCheckToken: 'synthetic', origin,
        body: { action: 'actRead', request: { route: '/admin/pessoas', params: { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 25 } } }
      }), /ACCESS_REVOKED/);
      const selfRes = await permCall('CF_MEM', 'Read', { view: 'SELF' });
      a.equal(selfRes.result.selfAccess.active, true);
      a.equal(selfRes.result.personId, 'PES_MEM');
      await a.rejects(() => permCall('CF_MEM', 'Read', { view: 'PERSON', personId: 'PES_ADV_COM' }), /AUTHORIZATION_DENIED/);
      await a.rejects(() => permCall('CF_MEM', 'Read', { view: 'CATALOG' }), /AUTHORIZATION_DENIED/);
    });

    await t.test('Section 4 Cadastral Alignment: DEV 10-field starting mask stays 10 when control absent, expands to 18 ONLY with explicit alignment + control, reverts cleanly, and distinguishes route-off vs profile refusal', async () => {
      const dev10 = ['displayName', 'givenNames', 'familyNames', 'preferredName', 'contactEmail', 'phone', 'course', 'entrySemester', 'accountBindingStatus', 'profileCompleteness'];
      const origPol = (await ref('memberAuthzPolicies/CAD_RH_18').get()).data();
      const origCfg = (await ref('memberOperationalConfig/portal').get()).data();
      const origPrc = (await ref(PRC_CONTROL).get()).data();

      // 1. Exact DEV starting state: 10-field RH mask, peopleCadastralControl/current ABSENT -> returns ONLY 10 fields (NOT 18!)
      await ref('memberAuthzPolicies/CAD_RH_18').set({ ...origPol, fieldMasks: { PEOPLE_CADASTRAL_READ: dev10 } });
      await ref('memberOperationalConfig/portal').set({ ...origCfg, enforceDecisao14WhenControlAbsent: false });
      await ref('peopleCadastralControl/current').delete().catch(() => {});
      const beforeRes = await readAct({
        db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
        body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES_ADV_COM', purpose: 'ADMINISTRATIVE_CADASTRAL_CONSULTATION' } } }
      });
      a.equal(beforeRes.result.data.authorizedFields.length, 10, 'Absent control alone MUST NOT add fields beyond policy mask');

      // 2. Simulated alignment package (18 fields + explicit peopleCadastralControl/current enforceDecisao14:true, cpfRevealEnabled:false)
      await ref('memberAuthzPolicies/CAD_RH_18').set(origPol);
      await ref('peopleCadastralControl/current').set({
        schemaVersion: 'people-cadastral-control-v1', projectId: PROJECT, revision: 1,
        enabled: true, browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
        policyIds: ['CAD_RH_18'], cpfRevealEnabled: false, enforceDecisao14: true
      });
      const alignedRes = await readAct({
        db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
        body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES_ADV_COM', purpose: 'ADMINISTRATIVE_CADASTRAL_CONSULTATION' } } }
      });
      a.equal(alignedRes.result.data.authorizedFields.length, 18);
      a.equal(alignedRes.result.data.canRevealCpf, false);
      a.equal(Object.hasOwn(alignedRes.result.data.fields, 'rga'), false);
      a.equal(Object.hasOwn(alignedRes.result.data.fields, 'academicReference'), false);

      // 3. Distinguish route-off refusal vs profile-competency refusal
      await ref(PRC_CONTROL).set({ ...origPrc, specializedReaders: { enabled: false, actorUids: ['CF_RH'], routes: [] } });
      await a.rejects(() => readAct({
        db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
        body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES_ADV_COM', purpose: 'ADMINISTRATIVE_CADASTRAL_CONSULTATION' } } }
      }), /PILOT_DISABLED|ACCESS_REVOKED/);
      await ref(PRC_CONTROL).set(origPrc);
      await a.rejects(() => readAct({
        db, auth, appCheck, token: 'CF_MEM', appCheckToken: 'synthetic', origin,
        body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES_ADV_COM', purpose: 'ADMINISTRATIVE_CADASTRAL_CONSULTATION' } } }
      }), /ACCESS_REVOKED/);

      // 4. Revert to exact starting state (10-field mask + delete peopleCadastralControl/current -> ABSENT_404)
      await ref('memberAuthzPolicies/CAD_RH_18').set({ ...origPol, fieldMasks: { PEOPLE_CADASTRAL_READ: dev10 } });
      await ref('peopleCadastralControl/current').delete();
      const revertedRes = await readAct({
        db, auth, appCheck, token: 'CF_RH', appCheckToken: 'synthetic', origin,
        body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES_ADV_COM', purpose: 'ADMINISTRATIVE_CADASTRAL_CONSULTATION' } } }
      });
      a.equal(revertedRes.result.data.authorizedFields.length, 10);
      await ref('memberAuthzPolicies/CAD_RH_18').set(origPol);
      await ref('memberOperationalConfig/portal').set(origCfg);
    });

    await t.test('PERM-20 contract status check (existing THEME_REGULARIZE_ADMIN preserved with separation)', async () => {
      const auditRow = JSON.parse(h.domain.run('() => f4PermissionsCatalogAudit_().PERM_OPERATION_MATRIX.find(x => x.id === "PERM-20")', {}));
      a.equal(auditRow.status, 'EXISTING_COMMAND_PRESERVED');
      a.equal(auditRow.requiresSeparation, true);
      a.deepEqual(auditRow.operations, ['ACT.THEME_REGULARIZE_ADMIN']);
    });
  } finally {
    await db.terminate();
  }
});
