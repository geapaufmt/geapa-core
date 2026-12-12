'use strict';

Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { Timestamp } = require('firebase-admin/firestore');

const { seed } = require('./fixtures.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { institutionalCodeClaimId } = require('../scripts/institutional-code-manifest.cjs');

const root = path.resolve(__dirname, '../../..');

function loadDomainWith(docs, extraFiles = []) {
  const readSet = new Map();
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') {
      const val = docs[x.path] ?? null;
      readSet.set(x.path, {
        path: x.path,
        revision: Number.isSafeInteger(val?.revision) ? val.revision : null
      });
      return JSON.stringify(val ? encode(val) : null);
    }
    if (x.kind === 'getAll') {
      return JSON.stringify(x.paths.map(p => {
        const val = docs[p] ?? null;
        readSet.set(p, {
          path: p,
          revision: Number.isSafeInteger(val?.revision) ? val.revision : null
        });
        return val ? encode(val) : null;
      }));
    }
    if (x.kind === 'query') {
      const col = x.plan.collection;
      const f = x.plan.filters[0];
      const val = f ? decode(f.value) : null;
      let rows = Object.entries(docs)
        .filter(([p, d]) => p.startsWith(col + '/') && (!f || d[f.field] === val))
        .sort((a, b) => a[0].localeCompare(b[0]));
      rows = rows.slice(0, x.plan.limit);
      return JSON.stringify(rows.map(([p, d]) => ({ path: p, data: encode(d) })));
    }
    if (x.kind === 'inspect') {
      return JSON.stringify({
        environment: 'SYNTHETIC_LOCAL',
        projectId: 'demo-geapa-m04-local',
        database: '(default)',
        host: '127.0.0.1',
        port: 8184,
        readSet: [...readSet.values()]
      });
    }
    if (x.kind === 'preview') {
      return JSON.stringify({
        writes: (x.effects || []).map(w => ({ update: w.data || null }))
      });
    }
    if (x.kind === 'guard') {
      readSet.clear();
      return JSON.stringify(true);
    }
    if (x.kind === 'pilotConfig') {
      const portalCfg = docs['memberOperationalConfig/portal'];
      return JSON.stringify({
        root: '',
        shared: true,
        executor: 'CANONICAL_READ_ONLY',
        settings: {
          commands: [],
          policyIds: portalCfg?.policyIds || ['PEOPLE_POLICY'],
          jobs: []
        }
      });
    }
    throw new Error('UNEXPECTED_IO_' + x.kind);
  });
  for (const file of extraFiles) {
    vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), domain.context);
  }
  return domain;
}

// Reproduces the exact pre-campaign PROD schema checks from Core ac6a90da and Portal 4ae34532.
function validateLegacyCoreAc6a90daIdentity(doc) {
  const keys = ['schemaVersion', 'id', 'revision', 'origin', 'idPessoa', 'displayName', 'technicalAccount', 'active'];
  if (!doc || Object.keys(doc).length !== keys.length || !keys.every(k => Object.hasOwn(doc, k))) {
    throw Object.assign(new Error('M1_SCHEMA_INVALID'), { code: 'M1_SCHEMA_INVALID' });
  }
}

function validateLegacyCoreAc6a90daPolicy(policy) {
  const legacyCaps = new Set([
    'INSTITUTIONAL_BOARD_ENACT', 'INSTITUTIONAL_BOARD_PROPOSE', 'INSTITUTIONAL_BOARD_MANIFEST',
    'INSTITUTIONAL_NORM_DOCUMENT_MANAGE', 'INSTITUTIONAL_NORM_MANAGE', 'INSTITUTIONAL_NORM_CONTEST',
    'INSTITUTIONAL_DOCUMENTARY_VERIFY', 'INSTITUTIONAL_GOVERNANCE_DRAFT', 'PUBLIC_CONTENT_MANAGE',
    'MEMBERS_SELF_READ', 'MEMBERS_SELF_UPDATE', 'MEMBERS_CASE_READ', 'MEMBERS_PROFILE_CORRECT',
    'MEMBERS_INGRESS_EXECUTE', 'MEMBERS_DISCIPLINE_EXECUTE', 'MEMBERS_GOVERNANCE_EXECUTE',
    'MEMBERS_BINDING_MANAGE', 'MEMBERS_PRIVATE_AUDIT', 'MEMBERS_VOLUNTARY_EXIT_EXECUTE',
    'MEMBERS_VOLUNTARY_REQUEST', 'MEMBERS_VOLUNTARY_SUSPENSION_EXECUTE', 'INSTITUTIONAL_MINUTES_EDIT',
    'INSTITUTIONAL_MINUTES_MANIFEST', 'INSTITUTIONAL_MINUTES_ARCHIVE', 'PEOPLE_DIRECTORY_READ',
    'INSTITUTIONAL_DIRECTORY_READ', 'INSTITUTIONAL_CONTACT_EDIT', 'INSTITUTIONAL_DOCUMENT_VISIBILITY',
    'INSTITUTIONAL_PARAMETER_PROPOSE', 'INSTITUTIONAL_PARAMETER_ACKNOWLEDGE', 'INSTITUTIONAL_PARAMETER_DECIDE'
  ]);
  for (const cap of policy.capabilities || []) {
    if (!legacyCaps.has(cap)) {
      throw Object.assign(new Error('M13_AUTHZ_DENIED'), { code: 'M13_AUTHZ_DENIED' });
    }
  }
}

function decodeLegacyPortal4ae34532Dto(data) {
  const models = {
    'safe-profile-v11': { idPessoa: 'string', displayLabel: 'string', sourceRevision: 'integer' },
    'safe-status-v11': { idPessoa: 'string', state: 'string', egressEndsAtExclusive: 'nullableTimestamp', sourceRevision: 'integer' }
  };
  const model = models[data?.schemaVersion];
  if (!model || Object.keys(data).length !== Object.keys(model).length + 1) {
    throw Object.assign(new Error('SCHEMA_UNSUPPORTED'), { code: 'SCHEMA_UNSUPPORTED' });
  }
  return data;
}

test('Impedimento B Part 1: reproducibly proves direct rollback to Core ac6a90da / Portal 4ae34532 fails on migrated data', () => {
  const migratedIdentity = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: 'PES-000001',
    revision: 2,
    origin: 'M13_COMMAND',
    idPessoa: 'PES-000001',
    displayName: 'Ana Paula Martins',
    technicalAccount: false,
    active: true,
    institutionalCode: 'GEAPA-000001'
  };
  const migratedCadastralPolicy = {
    id: 'PEOPLE_CADASTRAL_ADMIN_2026',
    capabilities: ['PEOPLE_CADASTRAL_READ']
  };
  const migratedProfileProjection = {
    schemaVersion: 'safe-profile-v11',
    idPessoa: 'PES-000001',
    displayLabel: 'Ana Paula Martins',
    institutionalCode: 'GEAPA-000001',
    sourceRevision: 2
  };
  const migratedStatusProjection = {
    schemaVersion: 'safe-status-v11',
    idPessoa: 'PES-000001',
    state: 'MEMBRO_EFETIVO',
    egressEndsAtExclusive: null,
    institutionalCode: 'GEAPA-000001',
    sourceRevision: 2
  };

  assert.throws(() => validateLegacyCoreAc6a90daIdentity(migratedIdentity), /M1_SCHEMA_INVALID/);
  assert.throws(() => validateLegacyCoreAc6a90daPolicy(migratedCadastralPolicy), /M13_AUTHZ_DENIED/);
  assert.throws(() => decodeLegacyPortal4ae34532Dto(migratedProfileProjection), /SCHEMA_UNSUPPORTED/);
  assert.throws(() => decodeLegacyPortal4ae34532Dto(migratedStatusProjection), /SCHEMA_UNSUPPORTED/);
});

test('Impedimento B Part 2: controlled feature deactivation rollback preserves <=104 & >=105 codes, claims, counter, advisor ASSESSORIA, and blocks cadastral reads', () => {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  const now = Date.parse('2026-11-18T12:00:00-04:00');
  const p104 = 'P_' + '4'.repeat(32);
  const p105 = 'P_' + '5'.repeat(32);
  const pNew = 'P_' + '6'.repeat(32);

  for (const k of Object.keys(docs)) {
    if (k.startsWith('coreDevAdmins/')) delete docs[k];
  }
  // Configure PES-000001 as active DIRETOR_ADMINISTRATIVO on DIR-001
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberRoleCatalog/CARGO-001'].group = 'DIRETORIA';
  docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  docs['memberFunctions/VIG-001'].endDatePlanned = '2026-12-31';

  // Seed migrated codes (000001, 000104, 000105) + earlier reserved claim (< 105)
  docs['memberIdentities/PES-000001'].institutionalCode = 'GEAPA-000001';
  docs['memberIdentities/PES-000001'].revision = 2;
  docs['memberAggregateHeads/PES-000001'].revision += 1;
  docs['memberIdentifierClaims/' + institutionalCodeClaimId('GEAPA-000001')] = { idPessoa: 'PES-000001', identifierId: 'PES-000001', active: true };
  docs['memberIdentifierClaims/' + institutionalCodeClaimId('GEAPA-000102')] = { idPessoa: 'P_' + '2'.repeat(32), identifierId: 'P_' + '2'.repeat(32), active: true };

  // Active ingressante advisor holding P_444... (GEAPA-000104)
  docs['memberRoleCatalog/ADV_ADMIN_SYN'] = {
    schemaVersion: 'm1-memberRoleCatalog-v1',
    id: 'ADV_ADMIN_SYN',
    revision: 1,
    origin: 'SEED',
    roleKey: 'ASSESSOR_ADMINISTRATIVO_1',
    group: 'ASSESSORIA',
    active: true
  };
  docs['memberIdentities/' + p104] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: p104,
    revision: 2,
    origin: 'M13_COMMAND',
    idPessoa: p104,
    displayName: 'Ingressante Assessora 104',
    technicalAccount: false,
    active: true,
    institutionalCode: 'GEAPA-000104'
  };
  docs['memberLinks/LNK_104'] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: 'LNK_104',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p104,
    type: 'MEMBRO_INGRESSANTE',
    startDate: '2026-10-01',
    endDate: null,
    exitDate: null
  };
  docs['memberEvents/EVT_104'] = {
    schemaVersion: 'm1-memberEvents-v1',
    id: 'EVT_104',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p104,
    idVinculo: 'LNK_104',
    type: 'INGRESSO',
    effect: 'INGRESSO',
    effectiveDate: '2026-10-01',
    endDate: null,
    supersedes: null,
    correctionPath: null,
    prior: null
  };
  docs['memberFunctions/VIG_ADV_104'] = {
    schemaVersion: 'm1-memberFunctions-v2',
    id: 'VIG_ADV_104',
    revision: 1,
    origin: 'BOARD_PROCEDURE',
    idPessoa: p104,
    idVinculo: 'LNK_104',
    idCargo: 'ADV_ADMIN_SYN',
    scopeKey: 'ADMINISTRACAO',
    idDiretoria: 'DIR-001',
    idTermo: 'TERM-001',
    startDate: '2026-11-10',
    endDatePlanned: '2026-12-20',
    endDateReal: null
  };
  docs['memberAggregateHeads/' + p104] = {
    schemaVersion: 'm11-head-v1',
    id: p104,
    kind: 'PERSON',
    revision: 2,
    paths: ['memberIdentities/' + p104, 'memberLinks/LNK_104', 'memberEvents/EVT_104', 'memberFunctions/VIG_ADV_104'].sort()
  };
  docs['memberIdentifierClaims/' + institutionalCodeClaimId('GEAPA-000104')] = { idPessoa: p104, identifierId: p104, active: true };

  // Post-activation member P_555... (GEAPA-000105)
  docs['memberIdentities/' + p105] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: p105,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p105,
    displayName: 'Membro Novo Pos Ativacao 105',
    technicalAccount: false,
    active: true,
    institutionalCode: 'GEAPA-000105'
  };
  docs['memberLinks/LNK_105'] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: 'LNK_105',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p105,
    type: 'MEMBRO_INGRESSANTE',
    startDate: '2026-11-12',
    endDate: null,
    exitDate: null
  };
  docs['memberEvents/EVT_105'] = {
    schemaVersion: 'm1-memberEvents-v1',
    id: 'EVT_105',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p105,
    idVinculo: 'LNK_105',
    type: 'INGRESSO',
    effect: 'INGRESSO',
    effectiveDate: '2026-11-12',
    endDate: null,
    supersedes: null,
    correctionPath: null,
    prior: null
  };
  docs['memberAggregateHeads/' + p105] = {
    schemaVersion: 'm11-head-v1',
    id: p105,
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/' + p105, 'memberLinks/LNK_105', 'memberEvents/EVT_105'].sort()
  };
  docs['memberIdentifierClaims/' + institutionalCodeClaimId('GEAPA-000105')] = { idPessoa: p105, identifierId: p105, active: true };

  docs['memberInstitutionalCodeCounters/current'] = {
    schemaVersion: 'member-institutional-code-counter-v1',
    id: 'current',
    enabled: true,
    revision: 5,
    lastIssued: 105,
    maxNumber: 999999,
    lastPersonId: p105,
    lastCode: 'GEAPA-000105'
  };

  // Policies & operational control enabled post-promotion
  const issued = Timestamp.fromMillis(now - 60000);
  const expires = Timestamp.fromMillis(now + 30 * 86400000);
  docs['memberAuthzPolicies/PEOPLE_DIRECTORY_DA'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'PEOPLE_DIRECTORY_DA',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'PROD_POL_1',
    issuedAt: issued,
    expiresAt: expires,
    proofKind: 'ROLE',
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations'] }
  };
  docs['memberAuthzPolicies/PEOPLE_CADASTRAL_DA'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'PEOPLE_CADASTRAL_DA',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'PROD_POL_2',
    issuedAt: issued,
    expiresAt: expires,
    proofKind: 'ROLE',
    capabilities: ['PEOPLE_CADASTRAL_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_CADASTRAL_READ: ['displayName', 'preferredName', 'rga', 'contactEmail', 'phone', 'course', 'academicReference', 'accountBindingStatus', 'profileCompleteness', 'cpfMasked', 'cpfReveal'] }
  };
  docs['memberOperationalConfig/portal'] = {
    ...(docs['memberOperationalConfig/portal'] || {}),
    schemaVersion: 'member-operational-portal-v1',
    id: 'portal',
    revision: 1,
    enabled: true,
    approvalRef: docs['memberOperationalConfig/portal']?.approvalRef || 'APR_PORTAL_RB',
    commands: docs['memberOperationalConfig/portal']?.commands || [],
    policyIds: ['PEOPLE_DIRECTORY_DA', 'PEOPLE_CADASTRAL_DA']
  };
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'projection-recovery-control-v1',
    id: 'current',
    revision: 1,
    specializedReaders: { routes: ['/admin/pessoas', '/admin/pessoas/dados-cadastrais'] }
  };
  docs['institutionalGovernanceControl/current'] = {
    schemaVersion: 'institutional-governance-control-v1',
    id: 'current',
    revision: 1,
    actorUids: ['CF_ADMIN'],
    policyIds: ['BP_POL'],
    boardProcedures: {
      enabled: true,
      actions: ['BP_CREATE', 'BP_ENACT'],
      boardIds: ['DIR-001'],
      targetPersonIds: ['PES-000001'],
      dynamicTargetTypes: ['ADVISOR_APPOINTMENT', 'ADVISOR_END', 'DIRECTOR_APPOINTMENT'],
      types: ['ADVISOR_APPOINTMENT', 'ADVISOR_END', 'DIRECTOR_APPOINTMENT']
    }
  };

  // === EXECUTE CONTROLLED FEATURE DEACTIVATION ROLLBACK ===
  docs['projectionRecoveryControl/current'] = {
    ...docs['projectionRecoveryControl/current'],
    revision: 2,
    specializedReaders: { routes: ['/admin/pessoas'] }
  };
  docs['memberOperationalConfig/portal'] = {
    ...docs['memberOperationalConfig/portal'],
    revision: 2,
    policyIds: ['PEOPLE_DIRECTORY_DA']
  };
  docs['memberAuthzPolicies/PEOPLE_CADASTRAL_DA'] = {
    ...docs['memberAuthzPolicies/PEOPLE_CADASTRAL_DA'],
    revision: 2,
    active: false
  };
  docs['memberInstitutionalCodeCounters/current'] = {
    ...docs['memberInstitutionalCodeCounters/current'],
    revision: 6,
    enabled: false
  };
  docs['institutionalGovernanceControl/current'] = {
    ...docs['institutionalGovernanceControl/current'],
    revision: 2,
    boardProcedures: {
      ...docs['institutionalGovernanceControl/current'].boardProcedures,
      dynamicTargetTypes: []
    }
  };

  const domain = loadDomainWith(docs, [
    'members/100_people_directory.gs',
    'members/116_people_cadastral_reader.gs',
    'institutional/211_board_procedures.gs'
  ]);

  // 1. Existing identities + GEAPA-000001, GEAPA-000104, GEAPA-000105, and ingressante advisor function remain 100% valid
  for (const pid of ['PES-000001', p104, p105]) {
    const derived = JSON.parse(domain.run('(x)=>{const F=f4Firestore_(),ctl=nodeRead("memberAuthorityControl/MEMBERS"),M=f4MemberModel_(true,ctl),R=f4MemberRepository_(ctl),L=R.load(nodeRead,x.id),proj=R.projections(L.docs,x.id,L.reg.revision,x.now,L);return {derived:M.derive(L.docs,x.id,L.reg.revision,x.now),encodedProj:Object.fromEntries(Object.entries(proj).map(([k,v])=>[k,F.encode(v)]))};}', {
      id: pid,
      now
    }));
    const proj = Object.fromEntries(Object.entries(derived.encodedProj).map(([k, v]) => [k, decode(v)]));
    Object.assign(docs, proj);
    assert.ok(proj['memberPortalProfiles/' + pid]);
    if (pid === p104) {
      assert.equal(derived.derived.state.state, 'MEMBRO_INGRESSANTE');
      assert.equal(derived.derived.currentFunctions.length, 1);
      assert.equal(derived.derived.currentFunctions[0].idVigencia, 'VIG_ADV_104');
      assert.equal(derived.derived.currentDirectors.length, 0);
    }
  }

  // 2. Cadastral read is immediately denied (ACCESS_REVOKED) and detail view indicates privateFieldsAvailable: false
  assert.throws(() => domain.run(
    '(x)=>f4PeopleCadastralReader_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).read({route:"/admin/pessoas/dados-cadastrais",params:{personId:x.target}})',
    { target: p105, now }
  ), /ACCESS_REVOKED/);
  const dirDetail = JSON.parse(domain.run(
    '(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).read({route:"/admin/pessoas/detalhe",params:{personId:x.target}})',
    { target: p105, now }
  ));
  assert.equal(dirDetail.data.privateFieldsAvailable, false);
  assert.equal(dirDetail.data.institutionalCode, 'GEAPA-000105');

  // 3. Preserved claims & counter: lastIssued stays 105 (NEVER decremented); claims <= 104 and 105 stay active
  assert.equal(docs['memberInstitutionalCodeCounters/current'].enabled, false);
  assert.equal(docs['memberInstitutionalCodeCounters/current'].lastIssued, 105);
  for (const code of ['GEAPA-000001', 'GEAPA-000102', 'GEAPA-000104', 'GEAPA-000105']) {
    assert.equal(docs['memberIdentifierClaims/' + institutionalCodeClaimId(code)].active, true);
  }

  // 4. New admission while counter is disabled succeeds WITHOUT allocating a code and WITHOUT overwriting counter
  const newPlan = JSON.parse(domain.run(
    '(x)=>{const db=f4Firestore_().connect(nodeConfig);return db.transaction(tx=>f4MemberMutationPlan_().planMutation(tx,{id:x.id,expected:0,changes:[{path:"memberIdentities/"+x.id,expectedRevision:0,data:{schemaVersion:"m1-memberIdentities-v1",id:x.id,revision:1,origin:"M13_COMMAND",idPessoa:x.id,displayName:"Admissao Durante Rollback",technicalAccount:false,active:true}}],now:x.now,boardExpected:{},mode:"LEGACY"}));}',
    { id: pNew, now }
  ));
  assert.equal(newPlan.sourceWrites[0].data.institutionalCode, undefined);
  assert.equal(newPlan.technicalWrites.some(w => w.path === 'memberInstitutionalCodeCounters/current'), false);

  // 5. Existing ingressante advisor function remains administratively closeable (ADVISOR_END) even with dynamicTargetTypes: []
  const normRb = { schemaVersion: 'institutional-norm-version-v1', id: 'SYN_NORM_RB', status: 'CURRENT', effectiveFrom: '2026-01-01', approvalRef: 'SYN_APP_RB', immutableVersionRef: 'SYN_IMM_RB' };
  const appRb = { active: true, normId: 'SYN_NORM_RB', immutableVersionRef: 'SYN_IMM_RB' };
  const hashRb = x => JSON.parse(domain.run('(x)=>f4Core_().hash(f4Firestore_().encode(x))', x));
  const basisRb = {
    schemaVersion: 'member-board-effect-basis-v1',
    boardId: 'DIR-001',
    types: ['ADVISOR_END'],
    normativeReferences: [{ path: 'institutionalNormVersions/SYN_NORM_RB', sha256: hashRb(normRb), approvalHash: hashRb(appRb) }],
    termUnits: [{ termId: 'TERM-001', semesterUnits: 2 }],
    allowedRoleIds: ['ADV_ADMIN_SYN'],
    advisorRoleByScope: { ADMINISTRACAO: 'ADV_ADMIN_SYN', PRESIDENCIA: 'ADV_ADMIN_SYN' },
    electronicProcedureEnabled: false,
    exceptionProcedureHashes: [],
    communicationProcedureHashes: [],
    sourceHash: 'a'.repeat(64)
  };
  const basisRbHash = JSON.parse(domain.run('(x)=>f4Core_().hash(x)', basisRb));
  docs['institutionalNormVersions/SYN_NORM_RB'] = normRb;
  docs['institutionalNormApprovals/SYN_APP_RB'] = appRb;
  docs['memberEvidenceContents/' + basisRbHash] = basisRb;
  docs['memberEvidenceAttestations/SYN_RB_BASIS'] = {
    schemaVersion: 'member-evidence-attestation-v13',
    id: 'SYN_RB_BASIS',
    revision: 1,
    active: true,
    kind: 'BOARD_DECISION',
    holderId: 'DIR-001',
    linkId: null,
    targetResourceIds: ['memberGovernanceBoards/DIR-001'],
    effect: 'BOARD_PROCEDURE_BASIS',
    effectiveDate: '2026-01-01',
    issuerRef: 'SYN_ISSUER',
    approvalRef: 'SYN_APP_RB',
    contentHash: basisRbHash,
    verifiedAt: Timestamp.fromMillis(now - 60000),
    expiresAt: Timestamp.fromMillis(now + 30 * 86400000)
  };
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'PRESIDENTE';
  docs['memberFunctions/VIG-001'].scopeKey = 'PRESIDENCIA';
  const rbCtl = {
    boardProcedures: {
      ...docs['institutionalGovernanceControl/current'].boardProcedures,
      targetPersonIds: ['PES-000001', p104],
      dynamicTargetTypes: [],
      effectEvidenceByType: { ADVISOR_END: 'SYN_RB_BASIS' }
    }
  };
  const presAuthRb = { actor: { actor: { h: { id: 'PES-000001' } }, derived: { currentDirectors: [{ idDiretoria: 'DIR-001', roleKey: 'PRESIDENTE', idVigencia: 'VIG-001', scopeKey: 'PRESIDENCIA' }] } } };
  const allowedStaticEnd = JSON.parse(domain.run(
    '(x)=>f4BoardProcedures_().targetAllowed(nodeRead,{config:nodeConfig,clock:()=>x.now},x.c,"ADVISOR_END","DIR-001",x.id,x.auth)',
    { id: p104, c: rbCtl, auth: presAuthRb, now }
  ));
  assert.equal(allowedStaticEnd, true);
  const endCreated = JSON.parse(domain.run(
    '(x)=>f4BoardProcedures_().transition(nodeRead,{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:"'+'f'.repeat(32)+'"},{action:"BP_CREATE",id:"",expectedRevision:0,expectedRecordRevision:0,reason:"Encerramento de assessoria preservada em rollback.",proposal:{type:"ADVISOR_END",title:"Encerramento rollback assessoria",object:"Encerrar assessoria constituida durante rollback seguro.",basis:"Art. 22 Regimento Interno.",boardId:"DIR-001",target:{personId:x.id,functionId:"VIG_ADV_104",endDate:"2026-11-18",reason:"ASSIGNMENT_COMPLETED"},documents:[],days:7}},{revision:0,records:[]},x.auth,x.c)',
    { id: p104, c: rbCtl, auth: presAuthRb, now }
  ));
  const endResolved = JSON.parse(domain.run(
    '(x)=>f4MemberBoardEffects_().resolve(nodeRead,{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:"'+'a'.repeat(32)+'"},{...x.r,id:"GOV_'+'2'.repeat(32)+'",revision:1},x.auth,x.c)',
    { r: endCreated.next, c: rbCtl, auth: presAuthRb, now }
  ));
  assert.equal(endResolved.changes.find(ch => ch.path === 'memberFunctions/VIG_ADV_104').data.endDateReal, '2026-11-18');

  // 6. Re-enabling counter later issues GEAPA-000106 (never reuses <= 105!)
  docs['memberInstitutionalCodeCounters/current'].enabled = true;
  const postReenablePlan = JSON.parse(domain.run(
    '(x)=>{const db=f4Firestore_().connect(nodeConfig);return db.transaction(tx=>f4MemberMutationPlan_().planMutation(tx,{id:x.id,expected:0,changes:[{path:"memberIdentities/"+x.id,expectedRevision:0,data:{schemaVersion:"m1-memberIdentities-v1",id:x.id,revision:1,origin:"M13_COMMAND",idPessoa:x.id,displayName:"Admissao Pos Reativacao",technicalAccount:false,active:true}}],now:x.now,boardExpected:{},mode:"LEGACY"}));}',
    { id: pNew, now }
  ));
  assert.equal(postReenablePlan.sourceWrites[0].data.institutionalCode, 'GEAPA-000106');
});
