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

const { seed } = require('./fixtures.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { PROJECT } = require('../src/environment.cjs');

const FULL_CADASTRAL_MASK = [
  'displayName', 'preferredName', 'rga', 'contactEmail', 'phone', 'course',
  'academicReference', 'accountBindingStatus', 'profileCompleteness',
  'cpfMasked', 'cpfReveal', 'birthDate', 'naturalness', 'sex', 'individualAuthorizations'
];

const DIRECTORY_ART10_MASK = [
  'idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations',
  'history', 'academicSummary', 'rga'
];

function makePortalPolicyIds14() {
  return [
    'PROD_ACT_REAL_MEMBERS_SELF',
    'PROD_MEMBERS_VOLUNTARY_SELF',
    'PROD_MEMBERS_VOLUNTARY_RH',
    'PROD_MEMBERS_PROFILE_SELF',
    'PROD_MEMBERS_DIRECTORY_ADMIN',
    'PROD_MEMBERS_PROFILE_CORRECTION_ADMIN',
    'PROD_PEOPLE_DIRECTORY_PRESIDENTE',
    'PROD_PEOPLE_DIRECTORY_VICE_PRESIDENTE',
    'PROD_PEOPLE_DIRECTORY_DIRETOR_ADMINISTRATIVO',
    'PROD_PEOPLE_DIRECTORY_DIRETOR_RECURSOS_HUMANOS',
    'PROD_PEOPLE_DIRECTORY_TESOUREIRO',
    'PROD_PEOPLE_DIRECTORY_DIRETOR_COMUNICACAO',
    'PROD_PEOPLE_DIRECTORY_DIRETOR_EXTENSAO',
    'RH_PREREGISTRATION_DRAFTS'
  ];
}

function setupScenario({
  role = 'DIRETOR_ADMINISTRATIVO',
  sectoralControl = undefined,
  includeCadastralInPortal = false,
  portalPolicyCount = 14
} = {}) {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(docs)) {
    if (k.startsWith('coreDevAdmins/')) delete docs[k];
  }

  const scopeMap = {
    DIRETOR_ADMINISTRATIVO: 'ADMINISTRACAO',
    DIRETOR_RECURSOS_HUMANOS: 'RECURSOS_HUMANOS',
    PRESIDENTE: 'PRESIDENCIA',
    TESOUREIRO: 'FINANCAS'
  };
  const actorScope = scopeMap[role];
  docs['memberRoleCatalog/CARGO-001'].roleKey = role;
  docs['memberRoleCatalog/CARGO-001'].group = 'DIRETORIA';
  docs['memberFunctions/VIG-001'].scopeKey = actorScope;

  // Course and semester for Art. 10 academicSummary
  docs['memberCourseCatalog/CRS_AGRO'] = {
    schemaVersion: 'm1-memberCourseCatalog-v1',
    id: 'CRS_AGRO',
    name: 'Agronomia - UFMT',
    shortName: 'Agro',
    institution: 'UFMT',
    campus: 'Sinop',
    active: true
  };
  docs['academicSemesters/SEM_2026_2'] = {
    schemaVersion: 'm1-academicSemesters-v1',
    id: 'SEM_2026_2',
    label: '2026/2',
    civilStart: '2026-08-01',
    civilEnd: '2026-12-31'
  };
  docs['memberOperationalConfig/registration'] = {
    schemaVersion: 'member-registration-policy-v1',
    enabled: true,
    semesterIds: ['SEM_2026_2'],
    courseIds: ['CRS_AGRO'],
    revision: 1
  };

  // Synthetic active member target
  const targetId = 'PES-000099';
  docs['memberIdentities/' + targetId] = {
    ...docs['memberIdentities/PES-000001'],
    id: targetId,
    idPessoa: targetId,
    displayName: 'Helena Campos Sintética',
    institutionalCode: 'GEAPA-000099',
    active: true,
    technicalAccount: false
  };
  docs['memberPrivateProfiles/' + targetId] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: targetId,
    revision: 2,
    origin: 'M13_COMMAND',
    idPessoa: targetId,
    contactEmail: 'helena.syn@example.invalid',
    academicReference: '2024119999',
    entrySemester: '2024/1',
    phone: '+5566999990099',
    courseId: 'CRS_AGRO',
    countryCode: 'BR',
    stateCode: 'MT',
    city: 'Sinop'
  };
  docs['memberIdentifiers/CPF_99'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'CPF_99',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: targetId,
    kind: 'CPF',
    value: '12345678901',
    active: true
  };
  docs['memberIdentifiers/RGA_99'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'RGA_99',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: targetId,
    kind: 'RGA',
    value: '2024119999',
    active: true
  };
  docs['memberLinks/LNK_99'] = {
    ...docs['memberLinks/VINC-001'],
    id: 'LNK_99',
    idPessoa: targetId,
    type: 'MEMBRO_EFETIVO',
    startDate: '2025-02-10',
    endDate: null
  };
  docs['memberAggregateHeads/' + targetId] = {
    schemaVersion: 'm11-head-v1',
    id: targetId,
    kind: 'PERSON',
    revision: 2,
    paths: [
      'memberIdentities/' + targetId,
      'memberPrivateProfiles/' + targetId,
      'memberIdentifiers/CPF_99',
      'memberIdentifiers/RGA_99',
      'memberLinks/LNK_99'
    ]
  };
  docs['memberCurrentStates/' + targetId] = {
    schemaVersion: 'member-current-state-v1',
    idPessoa: targetId,
    state: 'MEMBRO_EFETIVO',
    blocked: false,
    sourceRevision: 2
  };

  const tpl = docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'];
  const portalPolicyIds = makePortalPolicyIds14().slice(0, portalPolicyCount);

  // Directory policies for each board role (already part of the 14 existing slots)
  for (const [rKey, rScope] of Object.entries(scopeMap)) {
    const pid = 'PROD_PEOPLE_DIRECTORY_' + rKey;
    docs['memberAuthzPolicies/' + pid] = {
      schemaVersion: 'member-authz-policy-v13',
      id: pid,
      revision: 1,
      active: true,
      origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'SYN_APPROVED',
      issuedAt: tpl.issuedAt,
      expiresAt: tpl.expiresAt,
      proofKind: 'ROLE',
      capabilities: ['PEOPLE_DIRECTORY_READ'],
      actorSelector: { kind: 'ROLE', roleKey: rKey, group: 'DIRETORIA', actorScope: rScope },
      targets: {
        ownPerson: false,
        allowedTargetScopes: [],
        allowedBoards: [],
        allowedRoles: [],
        allowedPersons: [targetId],
        allowedResources: ['memberIdentities/' + targetId],
        commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS']
      },
      fieldMasks: { PEOPLE_DIRECTORY_READ: DIRECTORY_ART10_MASK }
    };
  }

  // Specialized cadastral policies (DA and RH) — NOT placed in portal.policyIds unless explicitly requested!
  for (const [rKey, rScope] of [
    ['DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO'],
    ['DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS']
  ]) {
    const pid = 'PROD_PEOPLE_CADASTRAL_' + rKey;
    docs['memberAuthzPolicies/' + pid] = {
      schemaVersion: 'member-authz-policy-v13',
      id: pid,
      revision: 1,
      active: true,
      origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'SYN_APPROVED',
      issuedAt: tpl.issuedAt,
      expiresAt: tpl.expiresAt,
      proofKind: 'ROLE',
      capabilities: ['PEOPLE_CADASTRAL_READ'],
      actorSelector: { kind: 'ROLE', roleKey: rKey, group: 'DIRETORIA', actorScope: rScope },
      targets: {
        ownPerson: false,
        allowedTargetScopes: [],
        allowedBoards: [],
        allowedRoles: [],
        allowedPersons: [targetId],
        allowedResources: ['memberIdentities/' + targetId],
        commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS']
      },
      fieldMasks: { PEOPLE_CADASTRAL_READ: FULL_CADASTRAL_MASK }
    };
  }

  if (includeCadastralInPortal) {
    portalPolicyIds.push('PROD_PEOPLE_CADASTRAL_DIRETOR_ADMINISTRATIVO');
    portalPolicyIds.push('PROD_PEOPLE_CADASTRAL_DIRETOR_RECURSOS_HUMANOS');
  }
  docs['memberOperationalConfig/portal'].policyIds = portalPolicyIds;

  if (sectoralControl !== undefined) {
    docs['peopleCadastralControl/current'] = sectoralControl;
  }

  const sp = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  if (sp) {
    docs['memberAuthzPolicies/' + sp.policyId] = {
      schemaVersion: 'member-authz-policy-v13',
      id: sp.policyId,
      revision: sp.policyRevision,
      active: true,
      origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'SYN_APPROVED',
      issuedAt: sp.issuedAt,
      expiresAt: sp.expiresAt,
      proofKind: 'SELF',
      capabilities: ['MEMBERS_SELF_READ'],
      actorSelector: { kind: 'SELF' },
      targets: {
        ownPerson: true,
        allowedTargetScopes: [],
        allowedBoards: [],
        allowedRoles: [],
        allowedPersons: [],
        allowedResources: [],
        commandScopes: ['OWN_MEMBER_RESOURCES']
      },
      fieldMasks: sp.fieldMasks
    };
  }

  const writes = [];
  const auditAt = f.now + 250;
  const now = f.now;
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'guard' || x.kind === 'inspect') return 'null';
    if (x.kind === 'auditClock') return JSON.stringify(auditAt);
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({
        root: '',
        executor: 'CANONICAL_READ_ONLY',
        settings: { enabled: true, commands: [], policyIds: portalPolicyIds }
      });
    }
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    if (x.kind === 'getAll') return JSON.stringify(x.paths.map(p => (docs[p] ? encode(docs[p]) : null)));
    if (x.kind === 'query') {
      const plan = x.plan;
      const matches = Object.entries(docs)
        .filter(([p, d]) => {
          if (p.split('/')[0] !== plan.collection) return false;
          return (plan.filters || []).every(flt => flt.op === 'EQUAL' && d[flt.field] === decode(flt.value));
        })
        .slice(0, plan.limit || 20)
        .map(([path, data]) => ({ path, data: encode(data), updateTime: new Date(now).toISOString() }));
      return JSON.stringify(matches);
    }
    if (x.kind === 'write') {
      const decoded = x.mode === 'delete' ? null : decode(x.data);
      if (x.mode === 'delete') delete docs[x.path];
      else docs[x.path] = decoded;
      writes.push({ path: x.path, mode: x.mode, decoded });
      return 'null';
    }
    throw Error('UNEXPECTED_IO_' + x.kind);
  });

  const readDirectory = (route, params) => JSON.parse(domain.run(
    '(input)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:input.now+60000},clock:()=>input.now,auditClock:()=>input.auditAt}).read(input.request)',
    { now, auditAt, request: { route, params } }
  ));

  const readCadastral = (params) => JSON.parse(domain.run(
    '(input)=>f4PeopleCadastralReader_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:input.now+60000},clock:()=>input.now,auditClock:()=>input.auditAt}).read({route:"/admin/pessoas/dados-cadastrais",params:input.params})',
    { now, auditAt, params }
  ));

  return { docs, writes, targetId, portalPolicyIds, readDirectory, readCadastral };
}

function makeSectoralControl(overrides = {}) {
  return {
    schemaVersion: 'people-cadastral-control-v1',
    projectId: PROJECT,
    enabled: true,
    browserEnabled: true,
    cpfRevealEnabled: false,
    policyIds: [
      'PROD_PEOPLE_CADASTRAL_DIRETOR_ADMINISTRATIVO',
      'PROD_PEOPLE_CADASTRAL_DIRETOR_RECURSOS_HUMANOS'
    ],
    appCheck: {
      mode: 'REQUIRED',
      appIds: ['1:000000000000:web:synthetic']
    },
    ...overrides
  };
}

test('Frente A isolada: Tesoureiro consulta diretório, acadêmico e RGA auditado sem consumir políticas novas nem acessar ficha cadastral', () => {
  const h = setupScenario({ role: 'TESOUREIRO', sectoralControl: undefined });
  assert.equal(h.portalPolicyIds.length, 14);

  const list = h.readDirectory('/admin/pessoas', { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 10 });
  assert.equal(list.ok, true);
  const row = list.data.items.find(i => i.idPessoa === h.targetId);
  assert.ok(row);
  assert.equal(row.entryDate, '2025-02-10');
  assert.equal(row.academicSummary.institutionEntrySemester, '2024/1');

  const detail = h.readDirectory('/admin/pessoas/detalhe', { personId: h.targetId });
  assert.equal(detail.data.rgaConsultationAvailable, true);
  assert.equal(detail.data.privateFieldsAvailable, false);

  const rga = h.readDirectory('/admin/pessoas/rga', {
    personId: h.targetId,
    purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION',
    justification: 'Conferência acadêmica ordinária da diretoria financeira.'
  });
  assert.equal(rga.ok, true);
  assert.equal(rga.data.rga, '2024119999');
  assert.ok(h.writes.some(w => w.path.startsWith('memberAudit/') && w.decoded.schemaVersion === 'member-rga-read-v1'));

  assert.throws(() => h.readCadastral({ personId: h.targetId }), /ACCESS_REVOKED/);
});

test('Frente B isolada sem C: peopleCadastralControl/current habilita DA e RH com 0 slots em portal.policyIds e bloqueia revealCpf', () => {
  const ctrl = makeSectoralControl({ cpfRevealEnabled: false });

  // DA lê ficha mascarada com canRevealCpf=false e portal.policyIds intacto em 14
  const da = setupScenario({ role: 'DIRETOR_ADMINISTRATIVO', sectoralControl: ctrl });
  assert.equal(da.portalPolicyIds.length, 14);
  const daRes = da.readCadastral({ personId: da.targetId });
  assert.equal(daRes.ok, true);
  assert.equal(daRes.data.fields.cpfMasked, '***.***.***-01');
  assert.equal(daRes.data.canRevealCpf, false);
  assert.equal(daRes.data.fields.cpf, undefined);
  assert.throws(
    () => da.readCadastral({ personId: da.targetId, revealCpf: true, purpose: 'CIVIL_IDENTITY_VERIFICATION' }),
    /CAPABILITY_REQUIRED/
  );

  // RH lê ficha mascarada com canRevealCpf=false
  const rh = setupScenario({ role: 'DIRETOR_RECURSOS_HUMANOS', sectoralControl: ctrl });
  assert.equal(rh.portalPolicyIds.length, 14);
  const rhRes = rh.readCadastral({ personId: rh.targetId });
  assert.equal(rhRes.ok, true);
  assert.equal(rhRes.data.canRevealCpf, false);
  assert.throws(
    () => rh.readCadastral({ personId: rh.targetId, revealCpf: true, purpose: 'CIVIL_IDENTITY_VERIFICATION' }),
    /CAPABILITY_REQUIRED/
  );

  // Presidente e Tesoureiro seguem bloqueados
  const pres = setupScenario({ role: 'PRESIDENTE', sectoralControl: ctrl });
  assert.throws(() => pres.readCadastral({ personId: pres.targetId }), /ACCESS_REVOKED/);
  const tes = setupScenario({ role: 'TESOUREIRO', sectoralControl: ctrl });
  assert.throws(() => tes.readCadastral({ personId: tes.targetId }), /ACCESS_REVOKED/);
});

test('Frente C independente: cpfRevealEnabled=true habilita revelação auditada respeitando DEC-SIS-07 (DA 6 / RH 5)', () => {
  const ctrl = makeSectoralControl({ cpfRevealEnabled: true });

  const da = setupScenario({ role: 'DIRETOR_ADMINISTRATIVO', sectoralControl: ctrl });
  assert.equal(da.portalPolicyIds.length, 14);
  const daRev = da.readCadastral({
    personId: da.targetId,
    revealCpf: true,
    purpose: 'DOCUMENT_AND_CERTIFICATE_ISSUANCE'
  });
  assert.equal(daRev.ok, true);
  assert.equal(daRev.data.canRevealCpf, true);
  assert.equal(daRev.data.cpfRevealed, true);
  assert.equal(daRev.data.fields.cpf, '12345678901');
  assert.ok(da.writes.some(w => w.path.startsWith('memberAudit/') && w.decoded.schemaVersion === 'member-cadastral-read-v1' && w.decoded.revealCpf === true));

  const rh = setupScenario({ role: 'DIRETOR_RECURSOS_HUMANOS', sectoralControl: ctrl });
  assert.equal(rh.portalPolicyIds.length, 14);
  const rhCommon = rh.readCadastral({
    personId: rh.targetId,
    revealCpf: true,
    purpose: 'CIVIL_IDENTITY_VERIFICATION'
  });
  assert.equal(rhCommon.ok, true);
  assert.equal(rhCommon.data.fields.cpf, '12345678901');
  assert.throws(
    () => rh.readCadastral({
      personId: rh.targetId,
      revealCpf: true,
      purpose: 'DOCUMENT_AND_CERTIFICATE_ISSUANCE'
    }),
    /CAPABILITY_REQUIRED/
  );
});

test('Kill-switch fail-closed: peopleCadastralControl/current desabilitado bloqueia mesmo com política cadastral em portal.policyIds', () => {
  const h = setupScenario({
    role: 'DIRETOR_ADMINISTRATIVO',
    includeCadastralInPortal: true,
    portalPolicyCount: 14,
    sectoralControl: makeSectoralControl({ enabled: false, cpfRevealEnabled: true })
  });
  assert.throws(() => h.readCadastral({ personId: h.targetId }), /ACCESS_REVOKED/);
});

test('Teto setorial: peopleCadastralControl/current com mais de 4 políticas falha fechado', () => {
  const h = setupScenario({
    role: 'DIRETOR_ADMINISTRATIVO',
    sectoralControl: makeSectoralControl({
      policyIds: ['P1', 'P2', 'P3', 'P4', 'P5'],
      cpfRevealEnabled: true
    })
  });
  assert.throws(() => h.readCadastral({ personId: h.targetId }), /ACCESS_REVOKED/);
});
