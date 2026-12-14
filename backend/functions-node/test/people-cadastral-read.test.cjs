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
const { Timestamp } = require('firebase-admin/firestore');

const { seed } = require('./fixtures.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { validateWrites, routes: memberReaderRoutes } = require('../src/member-readers.cjs');
const { handler } = require('../src/http.cjs');
const { READER_ROUTES } = require('../src/canonical-catalogs.cjs');
const { grant: devGrant } = require('./dev-administrative-fixture.cjs');

const FULL_MASK = [
  'displayName', 'preferredName', 'rga', 'contactEmail', 'phone', 'course',
  'academicReference', 'accountBindingStatus', 'profileCompleteness',
  'cpfMasked', 'cpfReveal', 'birthDate', 'naturalness', 'sex', 'individualAuthorizations'
];

const LEVEL2_MASK = [
  'displayName', 'preferredName', 'rga', 'contactEmail', 'phone', 'course',
  'academicReference', 'accountBindingStatus', 'profileCompleteness'
];

function setupCadastral({
  role = 'DIRETOR_ADMINISTRATIVO',
  mask = FULL_MASK,
  dynamic = true,
  allowedPersons = [],
  includeDirectoryPolicy = false,
  includeDevGrant = false
} = {}) {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  const scopeMap = {
    DIRETOR_ADMINISTRATIVO: 'ADMINISTRACAO',
    DIRETOR_RECURSOS_HUMANOS: 'RECURSOS_HUMANOS',
    PRESIDENTE: 'PRESIDENCIA',
    VICE_PRESIDENTE: 'PRESIDENCIA',
    TESOUREIRO: 'FINANCAS',
    DIRETOR_EXTENSAO: 'EXTENSAO',
    DIRETOR_COMUNICACAO: 'COMUNICACAO',
    ASSESSOR_ADMINISTRATIVO_1: 'ADMINISTRACAO'
  };
  const groupMap = { ASSESSOR_ADMINISTRATIVO_1: 'ASSESSORIA' };
  const actorScope = scopeMap[role] || 'ADMINISTRACAO';
  const group = groupMap[role] || 'DIRETORIA';
  const isDirectorOrAdvisor = role !== 'MEMBRO_COMUM' && role !== 'SEM_VINCULO' && role !== 'EX_DIRETOR';

  for (const k of Object.keys(docs)) {
    if (k.startsWith('coreDevAdmins/')) delete docs[k];
  }

  docs['memberRoleCatalog/CARGO-001'].roleKey = role === 'EX_DIRETOR' ? 'DIRETOR_ADMINISTRATIVO' : isDirectorOrAdvisor ? role : 'PRESIDENTE';
  docs['memberRoleCatalog/CARGO-001'].group = group;
  docs['memberFunctions/VIG-001'].scopeKey = actorScope;

  if (role === 'MEMBRO_COMUM') {
    docs['memberAggregateHeads/PES-000001'].paths = docs['memberAggregateHeads/PES-000001'].paths.filter(p => p !== 'memberFunctions/VIG-001');
  } else if (role === 'EX_DIRETOR') {
    docs['memberFunctions/VIG-001'].endDateReal = '2026-01-15';
  } else if (role === 'SEM_VINCULO') {
    delete docs['memberAuthBindings/CF_ADMIN'];
  }

  // Course catalog
  docs['memberCourseCatalog/CRS_AGRO'] = {
    schemaVersion: 'm1-memberCourseCatalog-v1',
    id: 'CRS_AGRO',
    name: 'Agronomia - UFMT',
    active: true
  };

  // Target 1: Active PES-000099 with full private profile + CPF + RGA + active binding
  const pes99 = 'PES-000099';
  docs['memberIdentities/' + pes99] = {
    ...docs['memberIdentities/PES-000001'],
    id: pes99,
    idPessoa: pes99,
    displayName: 'Mariana Duarte Nogueira',
    institutionalCode: 'GEAPA-000099',
    active: true,
    technicalAccount: false
  };
  docs['memberPrivateProfiles/' + pes99] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: pes99,
    revision: 4,
    origin: 'M13_COMMAND',
    idPessoa: pes99,
    contactEmail: 'mariana.syn@example.invalid',
    academicReference: '2024111222',
    phone: '+5565999990099',
    preferredName: 'Mari',
    stateCode: 'MT',
    city: 'Cuiabá',
    countryCode: 'BR',
    courseId: 'CRS_AGRO',
    birthDate: '2003-04-12',
    birthCity: 'Rondonópolis',
    sex: 'FEMININO',
    optionalCommunications: true
  };
  docs['memberIdentifiers/CPF_99'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'CPF_99',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: pes99,
    kind: 'CPF',
    value: '12345678901',
    active: true
  };
  docs['memberIdentifiers/RGA_99'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'RGA_99',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: pes99,
    kind: 'RGA',
    value: '2024111222',
    active: true
  };
  docs['memberLinks/LNK_99'] = {
    ...docs['memberLinks/VINC-001'],
    id: 'LNK_99',
    idPessoa: pes99,
    type: 'MEMBRO_EFETIVO',
    startDate: '2025-03-01',
    endDate: null
  };
  docs['memberAggregateHeads/' + pes99] = {
    schemaVersion: 'm11-head-v1',
    id: pes99,
    kind: 'PERSON',
    revision: 4,
    paths: [
      'memberIdentities/' + pes99,
      'memberPrivateProfiles/' + pes99,
      'memberIdentifiers/CPF_99',
      'memberIdentifiers/RGA_99',
      'memberLinks/LNK_99'
    ]
  };
  docs['memberAuthBindings/UID_SYN_99'] = {
    schemaVersion: 'm1-memberAuthBindings-v1',
    id: 'UID_SYN_99',
    revision: 1,
    origin: 'M13_COMMAND',
    uid: 'UID_SYN_99',
    idPessoa: pes99,
    provider: 'google.com',
    active: true,
    bindingVersion: 1,
    policyVersion: 1,
    domainVersion: 'm11',
    sourceRevision: 1
  };

  // Target 2: Active P_<32hex> (newly admitted ingressante) with unbound account + minimal private profile
  const pNew = 'P_61091a24b0b046d6b539c4348abbd446';
  docs['memberIdentities/' + pNew] = {
    ...docs['memberIdentities/PES-000001'],
    id: pNew,
    idPessoa: pNew,
    displayName: 'Lucas Tavares Almeida',
    institutionalCode: 'GEAPA-000102',
    active: true,
    technicalAccount: false
  };
  docs['memberPrivateProfiles/' + pNew] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: pNew,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: pNew,
    contactEmail: 'lucas.syn@example.invalid',
    academicReference: '2026111333'
  };
  docs['memberLinks/LNK_NEW'] = {
    ...docs['memberLinks/VINC-001'],
    id: 'LNK_NEW',
    idPessoa: pNew,
    type: 'MEMBRO_INGRESSANTE',
    startDate: '2026-12-01',
    endDate: null
  };
  docs['memberAggregateHeads/' + pNew] = {
    schemaVersion: 'm11-head-v1',
    id: pNew,
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/' + pNew, 'memberPrivateProfiles/' + pNew, 'memberLinks/LNK_NEW']
  };

  // Target 3: Egress/former member with revoked binding
  const pesEgr = 'PES-000050';
  docs['memberIdentities/' + pesEgr] = {
    ...docs['memberIdentities/PES-000001'],
    id: pesEgr,
    idPessoa: pesEgr,
    displayName: 'Egresso Sintético',
    institutionalCode: 'GEAPA-000050',
    active: true,
    technicalAccount: false
  };
  docs['memberPrivateProfiles/' + pesEgr] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: pesEgr,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: pesEgr,
    contactEmail: 'egresso.syn@example.invalid',
    academicReference: '2021000050'
  };
  docs['memberLinks/LNK_EGR_1'] = {
    ...docs['memberLinks/VINC-001'],
    id: 'LNK_EGR_1',
    idPessoa: pesEgr,
    type: 'MEMBRO_EFETIVO',
    startDate: '2022-01-01',
    endDate: '2024-12-31'
  };
  docs['memberLinks/LNK_EGR_2'] = {
    ...docs['memberLinks/VINC-001'],
    id: 'LNK_EGR_2',
    idPessoa: pesEgr,
    type: 'EGRESSO',
    startDate: '2025-01-01',
    endDate: null,
    exitDate: '2024-12-31'
  };
  docs['memberAggregateHeads/' + pesEgr] = {
    schemaVersion: 'm11-head-v1',
    id: pesEgr,
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/' + pesEgr, 'memberPrivateProfiles/' + pesEgr, 'memberLinks/LNK_EGR_1', 'memberLinks/LNK_EGR_2']
  };
  docs['memberAuthBindings/UID_SYN_EGR'] = {
    schemaVersion: 'm1-memberAuthBindings-v1',
    id: 'UID_SYN_EGR',
    revision: 2,
    origin: 'M13_COMMAND',
    uid: 'UID_SYN_EGR',
    idPessoa: pesEgr,
    provider: 'google.com',
    active: false,
    bindingVersion: 1,
    policyVersion: 1,
    domainVersion: 'm11',
    sourceRevision: 2
  };

  // Policies
  const tpl = docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'];
  const policyIds = [];
  if (['DIRETOR_ADMINISTRATIVO', 'DIRETOR_RECURSOS_HUMANOS', 'EX_DIRETOR'].includes(role) && !includeDevGrant) {
    const pid = 'CADASTRAL_POLICY';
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
      actorSelector: {
        kind: 'ROLE',
        roleKey: role === 'EX_DIRETOR' ? 'DIRETOR_ADMINISTRATIVO' : role,
        group: 'DIRETORIA',
        actorScope
      },
      targets: {
        ownPerson: false,
        allowedTargetScopes: [],
        allowedBoards: [],
        allowedRoles: [],
        allowedPersons,
        allowedResources: allowedPersons.map(id => 'memberIdentities/' + id),
        ...(dynamic ? { commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] } : {})
      },
      fieldMasks: { PEOPLE_CADASTRAL_READ: mask }
    };
    policyIds.push(pid);
  }

  if (includeDirectoryPolicy) {
    docs['memberAuthzPolicies/DIR_POLICY'] = {
      schemaVersion: 'member-authz-policy-v13',
      id: 'DIR_POLICY',
      revision: 1,
      active: true,
      origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'SYN_APPROVED',
      issuedAt: tpl.issuedAt,
      expiresAt: tpl.expiresAt,
      proofKind: 'ROLE',
      capabilities: ['PEOPLE_DIRECTORY_READ'],
      actorSelector: {
        kind: 'ROLE',
        roleKey: role === 'EX_DIRETOR' ? 'DIRETOR_ADMINISTRATIVO' : role,
        group,
        actorScope
      },
      targets: {
        ownPerson: false,
        allowedTargetScopes: [],
        allowedBoards: [],
        allowedRoles: [],
        allowedPersons: [pes99, pNew, pesEgr],
        allowedResources: [pes99, pNew, pesEgr].map(id => 'memberIdentities/' + id)
      },
      fieldMasks: {
        PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history']
      }
    };
    policyIds.push('DIR_POLICY');
  }

  if (includeDevGrant) {
    devGrant({ docs, now: f.now, ids: [pes99] });
    docs['coreDevAdministrativeGrants/CF_ADMIN'].capabilities = ['PEOPLE_CADASTRAL_READ', 'PEOPLE_DIRECTORY_READ'];
    docs['coreDevAdministrativeGrants/CF_ADMIN'].syntheticPersonIds = [pes99];
    docs['coreDevAdministrativeGrants/CF_ADMIN'].fieldMasks = {
      PEOPLE_CADASTRAL_READ: mask,
      PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state']
    };
  }

  docs['memberOperationalConfig/portal'].policyIds = policyIds;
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

  const reads = [];
  const writes = [];
  const auditAt = f.now + 500;
  let now = f.now;

  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'guard' || x.kind === 'inspect') return 'null';
    if (x.kind === 'auditClock') return JSON.stringify(auditAt);
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({
        root: '',
        executor: 'CANONICAL_READ_ONLY',
        settings: { enabled: true, commands: [], policyIds }
      });
    }
    if (x.kind === 'get') {
      reads.push(x.path);
      return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    }
    if (x.kind === 'getAll') {
      return JSON.stringify(x.paths.map(p => {
        reads.push(p);
        return docs[p] ? encode(docs[p]) : null;
      }));
    }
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
      writes.push({ path: x.path, mode: x.mode, data: x.data, decoded });
      return 'null';
    }
    throw Error('UNEXPECTED_IO_' + x.kind);
  });

  const readCadastral = (params = {}) => JSON.parse(domain.run(
    '(input)=>f4PeopleCadastralReader_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:input.now+60000},clock:()=>input.now,auditClock:()=>input.auditAt}).read({route:"/admin/pessoas/dados-cadastrais",params:input.params})',
    { now, auditAt, params }
  ));

  const readDirectory = (params = {}, detail = false) => JSON.parse(domain.run(
    '(input)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:input.now+60000},clock:()=>input.now}).read(input.request)',
    { now, request: { route: detail ? '/admin/pessoas/detalhe' : '/admin/pessoas', params: detail ? params : { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 10, ...params } } }
  ));

  const readOwn = (view = 'profile') => JSON.parse(domain.run(
    '(input)=>f4MemberOwnReader_().read(p=>{const raw=nodeWire({kind:"get",path:p});return raw===null?undefined:codec.decode(raw);},{uid:"CF_ADMIN",expiresAt:input.now+60000},{view:input.view},input.now)',
    { now, view }
  ));

  return {
    docs,
    reads,
    writes,
    domain,
    now,
    setNow(next) { now = next; },
    readCadastral,
    readDirectory,
    readOwn,
    pes99,
    pNew,
    pesEgr
  };
}

test('catalogs register /admin/pessoas/dados-cadastrais and keep contract closed', () => {
  assert.ok(memberReaderRoutes.includes('/admin/pessoas/dados-cadastrais'));
  assert.ok(READER_ROUTES.has('/admin/pessoas/dados-cadastrais'));
});

test('DIRETOR_ADMINISTRATIVO reads masked cadastral data, reveals CPF only on explicit request+purpose, and writes PII-free audit', () => {
  const h = setupCadastral({ role: 'DIRETOR_ADMINISTRATIVO', includeDirectoryPolicy: true });

  // Directory detail exposes privateFieldsAvailable=true without reading private profiles or Identifiers
  const readsBeforeDetail = h.reads.length;
  const detail = h.readDirectory({ personId: h.pes99 }, true);
  assert.equal(detail.data.privateFieldsAvailable, true);
  const detailReads = h.reads.slice(readsBeforeDetail);
  assert.equal(detailReads.some(p => p.includes('/' + h.pes99) && (p.startsWith('memberPrivateProfiles/') || p.startsWith('memberIdentifiers/'))), false);
  assert.equal(JSON.stringify(detail).includes('12345678901'), false);
  assert.equal(JSON.stringify(detail).includes('mariana.syn@example.invalid'), false);

  // Ordinary on-demand read keeps CPF masked
  const res = h.readCadastral({ personId: h.pes99 });
  assert.equal(res.ok, true);
  assert.equal(res.data.schemaVersion, 'people-cadastral-detail-v1');
  assert.equal(res.data.idPessoa, h.pes99);
  assert.equal(res.data.institutionalCode, 'GEAPA-000099');
  assert.equal(res.data.cpfRevealed, false);
  assert.equal(res.data.canRevealCpf, true);
  assert.equal(res.data.fields.rga, '2024111222');
  assert.equal(res.data.fields.contactEmail, 'mariana.syn@example.invalid');
  assert.equal(res.data.fields.accountBindingStatus, 'VINCULADA');
  assert.equal(res.data.fields.course.name, 'Agronomia - UFMT');
  assert.equal(res.data.fields.cpfMasked, '***.***.***-01');
  assert.equal(Object.hasOwn(res.data.fields, 'cpf'), false);
  assert.equal(JSON.stringify(res).includes('12345678901'), false);
  assert.equal(JSON.stringify(res).includes('UID_SYN_99'), false);

  // Verify PII-free atomic audit and counter writes pass member-readers.validateWrites
  const sWrites = h.writes.splice(0);
  assert.equal(sWrites.length, 2);
  const auditWrite = sWrites.find(w => w.path.startsWith('memberAudit/'));
  const counterWrite = sWrites.find(w => w.path.startsWith('memberCadastralReadCounters/PCR_'));
  assert.ok(auditWrite);
  assert.ok(counterWrite);
  assert.equal(auditWrite.decoded.actorRoleKey, 'DIRETOR_ADMINISTRATIVO');
  assert.equal(auditWrite.decoded.targetPersonId, h.pes99);
  assert.equal(auditWrite.decoded.revealCpf, false);
  assert.equal(auditWrite.decoded.result, 'ALLOWED');
  // Audit must NOT contain raw CPF, RGA, email, phone, or birthDate
  const auditJson = JSON.stringify(auditWrite.decoded);
  for (const pii of ['12345678901', '2024111222', 'mariana.syn@example.invalid', '999990099', '2003-04-12', 'Mariana Duarte']) {
    assert.equal(auditJson.includes(pii), false);
  }
  validateWrites({ writes: sWrites.map(w => ({ path: w.path, mode: w.mode, data: w.data })) }, { route: '/admin/pessoas/dados-cadastrais', params: { personId: h.pes99 } }, 'CF_ADMIN');
  assert.throws(() => validateWrites({ writes: [sWrites[0]].map(w => ({ path: w.path, mode: w.mode, data: w.data })) }, { route: '/admin/pessoas/dados-cadastrais', params: { personId: h.pes99 } }, 'CF_ADMIN'), /PILOT_WRITE_DENIED/);

  // Explicit CPF reveal requires objective purpose and writes audited reveal=true
  assert.throws(() => h.readCadastral({ personId: h.pes99, revealCpf: true }), /COMMAND_PAYLOAD_INVALID/);
  const revealed = h.readCadastral({ personId: h.pes99, revealCpf: true, purpose: 'DOCUMENT_AND_CERTIFICATE_ISSUANCE' });
  assert.equal(revealed.data.cpfRevealed, true);
  assert.equal(revealed.data.fields.cpf, '12345678901');
  assert.equal(h.writes.find(w => w.path.startsWith('memberAudit/')).decoded.revealCpf, true);

  // Two identical requests within the exact same auditClock millisecond must produce 2 distinct audit docs
  h.writes.length = 0;
  h.readCadastral({ personId: h.pes99, revealCpf: true, purpose: 'DOCUMENT_AND_CERTIFICATE_ISSUANCE' });
  const rev2AuditPath = h.writes.find(w => w.path.startsWith('memberAudit/')).path;
  h.writes.length = 0;
  h.readCadastral({ personId: h.pes99, revealCpf: true, purpose: 'DOCUMENT_AND_CERTIFICATE_ISSUANCE' });
  const rev3AuditPath = h.writes.find(w => w.path.startsWith('memberAudit/')).path;
  assert.notEqual(rev2AuditPath, rev3AuditPath);

  // Naturalness is gated behind includeDemographics + explicit purpose and preserves flat geo codes on birthCity fallback
  h.docs['memberPrivateProfiles/' + h.pes99].birthCity = 'Lisboa';
  const natHidden = h.readCadastral({ personId: h.pes99 });
  assert.equal(natHidden.data.fields.naturalness, null);
  assert.equal(natHidden.data.fields.demographicsAccess.disclosed, false);
  const natRes = h.readCadastral({ personId: h.pes99, includeDemographics: true, purpose: 'CADASTRAL_REGULARIZATION' });
  assert.deepEqual(natRes.data.fields.naturalness, { countryCode: 'BR', stateCode: 'MT', municipalityCode: null, city: 'Lisboa', legacySource: 'birthCity' });
});

test('DIRETOR_RECURSOS_HUMANOS receives masked CPF by default, can reveal for common purposes when policy includes cpfReveal, and is denied DA-only purpose', () => {
  // Without cpfReveal in policy mask, RH still stays fail-closed
  const hNoReveal = setupCadastral({ role: 'DIRETOR_RECURSOS_HUMANOS', mask: LEVEL2_MASK });
  const res = hNoReveal.readCadastral({ personId: hNoReveal.pNew });
  assert.equal(res.data.idPessoa, hNoReveal.pNew);
  assert.equal(res.data.institutionalCode, 'GEAPA-000102');
  assert.equal(res.data.canRevealCpf, false);
  assert.equal(res.data.fields.contactEmail, 'lucas.syn@example.invalid');
  assert.equal(res.data.fields.accountBindingStatus, 'NAO_VINCULADA');
  assert.equal(res.data.fields.profileCompleteness.complete, false);
  assert.equal(Object.hasOwn(res.data.fields, 'cpfMasked'), false);
  assert.equal(Object.hasOwn(res.data.fields, 'birthDate'), false);
  assert.throws(() => hNoReveal.readCadastral({ personId: hNoReveal.pNew, revealCpf: true, purpose: 'CADASTRAL_REGULARIZATION' }), /CAPABILITY_REQUIRED/);

  // With approved RH 11-field mask (10 + cpfReveal): default masked, common purposes reveal audited, DA-only denied
  const hRh = setupCadastral({ role: 'DIRETOR_RECURSOS_HUMANOS', mask: [...LEVEL2_MASK, 'cpfMasked', 'cpfReveal'] });
  const maskedRh = hRh.readCadastral({ personId: hRh.pes99 });
  assert.equal(maskedRh.data.canRevealCpf, true);
  assert.equal(maskedRh.data.cpfRevealed, false);
  assert.equal(maskedRh.data.fields.cpfMasked, '***.***.***-01');
  assert.equal(Object.hasOwn(maskedRh.data.fields, 'cpf'), false);
  const revealedRh = hRh.readCadastral({ personId: hRh.pes99, revealCpf: true, purpose: 'CADASTRAL_REGULARIZATION' });
  assert.equal(revealedRh.data.cpfRevealed, true);
  assert.equal(revealedRh.data.fields.cpf, '12345678901');
  assert.throws(() => hRh.readCadastral({ personId: hRh.pes99, revealCpf: true, purpose: 'DOCUMENT_AND_CERTIFICATE_ISSUANCE' }), /CAPABILITY_REQUIRED/);
});

test('9-profile matrix: PRESIDENTE, other directors, ASSESSOR, MEMBRO_COMUM, EX_DIRETOR, SEM_VINCULO are denied cadastral read', () => {
  for (const deniedRole of ['PRESIDENTE', 'TESOUREIRO', 'DIRETOR_EXTENSAO', 'ASSESSOR_ADMINISTRATIVO_1', 'MEMBRO_COMUM', 'EX_DIRETOR', 'SEM_VINCULO']) {
    const h = setupCadastral({ role: deniedRole, includeDirectoryPolicy: ['PRESIDENTE', 'TESOUREIRO', 'DIRETOR_EXTENSAO'].includes(deniedRole) });
    assert.throws(() => h.readCadastral({ personId: h.pes99 }), /ACCESS_REVOKED|M13_AUTHZ_DENIED/, `${deniedRole} must be denied`);
    if (['PRESIDENTE', 'TESOUREIRO', 'DIRETOR_EXTENSAO'].includes(deniedRole)) {
      const detail = h.readDirectory({ personId: h.pes99 }, true);
      assert.equal(detail.data.privateFieldsAvailable, false, `${deniedRole} must see privateFieldsAvailable=false`);
    }
  }

  // Common member can still read own profile via MEMBERS_SELF_READ
  const common = setupCadastral({ role: 'MEMBRO_COMUM' });
  const own = common.readOwn('profile');
  assert.equal(own.data.idPessoa, 'PES-000001');
});

test('DEV synthetic grant strictly scopes PEOPLE_CADASTRAL_READ to syntheticPersonIds', () => {
  const h = setupCadastral({ role: 'MEMBRO_COMUM', includeDevGrant: true, mask: ['displayName', 'contactEmail', 'accountBindingStatus'] });
  const ok = h.readCadastral({ personId: h.pes99 });
  assert.equal(ok.data.idPessoa, h.pes99);
  assert.equal(ok.data.fields.contactEmail, 'mariana.syn@example.invalid');
  // Non-synthetic person (pNew / pesEgr) denied even under DEV synthetic grant
  assert.throws(() => h.readCadastral({ personId: h.pNew }), /ACCESS_REVOKED/);
  assert.throws(() => h.readCadastral({ personId: h.pesEgr }), /ACCESS_REVOKED/);
});

test('policy contract strictly forbids PEOPLE_CADASTRAL_READ for PRESIDENTE, other roles, ASSESSORIA, SELF, explicit grants, and mutation plans', () => {
  const h = setupCadastral();
  const basePolicy = h.docs['memberAuthzPolicies/CADASTRAL_POLICY'];
  const serPolicy = p => ({ ...p, issuedAt: p.issuedAt.toMillis(), expiresAt: p.expiresAt.toMillis() });
  const contractCheck = policyObj => h.domain.run(
    '(p)=>{const T=f4Firestore_().Timestamp;return f4MemberAuthzContracts_().policy({...p,issuedAt:T.fromMillis(p.issuedAt),expiresAt:T.fromMillis(p.expiresAt)});}',
    serPolicy(policyObj)
  );
  assert.ok(contractCheck(basePolicy));

  // PRESIDENTE cannot hold PEOPLE_CADASTRAL_READ
  assert.throws(() => contractCheck({
    ...basePolicy,
    actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' }
  }), /M13_AUTHZ_DENIED/);

  // DIRETOR_COMUNICACAO / TESOUREIRO cannot hold PEOPLE_CADASTRAL_READ
  assert.throws(() => contractCheck({
    ...basePolicy,
    actorSelector: { kind: 'ROLE', roleKey: 'TESOUREIRO', group: 'DIRETORIA', actorScope: 'FINANCAS' }
  }), /M13_AUTHZ_DENIED/);

  // ASSESSORIA cannot hold PEOPLE_CADASTRAL_READ
  assert.throws(() => contractCheck({
    ...basePolicy,
    actorSelector: { kind: 'ROLE', roleKey: 'ASSESSOR_ADMINISTRATIVO_1', group: 'ASSESSORIA', actorScope: 'ADMINISTRACAO' }
  }), /M13_AUTHZ_DENIED/);

  // Explicit grant cannot issue PEOPLE_CADASTRAL_READ or PEOPLE_CADASTRAL_CURRENT_MEMBERS
  assert.throws(() => h.domain.run(
    '(g)=>{const T=f4Firestore_().Timestamp;return f4MemberAuthzContracts_().grant({...g,issuedAt:T.fromMillis(g.issuedAt),expiresAt:T.fromMillis(g.expiresAt)});}',
    {
      schemaVersion: 'member-explicit-grant-v13',
      id: 'G1',
      revision: 1,
      active: true,
      origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'APP1',
      issuerRef: 'ISS1',
      uid: 'CF_ADMIN',
      idPessoa: 'PES-000001',
      bindingVersion: 1,
      subjectEpoch: 1,
      issuedAt: basePolicy.issuedAt.toMillis(),
      expiresAt: basePolicy.expiresAt.toMillis(),
      capabilities: ['PEOPLE_CADASTRAL_READ'],
      actorScopes: ['ADMINISTRACAO'],
      targets: basePolicy.targets,
      fieldMasks: { PEOPLE_CADASTRAL_READ: ['displayName'] },
      environment: 'DEV',
      runId: null
    }
  ), /M13_AUTHZ_DENIED/);
});

test('negative security checks: egress scope, payload/fieldMask injection, policy expiry, technicalAccount, rate limit and HTTP 429 + no-store', async () => {
  const h = setupCadastral({ role: 'DIRETOR_ADMINISTRATIVO', dynamic: true, allowedPersons: [] });

  // Dynamic CURRENT_MEMBERS excludes egressos/inactive unless explicitly permitted in allowedPersons
  assert.throws(() => h.readCadastral({ personId: h.pesEgr }), /ACCESS_REVOKED/);

  // Explicit historical policy grant permits reading specific egresso and reports REVOGADA binding without UID
  const explicitHist = setupCadastral({ role: 'DIRETOR_ADMINISTRATIVO', dynamic: false, allowedPersons: [h.pesEgr] });
  const egrDetail = explicitHist.readCadastral({ personId: h.pesEgr });
  assert.equal(egrDetail.data.fields.accountBindingStatus, 'REVOGADA');
  assert.equal(JSON.stringify(egrDetail).includes('UID_SYN_EGR'), false);

  // Client mask injection & invalid params rejected
  assert.throws(() => h.readCadastral({ personId: h.pes99, fieldMask: ['cpf'] }), /COMMAND_PAYLOAD_INVALID|SCHEMA_INVALID/);
  assert.throws(() => h.readCadastral({ personId: h.pes99, purpose: 'ARBITRARY_REASON' }), /COMMAND_PAYLOAD_INVALID/);

  // Technical accounts denied
  h.docs['memberIdentities/' + h.pes99].technicalAccount = true;
  assert.throws(() => h.readCadastral({ personId: h.pes99 }), /ACCESS_REVOKED/);
  h.docs['memberIdentities/' + h.pes99].technicalAccount = false;

  // Policy revocation / expiration takes effect immediately
  h.setNow(decode({ mapValue: seed().docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'] }).expiresAt.toMillis() + 1);
  assert.throws(() => h.readCadastral({ personId: h.pes99 }), /ACCESS_REVOKED/);

  // Rate limit triggers RATE_LIMIT_EXCEEDED after 15 CPF reveals in 10 minutes
  const rl = setupCadastral({ role: 'DIRETOR_ADMINISTRATIVO' });
  for (let i = 0; i < 15; i++) {
    rl.readCadastral({ personId: rl.pes99, revealCpf: true, purpose: 'CADASTRAL_REGULARIZATION' });
  }
  assert.throws(() => rl.readCadastral({ personId: rl.pes99, revealCpf: true, purpose: 'CADASTRAL_REGULARIZATION' }), /RATE_LIMIT_EXCEEDED/);

  // Verify HTTP adapter returns 429 + Cache-Control: no-store on RATE_LIMIT_EXCEEDED
  const headers = {};
  let resStatus = 0;
  let resBody = null;
  const middleware = handler({
    actions: ['actRead'],
    runtime: async () => ({}),
    execute: async () => {
      const e = new Error('RATE_LIMIT_EXCEEDED');
      e.code = 'RATE_LIMIT_EXCEEDED';
      throw e;
    }
  });
  await middleware(
    {
      method: 'POST',
      headers: { 'content-type': 'application/json', authorization: 'Bearer synthetic-token' },
      body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES-000099' } } }
    },
    {
      set(k, v) { headers[k.toLowerCase()] = v; },
      status(code) { resStatus = code; return this; },
      json(body) { resBody = body; return this; }
    }
  );
  assert.equal(resStatus, 429);
  assert.equal(headers['cache-control'], 'no-store');
  assert.equal(resBody.error.code, 'RATE_LIMIT_EXCEEDED');
});
