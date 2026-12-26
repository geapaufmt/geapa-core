'use strict';

// P7-B (DIV-22) containment verification & atomic 2-policy transactional simulation (20 -> 18 fields).
// Tests DA and RH across 20, 19 (superseded), and 18 (final) field masks with 4 academicReference variants,
// alternative purposes, cumulative policies, role loss, other readers (SELF, /admin/membros, MEMBERS_PRIVATE_AUDIT),
// and atomic CAS simulation (success, no-op repeat, single-doc divergence, partial failure, conditioned rollback).
// Local/synthetic ONLY — zero network calls, zero live PROD writes.
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const test = require('node:test');
const assert = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');

Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});

const { seed } = require('./fixtures.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { CONTROL: PRC_CONTROL } = require('../src/projection-recovery.cjs');
const { PROJECT, fence } = require('../src/environment.cjs');

const SNAP_DIR = process.env.GEAPA_P7B_SNAP_DIR || null;
const DA_SNAP = SNAP_DIR ? path.join(SNAP_DIR, 'snap-memberAuthzPolicies__PROD_PEOPLE_CADASTRAL_DIRETOR_ADMINISTRATIVO.after.json') : null;
const RH_SNAP = SNAP_DIR ? path.join(SNAP_DIR, 'snap-memberAuthzPolicies__PROD_PEOPLE_CADASTRAL_DIRETOR_RECURSOS_HUMANOS.after.json') : null;

function syntheticPolicySnapshot(id, roleKey, actorScope) {
  return {
    updateTime: '2026-12-26T00:00:00.000Z',
    fields: {
      schemaVersion: { stringValue: 'member-authz-policy-v13' },
      id: { stringValue: id },
      revision: { integerValue: '1' },
      active: { booleanValue: true },
      origin: { stringValue: 'F4_M621_INSTITUTIONAL' },
      approvalRef: { stringValue: 'SYN_P7B_TEST' },
      proofKind: { stringValue: 'ROLE' },
      capabilities: { arrayValue: { values: [{ stringValue: 'PEOPLE_CADASTRAL_READ' }] } },
      actorSelector: { mapValue: { fields: { kind: { stringValue: 'ROLE' }, roleKey: { stringValue: roleKey }, group: { stringValue: 'DIRETORIA' }, actorScope: { stringValue: actorScope } } } },
      targets: { mapValue: { fields: { ownPerson: { booleanValue: false }, commandScopes: { arrayValue: { values: [{ stringValue: 'PEOPLE_CADASTRAL_CURRENT_MEMBERS' }] } } } } },
      fieldMasks: { mapValue: { fields: { PEOPLE_CADASTRAL_READ: { arrayValue: { values: PROD_20_MASK.map(s => ({ stringValue: s })) } } } } }
    }
  };
}

const SYNTHETIC_RGA = '2024119901';
const PROD_20_MASK = [
  'displayName', 'givenNames', 'familyNames', 'preferredName', 'nickname',
  'socialName', 'rga', 'contactEmail', 'phone', 'phoneConfirmationStatus',
  'course', 'academicReference', 'entrySemester', 'accountBindingStatus',
  'profileCompleteness', 'cpfMasked', 'birthDate', 'naturalness', 'sex',
  'individualAuthorizations'
];
const SUPERSEDED_19_MASK = PROD_20_MASK.filter(f => f !== 'rga');
const CONTAINMENT_18_MASK = PROD_20_MASK.filter(f => f !== 'rga' && f !== 'academicReference');

const COMMON_PURPOSES = [
  'ADMINISTRATIVE_CADASTRAL_CONSULTATION',
  'CIVIL_IDENTITY_VERIFICATION',
  'CADASTRAL_REGULARIZATION',
  'DUPLICATE_VERIFICATION',
  'INGRESS_PROCEDURES',
  'TENURE_MANAGEMENT'
];
const DA_PURPOSES = [...COMMON_PURPOSES, 'DOCUMENT_AND_CERTIFICATE_ISSUANCE'];

const ACADEMIC_REF_VARIANTS = [
  { name: 'identical_to_rga', value: SYNTHETIC_RGA, containsRga: true },
  { name: 'contains_rga_in_text', value: `Matrícula UFMT ${SYNTHETIC_RGA} - Agronomia`, containsRga: true },
  { name: 'independent_non_rga', value: 'Turma 2024 - Projeto PIBIC', containsRga: false },
  { name: 'empty', value: '', containsRga: false }
];

function canonicalJson(v) {
  if (v === null || v === undefined) return 'null';
  if (typeof v?.toMillis === 'function') return JSON.stringify({ __ts: v.toMillis() });
  if (Array.isArray(v)) return '[' + v.map(canonicalJson).join(',') + ']';
  if (typeof v === 'object') {
    const keys = Object.keys(v).sort();
    return '{' + keys.map(k => JSON.stringify(k) + ':' + canonicalJson(v[k])).join(',') + '}';
  }
  return JSON.stringify(v);
}

function sha256Canonical(v) {
  return crypto.createHash('sha256').update(canonicalJson(v), 'utf8').digest('hex');
}

function decodeRestDoc(restJson) {
  return decode({ mapValue: { fields: restJson.fields } });
}

function makeDb(docs, meta = {}, { failOnWriteNumber = 0 } = {}) {
  const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
  const deepEq = (x, y) => canonicalJson(x) === canonicalJson(y);
  let seq = 1;
  const getUpdateTime = p => meta[p]?.updateTime || Timestamp.fromMillis(1700000000000 + seq);

  function matchWheres(data, wheres) {
    return wheres.every(w => {
      if (w.op === '==' || w.op === 'EQUAL') {
        const val = data?.[w.field];
        return val === w.value || (val && w.value && typeof val === 'object' && deepEq(val, w.value));
      }
      return true;
    });
  }
  function makeQuery(col, wheres = [], limitVal = 500) {
    return {
      where(f, op, v) { return makeQuery(col, [...wheres, { field: f, op, value: v }], limitVal); },
      orderBy() { return makeQuery(col, wheres, limitVal); },
      startAfter() { return makeQuery(col, wheres, limitVal); },
      limit(n) { return makeQuery(col, wheres, n); },
      async get() {
        const prefix = col + '/';
        const rows = Object.entries(docs)
          .filter(([k, v]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/') && v && matchWheres(v, wheres))
          .sort(([a], [b]) => a.localeCompare(b))
          .slice(0, limitVal)
          .map(([p, data]) => ({ id: p.slice(prefix.length), exists: true, ref: { path: p }, updateTime: getUpdateTime(p), data: () => cloneDoc(data) }));
        return { docs: rows, empty: rows.length === 0, size: rows.length };
      }
    };
  }
  return {
    projectId: fence().projectId,
    collection: col => makeQuery(col),
    doc: p => ({
      path: p,
      async get() {
        const v = docs[p];
        return { id: p.split('/').pop(), exists: v !== undefined, ref: { path: p }, updateTime: getUpdateTime(p), data: () => (v === undefined ? undefined : cloneDoc(v)) };
      }
    }),
    async getAll(...refs) {
      return refs.map(r => {
        const v = docs[r.path];
        return { id: r.path.split('/').pop(), exists: v !== undefined, ref: r, updateTime: getUpdateTime(r.path), data: () => (v === undefined ? undefined : cloneDoc(v)) };
      });
    },
    async runTransaction(fn) {
      const writes = [];
      const tx = {
        async get(target) {
          if (target && typeof target.get === 'function' && !target.path) return target.get();
          const p = target.path;
          const v = docs[p];
          return { id: p.split('/').pop(), exists: v !== undefined, ref: { path: p }, updateTime: getUpdateTime(p), data: () => (v === undefined ? undefined : cloneDoc(v)) };
        },
        async getAll(...refs) {
          return refs.map(r => {
            const v = docs[r.path];
            return { id: r.path.split('/').pop(), exists: v !== undefined, ref: r, updateTime: getUpdateTime(r.path), data: () => (v === undefined ? undefined : cloneDoc(v)) };
          });
        },
        set(ref, data) {
          writes.push({ op: 'set', path: ref.path, data: cloneDoc(data) });
          if (failOnWriteNumber > 0 && writes.length === failOnWriteNumber) {
            throw Object.assign(new Error('SIMULATED_PARTIAL_TX_FAILURE'), { code: 'ABORTED' });
          }
        },
        delete(ref) { writes.push({ op: 'delete', path: ref.path }); }
      };
      const out = await fn(tx);
      seq++;
      for (const w of writes) {
        if (w.op === 'delete') delete docs[w.path];
        else {
          docs[w.path] = w.data;
          meta[w.path] = { updateTime: Timestamp.fromMillis(1700000000000 + seq * 1000) };
        }
      }
      return out;
    }
  };
}

function setupP7b({
  role = 'DIRETOR_ADMINISTRATIVO',
  mask = PROD_20_MASK,
  academicRef = SYNTHETIC_RGA,
  cumulativePortalPolicy = false,
  expiredDirector = false
} = {}) {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(docs)) {
    if (k.startsWith('coreDevAdmins/')) delete docs[k];
  }
  const now = Date.now();
  const actorScope = role === 'DIRETOR_ADMINISTRATIVO' ? 'ADMINISTRACAO' : 'RECURSOS_HUMANOS';
  docs['memberRoleCatalog/CARGO-001'].roleKey = role;
  docs['memberRoleCatalog/CARGO-001'].group = 'DIRETORIA';
  docs['memberFunctions/VIG-001'].scopeKey = actorScope;

  if (expiredDirector) {
    docs['memberLinks/VINC-001'].startDate = '2020-01-01';
    docs['memberGovernanceTerms/TERM-001'].startDate = '2020-01-01';
    docs['memberGovernanceTerms/TERM-001'].endDate = '2020-12-31';
    docs['memberFunctions/VIG-001'].startDate = '2020-01-01';
    docs['memberFunctions/VIG-001'].endDatePlanned = '2020-01-31';
    docs['memberFunctions/VIG-001'].endDateReal = '2020-01-31';
  }

  docs['memberCourseCatalog/CRS_AGRO'] = {
    schemaVersion: 'member-course-v1',
    id: 'CRS_AGRO',
    revision: 1,
    active: true,
    name: 'Agronomia',
    shortName: 'Agro',
    institution: 'UFMT',
    campus: 'Sinop',
    academicUnit: 'ICAA'
  };

  const targetId = 'PES-SYN-P7B';
  docs['memberIdentities/' + targetId] = {
    ...docs['memberIdentities/PES-000001'],
    id: targetId,
    idPessoa: targetId,
    displayName: 'Marina Alves Sintética',
    givenNames: 'Marina',
    familyNames: 'Alves Sintética',
    institutionalCode: 'GEAPA-990701',
    active: true,
    technicalAccount: false
  };
  docs['memberPrivateProfiles/' + targetId] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: targetId,
    idPessoa: targetId,
    revision: 2,
    origin: 'M13_COMMAND',
    contactEmail: 'marina.syn@example.invalid',
    phone: '+5566999990701',
    phoneConfirmationStatus: 'CONFIRMED',
    preferredName: 'Marina',
    nickname: 'Mari',
    courseId: 'CRS_AGRO',
    entrySemester: '2024/1',
    entrySemesterSource: 'DECLARED',
    academicReference: academicRef,
    countryCode: 'BR',
    stateCode: 'MT',
    city: 'Sinop',
    birthDate: '2003-08-12',
    sex: 'Feminino'
  };
  docs['memberIdentifiers/CPF_P7B'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'CPF_P7B',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: targetId,
    kind: 'CPF',
    value: '12345678901',
    active: true
  };
  docs['memberIdentifiers/RGA_P7B'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'RGA_P7B',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: targetId,
    kind: 'RGA',
    value: SYNTHETIC_RGA,
    active: true
  };
  docs['memberLinks/LNK_P7B'] = {
    ...docs['memberLinks/VINC-001'],
    id: 'LNK_P7B',
    revision: 1,
    idPessoa: targetId,
    type: 'MEMBRO_EFETIVO',
    startDate: '2024-03-01',
    endDate: null,
    exitDate: null
  };
  docs['memberAggregateHeads/' + targetId] = {
    schemaVersion: 'm11-head-v1',
    id: targetId,
    kind: 'PERSON',
    revision: 2,
    paths: [
      'memberIdentities/' + targetId,
      'memberPrivateProfiles/' + targetId,
      'memberIdentifiers/CPF_P7B',
      'memberIdentifiers/RGA_P7B',
      'memberLinks/LNK_P7B'
    ]
  };
  docs['memberCurrentStates/' + targetId] = {
    ...docs['memberCurrentStates/PES-000001'],
    idPessoa: targetId,
    state: 'MEMBRO_EFETIVO',
    blocked: false
  };

  const issuedAt = Timestamp.fromMillis(now - 86400000);
  const expiresAt = Timestamp.fromMillis(now + 86400000 * 30);

  const mkPolicy = (id, rKey, rScope, m) => ({
    schemaVersion: 'member-authz-policy-v13',
    id,
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'GEAPA-DATA-PRIVACY-3D8-P7B-20261226',
    issuedAt,
    expiresAt,
    proofKind: 'ROLE',
    capabilities: ['PEOPLE_CADASTRAL_READ'],
    actorSelector: { kind: 'ROLE', roleKey: rKey, group: 'DIRETORIA', actorScope: rScope },
    targets: {
      ownPerson: false,
      allowedTargetScopes: [],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [],
      allowedResources: [],
      commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS']
    },
    fieldMasks: { PEOPLE_CADASTRAL_READ: [...m] }
  });

  docs['memberAuthzPolicies/PROD_PEOPLE_CADASTRAL_DIRETOR_ADMINISTRATIVO'] = mkPolicy(
    'PROD_PEOPLE_CADASTRAL_DIRETOR_ADMINISTRATIVO', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', mask
  );
  docs['memberAuthzPolicies/PROD_PEOPLE_CADASTRAL_DIRETOR_RECURSOS_HUMANOS'] = mkPolicy(
    'PROD_PEOPLE_CADASTRAL_DIRETOR_RECURSOS_HUMANOS', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', mask
  );

  const portalPolicyIds = ['PROD_MEMBERS_DIRECTORY_ADMIN'];
  docs['memberAuthzPolicies/PROD_MEMBERS_DIRECTORY_ADMIN'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'PROD_MEMBERS_DIRECTORY_ADMIN',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_APPROVED',
    issuedAt,
    expiresAt,
    proofKind: 'ROLE',
    capabilities: ['MEMBERS_CASE_READ'],
    actorSelector: { kind: 'ROLE', roleKey: role, group: 'DIRETORIA', actorScope },
    targets: {
      ownPerson: false,
      allowedTargetScopes: [],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [targetId],
      allowedResources: ['memberIdentities/' + targetId, 'memberCurrentStates/' + targetId]
    },
    fieldMasks: { MEMBERS_CASE_READ: ['idPessoa', 'displayLabel', 'state'] }
  };

  if (cumulativePortalPolicy) {
    docs['memberAuthzPolicies/ROGUE_CUMULATIVE_CADASTRAL'] = mkPolicy(
      'ROGUE_CUMULATIVE_CADASTRAL', role, actorScope, PROD_20_MASK
    );
    portalPolicyIds.push('ROGUE_CUMULATIVE_CADASTRAL');
  }

  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1',
    revision: 8,
    enabled: true,
    approvalRef: 'USER_FUNCTIONAL_PARITY_20261014',
    commands: ['members.self.update'],
    policyIds: portalPolicyIds
  };
  docs['peopleCadastralControl/current'] = {
    schemaVersion: 'people-cadastral-control-v1',
    projectId: PROJECT,
    revision: 1,
    enabled: true,
    browserEnabled: true,
    cpfRevealEnabled: false,
    approvalRef: 'GEAPA-DATA-PRIVACY-3D8-P7B-20261226',
    appCheck: { mode: 'REQUIRED', appIds: ['test-app'] },
    policyIds: [
      'PROD_PEOPLE_CADASTRAL_DIRETOR_ADMINISTRATIVO',
      'PROD_PEOPLE_CADASTRAL_DIRETOR_RECURSOS_HUMANOS'
    ],
    updatedAt: now
  };
  docs[PRC_CONTROL] = {
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: PROJECT,
    namespace: '',
    mode: 'DEV_READERS_OPERATIONAL',
    revision: 27,
    enabled: true,
    operationalWrites: false,
    browserEnabled: true,
    startsAt: now - 86400000,
    expiresAt: now + 86400000,
    actorUids: ['CF_ADMIN'],
    readModelCommands: [],
    policyIds: portalPolicyIds,
    appCheck: { mode: 'REQUIRED', appIds: ['test-app'] },
    specializedReaders: {
      enabled: true,
      actorUids: ['CF_ADMIN'],
      routes: ['/admin/membros', '/admin/pessoas', '/admin/pessoas/detalhe', '/admin/pessoas/dados-cadastrais', '/members/own']
    }
  };

  const db = makeDb(docs);
  const auth = {
    async verifyIdToken() {
      const sec = Math.floor(now / 1000);
      const proj = fence().projectId;
      return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: proj, iss: 'https://securetoken.google.com/' + proj, iat: sec - 10, auth_time: sec - 10, exp: sec + 3600, email_verified: true };
    }
  };
  const appCheck = { async verifyToken() { return { appId: 'test-app' }; } };
  return { docs, db, auth, appCheck, targetId };
}

test('P7-B matriz 20 vs 19 (substituído) vs 18 (contenção) × DA/RH × 4 variantes de academicReference', async () => {
  for (const role of ['DIRETOR_ADMINISTRATIVO', 'DIRETOR_RECURSOS_HUMANOS']) {
    for (const variant of ACADEMIC_REF_VARIANTS) {
      // 20-field baseline (installed PROD): leaks rga AND academicReference
      const ctx20 = setupP7b({ role, mask: PROD_20_MASK, academicRef: variant.value });
      const r20 = (await readAct({
        db: ctx20.db, auth: ctx20.auth, appCheck: ctx20.appCheck, token: 't', appCheckToken: 'ac', origin: '',
        body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: ctx20.targetId } } }
      })).result.data;
      assert.equal(r20.authorizedFields.length, 20);
      assert.equal(r20.fields.rga, SYNTHETIC_RGA);
      assert.equal(r20.fields.academicReference, variant.value);
      assert.equal(r20.canRevealCpf, false);

      // 19-field (superseded): removes rga, but STILL leaks academicReference when it contains RGA
      const ctx19 = setupP7b({ role, mask: SUPERSEDED_19_MASK, academicRef: variant.value });
      const r19 = (await readAct({
        db: ctx19.db, auth: ctx19.auth, appCheck: ctx19.appCheck, token: 't', appCheckToken: 'ac', origin: '',
        body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: ctx19.targetId } } }
      })).result.data;
      assert.equal(r19.authorizedFields.length, 19);
      assert.equal(Object.hasOwn(r19.fields, 'rga'), false);
      assert.equal(Object.hasOwn(r19.fields, 'academicReference'), true);
      assert.equal(JSON.stringify(r19).includes(SYNTHETIC_RGA), variant.containsRga, `19-field leak check failed for ${role}/${variant.name}`);

      // 18-field (containment): removes BOTH rga AND academicReference — zero RGA anywhere in response!
      const ctx18 = setupP7b({ role, mask: CONTAINMENT_18_MASK, academicRef: variant.value });
      const r18 = (await readAct({
        db: ctx18.db, auth: ctx18.auth, appCheck: ctx18.appCheck, token: 't', appCheckToken: 'ac', origin: '',
        body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: ctx18.targetId } } }
      })).result.data;
      assert.equal(r18.authorizedFields.length, 18);
      assert.equal(r18.authorizedFields.includes('rga'), false);
      assert.equal(r18.authorizedFields.includes('academicReference'), false);
      assert.equal(Object.hasOwn(r18.fields, 'rga'), false);
      assert.equal(Object.hasOwn(r18.fields, 'academicReference'), false);
      assert.equal(JSON.stringify(r18).includes(SYNTHETIC_RGA), false, `18-field MUST NOT leak RGA for ${role}/${variant.name}`);
      // Preserved fields & completeness (no re-collection request!)
      assert.equal(r18.canRevealCpf, false);
      assert.equal(r18.cpfRevealed, false);
      assert.equal(r18.fields.cpfMasked, '***.***.***-01');
      assert.equal(r18.fields.course.name, 'Agronomia');
      assert.equal(r18.fields.course.institution, 'UFMT');
      assert.equal(r18.fields.course.campus, 'Sinop');
      assert.equal(r18.fields.entrySemester, '2024/1');
      assert.deepEqual(r18.fields.profileCompleteness.essentialMissing, []);
      // Stored data untouched
      assert.equal(ctx18.docs['memberIdentifiers/RGA_P7B'].value, SYNTHETIC_RGA);
      assert.equal(ctx18.docs['memberPrivateProfiles/' + ctx18.targetId].academicReference, variant.value);
    }
  }
});

test('P7-B (18 campos): todas as finalidades alternativas, includeDemographics, política cumulativa e perda da função', async () => {
  for (const role of ['DIRETOR_ADMINISTRATIVO', 'DIRETOR_RECURSOS_HUMANOS']) {
    const purposes = role === 'DIRETOR_ADMINISTRATIVO' ? DA_PURPOSES : COMMON_PURPOSES;
    const ctx = setupP7b({ role, mask: CONTAINMENT_18_MASK, academicRef: SYNTHETIC_RGA, cumulativePortalPolicy: true });
    for (const purpose of purposes) {
      const params = { personId: ctx.targetId, purpose };
      if (purpose !== 'ADMINISTRATIVE_CADASTRAL_CONSULTATION') params.includeDemographics = true;
      const res = (await readAct({
        db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
        body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params } }
      })).result.data;
      assert.equal(res.authorizedFields.length, 18);
      assert.equal(Object.hasOwn(res.fields, 'rga'), false);
      assert.equal(Object.hasOwn(res.fields, 'academicReference'), false);
      assert.equal(JSON.stringify(res).includes(SYNTHETIC_RGA), false);
    }
  }

  // Director losing office immediately gets ACCESS_REVOKED
  const expired = setupP7b({ role: 'DIRETOR_ADMINISTRATIVO', mask: CONTAINMENT_18_MASK, academicRef: SYNTHETIC_RGA, expiredDirector: true });
  await assert.rejects(
    () => readAct({
      db: expired.db, auth: expired.auth, appCheck: expired.appCheck, token: 't', appCheckToken: 'ac', origin: '',
      body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: expired.targetId } } }
    }),
    e => e.code === 'ACCESS_REVOKED'
  );
});

test('P7-B separação de outros caminhos: /admin/membros sem RGA/ref, MEMBERS_PRIVATE_AUDIT rejeitado em ROLE e SELF preservado', async () => {
  const ctx = setupP7b({ role: 'DIRETOR_ADMINISTRATIVO', mask: CONTAINMENT_18_MASK, academicRef: SYNTHETIC_RGA });
  const leg = await readAct({
    db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
    body: { action: 'actRead', request: { route: '/admin/membros', params: { filtros: JSON.stringify({ pagina: 1, pageSize: 25 }) } } }
  });
  assert.equal(leg.result.ok, true);
  assert.equal(leg.result.data.itens[0].rga, null);
  assert.equal(Object.hasOwn(leg.result.data.itens[0], 'academicReference'), false);
  assert.equal(JSON.stringify(leg.result.data).includes(SYNTHETIC_RGA), false);

  // MEMBERS_PRIVATE_AUDIT is strictly rejected for ROLE policies (independent basis required)
  const domain = createDomain(() => 'null');
  const badRolePolicy = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'BAD_AUDIT_ROLE',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_BAD',
    issuedAt: Timestamp.fromMillis(Date.now() - 1000),
    expiresAt: Timestamp.fromMillis(Date.now() + 86400000),
    proofKind: 'ROLE',
    capabilities: ['MEMBERS_PRIVATE_AUDIT'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [ctx.targetId], allowedResources: ['memberIdentities/' + ctx.targetId] },
    fieldMasks: { MEMBERS_PRIVATE_AUDIT: ['idPessoa', 'displayLabel', 'academicReference'] }
  };
  assert.throws(() => domain.run('(p)=>f4MemberAuthzContracts_().policy(p)', badRolePolicy), /M13_AUTHZ_DENIED/);

  // Legitimate SELF read remains fully available
  const sp = ctx.docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  sp.policyId = 'POL_SELF_OK';
  sp.policyRevision = 1;
  sp.eligibleStates = ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'];
  ctx.docs['memberAuthzPolicies/POL_SELF_OK'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_SELF_OK', revision: 1, active: true,
    origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN_SELF', issuedAt: sp.issuedAt, expiresAt: sp.expiresAt,
    proofKind: 'SELF', capabilities: ['MEMBERS_SELF_READ'], actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: { MEMBERS_SELF_READ: [...sp.fieldMasks.MEMBERS_SELF_READ] }
  };
  const selfRes = await readAct({
    db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
    body: { action: 'actRead', request: { route: '/members/own', params: { view: 'profile' } } }
  });
  const selfData = selfRes.result?.data || selfRes.result;
  assert.equal(selfData.idPessoa || selfData.profile?.idPessoa, 'PES-000001');
});

test('P7-B (20 -> 18) simulação transacional sobre snapshots PROD exatos: sucesso, no-op, divergência em 1 doc, falha parcial e rollback condicionado', async () => {
  const daRest = (DA_SNAP && fs.existsSync(DA_SNAP))
    ? JSON.parse(fs.readFileSync(DA_SNAP, 'utf8'))
    : syntheticPolicySnapshot('PROD_PEOPLE_CADASTRAL_DIRETOR_ADMINISTRATIVO', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO');
  const rhRest = (RH_SNAP && fs.existsSync(RH_SNAP))
    ? JSON.parse(fs.readFileSync(RH_SNAP, 'utf8'))
    : syntheticPolicySnapshot('PROD_PEOPLE_CADASTRAL_DIRETOR_RECURSOS_HUMANOS', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS');
  const daPath = 'memberAuthzPolicies/PROD_PEOPLE_CADASTRAL_DIRETOR_ADMINISTRATIVO';
  const rhPath = 'memberAuthzPolicies/PROD_PEOPLE_CADASTRAL_DIRETOR_RECURSOS_HUMANOS';
  const daDoc = decodeRestDoc(daRest);
  const rhDoc = decodeRestDoc(rhRest);

  const transformTo18 = doc => ({
    ...doc,
    revision: 2,
    fieldMasks: {
      ...doc.fieldMasks,
      PEOPLE_CADASTRAL_READ: doc.fieldMasks.PEOPLE_CADASTRAL_READ.filter(f => f !== 'rga' && f !== 'academicReference')
    }
  });
  const daAfter = transformTo18(daDoc);
  const rhAfter = transformTo18(rhDoc);
  assert.equal(daAfter.fieldMasks.PEOPLE_CADASTRAL_READ.length, 18);
  assert.equal(rhAfter.fieldMasks.PEOPLE_CADASTRAL_READ.length, 18);
  assert.equal(daAfter.fieldMasks.PEOPLE_CADASTRAL_READ.includes('cpfReveal'), false);
  assert.equal(rhAfter.fieldMasks.PEOPLE_CADASTRAL_READ.includes('cpfReveal'), false);

  const stripChanged = d => { const c = { ...d }; delete c.revision; delete c.fieldMasks; return c; };
  assert.equal(sha256Canonical(stripChanged(daDoc)), sha256Canonical(stripChanged(daAfter)));
  assert.equal(sha256Canonical(stripChanged(rhDoc)), sha256Canonical(stripChanged(rhAfter)));

  const preDigests = { [daPath]: sha256Canonical(daDoc), [rhPath]: sha256Canonical(rhDoc) };
  const postDigests = { [daPath]: sha256Canonical(daAfter), [rhPath]: sha256Canonical(rhAfter) };

  const applyAtomic = async (db, expectedMeta) => db.runTransaction(async tx => {
    const entries = [[daPath, daAfter], [rhPath, rhAfter]];
    const snaps = await Promise.all(entries.map(([p]) => tx.get(db.doc(p))));
    const allAfter = entries.every(([p], i) => snaps[i].exists && snaps[i].data().revision === 2 && sha256Canonical(snaps[i].data()) === postDigests[p]);
    if (allAfter) return { status: 'ALREADY_APPLIED_NOOP', writes: 0 };
    const allBefore = entries.every(([p], i) => snaps[i].exists && snaps[i].updateTime.toMillis() === expectedMeta[p].millis && snaps[i].data().revision === 1 && sha256Canonical(snaps[i].data()) === preDigests[p]);
    if (!allBefore) return { status: 'CONFLICT_RECALCULATE_REQUIRED', writes: 0 };
    for (const [p, next] of entries) tx.set(db.doc(p), next);
    return { status: 'APPLIED', writes: 2 };
  });

  const rollbackAtomic = async (db, appliedMeta) => db.runTransaction(async tx => {
    const entries = [[daPath, daDoc], [rhPath, rhDoc]];
    const snaps = await Promise.all(entries.map(([p]) => tx.get(db.doc(p))));
    const matchApplied = entries.every(([p], i) => snaps[i].exists && snaps[i].updateTime.toMillis() === appliedMeta[p].millis && snaps[i].data().revision === 2 && sha256Canonical(snaps[i].data()) === postDigests[p]);
    if (!matchApplied) return { status: 'ROLLBACK_CONFLICT_RECALCULATE', writes: 0 };
    for (const [p, before] of entries) tx.set(db.doc(p), { ...before, revision: 3 });
    return { status: 'ROLLED_BACK', writes: 2 };
  });

  const expectedMeta = { [daPath]: { millis: Date.parse(daRest.updateTime) }, [rhPath]: { millis: Date.parse(rhRest.updateTime) } };

  // 1. Success (20 -> 18 atomically)
  const meta = { [daPath]: { updateTime: Timestamp.fromMillis(expectedMeta[daPath].millis) }, [rhPath]: { updateTime: Timestamp.fromMillis(expectedMeta[rhPath].millis) } };
  const docs = { [daPath]: daDoc, [rhPath]: rhDoc };
  const db = makeDb(docs, meta);
  assert.deepEqual(await applyAtomic(db, expectedMeta), { status: 'APPLIED', writes: 2 });
  assert.equal(docs[daPath].revision, 2);
  assert.equal(docs[rhPath].revision, 2);
  assert.equal(docs[daPath].fieldMasks.PEOPLE_CADASTRAL_READ.length, 18);
  assert.equal(docs[rhPath].fieldMasks.PEOPLE_CADASTRAL_READ.length, 18);

  // 2. Idempotent repeat
  assert.deepEqual(await applyAtomic(db, expectedMeta), { status: 'ALREADY_APPLIED_NOOP', writes: 0 });

  // 3. Divergence in ONLY ONE doc (RH drifted while DA matches) -> 0 writes on BOTH
  const oneDriftDocs = { [daPath]: daDoc, [rhPath]: { ...rhDoc, approvalRef: 'DRIFTED_REF' } };
  const oneDriftMeta = { [daPath]: { updateTime: Timestamp.fromMillis(expectedMeta[daPath].millis) }, [rhPath]: { updateTime: Timestamp.fromMillis(expectedMeta[rhPath].millis) } };
  const oneDriftDb = makeDb(oneDriftDocs, oneDriftMeta);
  assert.deepEqual(await applyAtomic(oneDriftDb, expectedMeta), { status: 'CONFLICT_RECALCULATE_REQUIRED', writes: 0 });
  assert.equal(oneDriftDocs[daPath].fieldMasks.PEOPLE_CADASTRAL_READ.length, 20);
  assert.equal(oneDriftDocs[rhPath].fieldMasks.PEOPLE_CADASTRAL_READ.length, 20);

  // 4. Partial mid-transaction failure on 2nd write -> 0 committed writes, neither doc modified
  const partialDocs = { [daPath]: daDoc, [rhPath]: rhDoc };
  const partialMeta = { [daPath]: { updateTime: Timestamp.fromMillis(expectedMeta[daPath].millis) }, [rhPath]: { updateTime: Timestamp.fromMillis(expectedMeta[rhPath].millis) } };
  const partialDb = makeDb(partialDocs, partialMeta, { failOnWriteNumber: 2 });
  await assert.rejects(() => applyAtomic(partialDb, expectedMeta), /SIMULATED_PARTIAL_TX_FAILURE/);
  assert.equal(partialDocs[daPath].revision, 1);
  assert.equal(partialDocs[rhPath].revision, 1);
  assert.equal(partialDocs[daPath].fieldMasks.PEOPLE_CADASTRAL_READ.length, 20);
  assert.equal(partialDocs[rhPath].fieldMasks.PEOPLE_CADASTRAL_READ.length, 20);

  // 5. Conditioned rollback (rev 2 -> 3) & conflict abort after drift
  const appliedMeta = { [daPath]: { millis: meta[daPath].updateTime.toMillis() }, [rhPath]: { millis: meta[rhPath].updateTime.toMillis() } };
  assert.deepEqual(await rollbackAtomic(db, appliedMeta), { status: 'ROLLED_BACK', writes: 2 });
  assert.equal(docs[daPath].revision, 3);
  assert.equal(docs[daPath].fieldMasks.PEOPLE_CADASTRAL_READ.length, 20);
  assert.deepEqual(await rollbackAtomic(db, appliedMeta), { status: 'ROLLBACK_CONFLICT_RECALCULATE', writes: 0 });
});
