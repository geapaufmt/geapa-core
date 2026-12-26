'use strict';

// P7-B (DIV-22) containment verification & atomic 2-policy transactional simulation.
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
const { readAct } = require('../src/act-readers.cjs');
const { CONTROL: PRC_CONTROL } = require('../src/projection-recovery.cjs');
const { PROJECT, fence } = require('../src/environment.cjs');

const SNAP_DIR = 'C:/GEAPA-NOVO/verificacoes-locais/prod-3d8-20261226';
const DA_SNAP = path.join(SNAP_DIR, 'snap-memberAuthzPolicies__PROD_PEOPLE_CADASTRAL_DIRETOR_ADMINISTRATIVO.after.json');
const RH_SNAP = path.join(SNAP_DIR, 'snap-memberAuthzPolicies__PROD_PEOPLE_CADASTRAL_DIRETOR_RECURSOS_HUMANOS.after.json');

const PROD_20_MASK = [
  'displayName', 'givenNames', 'familyNames', 'preferredName', 'nickname',
  'socialName', 'rga', 'contactEmail', 'phone', 'phoneConfirmationStatus',
  'course', 'academicReference', 'entrySemester', 'accountBindingStatus',
  'profileCompleteness', 'cpfMasked', 'birthDate', 'naturalness', 'sex',
  'individualAuthorizations'
];
const CONTAINMENT_19_MASK = PROD_20_MASK.filter(f => f !== 'rga');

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

function makeDb(docs, meta = {}) {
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
        set(ref, data) { writes.push({ op: 'set', path: ref.path, data: cloneDoc(data) }); },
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

function setupP7b({ role = 'DIRETOR_ADMINISTRATIVO', mask = PROD_20_MASK, academicRef = '2024119901', cumulativePortalPolicy = false } = {}) {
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
    value: '2024119901',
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
    // Inject a rogue cumulative policy into portal.policyIds carrying 'rga' to verify sectoral override blocks it.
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
      routes: ['/admin/membros', '/admin/pessoas', '/admin/pessoas/detalhe', '/admin/pessoas/dados-cadastrais']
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

test('P7-B (20 campos PROD): reproduz vazamento de fields.rga sob finalidade padrão para DA e RH (sem cpfReveal)', async () => {
  for (const role of ['DIRETOR_ADMINISTRATIVO', 'DIRETOR_RECURSOS_HUMANOS']) {
    const ctx = setupP7b({ role, mask: PROD_20_MASK, academicRef: '' });
    const res = await readAct({
      db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
      body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: ctx.targetId } } }
    });
    assert.equal(res.result.ok, true);
    const d = res.result.data;
    assert.equal(d.purpose, 'ADMINISTRATIVE_CADASTRAL_CONSULTATION');
    assert.equal(d.authorizedFields.length, 20);
    assert.equal(d.authorizedFields.includes('rga'), true);
    assert.equal(d.fields.rga, '2024119901');
    assert.equal(d.canRevealCpf, false);
    assert.equal(d.cpfRevealed, false);
    assert.equal(d.fields.cpf, undefined);
    assert.equal(d.fields.cpfMasked, '***.***.***-01');
    assert.equal(d.demographicsDisclosed, false);
  }
});

test('P7-B (19 campos contenção): remove exclusivamente rga para DA e RH preservando os 19 campos e profileCompleteness sem pedir nova coleta', async () => {
  for (const role of ['DIRETOR_ADMINISTRATIVO', 'DIRETOR_RECURSOS_HUMANOS']) {
    const ctx = setupP7b({ role, mask: CONTAINMENT_19_MASK, academicRef: '' });
    const res = await readAct({
      db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
      body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: ctx.targetId } } }
    });
    assert.equal(res.result.ok, true);
    const d = res.result.data;
    assert.equal(d.authorizedFields.length, 19);
    assert.equal(d.authorizedFields.includes('rga'), false);
    assert.equal(Object.hasOwn(d.fields, 'rga'), false);
    assert.equal(d.canRevealCpf, false);
    assert.equal(d.cpfRevealed, false);
    assert.equal(d.fields.cpfMasked, '***.***.***-01');
    assert.equal(d.fields.displayName, 'Marina Alves Sintética');
    assert.equal(d.fields.contactEmail, 'marina.syn@example.invalid');
    assert.equal(d.fields.course.name, 'Agronomia');
    assert.equal(d.fields.entrySemester, '2024/1');
    assert.equal(d.fields.profileCompleteness.essentialMissing.includes('rga'), false);
    assert.equal(ctx.docs['memberIdentifiers/RGA_P7B'].value, '2024119901');
    assert.equal(ctx.docs['memberIdentifiers/RGA_P7B'].active, true);
  }
});

test('P7-B contenção: política cumulativa em portal.policyIds NÃO reinjeta rga e /admin/membros entrega rga: null', async () => {
  const ctx = setupP7b({ role: 'DIRETOR_ADMINISTRATIVO', mask: CONTAINMENT_19_MASK, academicRef: '', cumulativePortalPolicy: true });
  const cad = await readAct({
    db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
    body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: ctx.targetId } } }
  });
  assert.equal(cad.result.data.authorizedFields.includes('rga'), false);
  assert.equal(Object.hasOwn(cad.result.data.fields, 'rga'), false);

  const leg = await readAct({
    db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
    body: {
      action: 'actRead',
      request: {
        route: '/admin/membros',
        params: { filtros: JSON.stringify({ pagina: 1, pageSize: 25 }) }
      }
    }
  });
  assert.equal(leg.result.ok, true);
  assert.equal(leg.result.data.itens.length, 1);
  assert.equal(leg.result.data.itens[0].rga, null);
});

test('P7-B achado residual documentado: academicReference espelhando RGA permanece exposto sob máscara de 19 campos (decisão adicional necessária)', async () => {
  const ctx = setupP7b({ role: 'DIRETOR_ADMINISTRATIVO', mask: CONTAINMENT_19_MASK, academicRef: '2024119901' });
  const res = await readAct({
    db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
    body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: ctx.targetId } } }
  });
  const d = res.result.data;
  assert.equal(Object.hasOwn(d.fields, 'rga'), false);
  assert.equal(d.authorizedFields.includes('academicReference'), true);
  // Explicitly documents residual RGA mirror exposure via academicReference in historical profiles (47/50).
  assert.equal(d.fields.academicReference, '2024119901');
});

test('P7-B simulação transacional sobre snapshots PROD exatos: CAS, idempotência, divergência e rollback condicionado', async () => {
  const daRest = JSON.parse(fs.readFileSync(DA_SNAP, 'utf8'));
  const rhRest = JSON.parse(fs.readFileSync(RH_SNAP, 'utf8'));
  const daPath = 'memberAuthzPolicies/PROD_PEOPLE_CADASTRAL_DIRETOR_ADMINISTRATIVO';
  const rhPath = 'memberAuthzPolicies/PROD_PEOPLE_CADASTRAL_DIRETOR_RECURSOS_HUMANOS';
  const daDoc = decodeRestDoc(daRest);
  const rhDoc = decodeRestDoc(rhRest);

  assert.deepEqual(daDoc.fieldMasks.PEOPLE_CADASTRAL_READ, PROD_20_MASK);
  assert.deepEqual(rhDoc.fieldMasks.PEOPLE_CADASTRAL_READ, PROD_20_MASK);
  assert.equal(daDoc.fieldMasks.PEOPLE_CADASTRAL_READ.includes('cpfReveal'), false);
  assert.equal(rhDoc.fieldMasks.PEOPLE_CADASTRAL_READ.includes('cpfReveal'), false);
  assert.equal(daDoc.revision, 1);
  assert.equal(rhDoc.revision, 1);

  const transformTo19 = doc => ({
    ...doc,
    revision: 2,
    fieldMasks: {
      ...doc.fieldMasks,
      PEOPLE_CADASTRAL_READ: doc.fieldMasks.PEOPLE_CADASTRAL_READ.filter(f => f !== 'rga')
    }
  });
  const daExpectedAfter = transformTo19(daDoc);
  const rhExpectedAfter = transformTo19(rhDoc);

  // Confirm ONLY revision and fieldMasks.PEOPLE_CADASTRAL_READ differ
  const stripChanged = d => { const c = { ...d }; delete c.revision; delete c.fieldMasks; return c; };
  assert.equal(sha256Canonical(stripChanged(daDoc)), sha256Canonical(stripChanged(daExpectedAfter)));
  assert.equal(sha256Canonical(stripChanged(rhDoc)), sha256Canonical(stripChanged(rhExpectedAfter)));

  const preDigests = { [daPath]: sha256Canonical(daDoc), [rhPath]: sha256Canonical(rhDoc) };
  const postDigests = { [daPath]: sha256Canonical(daExpectedAfter), [rhPath]: sha256Canonical(rhExpectedAfter) };

  const applyAtomic = async (db, expectedMeta) => db.runTransaction(async tx => {
    const entries = [[daPath, daDoc, daExpectedAfter], [rhPath, rhDoc, rhExpectedAfter]];
    const snaps = await Promise.all(entries.map(([p]) => tx.get(db.doc(p))));
    const allBefore = entries.every(([p], i) =>
      snaps[i].exists &&
      snaps[i].updateTime.toMillis() === expectedMeta[p].millis &&
      sha256Canonical(snaps[i].data()) === preDigests[p]
    );
    const allAfter = entries.every(([p], i) =>
      snaps[i].exists &&
      sha256Canonical(snaps[i].data()) === postDigests[p]
    );
    if (allAfter) return { status: 'ALREADY_APPLIED_NOOP', writes: 0 };
    if (!allBefore) return { status: 'CONFLICT_RECALCULATE_REQUIRED', writes: 0 };
    for (const [p, , next] of entries) tx.set(db.doc(p), next);
    return { status: 'APPLIED', writes: 2 };
  });

  const rollbackAtomic = async (db, appliedMeta) => db.runTransaction(async tx => {
    const entries = [[daPath, daDoc], [rhPath, rhDoc]];
    const snaps = await Promise.all(entries.map(([p]) => tx.get(db.doc(p))));
    const matchApplied = entries.every(([p], i) =>
      snaps[i].exists &&
      snaps[i].updateTime.toMillis() === appliedMeta[p].millis &&
      snaps[i].data().revision === 2 &&
      sha256Canonical(snaps[i].data()) === postDigests[p]
    );
    if (!matchApplied) return { status: 'ROLLBACK_CONFLICT_RECALCULATE', writes: 0 };
    for (const [p, before] of entries) tx.set(db.doc(p), { ...before, revision: 3 });
    return { status: 'ROLLED_BACK', writes: 2 };
  });

  // 1. Atomic apply
  const meta = {
    [daPath]: { updateTime: Timestamp.fromMillis(Date.parse(daRest.updateTime)) },
    [rhPath]: { updateTime: Timestamp.fromMillis(Date.parse(rhRest.updateTime)) }
  };
  const expectedMeta = {
    [daPath]: { millis: Date.parse(daRest.updateTime) },
    [rhPath]: { millis: Date.parse(rhRest.updateTime) }
  };
  const docs = { [daPath]: daDoc, [rhPath]: rhDoc };
  const db = makeDb(docs, meta);

  const r1 = await applyAtomic(db, expectedMeta);
  assert.deepEqual(r1, { status: 'APPLIED', writes: 2 });
  assert.equal(docs[daPath].revision, 2);
  assert.equal(docs[rhPath].revision, 2);
  assert.equal(docs[daPath].fieldMasks.PEOPLE_CADASTRAL_READ.length, 19);
  assert.equal(docs[rhPath].fieldMasks.PEOPLE_CADASTRAL_READ.length, 19);

  // 2. Idempotent re-run
  const r2 = await applyAtomic(db, expectedMeta);
  assert.deepEqual(r2, { status: 'ALREADY_APPLIED_NOOP', writes: 0 });

  // 3. Version-conditioned rollback
  const appliedMeta = {
    [daPath]: { millis: meta[daPath].updateTime.toMillis() },
    [rhPath]: { millis: meta[rhPath].updateTime.toMillis() }
  };
  const rb1 = await rollbackAtomic(db, appliedMeta);
  assert.deepEqual(rb1, { status: 'ROLLED_BACK', writes: 2 });
  assert.equal(docs[daPath].revision, 3);
  assert.deepEqual(docs[daPath].fieldMasks.PEOPLE_CADASTRAL_READ, PROD_20_MASK);
  assert.deepEqual(docs[rhPath].fieldMasks.PEOPLE_CADASTRAL_READ, PROD_20_MASK);

  // 4. Rollback aborted if already drifted past rev 2
  const rb2 = await rollbackAtomic(db, appliedMeta);
  assert.deepEqual(rb2, { status: 'ROLLBACK_CONFLICT_RECALCULATE', writes: 0 });

  // 5. Apply aborted if live config diverged (e.g., extra field or different updateTime)
  const driftedDocs = { [daPath]: { ...daDoc, approvalRef: 'OTHER_REF' }, [rhPath]: rhDoc };
  const driftedDb = makeDb(driftedDocs, {
    [daPath]: { updateTime: Timestamp.fromMillis(Date.parse(daRest.updateTime)) },
    [rhPath]: { updateTime: Timestamp.fromMillis(Date.parse(rhRest.updateTime)) }
  });
  const rDrift = await applyAtomic(driftedDb, expectedMeta);
  assert.deepEqual(rDrift, { status: 'CONFLICT_RECALCULATE_REQUIRED', writes: 0 });
  assert.equal(driftedDocs[daPath].fieldMasks.PEOPLE_CADASTRAL_READ.length, 20);
  assert.equal(driftedDocs[rhPath].fieldMasks.PEOPLE_CADASTRAL_READ.length, 20);
});
