'use strict';

Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');
const assert = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');

const { setup } = require('./people-fixture.cjs');
const { seed } = require('./fixtures.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { memberQuery } = require('../src/member-query.cjs');
const { readAct } = require('../src/act-readers.cjs');
const E = require('../src/environment.cjs');

function setupDynamicDirectory({ role = 'DIRETOR_RECURSOS_HUMANOS', count = 6, staticAllowedPersons = [], fieldMasks = null } = {}) {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const scope = ({
    DIRETOR_RECURSOS_HUMANOS: 'RECURSOS_HUMANOS',
    DIRETOR_ADMINISTRATIVO: 'ADMINISTRACAO',
    DIRETOR_EXTENSAO: 'EXTENSAO',
    DIRETOR_COMUNICACAO: 'COMUNICACAO',
    DIRETOR_EVENTOS: 'EVENTOS',
    TESOUREIRO: 'FINANCAS'
  })[role] || 'PRESIDENCIA';
  docs['memberRoleCatalog/CARGO-001'].roleKey = role;
  docs['memberFunctions/VIG-001'].scopeKey = scope;
  for (const k of Object.keys(docs)) {
    if (k.startsWith('coreDevAdmins/')) delete docs[k];
  }

  // Default seed people remain available, plus controlled synthetic people for dynamic directory tests.
  const ids = [];
  for (let i = 0; i < count; i++) {
    const id = 'SYN_PER_' + String(i).padStart(3, '0');
    const link = 'SYN_LINK_' + i;
    ids.push(id);
    docs['memberIdentities/' + id] = {
      ...docs['memberIdentities/PES-000001'],
      id,
      idPessoa: id,
      displayName: `Integrante ${String(i).padStart(3, '0')}`,
      active: i !== 4, // 004 inactive identity even if projection claims active
      technicalAccount: i === 5 // 005 technical account
    };
    docs['memberAggregateHeads/' + id] = {
      schemaVersion: 'm11-head-v1',
      id,
      kind: 'PERSON',
      revision: 1,
      paths: ['memberIdentities/' + id]
    };

    if (i === 0) {
      // Active MEMBRO_EFETIVO
      docs['memberLinks/' + link] = { ...docs['memberLinks/VINC-001'], id: link, idPessoa: id, type: 'MEMBRO_EFETIVO', startDate: '2026-01-10', endDate: null };
      docs['memberAggregateHeads/' + id].paths.push('memberLinks/' + link);
      docs['memberCurrentStates/' + id] = { schemaVersion: 'member-state-v1', idPessoa: id, state: 'MEMBRO_EFETIVO', blocked: false };
    } else if (i === 1) {
      // Newly enrolled MEMBRO_INGRESSANTE (e.g., P_2518c368...)
      docs['memberLinks/' + link] = { ...docs['memberLinks/VINC-001'], id: link, idPessoa: id, type: 'MEMBRO_INGRESSANTE', startDate: '2026-12-10', endDate: null };
      docs['memberAggregateHeads/' + id].paths.push('memberLinks/' + link);
      docs['memberCurrentStates/' + id] = { schemaVersion: 'member-state-v1', idPessoa: id, state: 'MEMBRO_INGRESSANTE', blocked: false };
    } else if (i === 2) {
      // Spoofed memberCurrentStates claiming MEMBRO_EFETIVO while canonical graph has SEM_VINCULO
      docs['memberCurrentStates/' + id] = { schemaVersion: 'member-state-v1', idPessoa: id, state: 'MEMBRO_EFETIVO', blocked: false };
    } else if (i === 3) {
      // Canonical DESLIGADO (past closed link) with stale memberCurrentStates claiming MEMBRO_EFETIVO
      docs['memberLinks/' + link] = { ...docs['memberLinks/VINC-001'], id: link, idPessoa: id, type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: '2026-06-01' };
      docs['memberAggregateHeads/' + id].paths.push('memberLinks/' + link);
      docs['memberCurrentStates/' + id] = { schemaVersion: 'member-state-v1', idPessoa: id, state: 'MEMBRO_EFETIVO', blocked: false };
    } else if (i === 4) {
      // Inactive identity with MEMBRO_EFETIVO link and stale projection
      docs['memberLinks/' + link] = { ...docs['memberLinks/VINC-001'], id: link, idPessoa: id, type: 'MEMBRO_EFETIVO', startDate: '2026-01-10', endDate: null };
      docs['memberAggregateHeads/' + id].paths.push('memberLinks/' + link);
      docs['memberCurrentStates/' + id] = { schemaVersion: 'member-state-v1', idPessoa: id, state: 'MEMBRO_EFETIVO', blocked: false };
    } else if (i === 5) {
      // technicalAccount: true with MEMBRO_EFETIVO state projection
      docs['memberLinks/' + link] = { ...docs['memberLinks/VINC-001'], id: link, idPessoa: id, type: 'MEMBRO_EFETIVO', startDate: '2026-01-10', endDate: null };
      docs['memberAggregateHeads/' + id].paths.push('memberLinks/' + link);
      docs['memberCurrentStates/' + id] = { schemaVersion: 'member-state-v1', idPessoa: id, state: 'MEMBRO_EFETIVO', blocked: false };
    }

    docs['memberPrivateProfiles/' + id] = {
      ...docs['memberPrivateProfiles/PES-000001'],
      id,
      idPessoa: id,
      contactEmail: 'PRIVATE_SENTINEL@example.invalid'
    };
    docs['memberAggregateHeads/' + id].paths.push('memberPrivateProfiles/' + id);
  }

  const old = docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'];
  docs['memberAuthzPolicies/PEOPLE_POLICY'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'PEOPLE_POLICY',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_APPROVED',
    issuedAt: old.issuedAt,
    expiresAt: old.expiresAt,
    proofKind: 'ROLE',
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    actorSelector: { kind: 'ROLE', roleKey: role, group: 'DIRETORIA', actorScope: scope },
    targets: {
      ownPerson: false,
      allowedTargetScopes: [],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: staticAllowedPersons,
      allowedResources: staticAllowedPersons.map(id => 'memberIdentities/' + id),
      commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS']
    },
    fieldMasks: {
      PEOPLE_DIRECTORY_READ: fieldMasks || ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history']
    }
  };
  docs['memberOperationalConfig/portal'].policyIds = ['PEOPLE_POLICY'];

  const reads = [];
  const queries = [];
  const prefix = `projects/${E.PROJECT}/databases/(default)/documents/`;

  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') {
      reads.push(x.path);
      return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    }
    if (x.kind === 'getAll') {
      for (const p of x.paths) reads.push(p);
      return 'null';
    }
    if (x.kind === 'inspect' || x.kind === 'guard') return 'null';
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({ root: '', executor: 'CANONICAL_READ_ONLY', settings: { commands: [], policyIds: ['PEOPLE_POLICY'] } });
    }
    if (x.kind === 'query') {
      queries.push(x.plan);
      assert.equal(x.plan.collection, 'memberCurrentStates');
      const stateFilter = decode(x.plan.filters[0].value);
      let matched = Object.entries(docs)
        .filter(([p, v]) => p.startsWith('memberCurrentStates/') && v.state === stateFilter)
        .map(([p, v]) => ({ path: p, id: p.slice('memberCurrentStates/'.length), data: v }))
        .sort((a, b) => a.id.localeCompare(b.id));
      if (x.plan.cursor) {
        const ref = x.plan.cursor[0].referenceValue;
        assert(ref.startsWith(prefix + 'memberCurrentStates/'));
        const afterId = ref.slice((prefix + 'memberCurrentStates/').length);
        matched = matched.filter(r => r.id > afterId);
      }
      matched = matched.slice(0, x.plan.limit);
      return JSON.stringify(matched.map(r => ({ path: r.path, data: encode(r.data), updateTime: '2026-12-10T12:00:00Z' })));
    }
    throw Error('UNEXPECTED_IO_' + x.kind);
  });

  for (const file of ['members/66_member_contracts.gs', 'members/100_people_directory.gs']) {
    vm.runInContext(fs.readFileSync(path.resolve(__dirname, '../../..', file), 'utf8'), domain.context);
  }

  const read = (params = {}, detail = false) => JSON.parse(domain.run(
    '(input)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:input.now+60000},clock:()=>input.now}).read(input.request)',
    {
      now: f.now,
      request: {
        route: detail ? '/admin/pessoas/detalhe' : '/admin/pessoas',
        params: detail ? params : { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 10, ...params }
      }
    }
  ));

  return { docs, ids, read, reads, queries, policy: docs['memberAuthzPolicies/PEOPLE_POLICY'], domain, now: f.now };
}

test('PEOPLE_DIRECTORY_CURRENT_MEMBERS policy contract validates closed DIRETORIA + PEOPLE_DIRECTORY_READ and forbids grants/SELF', () => {
  const h = setup('DIRETOR_RECURSOS_HUMANOS', 2);
  h.policy.targets.commandScopes = ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'];
  assert.equal(JSON.parse(h.domain.run('(id)=>{f4MemberAuthzContracts_().policy(f4Firestore_().connect(nodeConfig).get(id));return true;}', 'memberAuthzPolicies/PEOPLE_POLICY')), true);

  // Must reject SELF proofKind
  const selfInvalid = {
    ...h.policy,
    proofKind: 'SELF',
    capabilities: ['MEMBERS_SELF_READ'],
    actorSelector: { kind: 'SELF' },
    targets: { ...h.policy.targets, ownPerson: true, commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
    fieldMasks: { MEMBERS_SELF_READ: ['idPessoa'] }
  };
  h.docs['memberAuthzPolicies/SELF_BAD'] = selfInvalid;
  assert.throws(() => h.domain.run('(id)=>f4MemberAuthzContracts_().policy(f4Firestore_().connect(nodeConfig).get(id))', 'memberAuthzPolicies/SELF_BAD'), /M13_AUTHZ_DENIED/);

  // Must reject explicit grant with PEOPLE_DIRECTORY_CURRENT_MEMBERS
  h.docs['memberExplicitGrants/BAD_GRANT'] = {
    schemaVersion: 'member-explicit-grant-v13',
    id: 'BAD_GRANT',
    revision: 1,
    active: true,
    origin: 'SYN_TEST',
    approvalRef: 'SYN_APPROVED',
    issuerRef: 'SYN_AUTH',
    uid: 'CF_ADMIN',
    idPessoa: 'PES-000001',
    bindingVersion: 1,
    subjectEpoch: 1,
    issuedAt: h.policy.issuedAt,
    expiresAt: h.policy.expiresAt,
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    actorScopes: ['ADMINISTRACAO'],
    targets: { ...h.policy.targets, ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel'] },
    environment: E.profile.environment,
    runId: null
  };
  assert.throws(() => h.domain.run('(id)=>f4MemberAuthzContracts_().grant(f4Firestore_().connect(nodeConfig).get(id))', 'memberExplicitGrants/BAD_GRANT'), /M13_AUTHZ_DENIED/);

  // Must reject non-DIRETORIA ROLE policy (e.g. ASSESSORIA)
  h.docs['memberAuthzPolicies/ASSESSORIA_BAD'] = {
    ...h.policy,
    actorSelector: { kind: 'ROLE', roleKey: 'ASSESSOR_ADMINISTRATIVO_1', group: 'ASSESSORIA', actorScope: 'ADMINISTRACAO' }
  };
  assert.throws(() => h.domain.run('(id)=>f4MemberAuthzContracts_().policy(f4Firestore_().connect(nodeConfig).get(id))', 'memberAuthzPolicies/ASSESSORIA_BAD'), /M13_AUTHZ_DENIED/);
});

test('dynamic PEOPLE_DIRECTORY_CURRENT_MEMBERS includes active EFETIVO/INGRESSANTE even with empty static allowedPersons and blocks spoofed/inactive targets', () => {
  const h = setupDynamicDirectory({ staticAllowedPersons: [] });
  const res = h.read();
  assert.equal(res.ok, true);
  assert.equal(res.data.scope, 'POLICY_PERSONS');
  assert.equal(res.data.privateFieldsIncluded, false);
  assert(!JSON.stringify(res).includes('PRIVATE_SENTINEL'));
  assert(!h.reads.some(p => p.startsWith('memberPrivateProfiles/SYN_PER_') || p.startsWith('memberIdentifiers/SYN_PER_')));

  const returnedIds = res.data.items.map(i => i.idPessoa).sort();
  assert.deepEqual(returnedIds, ['PES-000001', 'SYN_PER_000', 'SYN_PER_001']);
  assert.equal(res.data.items.find(i => i.idPessoa === 'SYN_PER_001').state, 'MEMBRO_INGRESSANTE');

  // Detail succeeds for dynamically included active ingressante and fails closed for spoofed/desligado/inactive/technical
  const detailOk = h.read({ personId: 'SYN_PER_001' }, true);
  assert.equal(detailOk.ok, true);
  assert.equal(detailOk.data.idPessoa, 'SYN_PER_001');
  assert.equal(detailOk.data.state, 'MEMBRO_INGRESSANTE');
  assert.equal(detailOk.data.privateFieldsAvailable, false);

  for (const deniedId of ['SYN_PER_002', 'SYN_PER_003', 'SYN_PER_004', 'SYN_PER_005', 'NON_EXISTENT']) {
    assert.throws(() => h.read({ personId: deniedId }, true), /ACCESS_REVOKED/);
  }
});

test('dynamic scope merges cleanly with existing static cohort without regressions or private reads', () => {
  // Static policy includes legacy SYN_PER_002 (SEM_VINCULO) while dynamic discovers PES-000001, SYN_PER_000 & SYN_PER_001
  const h = setupDynamicDirectory({ staticAllowedPersons: ['SYN_PER_002'] });
  const res = h.read();
  assert.deepEqual(res.data.items.map(i => i.idPessoa).sort(), ['PES-000001', 'SYN_PER_000', 'SYN_PER_001', 'SYN_PER_002']);

  // Snapshot stability and invalidation when a dynamically discovered member is mutated
  const page1 = h.read({ pageSize: 10 });
  assert.equal(h.read({ page: 1, pageSize: 10, snapshot: page1.data.snapshot }).data.total, 4);
  h.docs['memberIdentities/SYN_PER_001'].displayName = 'Nome Alterado';
  assert.throws(() => h.read({ page: 1, pageSize: 10, snapshot: page1.data.snapshot }), /DIRECTORY_CHANGED/);
});

test('dynamic discovery paginates across >20 memberCurrentStates and enforces 250-person cap and mask omission', () => {
  const h = setupDynamicDirectory({ staticAllowedPersons: [] });
  // Add 25 extra MEMBRO_INGRESSANTE records to force cursor pagination (> limit 20)
  for (let k = 0; k < 25; k++) {
    const id = 'BATCH_' + String(k).padStart(3, '0');
    const link = 'BLINK_' + k;
    h.docs['memberIdentities/' + id] = { ...h.docs['memberIdentities/PES-000001'], id, idPessoa: id, displayName: 'Batch ' + k, active: true, technicalAccount: false };
    h.docs['memberAggregateHeads/' + id] = { schemaVersion: 'm11-head-v1', id, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + id, 'memberLinks/' + link] };
    h.docs['memberLinks/' + link] = { ...h.docs['memberLinks/VINC-001'], id: link, idPessoa: id, type: 'MEMBRO_INGRESSANTE', startDate: '2026-12-10', endDate: null };
    h.docs['memberCurrentStates/' + id] = { schemaVersion: 'member-state-v1', idPessoa: id, state: 'MEMBRO_INGRESSANTE', blocked: false };
  }
  const paged = h.read({ pageSize: 50 });
  assert.equal(paged.data.total, 28); // PES-000001, SYN_PER_000, SYN_PER_001 + 25 batch
  assert(h.queries.some(q => Boolean(q.cursor)), 'Expected multi-page cursor query on memberCurrentStates');

  // Mask omission enforcement when only [idPessoa, displayLabel] are allowed (including when a stale projection yields 0 visible rows)
  const restricted = setupDynamicDirectory({ staticAllowedPersons: [], fieldMasks: ['idPessoa', 'displayLabel'] });
  for (const k of Object.keys(restricted.docs)) {
    if (k.startsWith('memberCurrentStates/SYN_PER_')) delete restricted.docs[k];
  }
  const restrictedRes = restricted.read();
  assert.equal(restrictedRes.data.total, 1);
  assert.deepEqual(Object.keys(restrictedRes.data.items[0]).sort(), ['displayLabel', 'idPessoa']);
  for (const deniedFilter of [{ state: 'MEMBRO_EFETIVO' }, { category: 'MEMBER' }, { role: 'PRESIDENTE' }]) {
    assert.throws(() => restricted.read(deniedFilter), /ACCESS_REVOKED/);
  }

  // Fallback check when resolved.length === 0 (stale projection points only to non-member technical account and mask omits state/category/role)
  const zeroResolved = setupDynamicDirectory({ staticAllowedPersons: [], fieldMasks: ['idPessoa', 'displayLabel'] });
  for (const k of Object.keys(zeroResolved.docs)) {
    if (k.startsWith('memberCurrentStates/')) delete zeroResolved.docs[k];
  }
  zeroResolved.docs['memberCurrentStates/ORPHAN_CAN'] = { schemaVersion: 'member-state-v1', idPessoa: 'ORPHAN_CAN', state: 'MEMBRO_INGRESSANTE', blocked: false };
  const zeroRes = zeroResolved.read();
  assert.equal(zeroRes.data.total, 0);
  for (const deniedFilter of [{ state: 'MEMBRO_INGRESSANTE' }, { category: 'MEMBER' }, { role: 'PRESIDENTE' }]) {
    assert.throws(() => zeroResolved.read(deniedFilter), /ACCESS_REVOKED/);
  }

  // >250 cap must fail closed
  const over = setupDynamicDirectory({ staticAllowedPersons: [] });
  for (let i = 0; i < 252; i++) {
    over.docs['memberCurrentStates/OVER_' + String(i).padStart(3, '0')] = { schemaVersion: 'member-state-v1', idPessoa: 'OVER_' + String(i).padStart(3, '0'), state: 'MEMBRO_EFETIVO', blocked: false };
  }
  assert.throws(() => over.read(), /SCOPE_TOO_LARGE/);
});

test('revocation (inactive policy, expired function, revoked binding) denies dynamic PEOPLE_DIRECTORY_READ immediately', () => {
  for (const [mutate, rx] of [
    [h => { h.policy.active = false; }, /ACCESS_REVOKED/],
    [h => { h.docs['memberFunctions/VIG-001'].endDateReal = '2026-02-01'; }, /ACCESS_REVOKED/],
    [h => { h.docs['memberAuthBindings/CF_ADMIN'].active = false; }, /M13_AUTHZ_DENIED|ACCESS_REVOKED/]
  ]) {
    const h = setupDynamicDirectory({ staticAllowedPersons: [] });
    mutate(h);
    assert.throws(() => h.read(), rx);
    assert.throws(() => h.read({ personId: 'SYN_PER_001' }, true), rx);
  }
});

test('operational-context reports canReadPeople: true with dynamic policy and empty allowedPersons without invoking query during access()', () => {
  const h = setupDynamicDirectory({ staticAllowedPersons: [] });
  const ctxOk = JSON.parse(h.domain.run(
    '(now)=>{const reader=f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:now+60000},clock:()=>now});const res=reader.access((p)=>f4Firestore_().connect(nodeConfig).get(p),now);return {canReadDynamic:res.canReadDynamic,ids:res.ids};}',
    h.now
  ));
  assert.equal(ctxOk.canReadDynamic, true);
  assert.deepEqual(ctxOk.ids, []);
  assert.equal(h.queries.length, 0);
});

test('memberQuery enforces strict bounded contract for memberCurrentStates discovery', () => {
  const calls = [];
  const docPrefix = `projects/${E.PROJECT}/databases/(default)/documents/${E.ROOT ? E.ROOT + '/' : ''}`;
  const fakeDb = {
    doc: p => ({ __docPath: p }),
    collection: name => {
      const state = { name, wheres: [], order: null, limit: null, startAfter: null };
      const chain = {
        where(f, op, v) { state.wheres.push([f, op, v]); return chain; },
        orderBy(f, d) { state.order = [f, d]; return chain; },
        limit(n) { state.limit = n; return chain; },
        startAfter(doc) { state.startAfter = doc; return chain; }
      };
      calls.push(state);
      return chain;
    }
  };

  memberQuery(fakeDb, {
    collection: 'memberCurrentStates',
    filters: [{ field: 'state', op: 'EQUAL', value: encode('MEMBRO_INGRESSANTE') }],
    order: [{ field: '__name__', direction: 'ASCENDING' }],
    limit: 20,
    cursor: [{ referenceValue: docPrefix + 'memberCurrentStates/PES-000100' }]
  }, decode);
  assert.equal(calls.length, 1);
  assert.deepEqual(calls[0].wheres, [['state', '==', 'MEMBRO_INGRESSANTE']]);
  assert.equal(calls[0].limit, 20);
  assert.deepEqual(calls[0].startAfter, { __docPath: (E.ROOT ? E.ROOT + '/' : '') + 'memberCurrentStates/PES-000100' });

  for (const bad of [
    { collection: 'memberCurrentStates', filters: [{ field: 'state', op: 'EQUAL', value: encode('EGRESSO') }], order: [{ field: '__name__', direction: 'ASCENDING' }], limit: 20 },
    { collection: 'memberCurrentStates', filters: [{ field: 'state', op: 'EQUAL', value: encode('SEM_VINCULO') }], order: [{ field: '__name__', direction: 'ASCENDING' }], limit: 20 },
    { collection: 'memberCurrentStates', filters: [{ field: 'state', op: 'EQUAL', value: encode('MEMBRO_EFETIVO') }], order: [{ field: '__name__', direction: 'ASCENDING' }], limit: 21 },
    { collection: 'memberCurrentStates', filters: [], order: [{ field: '__name__', direction: 'ASCENDING' }], limit: 20 },
    { collection: 'memberCurrentStates', filters: [{ field: 'state', op: 'EQUAL', value: encode('MEMBRO_EFETIVO') }], order: [{ field: 'state', direction: 'ASCENDING' }], limit: 20 },
    { collection: 'memberCurrentStates', filters: [{ field: 'state', op: 'EQUAL', value: encode('MEMBRO_EFETIVO') }], order: [{ field: '__name__', direction: 'ASCENDING' }], limit: 20, cursor: [{ referenceValue: docPrefix + 'memberPrivateProfiles/PES-000001' }] },
    { collection: 'memberCurrentStates', filters: [{ field: 'state', op: 'EQUAL' }], order: [{ field: '__name__', direction: 'ASCENDING' }], limit: 20 }
  ]) {
    assert.throws(() => memberQuery(fakeDb, bad, decode), /QUERY_NOT_IN_PILOT/);
  }
});

test('DEV_TECHNICAL grant keeps canReadDynamic: false even if institutional policy exists', () => {
  const h = setupDynamicDirectory({ staticAllowedPersons: [] });
  const now = h.now;
  h.docs['coreDevAdministrativeGrants/DEV_GRANT_TECH'] = {
    schemaVersion: 'core-dev-admin-grant-v1',
    id: 'DEV_GRANT_TECH',
    revision: 1,
    active: true,
    uid: 'CF_ADMIN',
    personId: 'PES-000001',
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    syntheticPersonIds: ['SYN_ONLY_ONE'],
    fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel'] },
    issuedAt: Timestamp.fromMillis(now - 60000),
    expiresAt: Timestamp.fromMillis(now + 600000)
  };
  h.docs['memberOperationalConfig/portal'].devAdministrativeGrantIds = ['DEV_GRANT_TECH'];
  const accessRes = JSON.parse(h.domain.run(
    '(now)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:now+60000},clock:()=>now}).access((p)=>f4Firestore_().connect(nodeConfig).get(p),now)',
    now
  ));
  assert.equal(accessRes.canReadDynamic, false);
  assert.deepEqual(accessRes.ids, ['SYN_ONLY_ONE']);
});

test('ReaderStore / readAct scales past 720-document Store budget up to 155 dynamic active members (250-person cap preserved)', async () => {
  const h = setupDynamicDirectory({ staticAllowedPersons: [] });
  const now = h.now;
  const docs = { ...h.docs };
  for (let i = 0; i < 153; i++) {
    const id = 'SCALE_' + String(i).padStart(3, '0');
    const link = 'SLINK_' + i;
    docs['memberIdentities/' + id] = { ...docs['memberIdentities/PES-000001'], id, idPessoa: id, displayName: `Membro Escala ${i}`, active: true, technicalAccount: false };
    docs['memberAggregateHeads/' + id] = { schemaVersion: 'm11-head-v1', id, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + id, 'memberLinks/' + link] };
    docs['memberLinks/' + link] = { ...docs['memberLinks/VINC-001'], id: link, idPessoa: id, type: i % 3 === 0 ? 'MEMBRO_INGRESSANTE' : 'MEMBRO_EFETIVO', startDate: '2026-12-01', endDate: null };
    docs['memberCurrentStates/' + id] = { schemaVersion: 'member-state-v1', idPessoa: id, state: i % 3 === 0 ? 'MEMBRO_INGRESSANTE' : 'MEMBRO_EFETIVO', blocked: false };
  }
  const control = {
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: E.PROJECT,
    namespace: E.ROOT,
    enabled: true,
    revision: 1,
    startsAt: now - 1000,
    expiresAt: now + 3600000,
    policyIds: ['PEOPLE_POLICY'],
    readModelCommands: [],
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    specializedReaders: { enabled: true, actorUids: ['CF_ADMIN'], routes: ['/admin/pessoas', '/admin/pessoas/detalhe'] }
  };
  docs['projectionRecoveryControl/current'] = control;
  docs['portalReaderResourceFences/members_operations'] = { revision: 7 };

  const prefix = E.ROOT ? E.ROOT + '/' : '';
  const stamp = Timestamp.fromMillis(1700000000000);
  const makeSnap = p => {
    const rel = p.startsWith(prefix) ? p.slice(prefix.length) : p;
    const data = docs[rel];
    return { ref: { path: p }, id: p.split('/').at(-1), exists: !!data, data: () => data, updateTime: stamp };
  };
  const makeQuery = (colPath, state = { wheres: [], order: null, lim: null, after: null }) => ({
    where(f, op, v) { return makeQuery(colPath, { ...state, wheres: [...state.wheres, [f, op, v]] }); },
    orderBy(f, d) { return makeQuery(colPath, { ...state, order: [f, d] }); },
    limit(n) { return makeQuery(colPath, { ...state, lim: n }); },
    startAfter(ref) { return makeQuery(colPath, { ...state, after: ref.path.split('/').at(-1) }); },
    async get() {
      const relCol = colPath.startsWith(prefix) ? colPath.slice(prefix.length) : colPath;
      let rows = Object.entries(docs)
        .filter(([k, v]) => k.startsWith(relCol + '/') && state.wheres.every(([f, op, val]) => op === '==' && v[f] === val))
        .map(([k, v]) => ({ ref: { path: prefix + k }, id: k.split('/').at(-1), data: () => v, updateTime: stamp }))
        .sort((a, b) => a.id.localeCompare(b.id));
      if (state.after) rows = rows.filter(r => r.id > state.after);
      if (state.lim) rows = rows.slice(0, state.lim);
      return { size: rows.length, empty: rows.length === 0, docs: rows };
    }
  });
  const fakeDb = {
    projectId: E.DEMO,
    doc: p => ({ path: p, id: p.split('/').at(-1) }),
    collection: colPath => makeQuery(colPath),
    getAll: async (...refs) => refs.map(r => makeSnap(r.path)),
    async runTransaction(fn) {
      const native = {
        getAll: async (...refs) => refs.map(r => makeSnap(r.path)),
        get: async q => (q.path ? makeSnap(q.path) : q.get())
      };
      return fn(native);
    }
  };
  const auth = {
    async verifyIdToken() {
      return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: E.DEMO, iss: 'https://securetoken.google.com/' + E.DEMO, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000), exp: Math.floor(now / 1000) + 3600 };
    }
  };
  const appCheck = { async verifyToken() { return { appId: 'SYN_APP' }; } };

  const res = await readAct({
    db: fakeDb,
    auth,
    appCheck,
    token: 'synthetic',
    appCheckToken: 'emulator',
    origin: 'https://geapa-convergencia-dev.web.app',
    body: {
      action: 'actRead',
      request: {
        route: '/admin/pessoas',
        params: { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 50 }
      }
    }
  });

  // 153 SCALE_* + PES-000001 + SYN_PER_000 + SYN_PER_001 = 156 active canonical members (>720 total cached docs)
  assert.equal(res.result.data.total, 156);
  assert.equal(res.result.data.items.length, 50);
  assert.equal(res.metrics.writes, 0);

  const detail = await readAct({
    db: fakeDb,
    auth,
    appCheck,
    token: 'synthetic',
    appCheckToken: 'emulator',
    origin: 'https://geapa-convergencia-dev.web.app',
    body: {
      action: 'actRead',
      request: { route: '/admin/pessoas/detalhe', params: { personId: 'SCALE_000' } }
    }
  });
  assert.equal(detail.result.data.idPessoa, 'SCALE_000');
  assert.equal(detail.result.data.state, 'MEMBRO_INGRESSANTE');
});
