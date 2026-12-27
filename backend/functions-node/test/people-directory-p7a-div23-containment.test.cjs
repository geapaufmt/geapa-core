'use strict';

// P7-A (DIV-23) containment test suite: proves static allowedPersons/allowedResources
// lists (alone or combined) NEVER expand academicSummary or /admin/pessoas/rga to
// EGRESSO, DESLIGADO, suspended, inactive, or waiting targets.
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
const { createDomain } = require('../src/domain.cjs');
const E = require('../src/environment.cjs');

const FULL_DIR_MASK = ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history', 'academicSummary', 'rga'];

function makeDb(docs) {
  const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
  const deepEq = (x, y) => JSON.stringify(x) === JSON.stringify(y);
  const reads = [];
  let seq = 0;
  let failSetMatch = null;
  const makeQuery = (col, wheres = [], limitVal = 500) => ({
    where(f, op, v) { return makeQuery(col, [...wheres, { field: f, op, value: v }], limitVal); },
    orderBy() { return makeQuery(col, wheres, limitVal); },
    startAfter() { return makeQuery(col, wheres, limitVal); },
    limit(n) { return makeQuery(col, wheres, n); },
    async get() {
      const pfx = col + '/';
      const rows = Object.entries(docs)
        .filter(([k, v]) => k.startsWith(pfx) && !k.slice(pfx.length).includes('/') && v && wheres.every(w => (w.op !== '==' && w.op !== 'EQUAL') || v[w.field] === w.value || deepEq(v[w.field], w.value)))
        .sort(([a], [b]) => a.localeCompare(b))
        .slice(0, limitVal)
        .map(([p, data]) => ({ id: p.slice(pfx.length), exists: true, ref: { path: p }, updateTime: Timestamp.fromMillis(1700000000000 + seq), data: () => cloneDoc(data) }));
      return { docs: rows, empty: rows.length === 0, size: rows.length };
    }
  });
  return {
    projectId: E.fence().projectId,
    reads,
    setFailSetMatch(re) { failSetMatch = re; },
    bumpSeq() { seq++; },
    collection: col => makeQuery(col),
    doc: p => ({
      path: p,
      async get() {
        reads.push(p);
        const v = docs[p];
        return { id: p.split('/').pop(), exists: v !== undefined, ref: { path: p }, updateTime: Timestamp.fromMillis(1700000000000 + seq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
      }
    }),
    async getAll(...refs) {
      for (const r of refs) reads.push(r.path);
      return refs.map(r => {
        const v = docs[r.path];
        return { id: r.path.split('/').pop(), exists: v !== undefined, ref: r, updateTime: Timestamp.fromMillis(1700000000000 + seq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
      });
    },
    async runTransaction(fn) {
      const writes = [];
      const tx = {
        async get(t) {
          if (t && typeof t.get === 'function' && !t.path) return t.get();
          const p = t.path;
          reads.push(p);
          const v = docs[p];
          return { id: p.split('/').pop(), exists: v !== undefined, ref: { path: p }, updateTime: Timestamp.fromMillis(1700000000000 + seq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
        },
        async getAll(...refs) {
          for (const r of refs) reads.push(r.path);
          return refs.map(r => {
            const v = docs[r.path];
            return { id: r.path.split('/').pop(), exists: v !== undefined, ref: r, updateTime: Timestamp.fromMillis(1700000000000 + seq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
          });
        },
        set(r, d) {
          if (failSetMatch && failSetMatch.test(r.path)) throw Object.assign(new Error('SIMULATED_AUDIT_WRITE_FAILURE'), { code: 'AUDIT_WRITE_FAILED' });
          writes.push({ op: 'set', path: r.path, data: cloneDoc(d) });
        },
        delete(r) { writes.push({ op: 'delete', path: r.path }); }
      };
      const out = await fn(tx);
      seq++;
      for (const w of writes) { if (w.op === 'delete') delete docs[w.path]; else docs[w.path] = w.data; }
      return out;
    }
  };
}

function setupP7a({
  actorRole = 'DIRETOR_ADMINISTRATIVO',
  actorGroup = 'DIRETORIA',
  actorScope = 'ADMINISTRACAO',
  actorState = 'MEMBRO_EFETIVO',
  expiredDirector = false,
  dualPolicy = false,
  staticOnlyPolicy = false
} = {}) {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];
  const now = Date.now();
  const pastIso = new Date(now - 86400000 * 30).toISOString();
  const futureIso = new Date(now + 86400000 * 30).toISOString();
  const today = new Date(now - 4 * 3600000).toISOString().slice(0, 10);
  const year = Number(today.slice(0, 4));
  const half = Number(today.slice(5, 7)) <= 6 ? 1 : 2;
  const entrySem = (year - 1) + '/' + half;

  docs['memberRoleCatalog/CARGO-001'].roleKey = actorRole;
  docs['memberRoleCatalog/CARGO-001'].group = actorGroup;
  docs['memberFunctions/VIG-001'].scopeKey = actorScope;

  if (actorState === 'EGRESSO') {
    docs['memberLinks/VINC-001'] = { ...docs['memberLinks/VINC-001'], type: 'EGRESSO', startDate: '2026-06-01', endDate: null, exitDate: '2026-05-31' };
    docs['memberEvents/EVT_ACT_EG'] = { schemaVersion: 'm1-memberEvents-v1', id: 'EVT_ACT_EG', revision: 1, origin: 'SYNTHETIC_M1', idPessoa: 'PES-000001', idVinculo: 'VINC-001', type: 'EGRESSO', effect: 'EGRESSO', effectiveDate: '2026-06-01', endDate: null, supersedes: null, correctionPath: null, prior: null };
    docs['memberAggregateHeads/PES-000001'].paths.push('memberEvents/EVT_ACT_EG');
    delete docs['memberFunctions/VIG-001'];
    docs['memberAggregateHeads/PES-000001'].paths = docs['memberAggregateHeads/PES-000001'].paths.filter(p => p !== 'memberFunctions/VIG-001');
  } else if (actorState === 'DESLIGADO') {
    docs['memberEvents/EVT_ACT_DE'] = { schemaVersion: 'm1-memberEvents-v1', id: 'EVT_ACT_DE', revision: 1, origin: 'SYNTHETIC_M1', idPessoa: 'PES-000001', idVinculo: 'VINC-001', type: 'DESLIGAMENTO', effect: 'DESLIGAMENTO', effectiveDate: '2026-05-15', endDate: null, supersedes: null, correctionPath: null, prior: null };
    docs['memberAggregateHeads/PES-000001'].paths.push('memberEvents/EVT_ACT_DE');
  }
  if (expiredDirector) {
    docs['memberLinks/VINC-001'].startDate = '2020-01-01';
    docs['memberGovernanceTerms/TERM-001'].startDate = '2020-01-01';
    docs['memberGovernanceTerms/TERM-001'].endDate = '2020-12-31';
    docs['memberFunctions/VIG-001'].startDate = '2020-01-01';
    docs['memberFunctions/VIG-001'].endDatePlanned = '2020-01-31';
    docs['memberFunctions/VIG-001'].endDateReal = '2020-01-31';
  }

  docs['memberCourseCatalog/CRS_AGRO'] = { schemaVersion: 'member-course-v1', id: 'CRS_AGRO', revision: 1, active: true, name: 'Agronomia', shortName: 'Agro', institution: 'UFMT', campus: 'Sinop', academicUnit: 'ICAA' };
  docs['academicSemesters/SEM_CUR'] = { schemaVersion: 'academic-semester-v1', id: 'SEM_CUR', revision: 1, label: year + '/' + half, civilStart: year + (half === 1 ? '-01-01' : '-07-01'), civilEnd: year + (half === 1 ? '-06-30' : '-12-31') };
  docs['memberOperationalConfig/registration'] = { schemaVersion: 'member-registration-policy-v1', revision: 1, enabled: true, courseIds: ['CRS_AGRO'], semesterIds: ['SEM_CUR'] };

  const addPerson = (id, kind, code, rgaVal, { purged = false, blockedOverride = false, activeIdentity = true } = {}) => {
    docs['memberIdentities/' + id] = { ...docs['memberIdentities/PES-000001'], id, idPessoa: id, displayName: 'Pessoa ' + id, institutionalCode: code, active: activeIdentity, technicalAccount: false };
    const paths = ['memberIdentities/' + id];
    if (kind === 'EFETIVO' || kind === 'INGRESSANTE') {
      const t = kind === 'EFETIVO' ? 'MEMBRO_EFETIVO' : 'MEMBRO_INGRESSANTE';
      docs['memberLinks/L_' + id] = { ...docs['memberLinks/VINC-001'], id: 'L_' + id, revision: 1, idPessoa: id, type: t, startDate: '2025-03-01', endDate: null, exitDate: null };
      paths.push('memberLinks/L_' + id);
      docs['memberCurrentStates/' + id] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: id, state: t, blocked: blockedOverride };
    } else if (kind === 'EGRESSO') {
      docs['memberLinks/L_' + id] = { ...docs['memberLinks/VINC-001'], id: 'L_' + id, revision: 1, idPessoa: id, type: 'EGRESSO', startDate: '2026-06-01', endDate: null, exitDate: '2026-05-31' };
      docs['memberEvents/E_' + id] = { schemaVersion: 'm1-memberEvents-v1', id: 'E_' + id, revision: 1, origin: 'SYNTHETIC_M1', idPessoa: id, idVinculo: 'L_' + id, type: 'EGRESSO', effect: 'EGRESSO', effectiveDate: '2026-06-01', endDate: null, supersedes: null, correctionPath: null, prior: null };
      paths.push('memberLinks/L_' + id, 'memberEvents/E_' + id);
      docs['memberCurrentStates/' + id] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: id, state: 'EGRESSO', blocked: false };
    } else if (kind === 'DESLIGADO') {
      docs['memberLinks/L_' + id] = { ...docs['memberLinks/VINC-001'], id: 'L_' + id, revision: 1, idPessoa: id, type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null, exitDate: null };
      docs['memberEvents/E_' + id] = { schemaVersion: 'm1-memberEvents-v1', id: 'E_' + id, revision: 1, origin: 'SYNTHETIC_M1', idPessoa: id, idVinculo: 'L_' + id, type: 'DESLIGAMENTO', effect: 'DESLIGAMENTO', effectiveDate: '2026-05-15', endDate: null, supersedes: null, correctionPath: null, prior: null };
      paths.push('memberLinks/L_' + id, 'memberEvents/E_' + id);
      docs['memberCurrentStates/' + id] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: id, state: 'DESLIGADO', blocked: true };
    }
    if (!purged) {
      docs['memberIdentifiers/R_' + id] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'R_' + id, revision: 1, origin: 'SYNTHETIC_M1', idPessoa: id, kind: 'RGA', value: rgaVal, active: true };
      paths.push('memberIdentifiers/R_' + id);
    } else {
      docs['memberPrivacyPurgeTombstones/' + id + '_RGA'] = { schemaVersion: 'member-privacy-purge-tombstone-v1', personId: id, identifierKind: 'RGA', suppressReimport: true };
    }
    docs['memberPrivateProfiles/' + id] = { schemaVersion: 'm1-memberPrivateProfiles-v2', id, idPessoa: id, revision: 1, origin: 'M13_COMMAND', contactEmail: id.toLowerCase() + '@example.invalid', courseId: 'CRS_AGRO', entrySemester: entrySem, entrySemesterSource: 'DECLARED', academicReference: '' };
    paths.push('memberPrivateProfiles/' + id);
    docs['memberAggregateHeads/' + id] = { schemaVersion: 'm11-head-v1', id, kind: 'PERSON', revision: 1, paths };
  };

  addPerson('SYN_EF_IN', 'EFETIVO', 'GEAPA-990201', '2025110201');
  addPerson('SYN_EF_OUT', 'EFETIVO', 'GEAPA-990202', '2025110202');
  addPerson('SYN_IN_IN', 'INGRESSANTE', 'GEAPA-990203', '2025110203');
  addPerson('SYN_IN_OUT', 'INGRESSANTE', 'GEAPA-990204', '2025110204');
  addPerson('SYN_EG_IN', 'EGRESSO', 'GEAPA-990205', '2025110205');
  addPerson('SYN_EG_OUT', 'EGRESSO', 'GEAPA-990206', '2025110206');
  addPerson('SYN_DE_IN', 'DESLIGADO', 'GEAPA-990207', '2025110207');
  addPerson('SYN_DE_OUT', 'DESLIGADO', 'GEAPA-990208', '2025110208');
  addPerson('SYN_EF_PURGED', 'EFETIVO', 'GEAPA-990209', '2025110209', { purged: true });
  addPerson('SYN_EG_PURGED', 'EGRESSO', 'GEAPA-990210', '2025110210', { purged: true });
  addPerson('SYN_INACTIVE_IN', 'EFETIVO', 'GEAPA-990211', '2025110211', { activeIdentity: false });

  const staticIds = ['SYN_EF_IN', 'SYN_IN_IN', 'SYN_EG_IN', 'SYN_DE_IN', 'SYN_EG_PURGED', 'SYN_INACTIVE_IN'];
  const policyIds = [];
  if (staticOnlyPolicy) {
    docs['memberAuthzPolicies/POL_STATIC_ONLY'] = {
      schemaVersion: 'member-authz-policy-v13', id: 'POL_STATIC_ONLY', revision: 1, active: true,
      origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN',
      issuedAt: Timestamp.fromMillis(Date.parse(pastIso)), expiresAt: Timestamp.fromMillis(Date.parse(futureIso)),
      proofKind: 'ROLE', capabilities: ['PEOPLE_DIRECTORY_READ'],
      actorSelector: { kind: 'ROLE', roleKey: actorRole, group: actorGroup, actorScope },
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: staticIds, allowedResources: staticIds.map(i => 'memberIdentities/' + i) },
      fieldMasks: { PEOPLE_DIRECTORY_READ: FULL_DIR_MASK }
    };
    policyIds.push('POL_STATIC_ONLY');
  } else {
    docs['memberAuthzPolicies/POL_HYBRID'] = {
      schemaVersion: 'member-authz-policy-v13', id: 'POL_HYBRID', revision: 3, active: true,
      origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN',
      issuedAt: Timestamp.fromMillis(Date.parse(pastIso)), expiresAt: Timestamp.fromMillis(Date.parse(futureIso)),
      proofKind: 'ROLE', capabilities: ['PEOPLE_DIRECTORY_READ'],
      actorSelector: { kind: 'ROLE', roleKey: actorRole, group: actorGroup, actorScope },
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: staticIds, allowedResources: staticIds.map(i => 'memberIdentities/' + i), commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
      fieldMasks: { PEOPLE_DIRECTORY_READ: FULL_DIR_MASK }
    };
    policyIds.push('POL_HYBRID');
    if (dualPolicy) {
      docs['memberAuthzPolicies/POL_STATIC_COMBINE'] = {
        schemaVersion: 'member-authz-policy-v13', id: 'POL_STATIC_COMBINE', revision: 5, active: true,
        origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN',
        issuedAt: Timestamp.fromMillis(Date.parse(pastIso)), expiresAt: Timestamp.fromMillis(Date.parse(futureIso)),
        proofKind: 'ROLE', capabilities: ['PEOPLE_DIRECTORY_READ'],
        actorSelector: { kind: 'ROLE', roleKey: actorRole, group: actorGroup, actorScope },
        targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: staticIds, allowedResources: staticIds.map(i => 'memberIdentities/' + i) },
        fieldMasks: { PEOPLE_DIRECTORY_READ: FULL_DIR_MASK }
      };
      policyIds.unshift('POL_STATIC_COMBINE');
    }
  }

  docs['memberOperationalConfig/portal'] = { schemaVersion: 'member-operational-portal-v1', revision: 8, enabled: true, approvalRef: 'SYN', commands: ['members.self.update'], policyIds };
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1', projectId: E.PROJECT, namespace: '', mode: 'DEV_READERS_OPERATIONAL',
    revision: 28, enabled: true, operationalWrites: false, browserEnabled: true, startsAt: now - 86400000, expiresAt: now + 86400000,
    actorUids: ['CF_ADMIN'], readModelCommands: [], policyIds, appCheck: { mode: 'REQUIRED', appIds: ['test-app'] },
    specializedReaders: { enabled: true, actorUids: ['CF_ADMIN'], routes: ['/admin/pessoas', '/admin/pessoas/detalhe', '/admin/pessoas/rga', '/members/own'] }
  };
  const db = makeDb(docs);
  const auth = { async verifyIdToken() { const sec = Math.floor(now / 1000); const proj = E.fence().projectId; return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: proj, iss: 'https://securetoken.google.com/' + proj, iat: sec - 10, auth_time: sec - 10, exp: sec + 3600, email_verified: true }; } };
  const appCheck = { async verifyToken() { return { appId: 'test-app' }; } };
  return { docs, db, auth, appCheck, now };
}

test('P7-A fix (DIV-23): EGRESSO (M1_EXIT_BOUNDARY válido) e DESLIGADO na lista estática NÃO recebem academicSummary nem /admin/pessoas/rga', async () => {
  const ctx = setupP7a({ dualPolicy: true });
  const listRes = await readAct({
    db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
    body: { action: 'actRead', request: { route: '/admin/pessoas', params: { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 50 } } }
  });
  const byId = new Map(listRes.result.data.items.map(i => [i.idPessoa, i]));

  // Active members (both in static and out of static) get academicSummary, NO inline rga
  for (const id of ['SYN_EF_IN', 'SYN_EF_OUT', 'SYN_IN_IN', 'SYN_IN_OUT']) {
    assert.ok(byId.get(id)?.academicSummary, id + ' should have academicSummary');
    assert.equal(Object.hasOwn(byId.get(id), 'rga'), false);
    const det = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: id } } } });
    assert.ok(det.result.data.academicSummary);
    assert.equal(det.result.data.rgaConsultationAvailable, true);
    assert.equal(Object.hasOwn(det.result.data, 'rga'), false);
    const rga = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: id, purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Verificacao academica de membro ativo.' } } } });
    assert.equal(rga.result.ok, true);
    assert.match(rga.result.data.rga, /^202511020/);
  }
  // Audit must attribute POL_HYBRID (dynamic scope), NEVER POL_STATIC_COMBINE
  const rgaAudits = Object.values(ctx.docs).filter(v => v?.schemaVersion === 'member-rga-read-v1');
  assert.equal(rgaAudits.length, 4);
  assert.ok(rgaAudits.every(a => a.authorizationSource === 'POL_HYBRID'));

  // Historical static-listed EGRESSO, DESLIGADO, and inactive identity get basic directory row ONLY, zero P7-A
  for (const id of ['SYN_EG_IN', 'SYN_DE_IN', 'SYN_INACTIVE_IN']) {
    assert.ok(byId.has(id), id + ' basic historical row documented separately');
    assert.equal(byId.get(id).academicSummary, undefined);
    assert.equal(Object.hasOwn(byId.get(id), 'rga'), false);
    const det = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: id } } } });
    assert.equal(det.result.data.academicSummary, undefined);
    assert.equal(det.result.data.rgaConsultationAvailable, false);
    assert.equal(Object.hasOwn(det.result.data, 'rga'), false);
    await assert.rejects(
      () => readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: id, purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Tentativa sobre ex-integrante na lista estatica.' } } } }),
      e => e.code === 'ACCESS_REVOKED'
    );
  }
  // Out-of-list EGRESSO & DESLIGADO are fully blocked
  for (const id of ['SYN_EG_OUT', 'SYN_DE_OUT']) {
    assert.equal(byId.has(id), false);
    await assert.rejects(
      () => readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: id } } } }),
      e => e.code === 'ACCESS_REVOKED'
    );
    await assert.rejects(
      () => readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: id, purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Tentativa sobre ex-integrante fora da lista.' } } } }),
      e => e.code === 'ACCESS_REVOKED'
    );
  }
  // Ensure list read NEVER prefetched memberPrivateProfiles of static-only EGRESSO/DESLIGADO
  assert.equal(ctx.db.reads.includes('memberPrivateProfiles/SYN_EG_IN'), false);
  assert.equal(ctx.db.reads.includes('memberPrivateProfiles/SYN_DE_IN'), false);
});

test('P7-A fix: política exclusivamente estática NÃO concede academicSummary nem /admin/pessoas/rga nem para membro ativo', async () => {
  const ctx = setupP7a({ staticOnlyPolicy: true });
  const det = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'SYN_EF_IN' } } } });
  assert.equal(det.result.data.academicSummary, undefined);
  assert.equal(det.result.data.rgaConsultationAvailable, false);
  await assert.rejects(
    () => readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Tentativa com politica estatica apenas.' } } } }),
    e => e.code === 'ACCESS_REVOKED'
  );
});

test('P7-A fix: mudança de vínculo com sessão aberta (EFETIVO->EGRESSO/DESLIGADO) e TOCTOU revogam imediatamente', async () => {
  const ctx = setupP7a();
  const ok1 = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_IN', purpose: 'ADMINISTRATIVE_OR_HR_DUTY', justification: 'Antes da mudanca de vinculo.' } } } });
  assert.equal(ok1.result.ok, true);

  // Transition SYN_EF_IN -> EGRESSO (valid M1_EXIT_BOUNDARY)
  ctx.docs['memberLinks/L_SYN_EF_IN'] = { ...ctx.docs['memberLinks/L_SYN_EF_IN'], type: 'EGRESSO', startDate: '2026-06-01', endDate: null, exitDate: '2026-05-31' };
  ctx.docs['memberEvents/E_SYN_EF_IN_EG'] = { schemaVersion: 'm1-memberEvents-v1', id: 'E_SYN_EF_IN_EG', revision: 1, origin: 'SYNTHETIC_M1', idPessoa: 'SYN_EF_IN', idVinculo: 'L_SYN_EF_IN', type: 'EGRESSO', effect: 'EGRESSO', effectiveDate: '2026-06-01', endDate: null, supersedes: null, correctionPath: null, prior: null };
  ctx.docs['memberAggregateHeads/SYN_EF_IN'].paths.push('memberEvents/E_SYN_EF_IN_EG');
  ctx.docs['memberAggregateHeads/SYN_EF_IN'].revision++;
  ctx.db.bumpSeq();

  const detAfter = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'SYN_EF_IN' } } } });
  assert.equal(detAfter.result.data.academicSummary, undefined);
  assert.equal(detAfter.result.data.rgaConsultationAvailable, false);
  await assert.rejects(
    () => readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_IN', purpose: 'ADMINISTRATIVE_OR_HR_DUTY', justification: 'Apos transicao para egresso.' } } } }),
    e => e.code === 'ACCESS_REVOKED'
  );

  // TOCTOU: mid-read mutation revokes before returning response
  await assert.rejects(
    () => readAct({
      db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
      body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_OUT', purpose: 'ADMINISTRATIVE_OR_HR_DUTY', justification: 'Teste TOCTOU de mutacao simultanea.' } } },
      hooks: {
        beforeReturn: async () => {
          ctx.docs['memberEvents/E_TOCTOU'] = { schemaVersion: 'm1-memberEvents-v1', id: 'E_TOCTOU', revision: 1, origin: 'SYNTHETIC_M1', idPessoa: 'SYN_EF_OUT', idVinculo: 'L_SYN_EF_OUT', type: 'DESLIGAMENTO', effect: 'DESLIGAMENTO', effectiveDate: '2026-05-15', endDate: null, supersedes: null, correctionPath: null, prior: null };
          ctx.docs['memberAggregateHeads/SYN_EF_OUT'].paths.push('memberEvents/E_TOCTOU');
          ctx.db.bumpSeq();
        }
      }
    }),
    e => e.code === 'ACCESS_REVOKED'
  );
});

test('P7-A fix: perda do cargo retira acesso diretivo sem encerrar vínculo SELF; perfis não autorizados negados', async () => {
  const expired = setupP7a({ expiredDirector: true });
  await assert.rejects(
    () => readAct({ db: expired.db, auth: expired.auth, appCheck: expired.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_IN', purpose: 'ADMINISTRATIVE_OR_HR_DUTY', justification: 'Ex-diretor tentando consultar RGA.' } } } }),
    e => e.code === 'ACCESS_REVOKED'
  );
  // Ex-director's own membership remains MEMBRO_EFETIVO and SELF read succeeds
  const sp = expired.docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  sp.policyId = 'POL_SELF_EX_DIR';
  sp.policyRevision = 1;
  sp.eligibleStates = ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'];
  expired.docs['memberAuthzPolicies/POL_SELF_EX_DIR'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_SELF_EX_DIR',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_SELF',
    issuedAt: sp.issuedAt,
    expiresAt: sp.expiresAt,
    proofKind: 'SELF',
    capabilities: ['MEMBERS_SELF_READ'],
    actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: { MEMBERS_SELF_READ: [...sp.fieldMasks.MEMBERS_SELF_READ] }
  };
  const selfRes = await readAct({ db: expired.db, auth: expired.auth, appCheck: expired.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/members/own', params: { view: 'profile' } } } });
  const selfData = selfRes.result?.data || selfRes.result;
  assert.equal(selfData.idPessoa || selfData.profile?.idPessoa, 'PES-000001');

  for (const cfg of [
    { actorRole: 'ASSESSOR_ADMINISTRATIVO_1', actorGroup: 'ASSESSORIA', actorScope: 'ADMINISTRACAO' },
    { actorState: 'EGRESSO' },
    { actorState: 'DESLIGADO' }
  ]) {
    const unauth = setupP7a(cfg);
    await assert.rejects(
      () => readAct({ db: unauth.db, auth: unauth.auth, appCheck: unauth.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_IN', purpose: 'ADMINISTRATIVE_OR_HR_DUTY', justification: 'Perfil nao autorizado tentando RGA.' } } } }),
      e => ['ACCESS_REVOKED', 'M13_AUTHZ_DENIED'].includes(e.code)
    );
  }
});

test('P7-A fix: falha de auditoria falha fechado e RGA descartado (RET-03) trata ativo vs egresso corretamente', async () => {
  const ctx = setupP7a();
  ctx.db.setFailSetMatch(/^memberAudit\//);
  await assert.rejects(
    () => readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_IN', purpose: 'ADMINISTRATIVE_OR_HR_DUTY', justification: 'Simulacao de falha na gravacao de auditoria.' } } } }),
    e => e.code === 'AUDIT_WRITE_FAILED'
  );
  ctx.db.setFailSetMatch(null);

  // Active member with RET-03 purged RGA returns rga: null, rgaPurged: true cleanly
  const purgedActive = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_PURGED', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Verificacao de RGA ja descartado (RET-03).' } } } });
  assert.equal(purgedActive.result.ok, true);
  assert.equal(purgedActive.result.data.rga, null);
  assert.equal(purgedActive.result.data.rgaPurged, true);

  // Static-listed EGRESSO with purged RGA is denied with ACCESS_REVOKED before lookup
  await assert.rejects(
    () => readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EG_PURGED', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Egresso com RGA descartado na lista estatica.' } } } }),
    e => e.code === 'ACCESS_REVOKED'
  );
});

test('P7-A Config 1 (equivalente PROD instalado sem P7-A) e histórico básico sem dados privados', async () => {
  const ctx = setupP7a();
  // Match PROD installed state without P7-A: 7-field mask and /admin/pessoas/rga absent
  ctx.docs['memberAuthzPolicies/POL_HYBRID'].fieldMasks.PEOPLE_DIRECTORY_READ = ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'];
  ctx.docs['projectionRecoveryControl/current'].specializedReaders.routes = ['/admin/pessoas', '/admin/pessoas/detalhe'];

  const det = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'SYN_EG_IN' } } } });
  assert.equal(det.result.data.academicSummary, undefined);
  assert.equal(det.result.data.rgaConsultationAvailable, false);
  assert.equal(det.result.data.rgaConsultationStatus, 'UNAVAILABLE');
  const activeDisabled = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'SYN_EF_IN' } } } });
  assert.equal(activeDisabled.result.data.rgaConsultationAvailable, false);
  assert.equal(activeDisabled.result.data.rgaConsultationStatus, 'DISABLED');
  const raw = JSON.stringify(det.result.data);
  for (const forbidden of ['2025110205', 'contactEmail', 'phone', 'cpf', 'birthDate', 'academicReference']) {
    assert.equal(raw.includes(forbidden), false, 'Basic historical detail leaked ' + forbidden);
  }
  await assert.rejects(
    () => readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Config 1 sem rota /admin/pessoas/rga.' } } } }),
    e => e.code === 'PILOT_DISABLED'
  );
});

test('P7-A fix: matriz completa das 7 políticas PROD_PEOPLE_DIRECTORY_* (com e sem lista estática, zero vazamento em history/contestation)', async () => {
  const sevenPolicies = [
    ['PRESIDENTE', 'PRESIDENCIA'],
    ['VICE_PRESIDENTE', 'PRESIDENCIA'],
    ['DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO'],
    ['DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS'],
    ['DIRETOR_FINANCEIRO', 'FINANCAS'],
    ['TESOUREIRO', 'FINANCAS'],
    ['DIRETOR_COMUNICACAO', 'COMUNICACAO'],
    ['DIRETOR_EXTENSAO', 'EXTENSAO']
  ];
  for (const [role, scope] of sevenPolicies) {
    // 1. With static allowedPersons containing BOTH active and egress/dismissed
    const withStatic = setupP7a({ actorRole: role, actorScope: scope, actorGroup: 'DIRETORIA', staticOnlyPolicy: false });
    for (const activeId of ['SYN_EF_IN', 'SYN_IN_IN', 'SYN_EF_OUT', 'SYN_IN_OUT']) {
      const det = await readAct({ db: withStatic.db, auth: withStatic.auth, appCheck: withStatic.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: activeId } } } });
      assert.equal(det.result.ok, true, role + ' active ' + activeId);
      assert.ok(det.result.data.academicSummary, role + ' should see academicSummary for active ' + activeId);
      assert.equal(det.result.data.rgaConsultationAvailable, true, role + ' should have RGA route for active ' + activeId);
      assert.equal(det.result.data.rgaConsultationStatus, 'AVAILABLE', role + ' should report AVAILABLE for active ' + activeId);
      assert.equal(det.result.data.academicSummary.academicPeriodEvaluation, undefined, role + ' must NOT receive full evaluation');
      const cp = det.result.data.academicSummary.currentAcademicPeriod;
      if (cp) {
        assert.equal(Object.hasOwn(cp, 'hasPendingContestation'), false, role + ' must NOT receive contestation flag');
        assert.equal(Object.hasOwn(cp, 'reviewStatus'), false, role + ' must NOT receive reviewStatus');
        assert.equal(Object.hasOwn(cp, 'decisionReference'), false, role + ' must NOT receive decisionReference');
      }
      const histRaw = JSON.stringify(det.result.data.history || {});
      for (const forbidden of ['2025110205', 'contactEmail', 'phone', 'cpf', 'birthDate', 'academicReference']) {
        assert.equal(histRaw.includes(forbidden), false, role + ' history leaked ' + forbidden);
      }
    }
    for (const inactiveId of ['SYN_EG_IN', 'SYN_DE_IN']) {
      const det = await readAct({ db: withStatic.db, auth: withStatic.auth, appCheck: withStatic.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: inactiveId } } } });
      assert.equal(det.result.data.academicSummary, undefined, role + ' must NOT leak academicSummary for ' + inactiveId);
      assert.equal(det.result.data.rgaConsultationAvailable, false, role + ' must NOT offer RGA for ' + inactiveId);
      assert.equal(det.result.data.rgaConsultationStatus, 'UNAVAILABLE', role + ' must report UNAVAILABLE for ' + inactiveId);
      await assert.rejects(
        () => readAct({ db: withStatic.db, auth: withStatic.auth, appCheck: withStatic.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: inactiveId, purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Teste negativo 7 politicas para inativo.' } } } }),
        e => e.code === 'ACCESS_REVOKED'
      );
    }

    // 2. Dynamic-only (without static allowedPersons)
    const noStatic = setupP7a({ actorRole: role, actorScope: scope, actorGroup: 'DIRETORIA', staticOnlyPolicy: false });
    noStatic.docs['memberAuthzPolicies/POL_HYBRID'].targets.allowedPersons = [];
    noStatic.docs['memberAuthzPolicies/POL_HYBRID'].targets.allowedResources = [];
    const activeDyn = await readAct({ db: noStatic.db, auth: noStatic.auth, appCheck: noStatic.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'SYN_EF_IN' } } } });
    assert.ok(activeDyn.result.data.academicSummary, role + ' dynamic-only active should see academicSummary');
    await assert.rejects(
      () => readAct({ db: noStatic.db, auth: noStatic.auth, appCheck: noStatic.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'SYN_EG_IN' } } } }),
      e => e.code === 'ACCESS_REVOKED'
    );
  }
});

test('Lote 2 privacidade: resumo do Diretório omite origin/originLabel/contestação nos 4 cenários de semestre (incluindo deferido com progressão posterior)', async () => {
  const ctx = setupP7a();
  const basePriv = ctx.docs['memberPrivateProfiles/SYN_EF_IN'];
  const today = new Date(Date.now() - 4 * 3600000).toISOString().slice(0, 10);
  const year = Number(today.slice(0, 4));
  const half = Number(today.slice(5, 7)) <= 6 ? 1 : 2;
  const curLabel = year + '/' + half;
  const prevLabel = half === 1 ? (year - 1) + '/2' : year + '/1';
  const scenarios = [
    { name: 'regular', priv: { ...basePriv, academicSemesterOverride: null }, ix: null, corr: null },
    {
      name: 'pendente',
      priv: { ...basePriv, academicSemesterOverride: null },
      ix: { schemaVersion: 'member-profile-corrections-index-v1', id: 'SYN_EF_IN', revision: 1, requestIds: ['11111111111111111111111111111111'], activeByField: { academicSemester: '11111111111111111111111111111111' } },
      corr: { schemaVersion: 'member-profile-correction-v1', id: '11111111111111111111111111111111', personId: 'SYN_EF_IN', field: 'academicSemester', status: 'PENDENTE', justificativa: 'Motivo confidencial pendente', newValue: JSON.stringify({ correctedSemester: 4, referencePeriod: curLabel, evidenceType: 'ACADEMIC_DECLARATION', evidenceReference: 'SIGA-PEND-001' }) }
    },
    {
      name: 'indeferido',
      priv: { ...basePriv, academicSemesterOverride: null },
      ix: { schemaVersion: 'member-profile-corrections-index-v1', id: 'SYN_EF_IN', revision: 2, requestIds: ['22222222222222222222222222222222'], activeByField: {} },
      corr: { schemaVersion: 'member-profile-correction-v1', id: '22222222222222222222222222222222', personId: 'SYN_EF_IN', field: 'academicSemester', status: 'INDEFERIDA', justificativa: 'Motivo confidencial indeferido', decisionReason: 'Indeferido por falta de prova', newValue: JSON.stringify({ correctedSemester: 4, referencePeriod: curLabel, evidenceType: 'ACADEMIC_DECLARATION', evidenceReference: 'SIGA-REJ-002' }) }
    },
    {
      name: 'deferido_com_progressao_posterior',
      priv: { ...basePriv, academicSemesterOverride: { schemaVersion: 'academic-semester-override-v1', baseSemester: 6, referencePeriod: prevLabel, decisionRef: 'DEC_SYN_OV_003', approvedAt: Date.now() - 86400000 } },
      ix: { schemaVersion: 'member-profile-corrections-index-v1', id: 'SYN_EF_IN', revision: 3, requestIds: ['33333333333333333333333333333333'], activeByField: {} },
      corr: { schemaVersion: 'member-profile-correction-v1', id: '33333333333333333333333333333333', personId: 'SYN_EF_IN', field: 'academicSemester', status: 'DEFERIDA', justificativa: 'Motivo confidencial deferido', newValue: JSON.stringify({ correctedSemester: 6, referencePeriod: prevLabel, evidenceType: 'ACADEMIC_DECLARATION', evidenceReference: 'SIGA-APR-003' }) }
    }
  ];
  const forbiddenTokens = [
    'VERIFIED_CONTESTATION_PROGRESSION', 'MASK_DERIVED_ENTRY_ESTIMATE', 'DECLARED_ENTRY_ESTIMATE',
    'originLabel', 'contestação', 'contestacao', 'deferida', 'indeferida',
    'hasPendingContestation', 'reviewStatus', 'decisionReference', 'DEC_SYN_OV_003',
    'SIGA-PEND-001', 'SIGA-REJ-002', 'SIGA-APR-003', 'Motivo confidencial', '2025110205'
  ];
  for (const s of scenarios) {
    ctx.docs['memberPrivateProfiles/SYN_EF_IN'] = s.priv;
    for (const k of Object.keys(ctx.docs)) {
      if (k.startsWith('memberProfileCorrectionIndexes/SYN_EF_IN') || k.startsWith('memberProfileCorrections/')) delete ctx.docs[k];
    }
    if (s.ix) ctx.docs['memberProfileCorrectionIndexes/SYN_EF_IN'] = s.ix;
    if (s.corr) ctx.docs['memberProfileCorrections/' + s.corr.id] = s.corr;

    const list = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas', params: { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 25 } } } });
    const item = list.result.data.items.find(i => i.idPessoa === 'SYN_EF_IN');
    assert.ok(item && item.academicSummary?.currentAcademicPeriod, s.name + ' list item');
    assert.equal(Object.hasOwn(item.academicSummary.currentAcademicPeriod, 'origin'), false, s.name + ' list must omit origin');
    assert.equal(Object.hasOwn(item.academicSummary.currentAcademicPeriod, 'originLabel'), false, s.name + ' list must omit originLabel');
    const det = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'SYN_EF_IN' } } } });
    const cp = det.result.data.academicSummary?.currentAcademicPeriod;
    assert.ok(cp && cp.referenceSemester === curLabel, s.name + ' detail period');
    assert.equal(Object.hasOwn(cp, 'origin'), false, s.name + ' detail must omit origin');
    assert.equal(Object.hasOwn(cp, 'originLabel'), false, s.name + ' detail must omit originLabel');
    if (s.name === 'deferido_com_progressao_posterior') {
      assert.equal(cp.periodNumber, 7, 'progressed override 6 (prev) -> 7 (cur)');
      assert.equal(cp.label, '7º semestre');
    }
    const rawBoth = JSON.stringify({ item, det: det.result.data });
    for (const tok of forbiddenTokens) {
      assert.equal(rawBoth.toLowerCase().includes(tok.toLowerCase()), false, `${s.name} leaked ${tok}`);
    }
  }
  // Audited RGA endpoint remains preserved
  const rga = await readAct({ db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Preservacao da consulta individual auditada.' } } } });
  assert.equal(rga.result.ok, true);
});

test('Lote 2 disponibilidade fail-closed: projectionRecoveryControl ausente, incompleto, desligado e ativo', async () => {
  const ctx = setupP7a();
  const baseControl = JSON.parse(JSON.stringify(ctx.docs['projectionRecoveryControl/current']));
  const withoutSr = { ...baseControl };
  delete withoutSr.specializedReaders;
  const cases = [
    { name: 'ausente', doc: null, expectAvail: false, expectStatus: 'DISABLED', expectRouteErr: true },
    { name: 'incompleto_sem_sr', doc: withoutSr, expectAvail: false, expectStatus: 'DISABLED', expectRouteErr: true },
    { name: 'incompleto_routes_invalido', doc: { ...baseControl, specializedReaders: { ...baseControl.specializedReaders, routes: null } }, expectAvail: false, expectStatus: 'DISABLED', expectRouteErr: true },
    { name: 'desligado_global', doc: { ...baseControl, enabled: false }, expectAvail: false, expectStatus: 'DISABLED', expectRouteErr: true },
    { name: 'desligado_sr', doc: { ...baseControl, specializedReaders: { ...baseControl.specializedReaders, enabled: false } }, expectAvail: false, expectStatus: 'DISABLED', expectRouteErr: true },
    { name: 'desligado_rota_omitida', doc: { ...baseControl, specializedReaders: { ...baseControl.specializedReaders, routes: ['/admin/pessoas', '/admin/pessoas/detalhe'] } }, expectAvail: false, expectStatus: 'DISABLED', expectRouteErr: true },
    { name: 'ativo', doc: baseControl, expectAvail: true, expectStatus: 'AVAILABLE', expectRouteErr: false }
  ];
  for (const c of cases) {
    // Domain-level direct probe matches fail-closed semantics for all 7 states
    const docs = { ...ctx.docs };
    if (c.doc === null) delete docs['projectionRecoveryControl/current'];
    else docs['projectionRecoveryControl/current'] = c.doc;
    const domain = createDomain(raw => {
      const x = JSON.parse(raw);
      if (x.kind === 'guard' || x.kind === 'inspect') return 'null';
      if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', executor: 'CANONICAL_READ_ONLY', settings: { enabled: true, commands: [], policyIds: ['POL_HYBRID'] } });
      if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
      if (x.kind === 'getAll') return JSON.stringify(x.paths.map(p => (docs[p] ? encode(docs[p]) : null)));
      return 'null';
    });
    const out = JSON.parse(domain.run('(x)=>{nodeIdentity({uid:"CF_ADMIN",expiresAt:x.exp});return f4PeopleDirectory_({config:{projectId:"geapa-convergencia-dev",environment:"DEV",database:"(default)",host:"firestore.googleapis.com",port:443},identity:{uid:"CF_ADMIN",expiresAt:x.exp},clock:()=>x.now}).read({route:"/admin/pessoas/detalhe",params:{personId:"SYN_EF_IN"}});}', { now: Date.now(), exp: Date.now() + 60000 }));
    assert.equal(out.data.rgaConsultationAvailable, c.expectAvail, c.name + ' available');
    assert.equal(out.data.rgaConsultationStatus, c.expectStatus, c.name + ' status');

    // Cross-check real act-readers.cjs behavior on /admin/pessoas/rga
    const db = makeDb(docs);
    if (c.expectRouteErr) {
      await assert.rejects(
        () => readAct({ db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Teste fail-closed disponibilidade rota.' } } } }),
        e => ['PILOT_DISABLED', 'ACCESS_REVOKED'].includes(e.code),
        c.name + ' route must fail closed'
      );
    } else {
      const ok = await readAct({ db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: 'SYN_EF_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Teste rota ativa disponibilidade.' } } } });
      assert.equal(ok.result.ok, true);
    }
  }
});
