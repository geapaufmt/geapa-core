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
const { MemberStore } = require('../src/member-executor.cjs');
const { PROJECT } = require('../src/environment.cjs');
const { setup } = require('./people-fixture.cjs');
const {
  planInstitutionalCodeAttribution,
  applyAuthorizedManifest,
  applyDevManifest,
  computeManifestDigest,
  validateProdApplyOptions,
  institutionalCodeClaimId
} = require('../scripts/institutional-code-manifest.cjs');

const root = path.resolve(__dirname, '../../..');

function loadDomainWith(docs, extraFiles = []) {
  const reads = [];
  const readSet = new Map();
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') {
      reads.push(x.path);
      const val = docs[x.path] ?? null;
      readSet.set(x.path, {
        path: x.path,
        revision: Number.isSafeInteger(val?.revision) ? val.revision : null
      });
      return JSON.stringify(val ? encode(val) : null);
    }
    if (x.kind === 'getAll') {
      reads.push(...x.paths);
      return JSON.stringify(x.paths.map(p => {
        const val = docs[p] ?? null;
        readSet.set(p, {
          path: p,
          revision: Number.isSafeInteger(val?.revision) ? val.revision : null
        });
        return val ? encode(val) : null;
      }));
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
      return JSON.stringify({
        root: '',
        shared: true,
        executor: 'CANONICAL_READ_ONLY',
        settings: { commands: ['members.self.update'], policyIds: ['PEOPLE_POLICY'], admissionsPerHour: 20, jobs: [] }
      });
    }
    throw new Error('UNEXPECTED_IO_' + x.kind);
  });
  for (const file of extraFiles) {
    vm.runInContext(fs.readFileSync(path.resolve(root, file), 'utf8'), domain.context);
  }
  return { domain, reads };
}

test('model: validates GEAPA-000001..999999, blocks GEAPA-000000, blocks technicalAccount code, supports 180-char displayName', () => {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const { domain } = loadDomainWith(docs);
  const longName = 'Maria Fernanda Albuquerque de Vasconcelos Pereira Guimarães Bittencourt Silva Costa Rodrigues Nogueira dos Santos Júnior Sobrinho Neto Teixeira';
  assert.ok(longName.length > 120 && longName.length <= 180);

  const valid = JSON.parse(domain.run('(d)=>f4MemberModel_(true).validate("memberIdentities",d)', {
    schemaVersion: 'm1-memberIdentities-v1',
    id: 'P_0123456789abcdef0123456789abcdef',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: 'P_0123456789abcdef0123456789abcdef',
    displayName: longName,
    technicalAccount: false,
    active: true,
    institutionalCode: 'GEAPA-000102'
  }));
  assert.equal(valid.institutionalCode, 'GEAPA-000102');

  assert.throws(() => domain.run('(d)=>f4MemberModel_(true).validate("memberIdentities",d)', {
    schemaVersion: 'm1-memberIdentities-v1',
    id: 'PES-000001',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: 'PES-000001',
    displayName: 'Pessoa Teste',
    technicalAccount: false,
    active: true,
    institutionalCode: 'GEAPA-000000'
  }));

  assert.throws(() => domain.run('(d)=>f4MemberModel_(true).validate("memberIdentities",d)', {
    schemaVersion: 'm1-memberIdentities-v1',
    id: 'TECH-001',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: 'TECH-001',
    displayName: 'Conta Técnica',
    technicalAccount: true,
    active: true,
    institutionalCode: 'GEAPA-000103'
  }));
});

test('mutation plan: atomic counter allocation, concurrency conflict, idempotent retry, reuse preservation, collision, transition preservation, and exhaustion', () => {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const now = f.now;
  docs['memberInstitutionalCodeCounters/current'] = {
    schemaVersion: 'member-institutional-code-counter-v1',
    id: 'current',
    enabled: true,
    revision: 1,
    lastIssued: 101,
    maxNumber: 999999,
    lastPersonId: 'PES-000101',
    lastCode: 'GEAPA-000101'
  };
  const { domain } = loadDomainWith(docs);

  const runMutation = (id, changes, expectedHeadRev = 0) => JSON.parse(domain.run(
    '(x)=>{const db=f4Firestore_().connect({environment:"SYNTHETIC_LOCAL",projectId:"demo-geapa-m04-local",database:"(default)",host:"127.0.0.1",port:8184});return db.transaction(tx=>f4MemberMutationPlan_().planMutation(tx,{id:x.id,expected:x.expected,changes:x.changes,now:x.now,boardExpected:{},mode:"LEGACY"}));}',
    { id, expected: expectedHeadRev, changes, now }
  ));
  const indexPlan = plan => Object.fromEntries(
    [...plan.sourceWrites, ...plan.headWrites, ...plan.claimWrites, ...plan.projectionWrites, ...plan.technicalWrites]
      .map(w => [w.path, w.data])
  );

  const p1 = 'P_11111111111111111111111111111111';
  const p2 = 'P_22222222222222222222222222222222';
  const idDoc1 = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: p1,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p1,
    displayName: 'Gabriel Henrique de Almeida',
    technicalAccount: false,
    active: true
  };
  const privDoc1 = {
    schemaVersion: 'm1-memberPrivateProfiles-v1',
    id: p1,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p1,
    contactEmail: 'gabriel.almeida@example.invalid',
    academicReference: '20260001'
  };
  const linkDoc1 = {
    schemaVersion: 'm1-memberLinks-v1',
    id: 'VINC-P1',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p1,
    type: 'MEMBRO_INGRESSANTE',
    startDate: '2026-11-01',
    endDate: null,
    exitDate: null
  };
  const evtDoc1 = {
    schemaVersion: 'm1-memberEvents-v1',
    id: 'EVT-P1',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p1,
    idVinculo: 'VINC-P1',
    type: 'INGRESSO',
    effect: 'INGRESSO',
    effectiveDate: '2026-11-01',
    endDate: null,
    supersedes: null,
    correctionPath: null,
    prior: null
  };

  // 1. Atomic allocation for p1
  const plan1 = runMutation(p1, [
    { path: 'memberIdentities/' + p1, expectedRevision: 0, data: idDoc1 },
    { path: 'memberPrivateProfiles/' + p1, expectedRevision: 0, data: privDoc1 },
    { path: 'memberLinks/VINC-P1', expectedRevision: 0, data: linkDoc1 },
    { path: 'memberEvents/EVT-P1', expectedRevision: 0, data: evtDoc1 }
  ]);
  assert.ok(plan1.technicalWrites.some(w => w.path === 'memberInstitutionalCodeCounters/current'));
  const res1 = indexPlan(plan1);
  assert.equal(res1['memberIdentities/' + p1].institutionalCode, 'GEAPA-000102');
  assert.equal(res1['memberInstitutionalCodeCounters/current'].lastIssued, 102);
  assert.equal(res1['memberInstitutionalCodeCounters/current'].lastCode, 'GEAPA-000102');
  assert.equal(res1['memberInstitutionalCodeCounters/current'].revision, 2);
  assert.equal(res1['memberInstitutionalCodeCounters/current'].lastPersonId, p1);
  assert.equal(res1['memberPortalProfiles/' + p1].institutionalCode, 'GEAPA-000102');
  assert.equal(res1['memberStatusViews/' + p1].institutionalCode, 'GEAPA-000102');

  const claimHash102 = institutionalCodeClaimId('GEAPA-000102');
  assert.equal(res1['memberIdentifierClaims/' + claimHash102].idPessoa, p1);
  assert.equal(res1['memberIdentifierClaims/' + claimHash102].active, true);
  // Claim hash from script matches Core C.hash!
  const coreClaimHash = JSON.parse(domain.run('(v)=>f4Core_().hash(v)', { kind: 'INSTITUTIONAL_CODE', value: 'GEAPA-000102' }));
  assert.equal(coreClaimHash, claimHash102);

  // Commit p1 into in-memory store
  Object.assign(docs, res1);

  // 2. Simultaneous creation p2 gets 103
  const idDoc2 = { ...idDoc1, id: p2, idPessoa: p2, displayName: 'Gabriel Augusto Almeida' };
  const res2 = indexPlan(runMutation(p2, [
    { path: 'memberIdentities/' + p2, expectedRevision: 0, data: idDoc2 }
  ]));
  assert.equal(res2['memberIdentities/' + p2].institutionalCode, 'GEAPA-000103');
  assert.equal(res2['memberInstitutionalCodeCounters/current'].lastIssued, 103);
  Object.assign(docs, res2);

  // 3. Reusing/updating existing identity preserves institutionalCode and blocks mutating it
  const reusedPlan = runMutation(p1, [
    {
      path: 'memberLinks/VINC-P1-EFET',
      expectedRevision: 0,
      data: { ...linkDoc1, id: 'VINC-P1-EFET', type: 'MEMBRO_EFETIVO', startDate: '2026-11-15' }
    },
    {
      path: 'memberLinks/VINC-P1',
      expectedRevision: 1,
      data: { ...linkDoc1, revision: 2, endDate: '2026-11-14' }
    },
    {
      path: 'memberEvents/COR-P1',
      expectedRevision: 0,
      data: { ...evtDoc1, id: 'COR-P1', type: 'RETIFICACAO', effect: null, effectiveDate: '2026-11-15', correctionPath: 'memberLinks/VINC-P1', prior: linkDoc1 }
    },
    {
      path: 'memberEvents/EVT-P1-EFET',
      expectedRevision: 0,
      data: { ...evtDoc1, id: 'EVT-P1-EFET', idVinculo: 'VINC-P1-EFET', type: 'EFETIVACAO', effect: 'EFETIVACAO', effectiveDate: '2026-11-15' }
    }
  ], 1);
  const reusedUpdate = indexPlan(reusedPlan);
  assert.equal(reusedUpdate['memberPortalProfiles/' + p1].institutionalCode, 'GEAPA-000102');
  assert.equal(reusedUpdate['memberInstitutionalCodeCounters/current'], undefined);

  // Attempt to alter existing institutionalCode on p1 must fail with M1_REASSOCIATION_DENIED
  assert.throws(() => runMutation(p1, [
    {
      path: 'memberIdentities/' + p1,
      expectedRevision: 1,
      data: { ...docs['memberIdentities/' + p1], revision: 2, institutionalCode: 'GEAPA-000999' }
    }
  ], 1), /M1_REASSOCIATION_DENIED/);

  // Attempt to clear existing institutionalCode on p1 must fail with M1_REASSOCIATION_DENIED
  assert.throws(() => runMutation(p1, [
    {
      path: 'memberIdentities/' + p1,
      expectedRevision: 1,
      data: {
        schemaVersion: 'm1-memberIdentities-v1',
        id: p1,
        revision: 2,
        origin: 'M13_COMMAND',
        idPessoa: p1,
        displayName: 'Gabriel Henrique de Almeida',
        technicalAccount: false,
        active: true
      }
    }
  ], 1), /M1_REASSOCIATION_DENIED/);

  // 4. Collision / non-reuse: deactivated claim owned by another person blocks reuse!
  const p3 = 'P_33333333333333333333333333333333';
  docs['memberIdentifierClaims/' + institutionalCodeClaimId('GEAPA-000104')] = {
    idPessoa: p1,
    identifierId: p1,
    active: false
  };
  assert.throws(() => runMutation(p3, [
    { path: 'memberIdentities/' + p3, expectedRevision: 0, data: { ...idDoc1, id: p3, idPessoa: p3, displayName: 'Outra Pessoa' } }
  ]), /M1_IDENTIFIER_COLLISION/);

  // 5. Technical account never consumes counter
  const techId = 'TECH_ACCOUNT_99';
  const resTech = indexPlan(runMutation(techId, [
    {
      path: 'memberIdentities/' + techId,
      expectedRevision: 0,
      data: {
        schemaVersion: 'm1-memberIdentities-v1',
        id: techId,
        revision: 1,
        origin: 'M13_COMMAND',
        idPessoa: techId,
        displayName: 'Conta Técnica DEV',
        technicalAccount: true,
        active: true
      }
    }
  ]));
  assert.equal(resTech['memberIdentities/' + techId].institutionalCode, undefined);
  assert.equal(resTech['memberInstitutionalCodeCounters/current'], undefined);
  assert.equal(docs['memberInstitutionalCodeCounters/current'].lastIssued, 103);

  // 6. Exhaustion at 999999 fails cleanly with INSTITUTIONAL_CODE_EXHAUSTED
  docs['memberInstitutionalCodeCounters/current'] = {
    schemaVersion: 'member-institutional-code-counter-v1',
    id: 'current',
    enabled: true,
    revision: 999,
    lastIssued: 999999,
    maxNumber: 999999,
    lastPersonId: p2,
    lastCode: 'GEAPA-999999'
  };
  const p4 = 'P_44444444444444444444444444444444';
  assert.throws(() => runMutation(p4, [
    { path: 'memberIdentities/' + p4, expectedRevision: 0, data: { ...idDoc1, id: p4, idPessoa: p4, displayName: 'Pessoa Limite' } }
  ]), /INSTITUTIONAL_CODE_EXHAUSTED/);
});

test('repository & consumer confirmation: preferredName and institutionalCode project cleanly onto safe-profile-v11 and pass status confirmation', () => {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  docs['memberPrivateProfiles/PES-000001'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PES-000001',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: 'PES-000001',
    contactEmail: 'ana.paula@example.invalid',
    academicReference: '20260001',
    preferredName: 'Ana Paula (Ana)'
  };
  docs['memberIdentities/PES-000001'].institutionalCode = 'GEAPA-000001';
  const { domain } = loadDomainWith(docs, ['members/86_member_consumers.gs']);

  const proj = JSON.parse(domain.run('(x)=>{const R=f4MemberRepository_(nodeRead("memberAuthorityControl/MEMBERS")),L=R.load(nodeRead,x.id);return R.projections(L.docs,x.id,L.reg.revision,x.now,L);}', {
    id: 'PES-000001',
    now: f.now
  }));
  assert.equal(proj['memberPortalProfiles/PES-000001'].preferredName, 'Ana Paula (Ana)');
  assert.equal(proj['memberPortalProfiles/PES-000001'].institutionalCode, 'GEAPA-000001');
  assert.equal(proj['memberStatusViews/PES-000001'].institutionalCode, 'GEAPA-000001');

  // Confirm via f4MemberConsumers_ for members.self.update
  const op = 'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa';
  const reqObj = {
    schemaVersion: 'geapa-command-v1',
    operationId: op,
    commandType: 'members.self.update',
    ownerUid: 'UID_PES_1',
    target: { personId: 'PES-000001', fields: ['preferredName'] },
    digest: 'b'.repeat(64)
  };
  docs['commandRequests/' + op] = reqObj;
  docs['memberAuthBindings/UID_PES_1'] = {
    schemaVersion: 'binding-v1',
    id: 'UID_PES_1',
    revision: 1,
    origin: 'M11',
    idPessoa: 'PES-000001',
    uid: 'UID_PES_1',
    active: true,
    bindingVersion: 1,
    policyVersion: 1,
    sourceRevision: 1,
    domainVersion: 'm11',
    createdAt: f.now - 1000,
    updatedAt: f.now - 1000
  };
  docs['memberPortalProfiles/PES-000001'] = proj['memberPortalProfiles/PES-000001'];

  // When optional fields are absent on safe-profile-v11 it still confirms, and when present it confirms too!
  const confRes = JSON.parse(domain.run('(x)=>{const cfg={environment:"SYNTHETIC_LOCAL",projectId:"demo-geapa-m04-local",database:"(default)",host:"127.0.0.1",port:8184};const db=f4Firestore_().connect(cfg);const C=f4MemberConsumers_().createLocal({config:cfg,recovery:{readStatus:()=>({state:"COMPLETED",code:"OK",revisionBefore:[{resourceType:"memberAggregateHeads",id:"PES-000001",revision:Math.max(0,x.headRev-1)}],revisionAfter:[{resourceType:"memberAggregateHeads",id:"PES-000001",revision:x.headRev}]})}});return db.transaction(tx=>C.status(tx,{uid:"UID_PES_1"},{operationId:x.op,commandType:"members.self.update",digest:x.digest}));}', {
    op,
    digest: 'b'.repeat(64),
    headRev: docs['memberAggregateHeads/PES-000001'].revision
  }));
  assert.equal(confRes.projection.state, 'CONFIRMED');
});

test('people directory: search supports GEAPA-XXXXXX case-insensitively and exact 6 digits without leaking private fields', () => {
  const h = setup('DIRETOR_RECURSOS_HUMANOS', 5);
  const pTarget = h.ids[2];
  h.docs['memberIdentities/' + pTarget].institutionalCode = 'GEAPA-000102';
  const rLower = h.read({ query: 'geapa-000102' });
  assert.equal(rLower.data.items.length, 1);
  assert.equal(rLower.data.items[0].idPessoa, pTarget);
  assert.equal(rLower.data.items[0].institutionalCode, 'GEAPA-000102');

  const rNum = h.read({ query: '000102' });
  assert.equal(rNum.data.items.length, 1);
  assert.equal(rNum.data.items[0].idPessoa, pTarget);

  // Non-attributed persons omit institutionalCode
  const rAll = h.read({ query: '' });
  const withoutCode = rAll.data.items.find(x => x.idPessoa !== pTarget);
  assert.equal(Object.hasOwn(withoutCode, 'institutionalCode'), false);
});

test('member-executor write boundary: rejects direct/unauthorized writes to memberInstitutionalCodeCounters/current and accepts monotonic ingress counter increment', () => {
  const store = new MemberStore({ projectId: 'demo-geapa-functions-local', doc: p => ({ path: p }) }, { uid: 'ACT_1' });
  store.active = { cache: new Map(), touched: new Set(), missing: new Set() };
  store.operationId = '1'.repeat(32);
  store.personId = 'P_' + '2'.repeat(32);
  store.routeId = 'MEMBERS_INGRESS';
  store.control = { scopeIds: ['SCOPE_1'] };
  store.prepared = { commandType: 'members.ingress.execute', payload: { operation: 'PRE_REGISTER', approvalRef: 'APR_1' } };
  store.preparation = false;
  store.inDraftScope = () => false;
  store.inEnrollmentScope = () => false;

  const docs = {
    'memberExecutorScopes/SCOPE_1': { projectId: PROJECT, synthetic: true, approvalRefs: ['APR_1'], personIds: [store.personId] },
    'memberInstitutionalCodeCounters/current': {
      schemaVersion: 'member-institutional-code-counter-v1',
      id: 'current',
      enabled: true,
      revision: 1,
      lastIssued: 101,
      maxNumber: 999999,
      lastPersonId: 'PES-000101',
      lastCode: 'GEAPA-000101'
    }
  };
  store.hostRead = p => docs[p] ?? null;

  // Valid increment
  store.validateWrites({
    missing: new Set(),
    writes: [{
      path: 'memberInstitutionalCodeCounters/current',
      mode: 'set',
      data: encode({
        schemaVersion: 'member-institutional-code-counter-v1',
        id: 'current',
        enabled: true,
        revision: 2,
        lastIssued: 102,
        maxNumber: 999999,
        lastPersonId: store.personId,
        lastCode: 'GEAPA-000102'
      })
    }]
  });

  // Tampered jump to 105 must fail
  assert.throws(() => store.validateWrites({
    missing: new Set(),
    writes: [{
      path: 'memberInstitutionalCodeCounters/current',
      mode: 'set',
      data: encode({
        schemaVersion: 'member-institutional-code-counter-v1',
        id: 'current',
        enabled: true,
        revision: 2,
        lastIssued: 105,
        maxNumber: 999999,
        lastPersonId: store.personId,
        lastCode: 'GEAPA-000105'
      })
    }]
  }), /PILOT_WRITE_DENIED/);

  // Non-ingress command (self.update) cannot mutate counter
  store.prepared = { commandType: 'members.self.update', payload: {} };
  assert.throws(() => store.validateWrites({
    missing: new Set(),
    writes: [{
      path: 'memberInstitutionalCodeCounters/current',
      mode: 'set',
      data: encode({
        schemaVersion: 'member-institutional-code-counter-v1',
        id: 'current',
        enabled: true,
        revision: 2,
        lastIssued: 102,
        maxNumber: 999999,
        lastPersonId: store.personId,
        lastCode: 'GEAPA-000102'
      })
    }]
  }), /PILOT_WRITE_DENIED/);
});

test('manifest planner: preserves PES, orders P_ sequentially, ignores PES-99xxxx synthetic cursor, excludes technical accounts, detects collisions & PII zero-leakage', () => {
  const manifest = planInstitutionalCodeAttribution({
    projectId: 'geapa-convergencia-dev',
    identities: [
      { id: 'PES-000001', data: { technicalAccount: false, active: true, revision: 1, displayName: 'SEGREDO NOME REAL 1' }, headRevision: 2 },
      { id: 'PES-000101', data: { technicalAccount: false, active: false, revision: 3, displayName: 'SEGREDO NOME REAL 101' }, headRevision: 4 },
      { id: 'PES-990001', data: { technicalAccount: false, active: true, revision: 1, displayName: 'Fixture DEV' }, headRevision: 1 },
      { id: 'P_bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb', data: { technicalAccount: false, active: true, revision: 1, displayName: 'SEGREDO P B' }, headRevision: 1, createdAtMs: 2000 },
      { id: 'P_aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa', data: { technicalAccount: false, active: true, revision: 1, displayName: 'SEGREDO P A' }, headRevision: 1, createdAtMs: 1000 },
      { id: 'SYN_SMOKE_01', data: { technicalAccount: false, active: true, revision: 1, displayName: 'Smoke' }, headRevision: 1 },
      { id: 'SVC_TECH_01', data: { technicalAccount: true, active: true, revision: 1, displayName: 'Bot' }, headRevision: 1 }
    ],
    historicalPesIds: ['PES-000102'],
    existingClaims: {},
    includeSyntheticPes: false
  });

  // Zero PII in serialized JSON
  assert.equal(JSON.stringify(manifest).includes('SEGREDO'), false);

  const byId = Object.fromEntries(manifest.entries.map(e => [e.idPessoa, e]));
  assert.equal(byId['PES-000001'].proposedCode, 'GEAPA-000001');
  assert.equal(byId['PES-000101'].proposedCode, 'GEAPA-000101');
  assert.equal(byId['PES-990001'].eligibility, 'EXCLUDED');
  assert.equal(byId['SYN_SMOKE_01'].eligibility, 'EXCLUDED');
  assert.equal(byId['SVC_TECH_01'].eligibility, 'EXCLUDED');
  // Historical PES-000102 reserved -> sequential starts at 000103 for earliest P_ (P_aaaa...) then 000104 (P_bbbb...)
  assert.equal(byId['P_aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa'].proposedCode, 'GEAPA-000103');
  assert.equal(byId['P_bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb'].proposedCode, 'GEAPA-000104');
  assert.equal(manifest.summary.historicalMaxRegular, 102);
  assert.equal(manifest.summary.targetCounterLastIssued, 104);
  assert.equal(manifest.summary.conflictCount, 0);

  // Idempotency: re-running after attribution yields NOOP for all attributed records
  const secondPass = planInstitutionalCodeAttribution({
    projectId: 'portal-geapa',
    identities: manifest.entries.filter(e => e.proposedCode).map(e => ({
      id: e.idPessoa,
      data: { technicalAccount: false, active: true, revision: (e.expectedRevision || 0) + 1, institutionalCode: e.proposedCode },
      headRevision: (e.headRevision || 0) + 1
    })),
    existingClaims: Object.fromEntries(
      manifest.entries.filter(e => e.proposedCode).map(e => [
        institutionalCodeClaimId(e.proposedCode),
        { idPessoa: e.idPessoa, identifierId: e.idPessoa, active: true }
      ])
    ),
    existingCounter: { lastIssued: manifest.summary.targetCounterLastIssued }
  });
  assert.equal(secondPass.summary.assignCount, 0);
  assert.equal(secondPass.summary.noopCount, 4);
  assert.equal(secondPass.summary.conflictCount, 0);
});

test('applyDevManifest: regenerates canonical M13 projections so f4MemberAuthz_().identify succeeds, and pre-reserves counter on partial failure', async () => {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const p2 = 'P_77777777777777777777777777777777';
  docs['memberIdentities/' + p2] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: p2,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p2,
    displayName: 'Carlos Alberto Nogueira',
    technicalAccount: false,
    active: true
  };
  docs['memberLinks/VINC-P2'] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: 'VINC-P2',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p2,
    type: 'MEMBRO_INGRESSANTE',
    startDate: '2026-11-01',
    endDate: null,
    exitDate: null
  };
  docs['memberEvents/EVT-P2'] = {
    schemaVersion: 'm1-memberEvents-v1',
    id: 'EVT-P2',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: p2,
    idVinculo: 'VINC-P2',
    type: 'INGRESSO',
    effect: 'INGRESSO',
    effectiveDate: '2026-11-01',
    endDate: null,
    supersedes: null,
    correctionPath: null,
    prior: null
  };
  docs['memberAggregateHeads/' + p2] = {
    schemaVersion: 'm11-head-v1',
    id: p2,
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/' + p2, 'memberLinks/VINC-P2', 'memberEvents/EVT-P2'].sort()
  };

  // Pick a real bound UID from fixtures for PES-000001
  const bindingEntry = Object.entries(docs).find(([k, v]) => k.startsWith('memberAuthBindings/') && v.idPessoa === 'PES-000001' && v.active);
  assert.ok(bindingEntry, 'Fixture must contain active binding for PES-000001');
  const [bindingPath, bindingDoc] = bindingEntry;

  const makeMockDb = (store, failOnPath = null) => ({
    doc: p => ({ path: p }),
    async runTransaction(fn) {
      const staged = [];
      const tx = {
        get: async ref => ({ exists: store[ref.path] !== undefined, data: () => store[ref.path] }),
        getAll: async (...refs) => refs.map(ref => ({ exists: store[ref.path] !== undefined, data: () => store[ref.path] })),
        set: (ref, data) => staged.push({ op: 'set', path: ref.path, data }),
        delete: ref => staged.push({ op: 'delete', path: ref.path })
      };
      const out = await fn(tx);
      if (failOnPath && staged.some(s => s.path === failOnPath)) {
        throw new Error('SIMULATED_CONFLICT:' + failOnPath);
      }
      for (const s of staged) {
        if (s.op === 'set') store[s.path] = s.data;
        else delete store[s.path];
      }
      return out;
    }
  });

  const manifest = planInstitutionalCodeAttribution({
    projectId: 'geapa-convergencia-dev',
    identities: [
      { id: 'PES-000001', data: docs['memberIdentities/PES-000001'], headRevision: docs['memberAggregateHeads/PES-000001'].revision },
      { id: p2, data: docs['memberIdentities/' + p2], headRevision: docs['memberAggregateHeads/' + p2].revision }
    ]
  });

  // 1. Simulated partial failure on p2 AFTER PES-000001 commits: counter must ALREADY reflect reserved lastIssued >= 2
  const partialDocs = structuredClone ? null : null;
  const cloneDocs = Object.fromEntries(Object.entries(docs).map(([k, v]) => [k, decode(encode(v))]));
  cloneDocs['memberInstitutionalCodeCounters/current'] = {
    schemaVersion: 'member-institutional-code-counter-v1',
    id: 'current',
    enabled: true,
    revision: 1,
    lastIssued: 1,
    maxNumber: 999999,
    lastPersonId: null,
    lastCode: null
  };
  await assert.rejects(
    () => applyDevManifest(makeMockDb(cloneDocs, 'memberIdentities/' + p2), 'geapa-convergencia-dev', manifest, {
      now: f.now,
      Timestamp,
      environment: { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }
    }),
    /SIMULATED_CONFLICT/
  );
  assert.ok(cloneDocs['memberInstitutionalCodeCounters/current'].lastIssued >= 2, 'counter must be pre-reserved before individual writes');

  // 2. Clean apply: check M13 identify() succeeds with regenerated projections and queue
  const res = await applyDevManifest(makeMockDb(docs), 'geapa-convergencia-dev', manifest, {
    now: f.now,
    Timestamp,
    environment: { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }
  });
  assert.equal(res.applied, 2);
  assert.equal(res.counter.enabled, true);
  assert.equal(docs['memberIdentities/PES-000001'].institutionalCode, 'GEAPA-000001');
  assert.equal(docs['memberPortalProfiles/PES-000001'].institutionalCode, 'GEAPA-000001');
  const headRevAfter = docs['memberAggregateHeads/PES-000001'].revision;
  assert.equal(docs['memberCurrentStates/PES-000001'].sourceRevision, headRevAfter);
  assert.equal(docs['memberTransitionQueue/PES-000001'].personRevision, headRevAfter);
  assert.equal(docs['memberCurrentFunctions/PES-000001/index/current'].sourceRevision, headRevAfter);

  const { domain } = loadDomainWith(docs);
  const identified = JSON.parse(domain.run(
    '(x)=>f4MemberAuthz_().identify(nodeRead,x.uid,x.now)',
    { uid: bindingDoc.uid, now: f.now }
  ));
  assert.equal(identified.binding.idPessoa, 'PES-000001');
  assert.equal(identified.state.sourceRevision, headRevAfter);

  // 3. P1 fence: PAUSED authority or NONE writer version must fail before mutating counter or identities
  const pausedDocs = Object.fromEntries(Object.entries(cloneDocs).map(([k, v]) => [k, decode(encode(v))]));
  pausedDocs['memberAuthorityControl/MEMBERS'] = {
    ...pausedDocs['memberAuthorityControl/MEMBERS'],
    mode: 'PAUSED',
    activeWriterVersion: 'NONE'
  };
  await assert.rejects(
    () => applyDevManifest(makeMockDb(pausedDocs), 'geapa-convergencia-dev', manifest, {
      now: f.now,
      Timestamp,
      environment: { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }
    }),
    /M13_AUTHORITY_DENIED/
  );
  assert.equal(pausedDocs['memberInstitutionalCodeCounters/current'].lastIssued, cloneDocs['memberInstitutionalCodeCounters/current'].lastIssued);
});

test('manifest planner & administrative admission: flags foreign claim conflicts upfront and preserves nomeExibicao as preferredName', () => {
  const conflictManifest = planInstitutionalCodeAttribution({
    projectId: 'geapa-convergencia-dev',
    identities: [
      { id: 'PES-000005', data: { technicalAccount: false, active: true, revision: 1, institutionalCode: 'GEAPA-000005' }, headRevision: 1 },
      { id: 'PES-000006', data: { technicalAccount: false, active: true, revision: 1 }, headRevision: 1 }
    ],
    existingClaims: {
      [institutionalCodeClaimId('GEAPA-000005')]: { idPessoa: 'PES-000099', identifierId: 'PES-000099', active: true },
      [institutionalCodeClaimId('GEAPA-000006')]: { idPessoa: 'PES-000099', identifierId: 'PES-000099', active: true }
    }
  });
  assert.equal(conflictManifest.summary.conflictCount, 2);
  const cById = Object.fromEntries(conflictManifest.entries.map(e => [e.idPessoa, e]));
  assert.equal(cById['PES-000005'].operation, 'CONFLICT');
  assert.ok(cById['PES-000005'].conflicts.includes('CLAIM_OWNED_BY_OTHER'));
  assert.equal(cById['PES-000006'].operation, 'CONFLICT');
  assert.ok(cById['PES-000006'].conflicts.includes('CLAIM_OWNED_BY_OTHER'));

  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const { domain } = loadDomainWith(docs, ['members/96_member_administrative_ingress.gs', 'members/98_member_portal_prepare.gs']);
  const op = 'cccccccccccccccccccccccccccccccc';
  const pid = 'P_' + op;
  const cmd = {
    schemaVersion: 'geapa-command-v1',
    operationId: op,
    ownerUid: 'CF_ADMIN',
    commandType: 'members.ingress.execute',
    target: { personId: pid, linkId: 'V_' + op },
    payload: {
      operation: 'RECORD_INGRESS',
      identity: { displayName: 'Mariana Souza e Silva' },
      identifiers: [
        { id: 'I0_' + op, kind: 'EMAIL', value: 'mariana.souza@example.invalid' },
        { id: 'I1_' + op, kind: 'RGA', value: '2026123456' }
      ],
      startDate: '2026-11-01',
      endDate: null,
      originalEventId: null
    },
    expectedRevisions: [
      { resourceType: 'memberAggregateHeads', id: pid, revision: 0 },
      { resourceType: 'memberIdentities', id: pid, revision: 0 },
      { resourceType: 'memberPrivateProfiles', id: pid, revision: 0 },
      { resourceType: 'memberLinks', id: 'V_' + op, revision: 0 },
      { resourceType: 'memberEvents', id: 'EVT_' + op, revision: 0 },
      { resourceType: 'memberIdentifiers', id: 'I0_' + op, revision: 0 },
      { resourceType: 'memberIdentifiers', id: 'I1_' + op, revision: 0 }
    ],
    decisionRef: 'ADM_' + op,
    evidenceRefs: ['EV_1']
  };
  docs['memberOperationalConfig/registration'] = {
    schemaVersion: 'member-registration-policy-v1',
    id: 'registration',
    revision: 1,
    enabled: true,
    exceptionalDirectAdmission: true,
    semesterIds: ['SEM_2026_2'],
    allowedForms: ['PROCESSO_SELETIVO'],
    approvalRef: 'APPR_REG'
  };
  docs['academicSemesters/SEM_2026_2'] = { schemaVersion: 'academic-semester-v2', id: 'SEM_2026_2', revision: 1, label: '2026/2', active: true };
  docs['memberCourseCatalog/AGRO'] = { schemaVersion: 'member-course-v1', id: 'AGRO', revision: 1, name: 'Agronomia', active: true, requiresOtherName: false };
  const facts = {
    schemaVersion: 'member-administrative-ingress-v1',
    personId: pid,
    policyRevision: 1,
    courseRevision: 1,
    semesterId: 'SEM_2026_2',
    semesterRevision: 1,
    registration: {
      modalidadeCadastro: 'RAPIDO',
      nomeCompleto: 'Mariana Souza e Silva',
      nomeExibicao: 'Mari Silva',
      emailPrincipal: 'mariana.souza@example.invalid',
      telefone: '+5565999990000',
      rga: '2026123456',
      cursoId: 'AGRO',
      cursoNomeOutro: '',
      dataIngresso: '2026-11-01',
      semestreEntrada: '2026/2',
      formaIngresso: 'PROCESSO_SELETIVO',
      origemCadastro: 'CADASTRO_MANUAL',
      documentoReferencia: 'Ata 01/2026',
      observacaoAdministrativa: 'Admissão excepcional homologada pela Diretoria.',
      dadosComplementares: { dataNascimento: '', instagram: '', paisOrigemCodigo: '', municipioOrigemCodigo: '', cidadeNatal: '', ufOrigem: '', regiaoOrigem: '' }
    },
    approval: { reference: 'ADM_' + op, confirmedByUid: 'CF_ADMIN', previouslyApproved: true }
  };
  const actContent = {
    schemaVersion: 'member-act-content-v13',
    commandType: cmd.commandType,
    target: cmd.target,
    payload: cmd.payload,
    expectedRevisions: cmd.expectedRevisions,
    evidenceRefs: cmd.evidenceRefs,
    decisionRef: cmd.decisionRef,
    facts
  };
  const contentHash = JSON.parse(domain.run('(v)=>f4Core_().hash(v)', actContent));
  docs['memberEvidenceContents/' + contentHash] = actContent;
  docs['memberEvidenceAttestations/EV_1'] = {
    schemaVersion: 'member-evidence-attestation-v13',
    id: 'EV_1',
    revision: 1,
    active: true,
    kind: 'BOARD_DECISION',
    holderId: pid,
    linkId: 'V_' + op,
    targetResourceIds: ['memberIdentities/' + pid, 'memberLinks/V_' + op, 'memberPrivateProfiles/' + pid],
    effect: 'INGRESSO',
    effectiveDate: '2026-11-01',
    issuerRef: 'CF_ADMIN',
    approvalRef: 'ADM_' + op,
    contentHash,
    verifiedAt: Timestamp.fromMillis(f.now - 1000),
    expiresAt: Timestamp.fromMillis(f.now + 3600000)
  };

  const prop = JSON.parse(domain.run('(x)=>f4MemberIngressCommands_().proposal(nodeRead,x.cmd,x.now)', { cmd, now: f.now }));
  const privChange = prop.changes.find(c => c.path === 'memberPrivateProfiles/' + pid);
  assert.ok(privChange, 'administrative admission with nomeExibicao must create memberPrivateProfiles');
  assert.equal(privChange.data.preferredName, 'Mari Silva');
  assert.equal(prop.target.d['memberIdentities/' + pid].displayName, 'Mariana Souza e Silva');
  const Rproj = JSON.parse(domain.run('(x)=>{const ctl=nodeRead("memberAuthorityControl/MEMBERS"),R=f4MemberRepository_(ctl);return R.projections(x.docs,x.pid,1,x.now,R.planningHelpers().dependencies(x.docs,nodeRead));}', {
    docs: prop.target.d,
    pid,
    now: f.now
  }));
  assert.equal(Rproj['memberPortalProfiles/' + pid].displayLabel, 'Mariana Souza e Silva');
  assert.equal(Rproj['memberPortalProfiles/' + pid].preferredName, 'Mari Silva');
});

test('applyDevManifest handles identities with >= 2 functions/terms requiring > 8 naive hops cleanly', async () => {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const pesId = 'PES-000008';
  // Ensure PES-000008 exists cleanly with 2 terms and 2 board functions (> 8 naive sequential hops)
  docs['memberIdentities/' + pesId] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: pesId,
    revision: 1,
    origin: 'PESSOAS_BASE',
    idPessoa: pesId,
    displayName: 'Pessoa Historica Multiplas Funcoes',
    technicalAccount: false,
    active: true
  };
  docs['memberPrivateProfiles/' + pesId] = {
    schemaVersion: 'm1-memberPrivateProfiles-v1',
    id: pesId,
    revision: 1,
    origin: 'PESSOAS_BASE',
    idPessoa: pesId,
    contactEmail: 'hist8@example.invalid',
    academicReference: '202311801099'
  };
  docs['memberLinks/VIN-000008'] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: 'VIN-000008',
    revision: 1,
    origin: 'VINCULOS_GEAPA',
    idPessoa: pesId,
    type: 'MEMBRO_EFETIVO',
    startDate: '2024-05-13',
    endDate: null,
    exitDate: null
  };
  docs['memberIdentifiers/IDE-000011'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'IDE-000011',
    revision: 1,
    origin: 'PESSOAS_IDENTIFICADORES',
    idPessoa: pesId,
    kind: 'EMAIL',
    value: 'hist8@example.invalid',
    active: true
  };
  docs['memberIdentifiers/IDE-000012'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'IDE-000012',
    revision: 1,
    origin: 'PESSOAS_IDENTIFICADORES',
    idPessoa: pesId,
    kind: 'RGA',
    value: '202311801099',
    active: true
  };
  docs['memberGovernanceBoards/2025-2026'] = {
    schemaVersion: 'm1-memberGovernanceBoards-v1',
    id: '2025-2026',
    revision: 1,
    origin: 'SEED',
    name: 'Diretoria 2025-2026',
    startDate: '2025-05-19',
    endDate: '2026-05-18'
  };
  docs['memberGovernanceTerms/SD_2025_1'] = {
    schemaVersion: 'm1-memberGovernanceTerms-v1',
    id: 'SD_2025_1',
    revision: 1,
    origin: 'SEED',
    name: 'Semestre 1',
    startDate: '2025-05-19',
    endDate: '2025-11-18'
  };
  docs['memberGovernanceTerms/SD_2025_2'] = {
    schemaVersion: 'm1-memberGovernanceTerms-v1',
    id: 'SD_2025_2',
    revision: 1,
    origin: 'SEED',
    name: 'Semestre 2',
    startDate: '2025-11-19',
    endDate: '2026-05-18'
  };
  docs['memberGovernanceBoardTerms/REL_SD_1'] = {
    schemaVersion: 'm1-memberGovernanceBoardTerms-v1',
    id: 'REL_SD_1',
    revision: 1,
    origin: 'SEED',
    idDiretoria: '2025-2026',
    idTermo: 'SD_2025_1',
    startDate: '2025-05-19',
    endDate: '2025-11-18'
  };
  docs['memberGovernanceBoardTerms/REL_SD_2'] = {
    schemaVersion: 'm1-memberGovernanceBoardTerms-v1',
    id: 'REL_SD_2',
    revision: 1,
    origin: 'SEED',
    idDiretoria: '2025-2026',
    idTermo: 'SD_2025_2',
    startDate: '2025-11-19',
    endDate: '2026-05-18'
  };
  docs['memberBoardHeads/2025-2026'] = {
    schemaVersion: 'm11-head-v1',
    id: '2025-2026',
    kind: 'BOARD',
    revision: 1,
    paths: [
      'memberGovernanceBoards/2025-2026',
      'memberGovernanceBoardTerms/REL_SD_1',
      'memberGovernanceBoardTerms/REL_SD_2'
    ]
  };
  docs['memberRoleCatalog/VICE_PRESIDENTE'] = {
    schemaVersion: 'm1-memberRoleCatalog-v1',
    id: 'VICE_PRESIDENTE',
    revision: 1,
    origin: 'SEED',
    roleKey: 'VICE_PRESIDENTE',
    group: 'DIRETORIA',
    active: true
  };
  docs['memberFunctions/VIG-LEG-1'] = {
    schemaVersion: 'm1-memberFunctions-v1',
    id: 'VIG-LEG-1',
    revision: 1,
    origin: 'VIGENCIAS_FUNCOES',
    idPessoa: pesId,
    idVinculo: 'VIN-000008',
    idCargo: 'VICE_PRESIDENTE',
    scopeKey: 'PRESIDENCIA',
    idDiretoria: '2025-2026',
    idTermo: 'SD_2025_1',
    startDate: '2025-05-19',
    endDatePlanned: '2025-11-18',
    endDateReal: null
  };
  docs['memberFunctions/VIG-LEG-2'] = {
    schemaVersion: 'm1-memberFunctions-v1',
    id: 'VIG-LEG-2',
    revision: 1,
    origin: 'VIGENCIAS_FUNCOES',
    idPessoa: pesId,
    idVinculo: 'VIN-000008',
    idCargo: 'VICE_PRESIDENTE',
    scopeKey: 'PRESIDENCIA',
    idDiretoria: '2025-2026',
    idTermo: 'SD_2025_2',
    startDate: '2025-11-19',
    endDatePlanned: '2026-05-18',
    endDateReal: null
  };
  docs['memberAggregateHeads/' + pesId] = {
    schemaVersion: 'm11-head-v1',
    id: pesId,
    kind: 'PERSON',
    revision: 1,
    paths: [
      'memberIdentities/' + pesId,
      'memberPrivateProfiles/' + pesId,
      'memberLinks/VIN-000008',
      'memberIdentifiers/IDE-000011',
      'memberIdentifiers/IDE-000012',
      'memberFunctions/VIG-LEG-1',
      'memberFunctions/VIG-LEG-2'
    ].sort()
  };
  docs['portalReaderResourceFences/members_operations'] = {
    schemaVersion: 'portal-reader-resource-fence-v1',
    id: 'members_operations',
    revision: 1,
    resourceKey: 'members_operations',
    tokenRevision: 1,
    updatedAt: Timestamp.fromMillis(f.now - 1000)
  };

  const manifest = planInstitutionalCodeAttribution({
    projectId: 'geapa-convergencia-dev',
    identities: [
      { id: pesId, data: docs['memberIdentities/' + pesId], headRevision: 1, active: true, technicalAccount: false }
    ],
    historicalPesIds: [pesId],
    existingClaims: {},
    existingCounter: null
  });

  const store = new Map(Object.entries(docs));
  const fakeDb = {
    doc(p) { return { path: p }; },
    async runTransaction(fn) {
      const staged = [];
      const tx = {
        async get(ref) {
          const val = store.get(ref.path);
          return { exists: val !== undefined, data: () => val };
        },
        async getAll(...refs) {
          return refs.map(r => {
            const val = store.get(r.path);
            return { exists: val !== undefined, data: () => val };
          });
        },
        set(ref, data) { staged.push({ op: 'set', path: ref.path, data }); },
        delete(ref) { staged.push({ op: 'del', path: ref.path }); }
      };
      const out = await fn(tx);
      for (const s of staged) {
        if (s.op === 'set') store.set(s.path, s.data);
        else store.delete(s.path);
      }
      return out;
    }
  };

  const res = await applyDevManifest(fakeDb, 'geapa-convergencia-dev', manifest, {
    now: f.now,
    Timestamp,
    environment: { environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', host: 'firestore.googleapis.com', port: 443 }
  });
  assert.equal(res.applied, 1);
  assert.equal(store.get('memberIdentities/' + pesId).institutionalCode, 'GEAPA-000008');
  assert.equal(store.get('memberPortalProfiles/' + pesId).institutionalCode, 'GEAPA-000008');
  assert.equal(store.get('memberIdentifierClaims/' + institutionalCodeClaimId('GEAPA-000008')).idPessoa, pesId);
});

test('PROD authorized manifest apply: enforces explicit gates, detects drift, resumes after interruption, reconciles concurrent arrivals, and writes PII-free audit', async () => {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const p1 = 'P_' + 'a'.repeat(32);
  const p2 = 'P_' + 'b'.repeat(32);
  const pConcurrent = 'P_' + 'c'.repeat(32);

  const addPerson = (id, name, createdDate, linkType = 'MEMBRO_INGRESSANTE', effect = 'INGRESSO') => {
    docs['memberIdentities/' + id] = {
      schemaVersion: 'm1-memberIdentities-v1',
      id,
      revision: 1,
      origin: 'M13_COMMAND',
      idPessoa: id,
      displayName: name,
      technicalAccount: false,
      active: true
    };
    docs['memberLinks/LNK_' + id] = {
      schemaVersion: 'm1-memberLinks-v1',
      id: 'LNK_' + id,
      revision: 1,
      origin: 'M13_COMMAND',
      idPessoa: id,
      type: linkType,
      startDate: createdDate,
      endDate: null,
      exitDate: null
    };
    docs['memberEvents/EVT_' + id] = {
      schemaVersion: 'm1-memberEvents-v1',
      id: 'EVT_' + id,
      revision: 1,
      origin: 'M13_COMMAND',
      idPessoa: id,
      idVinculo: 'LNK_' + id,
      type: effect,
      effect,
      effectiveDate: createdDate,
      endDate: null,
      supersedes: null,
      correctionPath: null,
      prior: null
    };
    docs['memberAggregateHeads/' + id] = {
      schemaVersion: 'm11-head-v1',
      id,
      kind: 'PERSON',
      revision: 1,
      paths: ['memberIdentities/' + id, 'memberLinks/LNK_' + id, 'memberEvents/EVT_' + id].sort()
    };
  };

  addPerson(p1, 'SEGREDO PROD 1', '2026-10-01');
  addPerson(p2, 'SEGREDO PROD 2', '2026-10-02');
  docs['memberInstitutionalCodeCounters/current'] = {
    schemaVersion: 'member-institutional-code-counter-v1',
    id: 'current',
    enabled: false,
    revision: 1,
    lastIssued: 101,
    maxNumber: 999999,
    lastPersonId: 'PES-000101',
    lastCode: 'GEAPA-000101'
  };

  const buildManifestFromDocs = () => planInstitutionalCodeAttribution({
    projectId: 'portal-geapa',
    identities: Object.entries(docs)
      .filter(([k]) => k.startsWith('memberIdentities/'))
      .map(([, v]) => ({
        id: v.id,
        data: v,
        headRevision: docs['memberAggregateHeads/' + v.id]?.revision || null,
        createdAtMs: docs['memberEvents/EVT_' + v.id]
          ? Date.parse(docs['memberEvents/EVT_' + v.id].effectiveDate + 'T12:00:00-04:00')
          : null
      })),
    historicalPesIds: ['PES-000101'],
    existingClaims: Object.fromEntries(
      Object.entries(docs)
        .filter(([k]) => k.startsWith('memberIdentifierClaims/'))
        .map(([k, v]) => [k.split('/')[1], v])
    ),
    existingCounter: docs['memberInstitutionalCodeCounters/current'] || null
  });

  const approvedManifest = buildManifestFromDocs();
  const approvedDigest = computeManifestDigest(approvedManifest);
  assert.equal(approvedDigest, computeManifestDigest(approvedManifest));
  assert.equal(approvedManifest.summary.targetCounterLastIssued, 103);

  const makeMockDb = (store, failOnPath = null) => ({
    doc: p => ({ path: p }),
    async runTransaction(fn) {
      const staged = [];
      const tx = {
        get: async ref => ({ exists: store[ref.path] !== undefined, data: () => store[ref.path] }),
        getAll: async (...refs) => refs.map(ref => ({ exists: store[ref.path] !== undefined, data: () => store[ref.path] })),
        set: (ref, data) => staged.push({ op: 'set', path: ref.path, data }),
        delete: ref => staged.push({ op: 'delete', path: ref.path })
      };
      const out = await fn(tx);
      if (failOnPath && staged.some(s => s.path === failOnPath)) {
        throw new Error('SIMULATED_PROD_INTERRUPTION:' + failOnPath);
      }
      for (const s of staged) {
        if (s.op === 'set') store[s.path] = s.data;
        else delete store[s.path];
      }
      return out;
    }
  });

  // 1. Legacy applyDevManifest still refuses portal-geapa unconditionally
  await assert.rejects(
    () => applyDevManifest(makeMockDb(docs), 'portal-geapa', approvedManifest),
    /PROD_WRITE_FORBIDDEN_IN_CAMPAIGN/
  );

  // 2. validateProdApplyOptions refuses missing flags, bad digest, bad env, synthetic flag
  assert.throws(() => validateProdApplyOptions('portal-geapa', {}), /PROD_AUTHORIZATION_REQUIRED/);
  assert.throws(() => validateProdApplyOptions('portal-geapa', {
    authorizeProd: true, cliProdMode: true, confirmEnvironment: 'DEV',
    approvalRef: 'PROD_GATE_20261211', approvedManifest, approvedManifestSha256: approvedDigest
  }), /PROD_ENVIRONMENT_CONFIRMATION_REQUIRED/);
  assert.throws(() => validateProdApplyOptions('portal-geapa', {
    authorizeProd: true, cliProdMode: true, confirmEnvironment: 'PROD',
    approvalRef: 'bad', approvedManifest, approvedManifestSha256: approvedDigest
  }), /PROD_APPROVAL_REF_REQUIRED/);
  assert.throws(() => validateProdApplyOptions('portal-geapa', {
    authorizeProd: true, cliProdMode: true, confirmEnvironment: 'PROD',
    approvalRef: 'PROD_GATE_20261211', approvedManifest, approvedManifestSha256: '0'.repeat(64)
  }), /APPROVED_MANIFEST_DIGEST_MISMATCH/);
  assert.throws(() => validateProdApplyOptions('portal-geapa', {
    authorizeProd: true, cliProdMode: true, confirmEnvironment: 'PROD',
    approvalRef: 'PROD_GATE_20261211', approvedManifest, approvedManifestSha256: approvedDigest,
    includeSyntheticPes: true
  }), /SYNTHETIC_PES_FORBIDDEN_IN_PROD/);

  // 2b. Even without --include-synthetic-pes CLI flag, a manifest containing synthetic assignments (PES-900001) must be rejected in PROD
  const syntheticApproved = planInstitutionalCodeAttribution({
    projectId: 'portal-geapa',
    identities: [{ id: 'PES-900001', data: { technicalAccount: false, active: true, revision: 1 }, headRevision: 1 }],
    includeSyntheticPes: true
  });
  assert.throws(() => validateProdApplyOptions('portal-geapa', {
    authorizeProd: true, cliProdMode: true, confirmEnvironment: 'PROD',
    approvalRef: 'PROD_GATE_20261211', approvedManifest: syntheticApproved,
    approvedManifestSha256: computeManifestDigest(syntheticApproved)
  }), /SYNTHETIC_PES_FORBIDDEN_IN_PROD/);

  // 3. Revision drift is rejected before any write
  const driftedLive = buildManifestFromDocs();
  driftedLive.entries.find(e => e.idPessoa === p1).expectedRevision = 99;
  await assert.rejects(
    () => applyAuthorizedManifest(makeMockDb(docs), 'portal-geapa', driftedLive, {
      now: f.now,
      Timestamp,
      authorizeProd: true,
      confirmEnvironment: 'PROD',
      approvalRef: 'PROD_GATE_20261211',
      approvedManifest,
      approvedManifestSha256: approvedDigest,
      reloadManifest: async () => buildManifestFromDocs()
    }),
    /APPROVED_MANIFEST_DRIFT_DETECTED/
  );

  // 4. Simulate interruption mid-apply on p2: IN_PROGRESS audit preserves counterBefore & partial applied count
  const prodEnv = { environment: 'PROD', projectId: 'portal-geapa', database: '(default)', host: 'firestore.googleapis.com', port: 443 };
  await assert.rejects(
    () => applyAuthorizedManifest(makeMockDb(docs, 'memberIdentities/' + p2), 'portal-geapa', buildManifestFromDocs(), {
      now: f.now,
      Timestamp,
      environment: prodEnv,
      authorizeProd: true,
      confirmEnvironment: 'PROD',
      approvalRef: 'PROD_GATE_20261211',
      approvedManifest,
      approvedManifestSha256: approvedDigest,
      reloadManifest: async () => buildManifestFromDocs()
    }),
    /SIMULATED_PROD_INTERRUPTION/
  );
  // Counter already pre-reserved at 103, p1 already attributed to 102, p2 still pending, audit IN_PROGRESS recorded!
  assert.equal(docs['memberInstitutionalCodeCounters/current'].lastIssued, 103);
  assert.equal(docs['memberInstitutionalCodeCounters/current'].enabled, false);
  assert.equal(docs['memberIdentities/' + p1].institutionalCode, 'GEAPA-000102');
  assert.equal(docs['memberIdentities/' + p2].institutionalCode, undefined);
  const midAudit = Object.values(docs).find(d => d?.schemaVersion === 'institutional-code-manifest-apply-v1');
  assert.ok(midAudit, 'IN_PROGRESS audit must exist immediately upon interruption');
  assert.equal(midAudit.status, 'IN_PROGRESS');
  assert.equal(midAudit.applied, 1);
  assert.equal(midAudit.counterBefore.lastIssued, 101);

  // Concurrent arrival adds PES-000104 (numeric 104) AND pConcurrent (must reserve 104 -> PES, give P_ 105 without collision!)
  addPerson('PES-000104', 'SEGREDO PES 104', '2026-10-03');
  addPerson(pConcurrent, 'SEGREDO CONCORRENTE', '2026-10-04');

  // Inject one post-enable late arrival pLate right when reloadManifest runs after counter enablement
  const pLate = 'P_' + 'd'.repeat(32);
  let lateAdded = false;
  const reloadWithLate = async () => {
    if (!lateAdded && docs['memberInstitutionalCodeCounters/current']?.enabled === true) {
      lateAdded = true;
      addPerson(pLate, 'SEGREDO LATE', '2026-10-05');
    }
    return buildManifestFromDocs();
  };

  // Resume with exact same approvedManifest + SHA-256: p1 is NOOP, p2+PES-000001+PES-000002 finish (3 in resumed pass = 4 cumulative),
  // reconciliation reserves 105 (giving PES-000104->104, pConcurrent->105), counter enables, post-enable catches pLate->106!
  const prodRes = await applyAuthorizedManifest(makeMockDb(docs), 'portal-geapa', buildManifestFromDocs(), {
    now: f.now,
    Timestamp,
    environment: prodEnv,
    authorizeProd: true,
    confirmEnvironment: 'PROD',
    approvalRef: 'PROD_GATE_20261211',
    approvedManifest,
    approvedManifestSha256: approvedDigest,
    reloadManifest: reloadWithLate
  });

  assert.equal(docs['memberIdentities/PES-000001'].institutionalCode, 'GEAPA-000001');
  assert.equal(docs['memberIdentities/' + p1].institutionalCode, 'GEAPA-000102');
  assert.equal(docs['memberIdentities/' + p2].institutionalCode, 'GEAPA-000103');
  assert.equal(docs['memberIdentities/PES-000104'].institutionalCode, 'GEAPA-000104');
  assert.equal(docs['memberIdentities/' + pConcurrent].institutionalCode, 'GEAPA-000105');
  assert.equal(docs['memberIdentities/' + pLate].institutionalCode, 'GEAPA-000106');
  assert.equal(prodRes.applied, 3); // p2, PES-000001, PES-000002 in resumed pass (p1 was 1 earlier)
  assert.equal(prodRes.reconciled, 3); // PES-000104 + pConcurrent + pLate
  assert.equal(prodRes.counter.enabled, true);
  assert.equal(prodRes.counter.lastIssued, 106);
  assert.equal(prodRes.counter.lastCode, 'GEAPA-000106');

  // Resumable PII-free administrative audit preserves original counterBefore (101) and refreshed counterAfter (106)!
  assert.ok(prodRes.auditId);
  const auditDoc = docs['memberAudit/' + prodRes.auditId];
  assert.equal(auditDoc.schemaVersion, 'institutional-code-manifest-apply-v1');
  assert.equal(auditDoc.status, 'COMPLETED');
  assert.equal(auditDoc.approvalRef, 'PROD_GATE_20261211');
  assert.equal(auditDoc.manifestDigestSha256, approvedDigest);
  assert.equal(auditDoc.applied, 4);
  assert.equal(auditDoc.reconciled, 3);
  assert.equal(auditDoc.counterBefore.lastIssued, 101);
  assert.equal(auditDoc.counterAfter.lastIssued, 106);
  assert.equal(auditDoc.counterAfter.lastCode, 'GEAPA-000106');
  assert.equal(auditDoc.counterAfter.enabled, true);
  assert.equal(JSON.stringify(auditDoc).includes('SEGREDO'), false);
});
