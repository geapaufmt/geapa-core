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
const { readAct } = require('../src/act-readers.cjs');
const { createDomain } = require('../src/domain.cjs');
const E = require('../src/environment.cjs');

function makeDb(docs) {
  const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
  const deepEq = (x, y) => JSON.stringify(x) === JSON.stringify(y);
  function matchWheres(data, wheres) {
    return wheres.every(w => {
      if (w.op === '==' || w.op === 'EQUAL') {
        const val = data?.[w.field];
        return val === w.value || (val && w.value && typeof val === 'object' && deepEq(val, w.value));
      }
      return true;
    });
  }
  function makeQuery(collection, wheres = [], limitVal = 500) {
    return {
      where(f, op, v) { return makeQuery(collection, [...wheres, { field: f, op, value: v }], limitVal); },
      orderBy() { return makeQuery(collection, wheres, limitVal); },
      startAfter() { return makeQuery(collection, wheres, limitVal); },
      limit(n) { return makeQuery(collection, wheres, n); },
      async get() {
        const prefix = collection + '/';
        const rows = Object.entries(docs)
          .filter(([k, v]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/') && v && matchWheres(v, wheres))
          .sort(([a], [b]) => a.localeCompare(b))
          .slice(0, limitVal)
          .map(([path, data]) => ({
            id: path.slice(prefix.length),
            exists: true,
            ref: { path },
            updateTime: Timestamp.fromMillis(1700000000000),
            data: () => cloneDoc(data)
          }));
        return { docs: rows, empty: rows.length === 0, size: rows.length };
      }
    };
  }
  let writeSeq = 0;
  return {
    projectId: E.fence().projectId,
    collection: name => makeQuery(name),
    doc: path => ({
      path,
      async get() {
        const v = docs[path];
        return {
          id: path.split('/').pop(),
          exists: v !== undefined,
          ref: { path },
          updateTime: Timestamp.fromMillis(1700000000000 + writeSeq),
          data: () => (v === undefined ? undefined : cloneDoc(v))
        };
      }
    }),
    async getAll(...refs) {
      return refs.map(r => {
        const v = docs[r.path];
        return {
          id: r.path.split('/').pop(),
          exists: v !== undefined,
          ref: r,
          updateTime: Timestamp.fromMillis(1700000000000 + writeSeq),
          data: () => (v === undefined ? undefined : cloneDoc(v))
        };
      });
    },
    async runTransaction(fn) {
      const writes = [];
      const tx = {
        async get(target) {
          if (target && typeof target.get === 'function' && !target.path) return target.get();
          const p = target.path;
          const v = docs[p];
          return {
            id: p.split('/').pop(),
            exists: v !== undefined,
            ref: { path: p },
            updateTime: Timestamp.fromMillis(1700000000000 + writeSeq),
            data: () => (v === undefined ? undefined : cloneDoc(v))
          };
        },
        async getAll(...refs) {
          return refs.map(r => {
            const v = docs[r.path];
            return {
              id: r.path.split('/').pop(),
              exists: v !== undefined,
              ref: r,
              updateTime: Timestamp.fromMillis(1700000000000 + writeSeq),
              data: () => (v === undefined ? undefined : cloneDoc(v))
            };
          });
        },
        set(ref, data) { writes.push({ op: 'set', path: ref.path, data: cloneDoc(data) }); },
        delete(ref) { writes.push({ op: 'delete', path: ref.path }); }
      };
      const out = await fn(tx);
      writeSeq++;
      for (const w of writes) {
        if (w.op === 'delete') delete docs[w.path];
        else docs[w.path] = w.data;
      }
      return out;
    }
  };
}

function setupArt10({ roleKey = 'DIRETOR_COMUNICACAO', group = 'DIRETORIA', scopeKey = 'COMUNICACAO', mask = ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history', 'academicSummary', 'rga'], expiredFunction = false, purgeRga = false } = {}) {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const now = Date.now();
  const futureIso = new Date(now + 86400000 * 30).toISOString();
  const pastIso = new Date(now - 86400000 * 60).toISOString();
  const today = new Date(now - 4 * 3600000).toISOString().slice(0, 10);
  const year = Number(today.slice(0, 4));
  const half = Number(today.slice(5, 7)) <= 6 ? 1 : 2;
  const entrySem = (year - 1) + '/' + half; // Should be 3rd period

  for (const k of Object.keys(docs)) {
    if (k.startsWith('coreDevAdmins/')) delete docs[k];
  }
  docs['memberRoleCatalog/CARGO-001'].roleKey = roleKey;
  docs['memberRoleCatalog/CARGO-001'].group = group;
  docs['memberFunctions/VIG-001'].scopeKey = scopeKey;
  if (expiredFunction) {
    docs['memberLinks/VINC-001'].startDate = '2020-01-01';
    docs['memberGovernanceTerms/TERM-001'].startDate = '2020-01-01';
    docs['memberGovernanceTerms/TERM-001'].endDate = '2020-12-31';
    docs['memberFunctions/VIG-001'].startDate = '2020-01-01';
    docs['memberFunctions/VIG-001'].endDatePlanned = '2020-01-31';
    docs['memberFunctions/VIG-001'].endDateReal = '2020-01-31';
  }

  const targetId = 'PES_ART10_TGT';
  docs['memberIdentities/' + targetId] = {
    ...docs['memberIdentities/PES-000001'],
    id: targetId,
    idPessoa: targetId,
    displayName: 'Aluna Sintetica Art10',
    institutionalCode: 'GEAPA-000901',
    active: true,
    technicalAccount: false
  };
  docs['memberLinks/LNK_ART10'] = {
    ...docs['memberLinks/VINC-001'],
    id: 'LNK_ART10',
    revision: 1,
    idPessoa: targetId,
    type: 'MEMBRO_INGRESSANTE',
    startDate: '2025-03-10',
    endDate: null,
    exitDate: null
  };
  docs['memberEvents/EVT_ART10'] = {
    schemaVersion: 'm1-memberEvents-v1',
    id: 'EVT_ART10',
    revision: 1,
    origin: 'SYNTHETIC_M1',
    idPessoa: targetId,
    idVinculo: 'LNK_ART10',
    type: 'INGRESSO',
    effect: 'INGRESSO',
    effectiveDate: '2025-03-10',
    endDate: null,
    supersedes: null,
    correctionPath: null,
    prior: null
  };
  docs['memberIdentifiers/ID_ART10_RGA'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'ID_ART10_RGA',
    revision: 1,
    origin: 'SYNTHETIC_M1',
    idPessoa: targetId,
    kind: 'RGA',
    value: '202511901001',
    active: !purgeRga
  };
  docs['memberIdentifiers/ID_ART10_CPF'] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: 'ID_ART10_CPF',
    revision: 1,
    origin: 'SYNTHETIC_M1',
    idPessoa: targetId,
    kind: 'CPF',
    value: '11122233344',
    active: true
  };
  docs['memberPrivateProfiles/' + targetId] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: targetId,
    idPessoa: targetId,
    revision: 1,
    origin: 'M13_COMMAND',
    contactEmail: 'privado.art10@example.invalid',
    phone: '+5565999990001',
    courseId: 'CRS_AGRO_CUIABA',
    entrySemester: entrySem,
    entrySemesterSource: 'DECLARED',
    sex: 'Feminino',
    birthDate: '2003-04-05',
    academicReference: ''
  };
  docs['memberAggregateHeads/' + targetId] = {
    schemaVersion: 'm11-head-v1',
    id: targetId,
    kind: 'PERSON',
    revision: 1,
    paths: [
      'memberIdentities/' + targetId,
      'memberLinks/LNK_ART10',
      'memberEvents/EVT_ART10',
      'memberIdentifiers/ID_ART10_RGA',
      'memberIdentifiers/ID_ART10_CPF',
      'memberPrivateProfiles/' + targetId
    ]
  };
  docs['memberCurrentStates/' + targetId] = {
    ...docs['memberCurrentStates/PES-000001'],
    idPessoa: targetId,
    state: 'MEMBRO_EFETIVO',
    blocked: false
  };
  docs['memberCourseCatalog/CRS_AGRO_CUIABA'] = {
    schemaVersion: 'member-course-v1',
    id: 'CRS_AGRO_CUIABA',
    revision: 1,
    active: true,
    name: 'Agronomia',
    shortName: 'Agro',
    institution: 'UFMT',
    campus: 'Cuiabá',
    academicUnit: 'FAAZ'
  };
  docs['academicSemesters/SEM_CUR'] = {
    schemaVersion: 'academic-semester-v1',
    id: 'SEM_CUR',
    revision: 1,
    label: year + '/' + half,
    civilStart: year + (half === 1 ? '-01-01' : '-07-01'),
    civilEnd: year + (half === 1 ? '-06-30' : '-12-31')
  };
  docs['memberOperationalConfig/registration'] = {
    schemaVersion: 'member-registration-policy-v1',
    revision: 1,
    enabled: true,
    courseIds: ['CRS_AGRO_CUIABA'],
    semesterIds: ['SEM_CUR']
  };
  if (purgeRga) {
    docs['memberPrivacyPurgeTombstones/' + targetId + '_RGA'] = {
      schemaVersion: 'member-privacy-purge-tombstone-v1',
      personId: targetId,
      identifierKind: 'RGA',
      suppressReimport: true
    };
  }

  const actorUid = 'CF_ADMIN';
  docs['memberAuthBindings/' + actorUid] = {
    ...docs['memberAuthBindings/CF_ADMIN'],
    uid: actorUid,
    idPessoa: 'PES-000001',
    active: true
  };
  docs['memberAuthzPolicies/POL_ART10_DIR'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_ART10_DIR',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'AP_ART10',
    issuedAt: Timestamp.fromMillis(Date.parse(pastIso)),
    expiresAt: Timestamp.fromMillis(Date.parse(futureIso)),
    proofKind: 'ROLE',
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    actorSelector: { kind: 'ROLE', roleKey, group, actorScope: scopeKey },
    targets: {
      ownPerson: false,
      allowedTargetScopes: [],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [targetId],
      allowedResources: ['memberIdentities/' + targetId],
      commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS']
    },
    fieldMasks: { PEOPLE_DIRECTORY_READ: mask }
  };
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1',
    revision: 1,
    enabled: true,
    approvalRef: 'AP_ART10',
    commands: ['members.self.update'],
    policyIds: ['POL_ART10_DIR']
  };
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: E.PROJECT,
    namespace: '',
    mode: 'DEV_READERS_OPERATIONAL',
    revision: 1,
    enabled: true,
    operationalWrites: false,
    browserEnabled: true,
    startsAt: now - 86400000,
    expiresAt: now + 86400000,
    actorUids: [actorUid],
    readModelCommands: [],
    policyIds: ['POL_ART10_DIR'],
    appCheck: { mode: 'REQUIRED', appIds: ['test-app'] },
    specializedReaders: {
      enabled: true,
      actorUids: [actorUid],
      routes: ['/admin/pessoas', '/admin/pessoas/detalhe', '/admin/pessoas/rga', '/admin/pessoas/dados-cadastrais']
    }
  };
  const db = makeDb(docs);
  const auth = { async verifyIdToken() { const sec = Math.floor(now / 1000); const proj = E.fence().projectId; return { uid: actorUid, sub: actorUid, aud: proj, iss: 'https://securetoken.google.com/' + proj, iat: sec - 10, auth_time: sec - 10, exp: sec + 3600, email_verified: true }; } };
  const appCheck = { async verifyToken() { return { appId: 'test-app' }; } };
  return { docs, db, auth, appCheck, actorUid, targetId, entrySem };
}

test('Art. 10 § 2º: Diretor de Comunicação (DIRETORIA) receives academicSummary and separated GEAPA entryDate without private data leakage', async () => {
  const ctx = setupArt10();
  const res = await readAct({
    db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
    body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: ctx.targetId } } }
  });
  assert.equal(res.result.ok, true);
  const d = res.result.data;
  assert.equal(d.entryDate, '2025-03-10');
  assert.equal(d.academicSummary.course.institution, 'UFMT');
  assert.equal(d.academicSummary.course.campus, 'Cuiabá');
  assert.equal(d.academicSummary.course.name, 'Agronomia');
  assert.equal(d.academicSummary.institutionEntrySemester, ctx.entrySem);
  assert.equal(d.academicSummary.currentAcademicPeriod.periodNumber, 3);
  assert.equal(d.academicSummary.currentAcademicPeriod.label, '3º semestre');
  // RGA must NEVER appear inline in /admin/pessoas/detalhe; only availability flag
  assert.equal(d.rga, undefined);
  assert.equal(d.rgaConsultationAvailable, true);
  // Zero private cadastral data leakage
  assert.equal(d.privateFieldsAvailable, false);
  assert.equal(d.cpf, undefined);
  assert.equal(d.phone, undefined);
  assert.equal(d.contactEmail, undefined);
  assert.equal(d.sex, undefined);
  assert.equal(d.birthDate, undefined);
});

test('Art. 10 § 3º: Audited RGA read requires explicit purpose + justification, writes memberAudit + counter, and rejects invalid/unauthorized requests', async () => {
  const ctx = setupArt10();
  // Short justification rejected
  await assert.rejects(
    () => readAct({
      db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
      body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: ctx.targetId, purpose: 'EXTENSION_OR_EVENT_CERTIFICATION', justification: 'curto' } } }
    }),
    e => e.code === 'COMMAND_PAYLOAD_INVALID'
  );
  // Invalid purpose rejected
  await assert.rejects(
    () => readAct({
      db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
      body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: ctx.targetId, purpose: 'CURIOSITY', justification: 'Justificativa valida com mais de dez caracteres' } } }
    }),
    e => e.code === 'COMMAND_PAYLOAD_INVALID'
  );
  // Valid request returns ONLY RGA + metadata and creates immutable audit + counter
  const ok = await readAct({
    db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
    body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: ctx.targetId, purpose: 'EXTENSION_OR_EVENT_CERTIFICATION', justification: 'Emissao de certificado de atividade de extensao.' } } }
  });
  assert.equal(ok.result.ok, true);
  assert.equal(ok.result.data.schemaVersion, 'people-rga-detail-v1');
  assert.equal(ok.result.data.rga, '202511901001');
  assert.equal(ok.result.data.rgaPurged, false);
  assert.equal(ok.result.data.cpf, undefined);
  assert.equal(ok.result.data.phone, undefined);
  const audits = Object.entries(ctx.docs).filter(([k, v]) => k.startsWith('memberAudit/') && v.schemaVersion === 'member-rga-read-v1');
  assert.equal(audits.length, 1);
  assert.equal(audits[0][1].targetPersonId, ctx.targetId);
  assert.equal(audits[0][1].purpose, 'EXTENSION_OR_EVENT_CERTIFICATION');
  assert.equal(audits[0][1].result, 'ALLOWED');

  // Diretor de Comunicação CANNOT access /admin/pessoas/dados-cadastrais (Art. 10 § 1º)
  await assert.rejects(
    () => readAct({
      db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
      body: { action: 'actRead', request: { route: '/admin/pessoas/dados-cadastrais', params: { personId: ctx.targetId } } }
    }),
    e => e.code === 'ACCESS_REVOKED'
  );
});

test('Art. 10 § 3º: Mandate end immediately revokes directory & RGA access; policy contract rejects academicSummary/rga for non-DIRETORIA', async () => {
  const expired = setupArt10({ expiredFunction: true });
  await assert.rejects(
    () => readAct({
      db: expired.db, auth: expired.auth, appCheck: expired.appCheck, token: 't', appCheckToken: 'ac', origin: '',
      body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: expired.targetId, purpose: 'ACADEMIC_ACTIVITY_REGISTRATION', justification: 'Tentativa apos termino de mandato na diretoria.' } } }
    }),
    e => e.code === 'ACCESS_REVOKED'
  );

  // Contract rejects academicSummary or rga mask on ASSESSORIA policy
  const domain = createDomain(() => 'null');
  const badPolicy = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_BAD_ASSESSOR',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'AP_BAD',
    issuedAt: Timestamp.fromMillis(Date.now() - 1000),
    expiresAt: Timestamp.fromMillis(Date.now() + 86400000),
    proofKind: 'ROLE',
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'ASSESSOR_COMUNICACAO_1', group: 'ASSESSORIA', actorScope: 'COMUNICACAO' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES_1'], allowedResources: ['memberIdentities/PES_1'] },
    fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'academicSummary'] }
  };
  assert.throws(() => domain.run('(p)=>f4MemberAuthzContracts_().policy(p)', badPolicy));
});

test('Art. 10 Codex P2: RGA audit records the policy that actually authorizes the target person', async () => {
  const ctx = setupArt10();
  const otherId = 'PES_OTHER_STATIC';
  const staticPol = {
    ...ctx.docs['memberAuthzPolicies/POL_ART10_DIR'],
    id: 'POL_A_STATIC_FIRST',
    revision: 7,
    targets: {
      ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [],
      allowedPersons: [otherId], allowedResources: ['memberIdentities/' + otherId]
    }
  };
  ctx.docs['memberAuthzPolicies/POL_A_STATIC_FIRST'] = staticPol;
  ctx.docs['memberOperationalConfig/portal'].policyIds = ['POL_A_STATIC_FIRST', 'POL_ART10_DIR'];
  const ok = await readAct({
    db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
    body: { action: 'actRead', request: { route: '/admin/pessoas/rga', params: { personId: ctx.targetId, purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Conferencia de auditoria com multiplas politicas.' } } }
  });
  assert.equal(ok.result.ok, true);
  const audits = Object.entries(ctx.docs).filter(([k, v]) => k.startsWith('memberAudit/') && v.schemaVersion === 'member-rga-read-v1');
  assert.equal(audits.length, 1);
  assert.equal(audits[0][1].authorizationSource, 'POL_ART10_DIR');
  assert.equal(audits[0][1].authorizationRevision, 1);
});
