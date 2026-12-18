'use strict';

const { test, after } = require('node:test');
const a = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');

const savedEnv = {};
const emuEnv = {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197',
  GEAPA_MEMBERS_ENABLED: 'true',
  GEAPA_ACT_READERS_ENABLED: 'true'
};
for (const [k, v] of Object.entries(emuEnv)) {
  savedEnv[k] = process.env[k];
  if (!process.env[k]) process.env[k] = v;
}
after(() => {
  for (const [k, v] of Object.entries(savedEnv)) {
    if (v === undefined) delete process.env[k];
    else process.env[k] = v;
  }
});

const { Timestamp } = require('firebase-admin/firestore');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { PROJECT, DEMO } = require('../src/environment.cjs');
const { bindingAdmin } = require('../src/member-binding-admin.cjs');
const {
  evaluateRetentionReadiness,
  runSyntheticPurge,
  planPayloadRedaction,
  planExpiredCommandRequests
} = require('../src/retention-prep.cjs');
const { seed } = require('./fixtures.cjs');

function op(label) {
  return crypto.createHash('sha256').update(label).digest('hex').slice(0, 32);
}

function makeMemoryDb(docs) {
  const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
  const deepEq = (x, y) => JSON.stringify(x) === JSON.stringify(y);
  function filterMatch(data, wheres) {
    return wheres.every(w => {
      if (w.op === '==' || w.op === 'EQUAL') {
        const val = data?.[w.field];
        return val === w.value || (val && w.value && typeof val === 'object' && deepEq(val, w.value));
      }
      return true;
    });
  }
  function makeQuery(collection, wheres = [], limitVal = 500, startAfterPath = null) {
    return {
      where(field, opName, value) { return makeQuery(collection, [...wheres, { field, op: opName, value }], limitVal, startAfterPath); },
      orderBy() { return makeQuery(collection, wheres, limitVal, startAfterPath); },
      startAfter(cursor) { return makeQuery(collection, wheres, limitVal, cursor?.ref?.path || cursor?.path || null); },
      limit(n) { return makeQuery(collection, wheres, n, startAfterPath); },
      async get() {
        const prefix = collection + '/';
        const matched = Object.entries(docs)
          .filter(([k]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/'))
          .sort(([aKey], [bKey]) => (aKey < bKey ? -1 : aKey > bKey ? 1 : 0))
          .filter(([k, v]) => v && filterMatch(v, wheres) && (!startAfterPath || k > startAfterPath))
          .slice(0, limitVal)
          .map(([k, v]) => ({ id: k.slice(prefix.length), ref: { path: k }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) }));
        return { docs: matched, size: matched.length, empty: matched.length === 0 };
      }
    };
  }
  return {
    projectId: DEMO || PROJECT,
    collection: col => makeQuery(col),
    doc: pathStr => ({
      path: pathStr,
      async get() {
        const v = docs[pathStr];
        return { exists: v !== undefined, ref: { path: pathStr }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
      }
    }),
    async getAll(...refs) {
      return refs.map(r => {
        const v = docs[r.path];
        return { exists: v !== undefined, ref: { path: r.path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
      });
    },
    async runTransaction(fn) {
      const staged = [];
      const tx = {
        get: async target => {
          if (target?.path) {
            const v = docs[target.path];
            return { exists: v !== undefined, ref: { path: target.path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
          }
          return target.get();
        },
        getAll: async (...refs) => refs.map(r => {
          const v = docs[r.path];
          return { exists: v !== undefined, ref: { path: r.path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
        }),
        set: (ref, data) => staged.push({ mode: 'set', path: ref.path, data: cloneDoc(data) }),
        update: (ref, data) => staged.push({ mode: 'update', path: ref.path, data: cloneDoc(data) }),
        delete: ref => staged.push({ mode: 'delete', path: ref.path })
      };
      const out = await fn(tx);
      for (const w of staged) {
        if (w.mode === 'delete') delete docs[w.path];
        else if (w.mode === 'update') docs[w.path] = { ...(docs[w.path] || {}), ...w.data };
        else docs[w.path] = w.data;
      }
      return out;
    }
  };
}

function setupRetentionFixture() {
  const s = seed();
  const docs = {};
  for (const [k, v] of Object.entries(s.docs)) {
    docs[k] = decode({ mapValue: v });
  }
  const now = s.now;
  const ts = ms => Timestamp.fromMillis(ms);

  docs['retentionPrepControl/current'] = {
    schemaVersion: 'retention-prep-control-v1',
    projectId: PROJECT,
    executor: 'SYNTHETIC_LOCAL',
    enabled: true,
    prodPurgeBlocked: true
  };
  docs['memberCourseCatalog/CRS_AGRO'] = {
    schemaVersion: 'member-course-catalog-v1',
    id: 'CRS_AGRO',
    revision: 1,
    active: true,
    name: 'Agronomia',
    institution: 'UFMT',
    campus: 'Sinop'
  };

  // EGRESSO ready for RGA & CPF purge
  const hashOf = v => crypto.createHash('sha256').update(JSON.stringify(v)).digest('hex');
  const cpfVal = '52998224725';
  const rgaVal = '202311101001';
  const emailVal = 'egresso.ret@example.invalid';
  const cpfClaim = 'memberIdentifierClaims/' + hashOf({ kind: 'CPF', value: cpfVal });
  const rgaClaim = 'memberIdentifierClaims/' + hashOf({ kind: 'RGA', value: rgaVal });
  const emailClaim = 'memberIdentifierClaims/' + hashOf({ kind: 'EMAIL', value: emailVal });

  docs['memberIdentities/PES_RET_OK'] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: 'PES_RET_OK',
    revision: 1,
    origin: 'SYNTHETIC_3D4',
    idPessoa: 'PES_RET_OK',
    institutionalCode: 'GEAPA-990701',
    displayName: 'Egresso Retencao Completo',
    technicalAccount: false,
    active: true
  };
  docs['memberPrivateProfiles/PES_RET_OK'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PES_RET_OK',
    revision: 1,
    origin: 'SYNTHETIC_3D4',
    idPessoa: 'PES_RET_OK',
    contactEmail: emailVal,
    academicReference: rgaVal,
    courseId: 'CRS_AGRO',
    entrySemester: '2023/1',
    entrySemesterSource: 'DECLARED'
  };
  docs['memberIdentifiers/ID_CPF_OK'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_CPF_OK', revision: 1, origin: 'SYNTHETIC_3D4', idPessoa: 'PES_RET_OK', kind: 'CPF', value: cpfVal, active: true };
  docs['memberIdentifiers/ID_RGA_OK'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_RGA_OK', revision: 1, origin: 'SYNTHETIC_3D4', idPessoa: 'PES_RET_OK', kind: 'RGA', value: rgaVal, active: true };
  docs['memberIdentifiers/ID_MAIL_OK'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_MAIL_OK', revision: 1, origin: 'SYNTHETIC_3D4', idPessoa: 'PES_RET_OK', kind: 'EMAIL', value: emailVal, active: true };
  docs[cpfClaim] = { idPessoa: 'PES_RET_OK', identifierId: 'ID_CPF_OK', kind: 'CPF', active: true };
  docs[rgaClaim] = { idPessoa: 'PES_RET_OK', identifierId: 'ID_RGA_OK', kind: 'RGA', active: true };
  docs[emailClaim] = { idPessoa: 'PES_RET_OK', identifierId: 'ID_MAIL_OK', kind: 'EMAIL', active: true };

  docs['memberLinks/L_RET_OK'] = { schemaVersion: 'm1-memberLinks-v1', id: 'L_RET_OK', revision: 1, origin: 'SYNTHETIC_3D4', idPessoa: 'PES_RET_OK', type: 'EGRESSO', startDate: '2026-06-01', endDate: null, exitDate: '2026-05-31' };
  docs['memberAggregateHeads/PES_RET_OK'] = {
    schemaVersion: 'm11-head-v1',
    id: 'PES_RET_OK',
    kind: 'PERSON',
    revision: 1,
    paths: [
      'memberIdentities/PES_RET_OK',
      'memberPrivateProfiles/PES_RET_OK',
      'memberIdentifiers/ID_CPF_OK',
      'memberIdentifiers/ID_RGA_OK',
      'memberIdentifiers/ID_MAIL_OK',
      'memberLinks/L_RET_OK'
    ]
  };
  const bindTpl = docs['memberAuthBindings/CF_ADMIN'];
  docs['memberAuthBindings/UID_RET_OK'] = { ...bindTpl, id: 'UID_RET_OK', uid: 'UID_RET_OK', idPessoa: 'PES_RET_OK', active: true, revision: 1, sourceRevision: 1, bindingVersion: 1, policyVersion: 1, createdAt: now, updatedAt: now };
  docs['portalReaderViews/UID_RET_OK/items/self'] = { schemaVersion: 'portal-reader-view-v1', viewId: 'self', data: { profile: { data: { profileDetails: { cpf: cpfVal, rga: rgaVal } } } } };

  // Admission approval digest (D1)
  const apDigest = crypto.createHash('sha256').update(JSON.stringify({ email: emailVal, rga: rgaVal })).digest('hex');
  docs['memberAdmissionApprovals/AP_REQ_1'] = { schemaVersion: 'm1-approval-v1', id: 'AP_REQ_1', personId: 'PES_RET_OK', active: false, revision: 1, registrationDigest: apDigest };
  docs['memberAdmissionApprovalIndexes/AP_' + apDigest.slice(0, 40)] = { personId: 'PES_RET_OK', registrationDigest: apDigest, approvalIds: ['AP_REQ_1'] };

  // EGRESSO missing materialized academic info (must stay BLOCKED_INCONCLUSIVE_ACADEMIC for RGA purge!)
  docs['memberIdentities/PES_RET_INC'] = { schemaVersion: 'm1-memberIdentities-v1', id: 'PES_RET_INC', revision: 1, origin: 'SYNTHETIC_3D4', idPessoa: 'PES_RET_INC', institutionalCode: 'GEAPA-990702', displayName: 'Egresso Sem Curso', technicalAccount: false, active: true };
  docs['memberPrivateProfiles/PES_RET_INC'] = { schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES_RET_INC', revision: 1, origin: 'SYNTHETIC_3D4', idPessoa: 'PES_RET_INC', contactEmail: 'inc@example.invalid', academicReference: '' };
  docs['memberIdentifiers/ID_RGA_INC'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_RGA_INC', revision: 1, origin: 'SYNTHETIC_3D4', idPessoa: 'PES_RET_INC', kind: 'RGA', value: '202211109999', active: true };
  docs['memberLinks/L_RET_INC'] = { schemaVersion: 'm1-memberLinks-v1', id: 'L_RET_INC', revision: 1, origin: 'SYNTHETIC_3D4', idPessoa: 'PES_RET_INC', type: 'EGRESSO', startDate: '2026-06-01', endDate: null, exitDate: '2026-05-31' };
  docs['memberAggregateHeads/PES_RET_INC'] = {
    schemaVersion: 'm11-head-v1',
    id: 'PES_RET_INC',
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/PES_RET_INC', 'memberPrivateProfiles/PES_RET_INC', 'memberIdentifiers/ID_RGA_INC', 'memberLinks/L_RET_INC']
  };

  return { docs, now, ts, cpfClaim, rgaClaim, emailClaim, apDigest };
}

test('3D.4 D1-D4, D6 & D9: academic independence check blocks incomplete RGA purge, synthetic purge removes CPF/RGA/claims/caches atomically, preserves RET-01, and suppresses backup re-introduction', async () => {
  const { docs, now, cpfClaim, rgaClaim, emailClaim, apDigest } = setupRetentionFixture();
  const db = makeMemoryDb(docs);

  // Inconclusive academic record MUST block RGA purge (never invent course/entrySemester)
  const incReadiness = await evaluateRetentionReadiness(db, 'PES_RET_INC', { now });
  a.equal(incReadiness.academic.status, 'BLOCKED_INCONCLUSIVE_ACADEMIC');
  a.ok(incReadiness.academic.missingFields.includes('courseId'));
  a.ok(incReadiness.academic.missingFields.includes('entrySemester'));
  await a.rejects(
    () => runSyntheticPurge(db, { personId: 'PES_RET_INC', operationId: op('purge-inc'), approvalRef: 'APR_RET_TEST', scopes: ['RGA'], now, certificationPending: false, activeHold: false, approvalIds: [] }),
    e => e.code === 'RETENTION_BLOCKED'
  );

  // Certification pending hold blocks CPF purge (RET-03) and missing positive confirmations block!
  const unverifiedReadiness = await evaluateRetentionReadiness(db, 'PES_RET_OK', { now });
  a.equal(unverifiedReadiness.cpf.status, 'BLOCKED');
  a.ok(unverifiedReadiness.cpf.blockers.includes('CERTIFICATION_STATUS_UNVERIFIED'));
  a.ok(unverifiedReadiness.cpf.blockers.includes('ADMIN_HOLD_STATUS_UNVERIFIED'));

  const heldReadiness = await evaluateRetentionReadiness(db, 'PES_RET_OK', { now, certificationPending: true, administrativeHoldClear: true });
  a.equal(heldReadiness.cpf.status, 'BLOCKED');
  a.ok(heldReadiness.cpf.blockers.includes('CERTIFICATION_PENDING'));

  // Ready EGRESSO executes synthetic purge cleanly across D1, D2, D3, D6, D9
  const purgeRes = await runSyntheticPurge(db, {
    personId: 'PES_RET_OK',
    operationId: op('purge-ok-1'),
    approvalRef: 'APR_RET_TEST',
    scopes: ['CPF', 'RGA'],
    now,
    certificationPending: false,
    certificationClear: true,
    activeHold: false,
    administrativeHoldClear: true,
    approvalIds: []
  });
  a.equal(purgeRes.status, 'SYNTHETIC_PURGE_APPLIED');

  // D1: Unsalted claim hashes & AP_ index physically deleted, registrationDigest redacted
  a.equal(docs[cpfClaim], undefined);
  a.equal(docs[rgaClaim], undefined);
  a.equal(docs[emailClaim].active, true);
  a.equal(docs['memberAdmissionApprovalIndexes/AP_' + apDigest.slice(0, 40)], undefined);
  a.equal(docs['memberAdmissionApprovals/AP_REQ_1'].registrationDigest, '0'.repeat(64));

  // D2 & D3: CPF/RGA deleted from memberIdentifiers & head.paths, academicReference cleared, course/entrySemester/RET-01 preserved!
  a.equal(docs['memberIdentifiers/ID_CPF_OK'], undefined);
  a.equal(docs['memberIdentifiers/ID_RGA_OK'], undefined);
  a.equal(docs['memberIdentifiers/ID_MAIL_OK'].value, 'egresso.ret@example.invalid');
  a.equal(docs['memberPrivateProfiles/PES_RET_OK'].academicReference, '');
  a.equal(docs['memberPrivateProfiles/PES_RET_OK'].courseId, 'CRS_AGRO');
  a.equal(docs['memberPrivateProfiles/PES_RET_OK'].entrySemester, '2023/1');
  a.equal(docs['memberIdentities/PES_RET_OK'].institutionalCode, 'GEAPA-990701');
  a.equal(docs['memberLinks/L_RET_OK'].id, 'L_RET_OK');
  a.equal(docs['memberAggregateHeads/PES_RET_OK'].revision, 2);
  a.equal(docs['memberAggregateHeads/PES_RET_OK'].paths.includes('memberIdentifiers/ID_CPF_OK'), false);

  // D6: Self cache invalidated and canonical projections rebuilt without CPF/RGA
  a.equal(docs['portalReaderViews/UID_RET_OK/items/self'], undefined);
  a.equal(docs['memberPortalProfiles/PES_RET_OK'].institutionalCode, 'GEAPA-990701');
  a.equal(docs['memberCurrentStates/PES_RET_OK'].state, 'EGRESSO');

  // D9: PII-free tombstones created, blocking correction re-hydration & handling backup PITR restore suppression
  const tombCpf = docs['memberPrivacyPurgeTombstones/PES_RET_OK_CPF'];
  const tombRga = docs['memberPrivacyPurgeTombstones/PES_RET_OK_RGA'];
  a.equal(tombCpf.schemaVersion, 'member-privacy-purge-tombstone-v1');
  a.equal(tombCpf.suppressReimport, true);
  a.equal(JSON.stringify(tombCpf).includes('52998224725'), false);
  a.equal(JSON.stringify(tombRga).includes('202311101001'), false);

  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] === undefined ? null : encode(docs[x.path]));
    return 'null';
  });
  // Profile correction attempting to re-submit CPF on purged EGRESSO is blocked by RETENTION_TOMBSTONE_ACTIVE
  a.throws(
    () => domain.run('(x)=>{const get=p=>{const v=JSON.parse(__io(JSON.stringify({kind:"get",path:p})));return v===null?undefined:f4Firestore_().decode(v);};return f4MemberProfileCorrections_().changes(get,{operationId:x.op,ownerUid:"UID_RET_OK",commandType:"members.self.update",target:{personId:"PES_RET_OK"},payload:{operation:"CORRECTION_REQUEST",action:"SUBMIT",requestId:x.op,field:"cpf",value:"52998224725",reason:"Tentativa de reidratacao"},decisionRef:null,evidenceRefs:[],expectedRevisions:[]},x.now);}', { op: op('rehydrate-cpf'), now }),
    /RETENTION_TOMBSTONE_ACTIVE/
  );

  // Simulate backup/PITR restoring old RGA document & academicReference; planPostRestoreSuppression catches and clears it
  docs['memberIdentifiers/ID_RGA_RESTORED'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID_RGA_RESTORED', revision: 1, origin: 'PITR_RESTORE', idPessoa: 'PES_RET_OK', kind: 'RGA', value: '202311101001', active: true };
  docs['memberAggregateHeads/PES_RET_OK'].paths.push('memberIdentifiers/ID_RGA_RESTORED');
  docs['memberPrivateProfiles/PES_RET_OK'].academicReference = '202311101001';
  const supPlan = JSON.parse(domain.run('(x)=>{const get=p=>{const v=JSON.parse(__io(JSON.stringify({kind:"get",path:p})));return v===null?undefined:f4Firestore_().decode(v);};return f4MemberRetentionPrep_().planPostRestoreSuppression(get,null,x);}', { personId: 'PES_RET_OK', operationId: op('post-restore'), now: now + 5000, approvalIds: [] }));
  a.equal(supPlan.needed, true);
  a.ok(supPlan.deletes.some(d => d.path === 'memberIdentifiers/ID_RGA_RESTORED'));
  a.ok(supPlan.sets.some(s => s.path === 'memberPrivateProfiles/PES_RET_OK' && s.data.academicReference === ''));
});

test('3D.4 D5 & D8: commandRequests collector honors RET-07 tombstones/leases, RET-05 redacts completed payloads preserving metadata, and D8 runtime silence verified', () => {
  const now = Date.UTC(2026, 11, 18, 12, 0, 0);
  const ts = ms => Timestamp.fromMillis(ms);
  const old = now - 100 * 86400000;

  const cmdPlan = planExpiredCommandRequests({
    commandRequests: [
      { operationId: op('cmd-eligible') },
      { operationId: op('cmd-no-tombstone') },
      { operationId: op('cmd-active-lease') },
      { operationId: op('cmd-not-expired') }
    ],
    commandLedgerByOp: {
      [op('cmd-eligible')]: { state: 'COMPLETED', commandType: 'members.self.update', requestPurgeAfter: ts(now - 1000) },
      [op('cmd-no-tombstone')]: { state: 'COMPLETED', commandType: 'members.self.update', requestPurgeAfter: ts(now - 1000) },
      [op('cmd-active-lease')]: { state: 'COMPLETED', commandType: 'members.self.update', requestPurgeAfter: ts(now - 1000) },
      [op('cmd-not-expired')]: { state: 'COMPLETED', commandType: 'members.self.update', requestPurgeAfter: ts(now + 86400000) }
    },
    commandTombstonesByOp: {
      [op('cmd-eligible')]: { operationId: op('cmd-eligible') },
      [op('cmd-active-lease')]: { operationId: op('cmd-active-lease') },
      [op('cmd-not-expired')]: { operationId: op('cmd-not-expired') }
    },
    activeLeasesByOp: { [op('cmd-active-lease')]: true },
    reconciliationByOp: {},
    transientDocs: [
      { path: 'memberPreparedIntents/' + op('intent-exp'), expiresAt: ts(now - 1) },
      { path: 'memberPreparedIntents/' + op('intent-live'), expiresAt: ts(now + 60000) }
    ]
  }, now);

  a.equal(cmdPlan.eligible.length, 2);
  a.ok(cmdPlan.eligible.some(e => e.path === 'commandRequests/' + op('cmd-eligible')));
  a.ok(cmdPlan.eligible.some(e => e.path === 'memberPreparedIntents/' + op('intent-exp')));
  a.equal(cmdPlan.skipped.length, 4);

  const redPlan = planPayloadRedaction({
    corrections: [{
      schemaVersion: 'member-profile-correction-v1',
      id: op('corr-1'),
      personId: 'PES_RET_OK',
      revision: 2,
      field: 'cpf',
      previousValue: '11122233344',
      proposedValue: '55566677788',
      baseValueHash: 'a'.repeat(64),
      status: 'APLICADA',
      createdAt: old - 1000,
      updatedAt: old,
      history: [{ operationId: op('corr-1'), actorUid: 'UID_DA', action: 'APPLY', at: old, reason: 'Aplicada' }]
    }],
    enrollments: [{
      id: 'ENR_1',
      personId: 'PES_RET_OK',
      revision: 3,
      status: 'COMPLETED',
      decidedAt: old,
      registration: { email: 'egresso@example.invalid', rga: '202311101001' },
      profile: { cpf: '11122233344', courseId: 'CRS_AGRO', entrySemester: '2023/1' },
      normAcknowledgement: { acknowledged: true, termVersion: '2026.1', at: old },
      imageManifestation: { state: 'GRANTED', termVersion: '2026.1', text: 'Autorizo', purpose: 'INSTITUCIONAL', at: old }
    }]
  }, op('ret-05-op'), now);

  a.equal(redPlan.writes.length, 2);
  const redactedCorr = redPlan.writes[0].data;
  const redactedEnr = redPlan.writes[1].data;
  a.equal(redactedCorr.schemaVersion, 'member-profile-correction-v2-redacted');
  a.equal(redactedCorr.previousValue, null);
  a.equal(redactedCorr.proposedValue, null);
  a.equal(redactedEnr.schemaVersion, 'member-enrollment-v2-redacted');
  a.equal(redactedEnr.registration, undefined);
  a.equal(redactedEnr.courseId, 'CRS_AGRO');
  a.equal(redactedEnr.normAcknowledgement.acknowledged, true);

  // D8 static guardrail: active .gs and src/*.cjs contain zero operational reads/writes of dead legacy collections
  const repoRoot = path.resolve(__dirname, '..', '..', '..');
  const activeDirs = ['members', path.join('activities', 'v2'), 'institutional', path.join('shared', 'core'), path.join('backend', 'functions-node', 'src')];
  for (const relDir of activeDirs) {
    const absDir = path.join(repoRoot, relDir);
    for (const file of fs.readdirSync(absDir)) {
      if (!file.endsWith('.gs') && !file.endsWith('.cjs')) continue;
      if (file === '119_member_retention_prep.gs') continue;
      const body = fs.readFileSync(path.join(absDir, file), 'utf8');
      for (const deadCol of ['activityPrivate/', 'presentationPrivate/', "collection('certificates')", '"certificates/']) {
        a.equal(body.includes(deadCol), false, `Unexpected D8 legacy reference ${deadCol} in ${relDir}/${file}`);
      }
    }
  }
});

test('3D.4 D7: EGRESSO without CPF/RGA links account via multi-signal challenge flow and rejects idPessoa/institutionalCode-only proof', async () => {
  const { docs, now, ts } = setupRetentionFixture();
  // Remove existing auth binding to simulate unlinked EGRESSO whose CPF & RGA were already purged
  delete docs['memberAuthBindings/UID_RET_OK'];
  delete docs['memberIdentifiers/ID_CPF_OK'];
  delete docs['memberIdentifiers/ID_RGA_OK'];
  docs['memberAggregateHeads/PES_RET_OK'].paths = docs['memberAggregateHeads/PES_RET_OK'].paths.filter(p => !p.includes('ID_CPF_OK') && !p.includes('ID_RGA_OK'));

  // Provision DIRETOR_ADMINISTRATIVO with MEMBERS_BINDING_MANAGE explicit grant
  const adminPid = 'PES_DA_BND';
  const adminUid = 'UID_DA_BND';
  const bindTpl = docs['memberAuthBindings/CF_ADMIN'];
  const subTpl = docs['memberAuthzSubjects/PES-000001'];
  const baseRole = docs['memberRoleCatalog/CARGO-001'];
  docs['memberRoleCatalog/DIRETOR_ADMINISTRATIVO'] = { ...baseRole, id: 'DIRETOR_ADMINISTRATIVO', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
  docs['memberIdentities/' + adminPid] = { schemaVersion: 'm1-memberIdentities-v1', id: adminPid, revision: 1, origin: 'SYNTHETIC_3D4', idPessoa: adminPid, displayName: 'DA Binding', technicalAccount: false, active: true };
  docs['memberLinks/L_' + adminPid] = { schemaVersion: 'm1-memberLinks-v1', id: 'L_' + adminPid, revision: 1, origin: 'SYNTHETIC_3D4', idPessoa: adminPid, type: 'MEMBRO_EFETIVO', startDate: '2026-01-01', endDate: null, exitDate: null };
  docs['memberFunctions/FN_' + adminPid] = { schemaVersion: 'm1-memberFunctions-v2', id: 'FN_' + adminPid, revision: 1, origin: 'SYNTHETIC_3D4', idPessoa: adminPid, idVinculo: 'L_' + adminPid, idCargo: 'DIRETOR_ADMINISTRATIVO', scopeKey: 'ADMINISTRACAO', idDiretoria: 'DIR-001', idTermo: 'TERM-001', startDate: '2026-01-01', endDatePlanned: '2026-12-31', endDateReal: null };
  docs['memberAggregateHeads/' + adminPid] = { schemaVersion: 'm11-head-v1', id: adminPid, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + adminPid, 'memberLinks/L_' + adminPid, 'memberFunctions/FN_' + adminPid] };
  docs['memberAuthBindings/' + adminUid] = { ...bindTpl, id: adminUid, uid: adminUid, idPessoa: adminPid, active: true, revision: 1, sourceRevision: 1, bindingVersion: 1, policyVersion: 1, createdAt: now, updatedAt: now };
  docs['portalUsers/' + adminUid] = { schemaVersion: 'portal-binding-v11', uid: adminUid, idPessoa: adminPid, active: true, bindingVersion: 1, sourceRevision: 1, policyVersion: 1, technicalAccount: false };
  docs['memberAuthzSubjects/' + adminPid] = { ...subTpl, idPessoa: adminPid, revision: 1, authzEpoch: 1, active: true, approvalRef: 'APR_BND', updatedAt: ts(now) };
  const tmpDom = createDomain(raw => {
    const q = JSON.parse(raw);
    return JSON.stringify(q.kind === 'get' && docs[q.path] !== undefined ? encode(docs[q.path]) : null);
  });
  const adminDerived = JSON.parse(tmpDom.run('(x)=>{const get=p=>{const v=JSON.parse(__io(JSON.stringify({kind:"get",path:p})));return v===null?undefined:f4Firestore_().decode(v);};const A=f4MemberAuthz_();const l=A.load(get,x.pid,f4MemberAuthority_().validate(get("memberAuthorityControl/MEMBERS")));return f4Firestore_().encode(l.M.derive(l.d,x.pid,1,x.now).state);}', { pid: adminPid, now }));
  docs['memberCurrentStates/' + adminPid] = { ...decode(adminDerived), technicalAccount: false };
  docs['memberExplicitGrants/GR_BND'] = {
    schemaVersion: 'member-explicit-grant-v13',
    id: 'GR_BND',
    revision: 1,
    active: true,
    origin: 'SYN_TEST',
    approvalRef: 'APR_BND',
    issuerRef: 'SYN_AUTHORITY',
    uid: adminUid,
    idPessoa: adminPid,
    bindingVersion: 1,
    subjectEpoch: 1,
    capabilities: ['MEMBERS_BINDING_MANAGE'],
    actorScopes: ['ADMINISTRACAO'],
    targets: { ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES_RET_OK'], allowedResources: [], commandScopes: ['ACCOUNT_BINDING', 'ACCOUNT_BINDING_CURRENT_MEMBERS'] },
    fieldMasks: { MEMBERS_BINDING_MANAGE: [] },
    issuedAt: ts(now - 10000),
    expiresAt: ts(now + 3600000),
    environment: 'DEV',
    runId: null
  };
  docs['memberBindingAdminControl/current'] = { schemaVersion: 'member-binding-admin-control-v1', projectId: PROJECT, revision: 1, enabled: true, grantIds: ['GR_BND'] };
  docs['memberExecutorControl/current'] = {
    schemaVersion: 'member-executor-control-v1',
    projectId: PROJECT,
    enabled: true,
    revision: 1,
    actorUids: [adminUid],
    scopeIds: ['SYN_BND_SCOPE'],
    startsAt: now - 1000,
    expiresAt: now + 3600000,
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  docs['memberExecutorScopes/SYN_BND_SCOPE'] = {
    schemaVersion: 'member-executor-scope-v1',
    id: 'SYN_BND_SCOPE',
    projectId: PROJECT,
    synthetic: true,
    revision: 1,
    personIds: ['PES_RET_OK'],
    approvalRefs: []
  };

  const db = makeMemoryDb(docs);
  const targetUid = 'UID_EG_NEW_GOOGLE';
  const targetEmail = 'egresso.ret@example.invalid';
  const auth = {
    verifyIdToken: async tok => {
      const iat = Math.floor(Date.now() / 1000) - 60;
      return {
        uid: tok,
        sub: tok,
        aud: DEMO,
        iss: 'https://securetoken.google.com/' + DEMO,
        iat,
        auth_time: iat,
        exp: iat + 3600,
        email: 'admin.bnd@example.invalid',
        email_verified: true,
        firebase: { sign_in_provider: 'google.com' }
      };
    },
    getUserByEmail: async email => ({ uid: targetUid, email, emailVerified: true, disabled: false, providerData: [{ providerId: 'google.com', email }] })
  };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const callBind = (action, request) => bindingAdmin({
    db, auth, appCheck, token: adminUid, appCheckToken: 'SYN_APP', origin: 'https://geapa-convergencia-dev.web.app',
    body: { action, request }
  });

  // 1. Rejects relying solely on idPessoa / institutionalCode
  await a.rejects(
    () => callBind('memberBindingChallengeIssue', {
      challengeId: 'CHG_BAD_1',
      personId: 'PES_RET_OK',
      email: targetEmail,
      reference: 'PRVREQ_1',
      signals: { displayName: 'Egresso Retencao Completo', secondaryType: 'INSTITUTIONAL_CODE', secondaryValue: 'GEAPA-990701' }
    }),
    e => e.code === 'BINDING_EVIDENCE_REQUIRED'
  );

  // 2. Rejects wrong secondary signal
  await a.rejects(
    () => callBind('memberBindingChallengeIssue', {
      challengeId: 'CHG_BAD_2',
      personId: 'PES_RET_OK',
      email: targetEmail,
      reference: 'PRVREQ_1',
      signals: { displayName: 'Egresso Retencao Completo', secondaryType: 'CANONICAL_EMAIL', secondaryValue: 'outro@example.invalid' }
    }),
    e => e.code === 'BINDING_EVIDENCE_REQUIRED'
  );

  // 3. Valid multi-signal issue creates salted challenge (no plaintext nonce persisted!)
  const issued = await callBind('memberBindingChallengeIssue', {
    challengeId: 'CHG_EG_1',
    personId: 'PES_RET_OK',
    email: targetEmail,
    reference: 'PRVREQ_1',
    signals: { displayName: 'Egresso Retencao Completo', secondaryType: 'CANONICAL_EMAIL', secondaryValue: targetEmail }
  });
  a.equal(issued.result.challengeId, 'CHG_EG_1');
  a.ok(/^[a-f0-9]{24}$/.test(issued.result.challengeCode));
  a.equal(JSON.stringify(docs['memberBindingChallenges/CHG_EG_1']).includes(issued.result.challengeCode), false);

  // 4. Verify rejects stale personRevision (A5) before accepting the matching revision
  const origRev = docs['memberAggregateHeads/PES_RET_OK'].revision;
  docs['memberAggregateHeads/PES_RET_OK'].revision = 99;
  await a.rejects(
    () => callBind('memberBindingVerify', {
      operationId: op('bind-eg-stale-rev'),
      personId: 'PES_RET_OK',
      email: targetEmail,
      evidence: {
        kind: 'EGRESSO_VERIFIED_RECOVERY',
        challengeId: 'CHG_EG_1',
        challengeCode: issued.result.challengeCode,
        reference: 'PRVREQ_1',
        identityConfirmed: true
      }
    }),
    e => e.code === 'REVISION_CONFLICT'
  );
  docs['memberAggregateHeads/PES_RET_OK'].revision = origRev;

  // Verify using challengeCode marks challenge used & writes memberBindingVerifications
  const opBind = op('bind-eg-recovery');
  const ver = await callBind('memberBindingVerify', {
    operationId: opBind,
    personId: 'PES_RET_OK',
    email: targetEmail,
    evidence: {
      kind: 'EGRESSO_VERIFIED_RECOVERY',
      challengeId: 'CHG_EG_1',
      challengeCode: issued.result.challengeCode,
      reference: 'PRVREQ_1',
      identityConfirmed: true
    }
  });
  a.equal(ver.result.email, targetEmail);
  a.equal(docs['memberBindingChallenges/CHG_EG_1'].used, true);
  a.equal(docs['memberBindingVerifications/' + opBind].evidence.kind, 'EGRESSO_VERIFIED_RECOVERY');

  // Retrying the SAME operationId succeeds idempotently even after challenge marked used
  const verReplay = await callBind('memberBindingVerify', {
    operationId: opBind,
    personId: 'PES_RET_OK',
    email: targetEmail,
    evidence: {
      kind: 'EGRESSO_VERIFIED_RECOVERY',
      challengeId: 'CHG_EG_1',
      challengeCode: issued.result.challengeCode,
      reference: 'PRVREQ_1',
      identityConfirmed: true
    }
  });
  a.equal(verReplay.result.operationId, opBind);

  // Reusing consumed single-use challenge under a DIFFERENT operationId fails closed
  await a.rejects(
    () => callBind('memberBindingVerify', {
      operationId: op('bind-eg-replay-ch'),
      personId: 'PES_RET_OK',
      email: targetEmail,
      evidence: {
        kind: 'EGRESSO_VERIFIED_RECOVERY',
        challengeId: 'CHG_EG_1',
        challengeCode: issued.result.challengeCode,
        reference: 'PRVREQ_1',
        identityConfirmed: true
      }
    }),
    e => e.code === 'BINDING_CHALLENGE_INVALID'
  );
});

test('retention collector classifies canonical TERMINAL leases and resolved active=false reconciliations cleanly', () => {
  const { isLeaseActive, isReconciliationActive } = require('../scripts/retention-command-collector.cjs');
  const now = Date.UTC(2026, 11, 18, 12, 0, 0);
  a.equal(isLeaseActive({ state: 'TERMINAL', deadline: now + 60000 }, now), false);
  a.equal(isLeaseActive({ state: 'CLAIMED', deadline: now + 60000 }, now), true);
  a.equal(isLeaseActive({ state: 'RECONCILIATION_REQUIRED', deadline: now - 60000 }, now), true);
  a.equal(isLeaseActive({ state: 'RELEASED', deadline: now - 1000 }, now), false);
  a.equal(isLeaseActive({ state: 'RELEASED', deadline: now + 60000 }, now), true);
  a.equal(isReconciliationActive({ active: false }), false);
  a.equal(isReconciliationActive({ active: true }), true);
});
