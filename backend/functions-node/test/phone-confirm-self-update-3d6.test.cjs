'use strict';

Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197',
  GEAPA_MEMBERS_ENABLED: 'true'
});

const test = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const { Timestamp } = require('firebase-admin/firestore');
const { encode, decode } = require('../src/firestore.cjs');
const { executeMember } = require('../src/member-executor.cjs');
const { seed } = require('./fixtures.cjs');
const E = require('../src/environment.cjs');

const op = label => crypto.createHash('sha256').update(label).digest('hex').slice(0, 32);

function makeMemoryDb(docs) {
  const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
  let writeSeq = 0;
  return {
    projectId: E.fence().projectId,
    doc: path => ({
      path,
      async get() {
        const v = docs[path];
        return { id: path.split('/').pop(), exists: v !== undefined, ref: { path }, updateTime: Timestamp.fromMillis(1700000000000 + writeSeq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
      }
    }),
    async getAll(...refs) {
      return refs.map(r => {
        const v = docs[r.path];
        return { id: r.path.split('/').pop(), exists: v !== undefined, ref: r, updateTime: Timestamp.fromMillis(1700000000000 + writeSeq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
      });
    },
    async runTransaction(fn) {
      const writes = [];
      const tx = {
        async get(target) {
          const p = target.path;
          const v = docs[p];
          return { id: p.split('/').pop(), exists: v !== undefined, ref: { path: p }, updateTime: Timestamp.fromMillis(1700000000000 + writeSeq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
        },
        async getAll(...refs) {
          return refs.map(r => {
            const v = docs[r.path];
            return { id: r.path.split('/').pop(), exists: v !== undefined, ref: r, updateTime: Timestamp.fromMillis(1700000000000 + writeSeq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
          });
        },
        set(ref, data) { writes.push({ op: 'set', path: ref.path, data: cloneDoc(data) }); },
        update(ref, data) { writes.push({ op: 'update', path: ref.path, data: cloneDoc(data) }); },
        delete(ref) { writes.push({ op: 'delete', path: ref.path }); }
      };
      const out = await fn(tx);
      writeSeq++;
      for (const w of writes) {
        if (w.op === 'delete') delete docs[w.path];
        else if (w.op === 'update') docs[w.path] = { ...(docs[w.path] || {}), ...w.data };
        else docs[w.path] = w.data;
      }
      return out;
    }
  };
}

function setupSelfPhoneConfirm({ expiredRoute = false, inactiveBinding = false } = {}) {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const now = Date.now();
  const uid = 'UID_SELF_PHONE';
  const pid = 'PES_SELF_PHONE';
  for (const k of Object.keys(docs)) {
    if (k.startsWith('coreDevAdmins/')) delete docs[k];
  }
  const { Timestamp: _t } = require('firebase-admin/firestore');
  docs['memberIdentities/' + pid] = {
    ...docs['memberIdentities/PES-000001'], id: pid, idPessoa: pid, displayName: 'Membro Telefone', active: true, technicalAccount: false
  };
  docs['memberLinks/LNK_SP'] = {
    ...docs['memberLinks/VINC-001'], id: 'LNK_SP', revision: 1, idPessoa: pid, type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null, exitDate: null
  };
  docs['memberPrivateProfiles/' + pid] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2', id: pid, idPessoa: pid, revision: 1, origin: 'M13_COMMAND',
    contactEmail: 'sp@example.invalid', phone: '+5565999991111', phoneConfirmationStatus: 'HISTORICAL_UNCONFIRMED', academicReference: ''
  };
  docs['memberAggregateHeads/' + pid] = {
    schemaVersion: 'm11-head-v1', id: pid, kind: 'PERSON', revision: 1,
    paths: ['memberIdentities/' + pid, 'memberLinks/LNK_SP', 'memberPrivateProfiles/' + pid]
  };
  docs['memberCurrentStates/' + pid] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: pid, state: 'MEMBRO_EFETIVO', blocked: false };
  docs['memberAuthzSubjects/' + pid] = { ...docs['memberAuthzSubjects/PES-000001'], idPessoa: pid, revision: 1, authzEpoch: 1, active: true };
  docs['memberAuthBindings/' + uid] = { ...docs['memberAuthBindings/CF_ADMIN'], id: uid, uid, idPessoa: pid, active: !inactiveBinding, bindingVersion: 1 };
  docs['portalUsers/' + uid] = { ...docs['portalUsers/CF_ADMIN'], uid, idPessoa: pid, active: !inactiveBinding, bindingVersion: 1, sourceRevision: 1 };
  const sp = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  docs['memberAuthzPolicies/' + sp.policyId] = {
    schemaVersion: 'member-authz-policy-v13', id: sp.policyId, revision: sp.policyRevision, active: true,
    origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'AP_SP',
    issuedAt: sp.issuedAt, expiresAt: sp.expiresAt,
    proofKind: 'SELF', capabilities: ['MEMBERS_SELF_READ'], actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: { MEMBERS_SELF_READ: sp.fieldMasks.MEMBERS_SELF_READ }
  };
  docs['memberAuthzPolicies/POL_SELF_UPDATE'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_SELF_UPDATE', revision: 1, active: true,
    origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'AP_SP',
    issuedAt: Timestamp.fromMillis(now - 86400000), expiresAt: Timestamp.fromMillis(now + 86400000 * 30),
    proofKind: 'SELF', capabilities: ['MEMBERS_SELF_UPDATE'], actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: { MEMBERS_SELF_UPDATE: ['phone', 'phoneConfirmationStatus', 'optionalCommunications'] }
  };
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1', revision: 1, enabled: true, approvalRef: 'AP_SP',
    commands: ['members.self.update'], policyIds: ['POL_SELF_UPDATE']
  };
  docs['memberExecutorScopes/SCOPE_SELF_DEV'] = {
    schemaVersion: 'member-executor-scope-v1', projectId: E.PROJECT, id: 'SCOPE_SELF_DEV',
    synthetic: true, personIds: [], approvalRefs: [], selfCurrentMembers: true, revision: 1
  };
  docs['memberExecutorControl/current'] = {
    schemaVersion: 'member-executor-control-v1', projectId: E.PROJECT, enabled: true,
    startsAt: now - 86400000, expiresAt: now + 86400000, actorUids: ['UID_ADMIN_TECH'],
    browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['app-1'] },
    mode: 'DEV_SCOPED_OPERATIONAL', scopeIds: ['SCOPE_SELF_DEV'], selfMembersEnabled: true, revision: 1
  };
  docs['commandExecutorRoutes/MEMBERS_SELF_UPDATE'] = {
    schemaVersion: 'member-executor-route-v1', projectId: E.PROJECT, routeId: 'MEMBERS_SELF_UPDATE',
    commandType: 'members.self.update', scopeId: 'SCOPE_SELF_DEV', executor: E.EXECUTOR,
    syntheticOnly: true, mode: 'DEV_SCOPED_OPERATIONAL',
    state: 'ACTIVE', revision: 1, epoch: 1, actorUids: ['UID_ADMIN_TECH'],
    operationIds: [], maxOperations: 50,
    startsAt: expiredRoute ? now - 7200000 : now - 3600000,
    expiresAt: expiredRoute ? now - 1000 : now + 3600000,
    selfMembersEnabled: true
  };
  const db = makeMemoryDb(docs);
  const auth = { async verifyIdToken() { const sec = Math.floor(now / 1000); const proj = E.fence().projectId; return { uid, sub: uid, aud: proj, iss: 'https://securetoken.google.com/' + proj, iat: sec - 10, auth_time: sec - 10, exp: sec + 3600, email_verified: true }; } };
  const appCheck = { async verifyToken() { return { appId: 'app-1' }; } };
  return { docs, db, auth, appCheck, uid, pid };
}

test('Meu Perfil -> Confirmar numero: full memberPrepare -> memberExecute confirms phone with zero auto opt-in and rejects stale/revoked', async () => {
  const ctx = setupSelfPhoneConfirm();
  const op1 = op('phone-confirm-1');
  const prep = await executeMember({
    db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
    body: {
      action: 'memberPrepare',
      request: {
        operationId: op1,
        route: '/meu-perfil/salvar',
        payload: { patch: { phoneConfirmationStatus: 'CONFIRMED' }, profileRevision: 1, personRevision: 1 }
      }
    }
  });
  assert.equal(prep.request.commandType, 'members.self.update');

  const exec = await executeMember({
    db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
    body: { action: 'memberExecute', request: prep.request }
  });
  assert.equal(exec.result.state, 'COMPLETED');

  const saved = ctx.docs['memberPrivateProfiles/' + ctx.pid];
  assert.equal(saved.phoneConfirmationStatus, 'CONFIRMED');
  assert.equal(typeof saved.phoneConfirmedAt, 'number');
  assert.equal(saved.revision, 2);
  // Zero auto opt-in for optional communications
  const comm = ctx.docs['memberCommunicationPreferences/' + ctx.pid];
  assert.equal(comm, undefined);
  // Zero real notification dispatch created for this phone confirmation operation
  const newOutboxDocs = Object.entries(ctx.docs).filter(([k]) => k.startsWith('jobOutbox/') && k !== 'jobOutbox/effect').map(([, v]) => v);
  assert.ok(newOutboxDocs.every(d => d.mode === 'DRY_RUN'));
  // Audit/receipt created
  assert.ok(ctx.docs['commandReceipts/' + op1]);

  // Stale profileRevision rejected
  await assert.rejects(
    () => executeMember({
      db: ctx.db, auth: ctx.auth, appCheck: ctx.appCheck, token: 't', appCheckToken: 'ac', origin: '',
      body: {
        action: 'memberPrepare',
        request: {
          operationId: op('phone-confirm-stale'),
          route: '/meu-perfil/salvar',
          payload: { patch: { phoneConfirmationStatus: 'CONFIRMED' }, profileRevision: 1, personRevision: 1 }
        }
      }
    }),
    e => e.code === 'REVISION_CONFLICT'
  );

  // Expired route window triggers ACCESS_REVOKED (root cause of DEV 403!)
  const exp = setupSelfPhoneConfirm({ expiredRoute: true });
  await assert.rejects(
    () => executeMember({
      db: exp.db, auth: exp.auth, appCheck: exp.appCheck, token: 't', appCheckToken: 'ac', origin: '',
      body: {
        action: 'memberPrepare',
        request: {
          operationId: op('phone-confirm-exp'),
          route: '/meu-perfil/salvar',
          payload: { patch: { phoneConfirmationStatus: 'CONFIRMED' }, profileRevision: 1, personRevision: 1 }
        }
      }
    }),
    e => e.code === 'ACCESS_REVOKED'
  );

  // Inactive binding triggers immediate denial
  const rev = setupSelfPhoneConfirm({ inactiveBinding: true });
  await assert.rejects(
    () => executeMember({
      db: rev.db, auth: rev.auth, appCheck: rev.appCheck, token: 't', appCheckToken: 'ac', origin: '',
      body: {
        action: 'memberPrepare',
        request: {
          operationId: op('phone-confirm-rev'),
          route: '/meu-perfil/salvar',
          payload: { patch: { phoneConfirmationStatus: 'CONFIRMED' }, profileRevision: 1, personRevision: 1 }
        }
      }
    }),
    e => ['PILOT_DISABLED', 'ACCESS_REVOKED'].includes(e.code)
  );
});
