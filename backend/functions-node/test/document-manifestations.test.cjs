'use strict';
const { test, after } = require('node:test');
const a = require('node:assert/strict');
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
const { Firestore } = require('@google-cloud/firestore');
const { manageNorms } = require('../src/institutional-norms.cjs');
const { handleManifestations, enforceAccessGate } = require('../src/document-manifestations.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { handler } = require('../src/http.cjs');
const { PROJECT, DEMO, EXECUTOR } = require('../src/environment.cjs');
const { encode, decode } = require('../src/firestore.cjs');

const ORIGIN = 'https://geapa-convergencia-dev.web.app';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

function makePdf(tag) {
  const buf = Buffer.from(`%PDF-1.4\n% doc manifestation fixture ${tag}\n1 0 obj<<>>endobj\ntrailer<<>>\n%%EOF\n`, 'utf8');
  return { name: tag + '.pdf', mime: 'application/pdf', base64: buf.toString('base64'), sha256: sha(buf), origin: 'LOCAL_UPLOAD', caption: tag };
}

function memoryProvider() {
  const objects = new Map();
  return {
    objects,
    async inspect(p) {
      const item = objects.get(p.objectName);
      return item ? { outcome: 'CONFIRMED', sha256: item.sha256, versionId: item.versionId } : { outcome: 'MISSING' };
    },
    async initiate(p) { return { sessionUri: 'mem://' + p.objectName }; },
    async chunk(p, _uri, _offset, bytes) {
      objects.set(p.objectName, { bytes: Buffer.from(bytes), sha256: sha(bytes), versionId: '1' });
      return { outcome: 'CONFIRMED' };
    },
    async downloadRange(p, _v, start, end) {
      const item = objects.get(p.objectName);
      if (!item) throw Object.assign(Error('NOT_FOUND'), { code: 'NOT_FOUND' });
      return item.bytes.subarray(start, end);
    }
  };
}

function setupManifestationFixture(opts = {}) {
  const { seed } = require('./fixtures.cjs');
  const seeded = seed();
  const baseDocs = Object.fromEntries(Object.entries(seeded.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(baseDocs)) if (k.startsWith('coreDevAdmins/')) delete baseDocs[k];
  const now = opts.now ?? Date.parse('2026-12-16T14:00:00-04:00');
  const ts = ms => Timestamp.fromMillis(ms);
  const boardId = 'DIR-001';
  const termId = baseDocs['memberFunctions/VIG-001'].idTermo;
  const docs = {};
  for (const k of Object.keys(baseDocs)) {
    if (/^(memberAuthorityControl\/|memberGovernance|memberBoardHeads\/)/.test(k)) docs[k] = { ...baseDocs[k] };
  }
  docs['memberAuthorityControl/MEMBERS'] = { ...docs['memberAuthorityControl/MEMBERS'], selfReadPolicy: { ...docs['memberAuthorityControl/MEMBERS'].selfReadPolicy } };
  docs['memberGovernanceBoards/' + boardId] = { ...docs['memberGovernanceBoards/' + boardId], startDate: '2026-01-01', endDate: '2027-12-31' };
  docs['memberGovernanceTerms/' + termId] = { ...docs['memberGovernanceTerms/' + termId], startDate: '2026-01-01', endDate: '2027-12-31' };
  for (const k of Object.keys(docs)) if (k.startsWith('memberGovernanceBoardTerms/')) docs[k] = { ...docs[k], startDate: '2026-01-01', endDate: '2027-12-31' };
  const selfPolicy = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  selfPolicy.issuedAt = ts(now - 86400000); selfPolicy.expiresAt = ts(now + 30 * 86400000);
  docs['memberAuthorityControl/MEMBERS'].updatedAt = ts(now - 10000);
  docs['memberAuthzPolicies/' + selfPolicy.policyId] = {
    schemaVersion: 'member-authz-policy-v13', id: selfPolicy.policyId, revision: selfPolicy.policyRevision,
    active: true, origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN_SELF',
    issuedAt: selfPolicy.issuedAt, expiresAt: selfPolicy.expiresAt, proofKind: 'SELF',
    capabilities: ['MEMBERS_SELF_READ'], actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: ['memberCurrentStates/PES_MEM'], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: selfPolicy.fieldMasks
  };

  const roleTemplate = baseDocs['memberRoleCatalog/CARGO-001'];
  for (const [id, roleKey, group] of [
    ['ROLE_PRES', 'PRESIDENTE', 'DIRETORIA'],
    ['ROLE_ADMIN', 'DIRETOR_ADMINISTRATIVO', 'DIRETORIA']
  ]) {
    docs['memberRoleCatalog/' + id] = { ...roleTemplate, id, roleKey, group, active: true };
  }

  const idTpl = baseDocs['memberIdentities/PES-000001'];
  const linkTpl = baseDocs['memberLinks/VINC-001'];
  const subTpl = baseDocs['memberAuthzSubjects/PES-000001'];
  const bindTpl = baseDocs['memberAuthBindings/CF_ADMIN'];
  const stateTpl = baseDocs['memberCurrentStates/PES-000001'];
  const headTpl = baseDocs['memberAggregateHeads/PES-000001'];
  const fnTpl = baseDocs['memberFunctions/VIG-001'];

  function addPerson(pid, uid, state, roleSpec, extra = {}) {
    docs['memberIdentities/' + pid] = { ...idTpl, id: pid, idPessoa: pid, displayName: 'Pessoa ' + pid, active: true, technicalAccount: extra.technical === true };
    const lPath = 'memberLinks/V_' + pid;
    const fPath = roleSpec ? 'memberFunctions/F_' + pid : null;
    docs[lPath] = { ...linkTpl, id: 'V_' + pid, idPessoa: pid, type: state === 'EGRESSO' ? 'EGRESSO' : state === 'MEMBRO_EM_ESPERA' ? 'MEMBRO_EM_ESPERA' : 'MEMBRO_EFETIVO', startDate: '2026-01-01', endDate: null, revision: 1 };
    docs['memberAuthzSubjects/' + pid] = { ...subTpl, idPessoa: pid, active: true, authzEpoch: 1, updatedAt: ts(now - 10000) };
    docs['memberAuthBindings/' + uid] = { ...bindTpl, id: uid, uid, idPessoa: pid, active: true, bindingVersion: 1, createdAt: now - 20000, updatedAt: now - 10000 };
    docs['portalUsers/' + uid] = { schemaVersion: 'portal-binding-v11', uid, idPessoa: pid, active: true, bindingVersion: 1, sourceRevision: 1, policyVersion: 1, technicalAccount: extra.technical === true };
    docs['memberAggregateHeads/' + pid] = { ...headTpl, id: pid, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + pid, lPath, ...(fPath ? [fPath] : [])] };
    docs['memberCurrentStates/' + pid] = {
      ...stateTpl,
      idPessoa: pid,
      state,
      blocked: state === 'MEMBRO_EM_ESPERA',
      technicalAccount: extra.technical === true,
      asOf: ts(now - 5000),
      startsAt: ts(now - 5000),
      validUntil: ts(now + 30 * 86400000)
    };
    if (roleSpec) {
      const fid = 'F_' + pid;
      docs['memberFunctions/' + fid] = { ...fnTpl, id: fid, idVinculo: 'V_' + pid, idPessoa: pid, idCargo: roleSpec.id, idDiretoria: boardId, idTermo: termId, scopeKey: roleSpec.scope, startDate: '2026-01-01', endDatePlanned: '2027-12-31', endDateReal: null, revision: 1 };
      docs['memberCurrentFunctions/' + pid] = { schemaVersion: 'm1-functions-view-v1', idPessoa: pid, sourceRevision: 1, asOf: ts(now - 5000), validUntil: ts(now + 30 * 86400000), records: [{ idPessoa: pid, idVigencia: fid, idCargo: roleSpec.id, roleKey: roleSpec.roleKey, group: roleSpec.group, scopeKey: roleSpec.scope }] };
      if (roleSpec.group === 'DIRETORIA') {
        const dRec = { idPessoa: pid, idVigencia: fid, idCargo: roleSpec.id, idDiretoria: boardId, idTermo: termId, sourceRevision: 1 };
        docs['memberCurrentDirectors/' + pid] = { schemaVersion: 'm1-directors-view-v1', idPessoa: pid, sourceRevision: 1, asOf: ts(now - 5000), validUntil: ts(now + 30 * 86400000), records: [dRec] };
        docs['memberCurrentDirectors/' + pid + '/index/current'] = { schemaVersion: 'member-function-index-v12', idPessoa: pid, kind: 'memberCurrentDirectors', ids: [fid], sourceRevision: 1, asOf: ts(now - 5000), validUntil: ts(now + 30 * 86400000) };
      }
    }
    if (extra.collaborator) {
      docs['memberInstitutionalRelations/' + pid] = {
        schemaVersion: 'people-relations-v1',
        idPessoa: pid,
        revision: 1,
        approvalRef: 'SYN_REL',
        records: [{ id: 'REL_' + pid, type: 'PROFESSOR', label: 'Docente colaborador', sourceRef: 'SYN_REL', startDate: '2026-01-01', endDate: null }]
      };
    }
  }

  addPerson('PES_ADMIN', 'UID_ADMIN', 'MEMBRO_EFETIVO', { id: 'ROLE_ADMIN', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', scope: 'ADMINISTRACAO' });
  addPerson('PES_PRES', 'UID_PRES', 'MEMBRO_EFETIVO', { id: 'ROLE_PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA', scope: 'PRESIDENCIA' });
  addPerson('PES_MEM', 'UID_MEM', 'MEMBRO_EFETIVO', null);
  addPerson('PES_EG', 'UID_EG', 'EGRESSO', null);
  addPerson('PES_COL', 'UID_COL', 'MEMBRO_EFETIVO', null, { collaborator: true });
  docs['memberEnrollmentSessions/UID_CAND'] = { schemaVersion: 'member-enrollment-session-v1', uid: 'UID_CAND', personId: 'PES_CAND', environment: 'DEV', projectId: PROJECT };

  const normPolicies = [];
  for (const [roleKey, scope, cap, pid] of [
    ['DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'INSTITUTIONAL_NORM_MANAGE', 'POL_NORM_ADMIN'],
    ['PRESIDENTE', 'PRESIDENCIA', 'INSTITUTIONAL_NORM_MANAGE', 'POL_NORM_PRES']
  ]) {
    normPolicies.push(pid);
    docs['memberAuthzPolicies/' + pid] = {
      schemaVersion: 'member-authz-policy-v13', id: pid, revision: 1, active: true,
      origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN_3C',
      issuedAt: ts(now - 86400000), expiresAt: ts(now + 30 * 86400000),
      proofKind: 'ROLE', capabilities: [cap],
      actorSelector: { kind: 'ROLE', roleKey, group: 'DIRETORIA', actorScope: scope },
      targets: { ownPerson: false, allowedTargetScopes: [scope], allowedBoards: [boardId], allowedRoles: [roleKey === 'PRESIDENTE' ? 'ROLE_PRES' : 'ROLE_ADMIN'], allowedPersons: [roleKey === 'PRESIDENTE' ? 'PES_PRES' : 'PES_ADMIN'], allowedResources: ['institutionalNormUpdates/current'] },
      fieldMasks: { [cap]: ['norms'] }
    };
  }
  docs['memberAuthzPolicies/POL_DIR_ADMIN'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_DIR_ADMIN', revision: 1, active: true,
    origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN_3C',
    issuedAt: ts(now - 86400000), expiresAt: ts(now + 30 * 86400000),
    proofKind: 'ROLE', capabilities: ['INSTITUTIONAL_DIRECTORY_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: [boardId], allowedRoles: ['ROLE_ADMIN'], allowedPersons: ['PES_ADMIN'], allowedResources: ['institutionalDirectory/norms', 'institutionalDirectory/governance'] },
    fieldMasks: { INSTITUTIONAL_DIRECTORY_READ: ['summary', 'fields', 'canonical'] }
  };
  docs['institutionalDirectoryControl/current'] = {
    schemaVersion: 'institutional-directory-control-v1', enabled: true, revision: 1, policyIds: ['POL_DIR_ADMIN']
  };
  docs['institutionalDirectory/norms'] = { schemaVersion: 'institutional-directory-v1', id: 'norms', section: 'norms', nature: 'DOCUMENTARY_ONLY', sourceHash: '0'.repeat(64), revision: 1, records: [] };
  docs['institutionalNormUpdateControl/current'] = {
    schemaVersion: 'institutional-norm-update-control-v1', projectId: PROJECT, executor: EXECUTOR,
    commandType: 'institutional.norm.manage',
    enabled: true, documentFilesEnabled: true, publicProjectionEnabled: true,
    autoPublicationEnabled: true, memberNotificationsEnabled: true, memberNoticePersonIds: ['PES_MEM'],
    epoch: 1, revision: 1, conferenceBusinessDays: 3, holidays: [], boardIds: [boardId],
    actorUids: ['UID_ADMIN', 'UID_PRES'], policyIds: normPolicies,
    browserEnabled: true, startsAt: now - 86400000, expiresAt: now + 30 * 86400000,
    rateLimit: { windowMs: 3600000, maxAdmissions: 40 }, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  docs['institutionalNormInstruments/index'] = { schemaVersion: 'institutional-norm-instrument-index-v1', revision: 1, instrumentIds: [], updateIds: [] };
  docs['portalReaderControl/current'] = { schemaVersion: 'portal-reader-control-v1', enabled: true, operationalWrites: true, generation: 1, startsAt: now - 86400000, expiresAt: now + 30 * 86400000 };
  const realNow = Math.max(now, Date.now());
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: '', executor: EXECUTOR,
    enabled: true, mode: 'DEV_READERS_OPERATIONAL', selfMembersEnabled: true,
    revision: 1, epoch: 1, readModelCommands: ['ACTIVITY_SAVE'],
    actorUids: ['UID_ADMIN', 'UID_PRES', 'UID_MEM', 'UID_EG'], policyIds: ['POL_DIR_ADMIN'],
    browserEnabled: true, startsAt: realNow - 86400000, expiresAt: realNow + 30 * 86400000,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    specializedReaders: {
      enabled: true,
      actorUids: ['UID_ADMIN', 'UID_PRES', 'UID_MEM', 'UID_EG'],
      routes: ['/admin/gestao-institucional', '/members/operational-context', '/meu-vinculo/notificacoes', '/meu-vinculo/opcoes', '/v2/minha-frequencia', '/admin/membros']
    }
  };
  docs['institutionalManifestationControl/current'] = {
    schemaVersion: 'institutional-manifestation-control-v1',
    projectId: PROJECT, executor: EXECUTOR,
    enabled: opts.enabled !== false,
    blockingEnforced: opts.blockingEnforced === true,
    browserEnabled: true,
    revision: 1,
    rateLimit: { windowMs: 3600000, maxAdmissions: 40 },
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-config-v1',
    policyIds: Array.from({ length: 14 }, (_, i) => 'POL_EXIST_' + i)
  };
  return { docs, now, ts, boardId, provider: memoryProvider(), policyIdsBefore: docs['memberOperationalConfig/portal'].policyIds.length };
}

function makeMemoryDb(docs) {
  const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
  function filterMatch(data, wheres) {
    return wheres.every(w => {
      if (w.op === '==' || w.op === 'EQUAL') return data?.[w.field] === w.value;
      return true;
    });
  }
  function makeQuery(collection, wheres = [], limitVal = 500, startAfterPath = null) {
    return {
      where(field, op, value) { return makeQuery(collection, [...wheres, { field, op, value }], limitVal, startAfterPath); },
      orderBy() { return makeQuery(collection, wheres, limitVal, startAfterPath); },
      startAfter(cursor) { return makeQuery(collection, wheres, limitVal, cursor?.ref?.path || (typeof cursor === 'string' ? `${collection}/${cursor}` : null)); },
      limit(n) { return makeQuery(collection, wheres, n, startAfterPath); },
      async get() {
        const prefix = collection + '/';
        const matched = Object.entries(docs)
          .filter(([k]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/'))
          .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
          .filter(([k, v]) => v && filterMatch(v, wheres) && (!startAfterPath || k > startAfterPath))
          .slice(0, limitVal)
          .map(([k, v]) => ({
            id: k.slice(prefix.length),
            ref: { path: k },
            data: () => cloneDoc(v),
            updateTime: Timestamp.fromMillis(1000)
          }));
        return { docs: matched, size: matched.length, empty: matched.length === 0 };
      }
    };
  }
  const db = {
    projectId: DEMO,
    collection: col => makeQuery(col),
    doc: path => ({
      path,
      async get() {
        const v = docs[path];
        return { exists: !!v, ref: { path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
      }
    }),
    async getAll(...refs) {
      return Promise.all(refs.map(r => r.get()));
    },
    async runTransaction(fn) {
      const staged = new Map();
      const deleted = new Set();
      const tx = {
        get: async target => {
          if (target?.path) {
            if (deleted.has(target.path)) return { exists: false, ref: target, data: () => undefined, updateTime: Timestamp.fromMillis(1000) };
            const val = staged.has(target.path) ? staged.get(target.path) : docs[target.path];
            return { exists: !!val, ref: target, data: () => cloneDoc(val), updateTime: Timestamp.fromMillis(1000) };
          }
          return target.get();
        },
        getAll: async (...refs) => Promise.all(refs.map(r => tx.get(r))),
        set: (ref, data) => { deleted.delete(ref.path); staged.set(ref.path, cloneDoc(data)); },
        update: (ref, data) => { staged.set(ref.path, cloneDoc({ ...(docs[ref.path] || {}), ...data })); },
        delete: ref => { staged.delete(ref.path); deleted.add(ref.path); }
      };
      const out = await fn(tx);
      for (const p of deleted) delete docs[p];
      for (const [p, v] of staged) docs[p] = v;
      return out;
    }
  };
  return db;
}

const makeAuth = uid => ({
  verifyIdToken: async () => {
    const t = Math.floor(Date.now() / 1000);
    return { uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, exp: t + 3600, iat: t - 10, auth_time: t - 10 };
  }
});
const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };

async function execDoc(db, uid, input, now, provider) {
  const opId = crypto.randomUUID().replaceAll('-', '');
  const auth = makeAuth(uid, now);
  const prev = await manageNorms({ db, auth, appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'institutionalNormPreview', request: { operationId: opId, input } }, hooks: { clock: () => now, pdfProvider: provider } });
  const exec = await manageNorms({ db, auth, appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'institutionalNormExecute', request: prev.result.request }, hooks: { clock: () => now, pdfProvider: provider } });
  return exec.result;
}

const sc = (heading, body) => ({
  schemaVersion: 'institutional-doc-content-v1',
  format: 'SECTIONS_V1',
  sections: [{ id: 'sec-1', heading, body }]
});

test('3C Contract & Lifecycle: inert mode, multi-audience applicability, editorial-vs-material, future effectiveFrom, batch recording, idempotency, impersonation defense, defer/decline, revoke, concurrency conflict, proportional gate & automatic restore', async () => {
  // 14. Comportamento com mecanismo integralmente desativado (controle ausente / enabled: false)
  {
    const f = setupManifestationFixture({ enabled: false, blockingEnforced: false });
    const db = makeMemoryDb(f.docs);
    const res = await handleManifestations({
      db, auth: makeAuth('UID_MEM', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
      body: { action: 'documentManifestationStatus', request: {} },
      hooks: { clock: () => f.now }
    });
    a.equal(res.result.enabled, false);
    a.equal(res.result.blockingEnforced, false);
    a.deepEqual(res.result.pending, []);
    a.equal(res.result.restrictions.blocked, false);
    await a.rejects(handleManifestations({
      db, auth: makeAuth('UID_MEM', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
      body: { action: 'documentManifestationRecord', request: { operationId: 'a'.repeat(32), items: [{ instrumentId: 'X', versionId: 'Y', versionBindingKey: 'b'.repeat(64), decision: 'CONFIRM' }] } },
      hooks: { clock: () => f.now }
    }), /PILOT_DISABLED/);
  }

  // Main lifecycle fixture
  const f = setupManifestationFixture({ enabled: true, blockingEnforced: true });
  const db = makeMemoryDb(f.docs);

  // 15. blockingEnforced: true rejected on PRIVACIDADE (ACKNOWLEDGMENT) and SPECIFIC_CONSENT, allowed ONLY on POLICY + TERMOS_DE_USO + ACCEPTANCE
  await a.rejects(execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_PRIV_BAD',
    documentCategory: 'POLICY', documentSubtype: 'POLITICA_PRIVACIDADE', code: 'PRIV-BAD',
    title: 'Política de Privacidade Bloqueante Indevida', description: 'Teste negativa blockingEnforced.',
    accessLevel: 'PUBLIC', publicOrder: 1, canonicalFormat: 'STRUCTURED_TEXT',
    manifestationConfig: { mode: 'ACKNOWLEDGMENT', targetAudiences: ['ACTIVE_MEMBER'], blockingEnforced: true }
  }, f.now, f.provider), /COMMAND_PAYLOAD_INVALID/);

  // Publish 3 real-shaped synthetic documents: Terms (blocking ACCEPTANCE), Privacy (non-blocking ACKNOWLEDGMENT), Consent (revokable SPECIFIC_CONSENT) + 1 future-dated Policy
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_TERMOS_SYN',
    documentCategory: 'POLICY', documentSubtype: 'TERMOS_DE_USO', code: 'TERMOS-SYN',
    title: 'Termos de Uso Sintéticos', description: 'Regras sintéticas de uso.',
    accessLevel: 'PUBLIC', publicOrder: 10, canonicalFormat: 'STRUCTURED_TEXT', publicSlug: 'termos-syn',
    manifestationConfig: { mode: 'ACCEPTANCE', targetAudiences: ['ACTIVE_MEMBER', 'EGRESSO', 'CANDIDATE', 'BOARD', 'COLLABORATOR', 'ALL_AUTHENTICATED'], blockingEnforced: true },
    initialDraft: { summary: 'Publicação inicial sintética dos Termos de Uso.', approvalReference: 'ATA-3C-01', effectiveFrom: '2026-12-16', structuredContent: sc('1. Termos', 'Texto v1.0.') }
  }, f.now + 100, f.provider);
  const pubTermV1 = await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_TERMOS_SYN', expectedInstrumentRevision: 1 }, f.now + 200, f.provider);

  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_PRIV_SYN',
    documentCategory: 'POLICY', documentSubtype: 'POLITICA_PRIVACIDADE', code: 'PRIV-SYN',
    title: 'Política de Privacidade Sintética', description: 'Transparência sobre dados pessoais.',
    accessLevel: 'PUBLIC', publicOrder: 11, canonicalFormat: 'STRUCTURED_TEXT', publicSlug: 'privacidade-syn',
    manifestationConfig: { mode: 'ACKNOWLEDGMENT', targetAudiences: ['ACTIVE_MEMBER', 'EGRESSO', 'CANDIDATE'], blockingEnforced: false },
    initialDraft: { summary: 'Publicação inicial sintética de Privacidade.', approvalReference: 'ATA-3C-02', effectiveFrom: '2026-12-16', structuredContent: sc('1. Dados', 'Ciência não é consentimento.') }
  }, f.now + 300, f.provider);
  const pubPrivV1 = await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_PRIV_SYN', expectedInstrumentRevision: 1 }, f.now + 400, f.provider);

  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_CONSENT_SYN',
    documentCategory: 'POLICY', documentSubtype: 'POLITICA_COOKIES', code: 'CONSENT-SYN',
    title: 'Autorização Opcional Sintética', description: 'Finalidade específica sintética.',
    accessLevel: 'MEMBERS_ONLY', publicOrder: 12, canonicalFormat: 'STRUCTURED_TEXT',
    manifestationConfig: { mode: 'SPECIFIC_CONSENT', targetAudiences: ['ACTIVE_MEMBER', 'EGRESSO'], blockingEnforced: false, purposeId: 'PURP_SYN_DIVULGACAO', purposeSummary: 'Divulgação facultativa de atividades acadêmicas.' },
    initialDraft: { summary: 'Autorização facultativa sintética.', approvalReference: 'ATA-3C-03', effectiveFrom: '2026-12-16', structuredContent: sc('1. Finalidade', 'Participação estritamente opcional.') }
  }, f.now + 500, f.provider);
  const pubConsentV1 = await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_CONSENT_SYN', expectedInstrumentRevision: 1 }, f.now + 600, f.provider);

  // 5. Documento com vigência futura NÃO deve gerar pendência antecipada
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_FUTURO_SYN',
    documentCategory: 'POLICY', documentSubtype: 'POLITICA_RETENCAO_DESCARTE', code: 'FUT-SYN',
    title: 'Política Futura Sintética', description: 'Entra em vigor no futuro.',
    accessLevel: 'MEMBERS_ONLY', publicOrder: 13, canonicalFormat: 'STRUCTURED_TEXT',
    manifestationConfig: { mode: 'ACKNOWLEDGMENT', targetAudiences: ['ACTIVE_MEMBER'], blockingEnforced: false },
    initialDraft: { summary: 'Publicação com vigência futura.', approvalReference: 'ATA-3C-04', effectiveFrom: '2099-01-01', structuredContent: sc('1. Futuro', 'Ainda não vigente.') }
  }, f.now + 700, f.provider);
  await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_FUTURO_SYN', expectedInstrumentRevision: 1 }, f.now + 800, f.provider);

  // 1. Primeiro acesso: ACTIVE_MEMBER, EGRESSO, CANDIDATE, COLLABORATOR, unlinked ALL_AUTHENTICATED
  const memStatus = (await handleManifestations({ db, auth: makeAuth('UID_MEM', f.now + 900), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'documentManifestationStatus', request: {} }, hooks: { clock: () => f.now + 900 } })).result;
  a.deepEqual(memStatus.pending.map(p => p.instrumentId).sort(), ['DOC_CONSENT_SYN', 'DOC_PRIV_SYN', 'DOC_TERMOS_SYN']);
  a.equal(memStatus.restrictions.blocked, true);

  const egStatus = (await handleManifestations({ db, auth: makeAuth('UID_EG', f.now + 900), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'documentManifestationStatus', request: {} }, hooks: { clock: () => f.now + 900 } })).result;
  a.deepEqual(egStatus.pending.map(p => p.instrumentId).sort(), ['DOC_CONSENT_SYN', 'DOC_PRIV_SYN', 'DOC_TERMOS_SYN']);

  const candStatus = (await handleManifestations({ db, auth: makeAuth('UID_CAND', f.now + 900), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'documentManifestationStatus', request: {} }, hooks: { clock: () => f.now + 900 } })).result;
  a.deepEqual(candStatus.pending.map(p => p.instrumentId).sort(), ['DOC_PRIV_SYN', 'DOC_TERMOS_SYN']);

  const unlinkedStatus = (await handleManifestations({ db, auth: makeAuth('UID_OUTSIDER', f.now + 900), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'documentManifestationStatus', request: {} }, hooks: { clock: () => f.now + 900 } })).result;
  a.deepEqual(unlinkedStatus.pending.map(p => p.instrumentId), ['DOC_TERMOS_SYN']);

  // 12. Proportional gate checks (inclusive direct API calls):
  // Non-essential route MUST fail with HTTP 422 / DOCUMENT_MANIFESTATION_REQUIRED
  await a.rejects(
    enforceAccessGate({ db, auth: makeAuth('UID_MEM', f.now + 950), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'actRead', request: { route: '/admin/membros', params: {} } }, hooks: { clock: () => f.now + 950 } }),
    /DOCUMENT_MANIFESTATION_REQUIRED/
  );
  // HTTP handler status mapping for DOCUMENT_MANIFESTATION_REQUIRED -> 422
  {
    const resObj = { statusCode: 0, headers: {}, body: null, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } };
    await handler({
      runtime: async () => ({ db, auth: makeAuth('UID_MEM', f.now + 950), appCheck }),
      actions: ['actRead'],
      execute: opts => enforceAccessGate(opts)
    })({ method: 'POST', headers: { origin: ORIGIN, authorization: 'Bearer tok', 'x-firebase-appcheck': 'syn', 'content-type': 'application/json' }, body: { action: 'actRead', request: { route: '/admin/membros', params: {} } } }, resObj);
    a.equal(resObj.statusCode, 422);
    a.equal(resObj.body.error.code, 'DOCUMENT_MANIFESTATION_REQUIRED');
  }
  // Essential LGPD/SELF/attendance/justification/presentation/exit routes & real client payloads MUST NOT be blocked!
  for (const allowedCall of [
    { action: 'actRead', request: { route: '/members/own', params: {} } },
    { action: 'actRead', request: { route: '/v2/minha-frequencia', params: {} } },
    { action: 'actRead', request: { route: '/meu-vinculo/acompanhamento', params: {} } },
    { action: 'memberPrepare', request: { operationId: 'e'.repeat(32), route: '/meu-perfil/salvar', payload: {} } },
    { action: 'memberPrepare', request: { operationId: 'e'.repeat(32), route: '/meu-perfil/correcoes/solicitar', payload: {} } },
    { action: 'memberPrepare', request: { operationId: 'e'.repeat(32), route: '/meu-vinculo/solicitar-desligamento', payload: {} } },
    { action: 'memberPrepare', request: { operationId: 'e'.repeat(32), route: '/meu-vinculo/solicitacoes/acao', payload: { action: 'CANCEL_SELF' } } },
    { action: 'memberExecute', request: { commandType: 'members.profile.correct' } },
    { action: 'memberExecute', request: { commandType: 'members.membership.voluntaryExit' } },
    { action: 'flowPortalPrepare', request: { operationId: 'e'.repeat(32), route: '/v2/justificativas/enviar', payload: {} } },
    { action: 'flowPortalPrepare', request: { operationId: 'e'.repeat(32), route: '/v2/apresentacoes/material/submeter', payload: {} } },
    { action: 'flowRoute', request: { route: '/v2/justificativas/enviar' } },
    { action: 'flowRoute', request: { route: '/v2/apresentacoes/material/submeter' } },
    { action: 'execute', request: { commandType: 'ACT.ATTENDANCE_JUSTIFICATION_REQUEST' } },
    { action: 'execute', request: { commandType: 'ACT.ARTIFACT_UPLOAD_REQUEST' } },
    { action: 'execute', request: { commandType: 'ACT.MATERIAL_SUBMIT' } },
    { action: 'execute', request: { commandType: 'ACT.MATERIAL_CORRECTION_SUBMIT' } },
    { action: 'storageNotice', request: { operationId: 'e'.repeat(32) } },
    { action: 'workspaceDownload', request: { route: '/v2/justificativas/documento/arquivo' } },
    { action: 'workspaceDownload', request: { route: '/v2/apresentacoes/material/arquivo' } }
  ]) {
    await enforceAccessGate({ db, auth: makeAuth('UID_MEM', f.now + 950), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: allowedCall, hooks: { clock: () => f.now + 950 } });
  }
  // Admin vinculation action on shared route must still be blocked when Termos pending
  await a.rejects(
    enforceAccessGate({ db, auth: makeAuth('UID_MEM', f.now + 950), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'memberPrepare', request: { operationId: 'e'.repeat(32), route: '/admin/solicitacoes-vinculo/acao', payload: { action: 'APPROVE' } } }, hooks: { clock: () => f.now + 950 } }),
    /DOCUMENT_MANIFESTATION_REQUIRED/
  );

  // 7. Tentativa de registrar manifestação em nome de terceiro deve ser rejeitada
  const termDoc = memStatus.activeDocuments.find(d => d.instrumentId === 'DOC_TERMOS_SYN');
  const privDoc = memStatus.activeDocuments.find(d => d.instrumentId === 'DOC_PRIV_SYN');
  const consentDoc = memStatus.activeDocuments.find(d => d.instrumentId === 'DOC_CONSENT_SYN');
  await a.rejects(handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 1000), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationRecord', request: { operationId: 'b'.repeat(32), subjectId: 'PES_ADMIN', items: [{ instrumentId: 'DOC_TERMOS_SYN', versionId: termDoc.versionId, versionBindingKey: termDoc.versionBindingKey, decision: 'CONFIRM' }] } },
    hooks: { clock: () => f.now + 1000 }
  }), /SELF_REQUIRED/);
  await a.rejects(handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 1000), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationRecord', request: { operationId: 'c'.repeat(32), personId: 'PES_ADMIN', items: [{ instrumentId: 'DOC_TERMOS_SYN', versionId: termDoc.versionId, versionBindingKey: termDoc.versionBindingKey, decision: 'CONFIRM' }] } },
    hooks: { clock: () => f.now + 1000 }
  }), /SELF_REQUIRED/);

  // 8. Recusa e adiamento sem registrar aceite fictício
  const deferOp = 'd'.repeat(32);
  const deferRes = (await handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 1100), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationRecord', request: { operationId: deferOp, items: [{ instrumentId: 'DOC_TERMOS_SYN', versionId: termDoc.versionId, versionBindingKey: termDoc.versionBindingKey, decision: 'DEFER' }, { instrumentId: 'DOC_CONSENT_SYN', versionId: consentDoc.versionId, versionBindingKey: consentDoc.versionBindingKey, decision: 'DECLINE' }] } },
    hooks: { clock: () => f.now + 1100 }
  })).result;
  a.equal(deferRes.status.restrictions.blocked, true); // DEFER kept Terms pending & blocked!
  a.equal(deferRes.status.pending.some(p => p.instrumentId === 'DOC_CONSENT_SYN'), false); // DECLINE closed optional consent without granting
  a.equal(deferRes.status.pending.some(p => p.instrumentId === 'DOC_TERMOS_SYN'), true);

  // 10. Mudança concorrente de versão durante confirmação (stale versionBindingKey -> MANIFESTATION_VERSION_CONFLICT)
  await a.rejects(handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 1200), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationRecord', request: { operationId: 'e'.repeat(32), items: [{ instrumentId: 'DOC_TERMOS_SYN', versionId: termDoc.versionId, versionBindingKey: '0'.repeat(64), decision: 'CONFIRM' }] } },
    hooks: { clock: () => f.now + 1200 }
  }), /MANIFESTATION_VERSION_CONFLICT/);

  // Confirm multiple items in one action (Terms CONFIRM + Privacy CONFIRM + Consent CONFIRM) -> separate individual records + automatic gate unlock!
  const beforeLink = JSON.stringify(f.docs['memberLinks/V_PES_MEM']);
  const beforeState = JSON.stringify(f.docs['memberCurrentStates/PES_MEM']);
  const batchOp = '1'.repeat(32);
  const batchRes = (await handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 1300), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: {
      action: 'documentManifestationRecord',
      request: {
        operationId: batchOp,
        items: [
          { instrumentId: 'DOC_TERMOS_SYN', versionId: termDoc.versionId, versionBindingKey: termDoc.versionBindingKey, decision: 'CONFIRM' },
          { instrumentId: 'DOC_PRIV_SYN', versionId: privDoc.versionId, versionBindingKey: privDoc.versionBindingKey, decision: 'CONFIRM' },
          { instrumentId: 'DOC_CONSENT_SYN', versionId: consentDoc.versionId, versionBindingKey: consentDoc.versionBindingKey, decision: 'CONFIRM', purposeId: 'PURP_SYN_DIVULGACAO' }
        ]
      }
    },
    hooks: { clock: () => f.now + 1300 }
  })).result;
  a.equal(batchRes.recorded.length, 3);
  a.equal(batchRes.recorded[0].meaning, 'TERMS_OF_USE_ACCEPTANCE');
  a.equal(batchRes.recorded[1].meaning, 'PRIVACY_POLICY_ACKNOWLEDGMENT_NOT_CONSENT_OR_WAIVER');
  a.equal(batchRes.recorded[2].meaning, 'SPECIFIC_CONSENT_GRANTED');
  a.notEqual(batchRes.recorded[0].recordId, batchRes.recorded[1].recordId);
  // 2 & 11. Usuário válido & restabelecimento automático após aceite
  a.equal(batchRes.status.pending.length, 0);
  a.equal(batchRes.status.restrictions.blocked, false);
  await enforceAccessGate({ db, auth: makeAuth('UID_MEM', f.now + 1350), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'actRead', request: { route: '/admin/membros', params: {} } }, hooks: { clock: () => f.now + 1350 } });

  // 13. Ausência de alterações em vínculos, estados ou políticas operacionais
  a.equal(JSON.stringify(f.docs['memberLinks/V_PES_MEM']), beforeLink);
  a.equal(JSON.stringify(f.docs['memberCurrentStates/PES_MEM']), beforeState);
  a.equal(f.docs['memberOperationalConfig/portal'].policyIds.length, f.policyIdsBefore);

  // 6. Manifestação duplicada (mesmo operationId replay + novo operationId deduplica)
  const replay = (await handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 1400), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationRecord', request: { operationId: batchOp, items: [{ instrumentId: 'DOC_TERMOS_SYN', versionId: termDoc.versionId, versionBindingKey: termDoc.versionBindingKey, decision: 'CONFIRM' }] } },
    hooks: { clock: () => f.now + 1400 }
  })).result;
  a.equal(replay.replay, true);

  const dupOp = (await handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 1450), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationRecord', request: { operationId: '2'.repeat(32), items: [{ instrumentId: 'DOC_TERMOS_SYN', versionId: termDoc.versionId, versionBindingKey: termDoc.versionBindingKey, decision: 'CONFIRM' }] } },
    hooks: { clock: () => f.now + 1450 }
  })).result;
  a.equal(dupOp.recorded.length, 0);
  a.equal(dupOp.deduplicated.length, 1);

  // 9. Revogação de SPECIFIC_CONSENT ok, e tentativa de revogar ACCEPTANCE/ACKNOWLEDGMENT rejeitada
  await a.rejects(handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 1500), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationRecord', request: { operationId: '3'.repeat(32), items: [{ instrumentId: 'DOC_TERMOS_SYN', versionId: termDoc.versionId, versionBindingKey: termDoc.versionBindingKey, decision: 'REVOKE' }] } },
    hooks: { clock: () => f.now + 1500 }
  }), /MANIFESTATION_NOT_REVOCABLE/);

  const revRes = (await handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 1550), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationRecord', request: { operationId: '4'.repeat(32), items: [{ instrumentId: 'DOC_CONSENT_SYN', versionId: consentDoc.versionId, versionBindingKey: consentDoc.versionBindingKey, decision: 'REVOKE' }] } },
    hooks: { clock: () => f.now + 1550 }
  })).result;
  a.equal(revRes.recorded[0].meaning, 'SPECIFIC_CONSENT_REVOKED');
  a.equal(revRes.status.activeDocuments.find(d => d.instrumentId === 'DOC_CONSENT_SYN').status, 'REVOKED');
  a.equal(revRes.status.pending.length, 0);

  // 3. Atualização EDITORIAL (1.0 -> 1.1) em Termos de Uso NÃO reabre pendência nem bloqueia quem já aceitou 1.0!
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_TERMOS_SYN', expectedInstrumentRevision: pubTermV1.revision,
    changeNature: 'EDITORIAL', summary: 'Correção ortográfica menor sem mudança material.', effectiveFrom: '2026-12-16',
    structuredContent: sc('1. Termos', 'Texto corrigido ortograficamente (v1.1).')
  }, f.now + 1600, f.provider);
  const pubTermEd = await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_TERMOS_SYN', expectedInstrumentRevision: pubTermV1.revision + 1 }, f.now + 1700, f.provider);
  a.equal(pubTermEd.versionNumber, '1.1');

  const afterEditorial = (await handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 1800), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationStatus', request: {} },
    hooks: { clock: () => f.now + 1800 }
  })).result;
  a.equal(afterEditorial.pending.length, 0);
  a.equal(afterEditorial.restrictions.blocked, false);

  // 4. Atualização MATERIAL (1.1 -> 2.0) gera nova pendência, marca histórico como SUPERSEDED_BY_MATERIAL_UPDATE e reativa bloqueio até novo aceite!
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_TERMOS_SYN', expectedInstrumentRevision: pubTermEd.revision,
    changeNature: 'MATERIAL', approvalReference: 'ATA-3C-05', summary: 'Alteração material dos Termos de Uso.', effectiveFrom: '2026-12-16',
    structuredContent: sc('1. Termos v2', 'Novas obrigações materiais (v2.0).')
  }, f.now + 1900, f.provider);
  const pubTermV2 = await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_TERMOS_SYN', expectedInstrumentRevision: pubTermEd.revision + 1 }, f.now + 2000, f.provider);
  a.equal(pubTermV2.versionNumber, '2.0');

  const afterMaterial = (await handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 2100), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationHistory', request: {} },
    hooks: { clock: () => f.now + 2100 }
  })).result;
  a.equal(afterMaterial.activeDocuments.find(d => d.instrumentId === 'DOC_TERMOS_SYN').status, 'PENDING');
  a.equal(afterMaterial.history.find(h => h.instrumentId === 'DOC_TERMOS_SYN' && h.versionNumber === '1.0' && h.decision === 'CONFIRM').lifecycleStatus, 'SUPERSEDED_BY_MATERIAL_UPDATE');

  await a.rejects(
    enforceAccessGate({ db, auth: makeAuth('UID_MEM', f.now + 2150), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'actRead', request: { route: '/admin/membros', params: {} } }, hooks: { clock: () => f.now + 2150 } }),
    /DOCUMENT_MANIFESTATION_REQUIRED/
  );

  // Admin aggregated summary check (authorized director succeeds with PII-free counts; ordinary member denied)
  const summaryRes = (await handleManifestations({
    db, auth: makeAuth('UID_ADMIN', f.now + 2200), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationSummary', request: {} },
    hooks: { clock: () => f.now + 2200 }
  })).result;
  a.equal(summaryRes.itemsByInstrument.DOC_PRIV_SYN.confirmedCount, 1);
  a.equal(summaryRes.itemsByInstrument.DOC_PRIV_SYN.coveredCount, 5); // ADMIN, PRES, MEM, EG, COL
  a.equal(summaryRes.itemsByInstrument.DOC_PRIV_SYN.pendingCount, 4);
  a.equal(summaryRes.itemsByInstrument.DOC_CONSENT_SYN.revokedCount, 1);
  await a.rejects(handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 2200), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationSummary', request: {} },
    hooks: { clock: () => f.now + 2200 }
  }), /ACCESS_REVOKED|AUTHORIZATION_DENIED|M13_AUTHZ_DENIED/);

  // Empty people-relations-v1 document (records: []) must NOT mark member as COLLABORATOR
  f.docs['memberInstitutionalRelations/PES_MEM'] = {
    schemaVersion: 'people-relations-v1', idPessoa: 'PES_MEM', revision: 1, approvalRef: 'SYN_REL', records: []
  };
  const emptyRelStatus = (await handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 2250), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationStatus', request: {} },
    hooks: { clock: () => f.now + 2250 }
  })).result;
  a.equal(emptyRelStatus.subject.audiences.includes('COLLABORATOR'), false);

  // MEMBERS_ONLY document cannot leak to unlinked AUTHENTICATED_USER or CANDIDATE even if included in targetAudiences
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_MEM_ONLY',
    documentCategory: 'GUIDANCE', documentSubtype: 'GUIA', code: 'GUIA-MEM',
    title: 'Guia Interno Membros', description: 'Restrito aos membros.',
    accessLevel: 'MEMBERS_ONLY', publicOrder: 4, canonicalFormat: 'STRUCTURED_TEXT',
    manifestationConfig: { mode: 'ACKNOWLEDGMENT', targetAudiences: ['ALL_AUTHENTICATED', 'ACTIVE_MEMBER'], blockingEnforced: false },
    initialDraft: { summary: 'Guia membros.', effectiveFrom: '2026-12-16', structuredContent: sc('1. Interno', 'Somente membros.') }
  }, f.now + 2260, f.provider);
  await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_MEM_ONLY', expectedInstrumentRevision: 1 }, f.now + 2270, f.provider);
  const outsiderMemOnly = (await handleManifestations({
    db, auth: makeAuth('UID_OUTSIDER', f.now + 2280), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationStatus', request: {} }, hooks: { clock: () => f.now + 2280 }
  })).result;
  a.equal(outsiderMemOnly.activeDocuments.some(d => d.instrumentId === 'DOC_MEM_ONLY'), false);

  // 201 historical records on one subject stay within read budget via idx.latestByInstrument (no AGGREGATE_LIMIT_EXCEEDED)
  const memIdxPath = 'memberDocumentManifestationIndexes/PES_MEM';
  const memIdx = f.docs[memIdxPath];
  const syntheticHistIds = Array.from({ length: 205 }, (_, i) => crypto.createHash('sha256').update('syn-hist-' + i).digest('hex').slice(0, 32));
  for (let i = 0; i < syntheticHistIds.length; i++) {
    f.docs['memberDocumentManifestations/' + syntheticHistIds[i]] = {
      schemaVersion: 'member-document-manifestation-v1', id: syntheticHistIds[i],
      subjectKey: 'PES_MEM', subjectKind: 'ACTIVE_MEMBER', personId: 'PES_MEM', actorUid: 'UID_MEM',
      instrumentId: 'DOC_TERMOS_SYN', versionId: pubTermV1.versionId, versionLabel: 'V1', versionNumber: '1.0',
      versionBindingKey: termDoc.versionBindingKey, mode: 'ACCEPTANCE', decision: 'DEFER',
      meaning: 'MANIFESTATION_DEFERRED', at: f.now + i, operationId: crypto.createHash('sha256').update('op-h-' + i).digest('hex').slice(0, 32)
    };
  }
  f.docs[memIdxPath] = { ...memIdx, recordIds: [...syntheticHistIds, ...memIdx.recordIds] };
  const memDocBefore = (await handleManifestations({ db, auth: makeAuth('UID_MEM', f.now + 2295), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'documentManifestationStatus', request: {} }, hooks: { clock: () => f.now + 2295 } })).result.pending.find(d => d.instrumentId === 'DOC_MEM_ONLY');
  const after200Rec = (await handleManifestations({
    db, auth: makeAuth('UID_MEM', f.now + 2300), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: {
      action: 'documentManifestationRecord',
      request: {
        operationId: '7'.repeat(32),
        items: [{ instrumentId: 'DOC_MEM_ONLY', versionId: memDocBefore.versionId, versionBindingKey: memDocBefore.versionBindingKey, decision: 'CONFIRM' }]
      }
    },
    hooks: { clock: () => f.now + 2300 }
  })).result;
  a.equal(after200Rec.state, 'COMPLETED');

  // Disabled summary returns enabled: false with empty itemsByInstrument
  f.docs['institutionalManifestationControl/current'].enabled = false;
  const disSummary = (await handleManifestations({
    db, auth: makeAuth('UID_ADMIN', f.now + 2350), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationSummary', request: {} }, hooks: { clock: () => f.now + 2350 }
  })).result;
  a.equal(disSummary.enabled, false);
  a.deepEqual(disSummary.itemsByInstrument, {});
});

test('3C security & pagination: canonical BOARD derivation, effectRef.id storage gate, private PDF download, paginated summary', async () => {
  const f = setupManifestationFixture({ enabled: true, blockingEnforced: true });
  const ts = ms => Timestamp.fromMillis(ms);

  // Add PES_EXDIR: ended director function in canonical memberFunctions while stale memberCurrentDirectors still exists
  const pid = 'PES_EXDIR';
  const uid = 'UID_EXDIR';
  const exFid = 'F_PES_EXDIR';
  const exLid = 'V_PES_EXDIR';
  const baseMemFn = f.docs['memberFunctions/F_PES_ADMIN'];
  f.docs['memberIdentities/' + pid] = { ...f.docs['memberIdentities/PES_MEM'], id: pid, idPessoa: pid, displayName: 'Ex Diretor' };
  f.docs['memberLinks/' + exLid] = { ...f.docs['memberLinks/V_PES_MEM'], id: exLid, idPessoa: pid };
  f.docs['memberFunctions/' + exFid] = { ...baseMemFn, id: exFid, idVinculo: exLid, idPessoa: pid, startDate: '2026-01-01', endDatePlanned: '2027-12-31', endDateReal: '2026-12-01' };
  f.docs['memberAggregateHeads/' + pid] = { ...f.docs['memberAggregateHeads/PES_MEM'], id: pid, paths: ['memberIdentities/' + pid, 'memberLinks/' + exLid, 'memberFunctions/' + exFid] };
  f.docs['memberAuthzSubjects/' + pid] = { ...f.docs['memberAuthzSubjects/PES_MEM'], idPessoa: pid };
  f.docs['memberAuthBindings/' + uid] = { ...f.docs['memberAuthBindings/UID_MEM'], id: uid, uid, idPessoa: pid };
  f.docs['portalUsers/' + uid] = { ...f.docs['portalUsers/UID_MEM'], uid, idPessoa: pid };
  f.docs['memberCurrentStates/' + pid] = { ...f.docs['memberCurrentStates/PES_MEM'], idPessoa: pid, state: 'MEMBRO_EFETIVO', blocked: false, asOf: ts(f.now - 5000), startsAt: ts(f.now - 5000), validUntil: ts(f.now + 30 * 86400000) };
  f.docs['memberCurrentDirectors/' + pid] = { schemaVersion: 'm1-directors-view-v1', idPessoa: pid, sourceRevision: 1, asOf: ts(f.now - 5000), validUntil: ts(f.now + 30 * 86400000), records: [{ idPessoa: pid, idVigencia: exFid, idCargo: 'ROLE_ADMIN', idDiretoria: f.boardId, idTermo: baseMemFn.idTermo, sourceRevision: 1 }] };
  f.docs['memberCurrentDirectors/' + pid + '/index/current'] = { schemaVersion: 'member-function-index-v12', idPessoa: pid, kind: 'memberCurrentDirectors', ids: [exFid], sourceRevision: 1, asOf: ts(f.now - 5000), validUntil: ts(f.now + 30 * 86400000) };

  const db = makeMemoryDb(f.docs);
  const boardPdf = makePdf('norma-diretoria-privada');

  // Register & publish BOARD_ONLY policy with private PDF + blocking TERMOS_DE_USO
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_BOARD_ONLY',
    documentCategory: 'POLICY', documentSubtype: 'POLITICA_SEGURANCA_INFORMACAO', code: 'POL-DIR-3C',
    title: 'Politica Diretoria 3C', description: 'Restrita a diretoria.',
    accessLevel: 'BOARD_ONLY', publicOrder: 90, canonicalFormat: 'OFFICIAL_PDF',
    manifestationConfig: { mode: 'ACKNOWLEDGMENT', targetAudiences: ['BOARD'], blockingEnforced: false },
    initialDraft: { summary: 'Somente diretoria vigente.', approvalReference: 'ATA-DIR-3C', effectiveFrom: '2026-12-16', officialPdf: boardPdf }
  }, f.now + 100, f.provider);
  const pubBoard = await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_BOARD_ONLY', expectedInstrumentRevision: 1 }, f.now + 150, f.provider);

  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_TERMOS_FIX',
    documentCategory: 'POLICY', documentSubtype: 'TERMOS_DE_USO', code: 'TERMOS-FIX',
    title: 'Termos 3C Fix', description: 'Termos bloqueantes.',
    accessLevel: 'PUBLIC', publicOrder: 10, canonicalFormat: 'STRUCTURED_TEXT',
    manifestationConfig: { mode: 'ACCEPTANCE', targetAudiences: ['ACTIVE_MEMBER'], blockingEnforced: true },
    initialDraft: { summary: 'Termos obrigatorios.', approvalReference: 'ATA-TERMOS-FIX', effectiveFrom: '2026-12-16', structuredContent: sc('1. Regras', 'Aceite obrigatorio.') }
  }, f.now + 200, f.provider);
  await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_TERMOS_FIX', expectedInstrumentRevision: 1 }, f.now + 250, f.provider);

  // 1) Active director gets BOARD; expired director with stale projection does NOT get BOARD
  const adminStatus = (await handleManifestations({
    db, auth: makeAuth('UID_ADMIN', f.now + 300), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationStatus', request: {} }, hooks: { clock: () => f.now + 300 }
  })).result;
  a.equal(adminStatus.subject.audiences.includes('BOARD'), true);
  a.equal(adminStatus.activeDocuments.some(d => d.instrumentId === 'DOC_BOARD_ONLY'), true);

  const exDirStatus = (await handleManifestations({
    db, auth: makeAuth('UID_EXDIR', f.now + 310), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationStatus', request: {} }, hooks: { clock: () => f.now + 310 }
  })).result;
  a.equal(exDirStatus.subject.audiences.includes('BOARD'), false);
  a.equal(exDirStatus.activeDocuments.some(d => d.instrumentId === 'DOC_BOARD_ONLY'), false);

  // 2) Private PDF attachment download: covered board member succeeds; stale expired director and regular member fail
  const boardDoc = adminStatus.activeDocuments.find(d => d.instrumentId === 'DOC_BOARD_ONLY');
  const dlAdmin = (await handleManifestations({
    db, auth: makeAuth('UID_ADMIN', f.now + 320), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationAttachment', request: { instrumentId: 'DOC_BOARD_ONLY', versionId: boardDoc.versionId, fileId: boardDoc.officialFileId } },
    hooks: { clock: () => f.now + 320, pdfProvider: f.provider }
  })).result;
  a.equal(dlAdmin.sha256, boardPdf.sha256);
  a.equal(dlAdmin.contentBase64, boardPdf.base64);

  await a.rejects(
    handleManifestations({
      db, auth: makeAuth('UID_EXDIR', f.now + 330), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
      body: { action: 'documentManifestationAttachment', request: { instrumentId: 'DOC_BOARD_ONLY', versionId: boardDoc.versionId, fileId: boardDoc.officialFileId } },
      hooks: { clock: () => f.now + 330, pdfProvider: f.provider }
    }),
    /AUTHORIZATION_DENIED/
  );
  await a.rejects(
    handleManifestations({
      db, auth: makeAuth('UID_MEM', f.now + 340), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
      body: { action: 'documentManifestationAttachment', request: { instrumentId: 'DOC_BOARD_ONLY', versionId: pubBoard.versionId || boardDoc.versionId, fileId: boardDoc.officialFileId } },
      hooks: { clock: () => f.now + 340, pdfProvider: f.provider }
    }),
    /AUTHORIZATION_DENIED/
  );

  // 3) Proportional storageStart/Chunk/Finalize gate with real { effectRef: { kind: 'outbox', id } } payload
  const outAtt = 'a'.repeat(32);
  const outPres = 'b'.repeat(32);
  const outOther = 'c'.repeat(32);
  f.docs['jobOutbox/' + outAtt] = { id: outAtt, details: { purpose: 'ATTENDANCE_PROOF' } };
  f.docs['jobOutbox/' + outPres] = { id: outPres, details: { purpose: 'PRESENTATION_MATERIAL' } };
  f.docs['jobOutbox/' + outOther] = { id: outOther, details: { purpose: 'OTHER_ARTIFACT' } };

  for (const act of ['storageStart', 'storageChunk', 'storageFinalize']) {
    await enforceAccessGate({ db, auth: makeAuth('UID_MEM', f.now + 350), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: act, request: { effectRef: { kind: 'outbox', id: outAtt } } }, hooks: { clock: () => f.now + 350 } });
    await enforceAccessGate({ db, auth: makeAuth('UID_MEM', f.now + 355), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: act, request: { effectRef: { kind: 'outbox', id: outPres } } }, hooks: { clock: () => f.now + 355 } });
    await a.rejects(
      enforceAccessGate({ db, auth: makeAuth('UID_MEM', f.now + 360), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: act, request: { effectRef: { kind: 'outbox', id: outOther } } }, hooks: { clock: () => f.now + 360 } }),
      /DOCUMENT_MANIFESTATION_REQUIRED/
    );
  }

  // 4) Paginated documentManifestationSummary: covers >1 page accurately and sets truncated flag cleanly
  const truncSummary = (await handleManifestations({
    db, auth: makeAuth('UID_ADMIN', f.now + 370), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationSummary', request: {} },
    hooks: { clock: () => f.now + 370, summaryPageSize: 2, summaryMaxPages: 2 }
  })).result;
  a.equal(truncSummary.truncated, true);

  const fullSummary = (await handleManifestations({
    db, auth: makeAuth('UID_ADMIN', f.now + 380), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationSummary', request: {} },
    hooks: { clock: () => f.now + 380, summaryPageSize: 2, summaryMaxPages: 10 }
  })).result;
  a.equal(fullSummary.truncated, false);
  // Active directors covered by DOC_BOARD_ONLY = PES_ADMIN + PES_PRES (2, NOT PES_EXDIR)
  a.equal(fullSummary.itemsByInstrument.DOC_BOARD_ONLY.coveredCount, 2);
  a.equal(fullSummary.itemsByInstrument.DOC_BOARD_ONLY.pendingCount, 2);
  // Active members covered by DOC_TERMOS_FIX = PES_ADMIN, PES_PRES, PES_MEM, PES_COL, PES_EXDIR (5)
  a.equal(fullSummary.itemsByInstrument.DOC_TERMOS_FIX.coveredCount, 5);

  // 5) Population stress test: 160 active subjects (140 ordinary members + 15 extra active directors + 5 base) stay cleanly under 720-doc Store limit via subject batching
  for (let i = 1; i <= 155; i++) {
    const spid = 'PES_STRESS_' + String(i).padStart(3, '0');
    const suid = 'UID_STRESS_' + String(i).padStart(3, '0');
    const slid = 'V_' + spid;
    const isDir = i <= 15;
    const sfid = 'F_' + spid;
    f.docs['memberIdentities/' + spid] = { ...f.docs['memberIdentities/PES_ADMIN'], id: spid, idPessoa: spid, displayName: 'Membro Stress ' + i };
    f.docs['memberLinks/' + slid] = { ...f.docs['memberLinks/V_PES_ADMIN'], id: slid, idPessoa: spid };
    if (isDir) f.docs['memberFunctions/' + sfid] = { ...baseMemFn, id: sfid, idVinculo: slid, idPessoa: spid };
    f.docs['memberAggregateHeads/' + spid] = { ...f.docs['memberAggregateHeads/PES_ADMIN'], id: spid, paths: ['memberIdentities/' + spid, 'memberLinks/' + slid, ...(isDir ? ['memberFunctions/' + sfid] : [])] };
    f.docs['memberAuthzSubjects/' + spid] = { ...f.docs['memberAuthzSubjects/PES_ADMIN'], idPessoa: spid };
    f.docs['memberAuthBindings/' + suid] = { ...f.docs['memberAuthBindings/UID_ADMIN'], id: suid, uid: suid, idPessoa: spid };
    f.docs['memberCurrentStates/' + spid] = { ...f.docs['memberCurrentStates/PES_ADMIN'], idPessoa: spid };
  }
  const stressSummary = (await handleManifestations({
    db, auth: makeAuth('UID_ADMIN', f.now + 390), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'documentManifestationSummary', request: {} },
    hooks: { clock: () => f.now + 390 }
  })).result;
  a.equal(stressSummary.truncated, false);
  a.equal(stressSummary.itemsByInstrument.DOC_TERMOS_FIX.coveredCount, 160);
  a.equal(stressSummary.itemsByInstrument.DOC_BOARD_ONLY.coveredCount, 17);
});

test('3C Emulator integration: live Firestore transaction & App Check isolation', {
  skip: process.env.GEAPA_MANIFESTATION_EMULATOR_TEST !== '1'
}, async () => {
  await fetch(`http://${process.env.FIRESTORE_EMULATOR_HOST || '127.0.0.1:8187'}/emulator/v1/projects/${DEMO}/databases/(default)/documents`, { method: 'DELETE' });
  const f = setupManifestationFixture({ enabled: true, blockingEnforced: true });
  const db = new Firestore({ projectId: DEMO });
  const b = db.batch();
  for (const [p, v] of Object.entries(f.docs)) b.set(db.doc(p), v);
  await b.commit();

  try {
    await execDoc(db, 'UID_ADMIN', {
      action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_EMU_TERMOS',
      documentCategory: 'POLICY', documentSubtype: 'TERMOS_DE_USO', code: 'TERMOS-EMU',
      title: 'Termos Emulador 3C', description: 'Teste transacional no emulador.',
      accessLevel: 'PUBLIC', publicOrder: 10, canonicalFormat: 'STRUCTURED_TEXT',
      manifestationConfig: { mode: 'ACCEPTANCE', targetAudiences: ['ACTIVE_MEMBER'], blockingEnforced: true },
      initialDraft: { summary: 'Publicação emulador 3C.', approvalReference: 'ATA-EMU-3C', effectiveFrom: '2026-12-16', structuredContent: sc('1. Objeto', 'Texto emulador.') }
    }, f.now + 100, f.provider);
    await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_EMU_TERMOS', expectedInstrumentRevision: 1 }, f.now + 200, f.provider);

    await a.rejects(
      enforceAccessGate({ db, auth: makeAuth('UID_MEM', f.now + 300), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'actRead', request: { route: '/admin/membros', params: {} } }, hooks: { clock: () => f.now + 300 } }),
      /DOCUMENT_MANIFESTATION_REQUIRED/
    );

    const st = (await handleManifestations({
      db, auth: makeAuth('UID_MEM', f.now + 350), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
      body: { action: 'documentManifestationStatus', request: {} }, hooks: { clock: () => f.now + 350 }
    })).result;
    a.equal(st.pending.length, 1);

    const docItem = st.pending[0];
    const rec = (await handleManifestations({
      db, auth: makeAuth('UID_MEM', f.now + 400), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
      body: { action: 'documentManifestationRecord', request: { operationId: '5'.repeat(32), items: [{ instrumentId: docItem.instrumentId, versionId: docItem.versionId, versionBindingKey: docItem.versionBindingKey, decision: 'CONFIRM' }] } },
      hooks: { clock: () => f.now + 400 }
    })).result;
    a.equal(rec.status.restrictions.blocked, false);

    // Essential route + unblocked non-essential route succeed after acceptance
    await enforceAccessGate({ db, auth: makeAuth('UID_MEM', f.now + 450), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'actRead', request: { route: '/admin/membros', params: {} } }, hooks: { clock: () => f.now + 450 } });
  } finally {
    await db.terminate();
  }
});
