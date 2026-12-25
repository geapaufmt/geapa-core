'use strict';
const { test, after } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');

const savedEnv = {};
const emuEnv = {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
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
const { manageNorms } = require('../src/institutional-norms.cjs');
const { runDue } = require('../src/norm-automation.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { transformEditorialRules } = require('../scripts/compose-editorial-rules.cjs');
const { PROJECT, DEMO, EXECUTOR } = require('../src/environment.cjs');
const { decode } = require('../src/firestore.cjs');

const ORIGIN = 'https://geapa-convergencia-dev.web.app';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

function makePdf(tag) {
  const buf = Buffer.from(`%PDF-1.4\n% doc catalog fixture ${tag}\n1 0 obj<<>>endobj\ntrailer<<>>\n%%EOF\n`, 'utf8');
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

function setupCatalogFixture(opts = {}) {
  const { seed } = require('./fixtures.cjs');
  const seeded = seed();
  const baseDocs = Object.fromEntries(Object.entries(seeded.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(baseDocs)) if (k.startsWith('coreDevAdmins/')) delete baseDocs[k];
  const now = opts.now ?? Date.parse('2026-12-15T14:00:00-04:00');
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
  docs['memberAuthzPolicies/' + selfPolicy.policyId] = { schemaVersion: 'member-authz-policy-v13', id: selfPolicy.policyId, revision: selfPolicy.policyRevision, active: true, origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN_SELF', issuedAt: selfPolicy.issuedAt, expiresAt: selfPolicy.expiresAt, proofKind: 'SELF', capabilities: ['MEMBERS_SELF_READ'], actorSelector: { kind: 'SELF' }, targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: ['memberCurrentStates/PES_MEM'], commandScopes: ['OWN_MEMBER_RESOURCES'] }, fieldMasks: selfPolicy.fieldMasks };

  const roleTemplate = baseDocs['memberRoleCatalog/CARGO-001'];
  const roles = [
    ['ROLE_PRES', 'PRESIDENTE', 'DIRETORIA', 'PRESIDENCIA'],
    ['ROLE_VICE', 'VICE_PRESIDENTE', 'DIRETORIA', 'PRESIDENCIA'],
    ['ROLE_ADMIN', 'DIRETOR_ADMINISTRATIVO', 'DIRETORIA', 'ADMINISTRACAO'],
    ['ROLE_COM', 'DIRETOR_COMUNICACAO', 'DIRETORIA', 'COMUNICACAO'],
    ['ROLE_ASS_COM', 'ASSESSOR_COMUNICACAO_1', 'ASSESSORIA', 'COMUNICACAO']
  ];
  for (const [id, roleKey, group] of roles) {
    docs['memberRoleCatalog/' + id] = { ...roleTemplate, id, roleKey, group, active: true };
  }

  const idTpl = baseDocs['memberIdentities/PES-000001'];
  const linkTpl = baseDocs['memberLinks/VINC-001'];
  const fnTpl = baseDocs['memberFunctions/VIG-001'];
  const bindTpl = baseDocs['memberAuthBindings/CF_ADMIN'];
  const subjTpl = baseDocs['memberAuthzSubjects/PES-000001'];
  const stateTpl = baseDocs['memberCurrentStates/PES-000001'];
  const headTpl = baseDocs['memberAggregateHeads/PES-000001'];

  const people = [
    { uid: 'UID_PRES', pid: 'PES_PRES', name: 'Presidente Syn', roleId: 'ROLE_PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA', scope: 'PRESIDENCIA', activeFn: !opts.presidentVacant },
    { uid: 'UID_VICE', pid: 'PES_VICE', name: 'Vice Syn', roleId: 'ROLE_VICE', roleKey: 'VICE_PRESIDENTE', group: 'DIRETORIA', scope: 'PRESIDENCIA', activeFn: true },
    { uid: 'UID_ADMIN', pid: 'PES_ADMIN', name: 'Admin Syn', roleId: 'ROLE_ADMIN', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', scope: 'ADMINISTRACAO', activeFn: true },
    { uid: 'UID_COM', pid: 'PES_COM', name: 'Com Syn', roleId: 'ROLE_COM', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', scope: 'COMUNICACAO', activeFn: true },
    { uid: 'UID_ASS', pid: 'PES_ASS', name: 'Assessor Syn', roleId: 'ROLE_ASS_COM', roleKey: 'ASSESSOR_COMUNICACAO_1', group: 'ASSESSORIA', scope: 'COMUNICACAO', activeFn: true },
    { uid: 'UID_MEM', pid: 'PES_MEM', name: 'Membro Syn', roleId: null, roleKey: null, group: null, scope: null, activeFn: false }
  ];

  const policyIds = [], dirPolicyIds = [];
  for (const p of people) {
    const linkPath = 'memberLinks/LNK_' + p.pid;
    const fnPath = p.roleId ? 'memberFunctions/FN_' + p.pid : null;
    docs['memberIdentities/' + p.pid] = { ...idTpl, id: p.pid, idPessoa: p.pid, displayName: p.name, technicalAccount: false };
    docs[linkPath] = { ...linkTpl, id: 'LNK_' + p.pid, idPessoa: p.pid, type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null };
    if (fnPath) {
      docs[fnPath] = { ...fnTpl, id: 'FN_' + p.pid, idPessoa: p.pid, idVinculo: 'LNK_' + p.pid, idCargo: p.roleId, scopeKey: p.scope, idDiretoria: boardId, idTermo: termId, startDate: '2026-01-01', endDatePlanned: '2027-12-31', endDateReal: p.activeFn ? null : '2026-10-01' };
    }
    docs['memberAggregateHeads/' + p.pid] = { ...headTpl, id: p.pid, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + p.pid, linkPath, ...(fnPath ? [fnPath] : [])] };
    docs['memberAuthBindings/' + p.uid] = { ...bindTpl, id: p.uid, uid: p.uid, idPessoa: p.pid, active: true, createdAt: now - 20000, updatedAt: now - 10000 };
    docs['portalUsers/' + p.uid] = { schemaVersion: 'portal-binding-v11', uid: p.uid, idPessoa: p.pid, active: true, bindingVersion: 1, sourceRevision: 1, policyVersion: 1, technicalAccount: false };
    docs['memberAuthzSubjects/' + p.pid] = { ...subjTpl, idPessoa: p.pid, active: true, updatedAt: ts(now - 10000) };
    docs['memberCurrentStates/' + p.pid] = { ...stateTpl, idPessoa: p.pid, state: 'MEMBRO_EFETIVO', blocked: false, asOf: ts(now - 1000), startsAt: ts(now - 86400000), validUntil: ts(now + 30 * 86400000) };

    if (p.group === 'DIRETORIA') {
      const caps = ['INSTITUTIONAL_NORM_CONTEST'];
      const fieldMasks = { INSTITUTIONAL_NORM_CONTEST: ['norms'] };
      if (['PRESIDENTE', 'VICE_PRESIDENTE', 'DIRETOR_ADMINISTRATIVO'].includes(p.roleKey)) {
        caps.push('INSTITUTIONAL_NORM_MANAGE');
        fieldMasks.INSTITUTIONAL_NORM_MANAGE = ['norms'];
      }
      const polId = 'POL_NORM_' + p.pid;
      policyIds.push(polId);
      docs['memberAuthzPolicies/' + polId] = { schemaVersion: 'member-authz-policy-v13', id: polId, revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'APR_SYN', issuedAt: ts(now - 86400000), expiresAt: ts(now + 30 * 86400000), proofKind: 'ROLE', capabilities: caps, actorSelector: { kind: 'ROLE', roleKey: p.roleKey, group: p.group, actorScope: p.scope }, targets: { ownPerson: false, allowedTargetScopes: [p.scope], allowedBoards: [boardId], allowedRoles: [p.roleId], allowedPersons: [p.pid], allowedResources: ['institutionalNormUpdates/current'] }, fieldMasks };

      const dPolId = 'POL_DIR_' + p.pid;
      dirPolicyIds.push(dPolId);
      docs['memberAuthzPolicies/' + dPolId] = { schemaVersion: 'member-authz-policy-v13', id: dPolId, revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'APR_SYN', issuedAt: ts(now - 86400000), expiresAt: ts(now + 30 * 86400000), proofKind: 'ROLE', capabilities: ['INSTITUTIONAL_DIRECTORY_READ'], actorSelector: { kind: 'ROLE', roleKey: p.roleKey, group: p.group, actorScope: p.scope }, targets: { ownPerson: false, allowedTargetScopes: [p.scope], allowedBoards: [boardId], allowedRoles: [p.roleId], allowedPersons: [p.pid], allowedResources: ['institutionalDirectory/norms', 'institutionalDirectory/governance'] }, fieldMasks: { INSTITUTIONAL_DIRECTORY_READ: ['summary', 'fields', 'canonical'] } };
    }
  }

  docs['institutionalNormVersions/REG_SYN_V1'] = {
    schemaVersion: 'institutional-norm-version-v2', id: 'REG_SYN_V1', instrumentId: 'REGIMENTO_GEAPA', revision: 1,
    version: 'V1', editorialRevision: 1, status: 'CURRENT', approvedOn: '2026-05-14', effectiveFrom: '2026-05-14',
    submittedAt: now - 86400000, publishedAt: now - 86400000, approvalRef: 'APR_REG_V1', immutableVersionRef: 'REF_REG_V1',
    summary: 'Regimento V1.', publicSummary: 'Regimento V1.', publicUrl: 'https://drive.google.com/file/d/REG_SYN_V1/view',
    authorPersonId: 'PES_ADMIN', authorRoleKey: 'DIRETOR_ADMINISTRATIVO', authorActingAsPresident: false
  };
  docs['institutionalNormApprovals/APR_REG_V1'] = { schemaVersion: 'institutional-norm-approval-v2', id: 'APR_REG_V1', normId: 'REG_SYN_V1', instrumentId: 'REGIMENTO_GEAPA', version: 'V1', active: true, immutableVersionRef: 'REF_REG_V1', approvedOn: '2026-05-14' };
  docs['institutionalNormInstruments/REGIMENTO_GEAPA'] = {
    schemaVersion: 'institutional-norm-instrument-v1', id: 'REGIMENTO_GEAPA', revision: 1,
    kind: 'REGIMENTO', code: 'REGIMENTO', title: 'Regimento Interno do GEAPA', description: 'Regimento vigente.',
    publicAccess: 'PUBLIC', publicOrder: 1, lifecycleState: 'ACTIVE',
    currentVersionId: 'REG_SYN_V1', latestPublishedVersionId: 'REG_SYN_V1', versionIds: ['REG_SYN_V1'],
    activeUpdateId: null, createdAt: now - 86400000, updatedAt: now - 86400000
  };
  docs['institutionalNormInstruments/index'] = { schemaVersion: 'institutional-norm-instrument-index-v1', revision: 1, instrumentIds: ['REGIMENTO_GEAPA'], updateIds: [] };
  docs['institutionalDirectoryControl/current'] = { schemaVersion: 'institutional-directory-control-v1', enabled: true, policyIds: dirPolicyIds };
  docs['institutionalDirectory/norms'] = { schemaVersion: 'institutional-directory-v1', id: 'norms', revision: 1, section: 'norms', nature: 'DOCUMENTARY_ONLY', sourceHash: '0'.repeat(64), records: [] };
  docs['institutionalNormUpdateControl/current'] = {
    schemaVersion: 'institutional-norm-update-control-v1', projectId: PROJECT, executor: EXECUTOR, commandType: 'institutional.norm.manage',
    enabled: true, browserEnabled: true, revision: 1, epoch: 1, startsAt: now - 86400000, expiresAt: now + 30 * 86400000,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }, actorUids: people.map(p => p.uid), policyIds, boardIds: [boardId],
    rateLimit: { windowMs: 3600000, maxAdmissions: 40 }, conferenceBusinessDays: 3, holidays: [],
    autoPublicationEnabled: true, publicProjectionEnabled: true, memberNotificationsEnabled: true, documentFilesEnabled: true,
    memberNoticePersonIds: ['PES_MEM']
  };
  const realNow = Math.max(now, Date.now());
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: '', mode: 'DEV_READERS_OPERATIONAL',
    enabled: true, revision: 1, startsAt: realNow - 1000, expiresAt: realNow + 3600000,
    actorUids: people.map(p => p.uid), policyIds: [selfPolicy.policyId, ...dirPolicyIds], readModelCommands: [], browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    specializedReaders: { enabled: true, actorUids: people.map(p => p.uid), routes: ['/admin/gestao-institucional'] }
  };
  return { docs, now, boardId, provider: memoryProvider() };
}

function makeMemoryDb(docs) {
  let stamp = 1;
  const snap = p => {
    const exists = Object.prototype.hasOwnProperty.call(docs, p);
    return { exists, id: p.split('/').pop(), ref: { path: p }, data: () => (exists ? docs[p] : undefined), updateTime: Timestamp.fromMillis(1700000000000 + stamp * 1000) };
  };
  const makeQuery = (col, filters = [], lim = 100) => ({
    where(field, op, val) { return makeQuery(col, [...filters, { field, op, val }], lim); },
    orderBy() { return makeQuery(col, filters, lim); },
    limit(n) { return makeQuery(col, filters, n); },
    async get() {
      const matched = Object.keys(docs).filter(k => k.startsWith(col + '/') && !k.slice(col.length + 1).includes('/')).sort().filter(k => filters.every(f => f.op === '==' ? docs[k]?.[f.field] === f.val : true)).slice(0, lim);
      const list = matched.map(snap);
      return { empty: !list.length, size: list.length, docs: list };
    }
  });
  return {
    projectId: DEMO,
    doc: p => ({ path: p, async get() { return snap(p); } }),
    collection: col => makeQuery(col),
    async getAll(...refs) { return refs.map(r => snap(r.path)); },
    async runTransaction(fn) {
      const pending = [];
      const tx = {
        async get(x) { return typeof x.get === 'function' && !x.path ? x.get() : snap(x.path); },
        async getAll(...refs) { return refs.map(r => snap(r.path)); },
        set(ref, data) { pending.push({ mode: 'set', path: ref.path, data }); },
        delete(ref) { pending.push({ mode: 'delete', path: ref.path }); }
      };
      const res = await fn(tx);
      stamp++;
      for (const w of pending) { if (w.mode === 'delete') delete docs[w.path]; else docs[w.path] = w.data; }
      return res;
    }
  };
}

function makeAuth(uid, now) {
  const sec = Math.floor(Math.min(now, Date.now()) / 1000);
  const exp = Math.floor(Math.max(now, Date.now()) / 1000) + 3600;
  return { verifyIdToken: async () => ({ uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: sec, exp, auth_time: sec }) };
}
const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };

async function execDoc(db, uid, input, now, provider) {
  const opId = crypto.randomUUID().replaceAll('-', '');
  const auth = makeAuth(uid, now);
  const prev = await manageNorms({ db, auth, appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'institutionalNormPreview', request: { operationId: opId, input } }, hooks: { clock: () => now, pdfProvider: provider } });
  const exec = await manageNorms({ db, auth, appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'institutionalNormExecute', request: prev.result.request }, hooks: { clock: () => now, pdfProvider: provider } });
  return { preview: prev.result, execute: exec.result };
}

test('POLICY hybrid lifecycle: register draft -> save draft -> require approval for material publish -> draft isolation -> editorial 1.1 -> archive preserves history and closes public access', async () => {
  const f = setupCatalogFixture();
  const db = makeMemoryDb(f.docs);

  const structuredV1 = {
    schemaVersion: 'institutional-doc-content-v1',
    format: 'SECTIONS_V1',
    preamble: 'Regras gerais de uso do Portal GEAPA.',
    sections: [
      { id: 'sec-1', heading: '1. Objeto', body: 'Este documento define condições de uso do Portal institucional.', items: ['Respeitar finalidade acadêmica'] }
    ]
  };
  const reg = await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER',
    boardId: f.boardId,
    instrumentId: 'DOC_TERMOS_USO',
    documentCategory: 'POLICY',
    documentSubtype: 'TERMOS_DE_USO',
    code: 'TERMOS-USO',
    title: 'Termos de Uso do Portal GEAPA',
    description: 'Condições aplicáveis a visitantes e membros.',
    accessLevel: 'PUBLIC',
    publicOrder: 10,
    canonicalFormat: 'HYBRID',
    publicSlug: 'termos-de-uso',
    manifestationConfig: { mode: 'ACCEPTANCE', targetAudiences: ['ACTIVE_MEMBER'], blockingEnforced: false, note: 'Preparado para Bloco 3C' },
    initialDraft: {
      summary: 'Versão inicial dos Termos de Uso.',
      structuredContent: structuredV1,
      effectiveFrom: '2026-12-15',
      officialPdf: makePdf('TERMOS_V1')
    }
  }, f.now, f.provider);

  a.equal(reg.execute.state, 'COMPLETED');
  a.equal(reg.execute.lifecycleState, 'DRAFT');
  a.equal(f.docs['publicDocuments/DOC_TERMOS_USO'], undefined);

  // Material POLICY publish MUST fail without approvalReference
  await a.rejects(
    execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_TERMOS_USO', expectedInstrumentRevision: 1 }, f.now + 1000, f.provider),
    /BASIS_REQUIRED/
  );

  // Save draft with approval reference, keeping DRAFT isolated from publicDocuments
  const save1 = await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE',
    boardId: f.boardId,
    instrumentId: 'DOC_TERMOS_USO',
    expectedInstrumentRevision: 1,
    approvalReference: 'ATA-DIR-2026-12'
  }, f.now + 2000, f.provider);
  a.equal(save1.execute.draftRevision, 2);
  a.equal(f.docs['publicDocuments/DOC_TERMOS_USO'], undefined);

  // Material publish creates immutable v1.0 and sanitized publicDocuments projection
  const pub1 = await execDoc(db, 'UID_PRES', {
    action: 'DOC_PUBLISH',
    boardId: f.boardId,
    instrumentId: 'DOC_TERMOS_USO',
    expectedInstrumentRevision: 2,
    expectedDraftRevision: 2
  }, f.now + 3000, f.provider);
  a.equal(pub1.execute.versionNumber, '1.0');
  a.equal(pub1.execute.publicUpdate, true);

  const v1Id = pub1.execute.publishedVersionId;
  const sealedV1Snapshot = JSON.stringify(f.docs['institutionalNormVersions/' + v1Id]);
  const pubV1 = f.docs['publicDocuments/DOC_TERMOS_USO'];
  a.equal(pubV1.published, true);
  a.equal(pubV1.documentCategory, 'POLICY');
  a.equal(pubV1.publicSlug, 'termos-de-uso');
  a.equal(pubV1.versionNumber, '1.0');
  a.equal(pubV1.publicUrl, null);
  a.equal(pubV1.manifestationMode, 'ACCEPTANCE');

  // New editorial draft does NOT alter published v1.0 in publicDocuments
  const save2 = await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE',
    boardId: f.boardId,
    instrumentId: 'DOC_TERMOS_USO',
    expectedInstrumentRevision: 3,
    changeNature: 'EDITORIAL',
    summary: 'Ajuste ortográfico de redação.',
    structuredContent: { ...structuredV1, preamble: 'Texto revisado em rascunho ainda não publicado.' }
  }, f.now + 4000, f.provider);
  a.equal(save2.execute.draftRevision, 1);
  a.equal(f.docs['publicDocuments/DOC_TERMOS_USO'].structuredContent.preamble, structuredV1.preamble);

  // Discard and re-save draft works safely, then editorial publish creates v1.1 without mutating v1.0
  await execDoc(db, 'UID_ADMIN', { action: 'DOC_DRAFT_DISCARD', boardId: f.boardId, instrumentId: 'DOC_TERMOS_USO', expectedInstrumentRevision: 4 }, f.now + 4500, f.provider);
  a.equal(f.docs['institutionalNormInstruments/DOC_TERMOS_USO'].activeDraft, null);

  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE',
    boardId: f.boardId,
    instrumentId: 'DOC_TERMOS_USO',
    expectedInstrumentRevision: 5,
    changeNature: 'EDITORIAL',
    summary: 'Correção ortográfica publicada.',
    structuredContent: { ...structuredV1, preamble: 'Texto revisado publicado na versão 1.1.' }
  }, f.now + 5000, f.provider);
  const pub2 = await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_TERMOS_USO', expectedInstrumentRevision: 6 }, f.now + 6000, f.provider);
  a.equal(pub2.execute.versionNumber, '1.1');
  a.equal(JSON.stringify(f.docs['institutionalNormVersions/' + v1Id]), sealedV1Snapshot);
  a.equal(f.docs['publicDocuments/DOC_TERMOS_USO'].versionNumber, '1.1');
  a.equal(f.docs['publicDocuments/DOC_TERMOS_USO'].historicalVersions.length, 1);

  // Scheduled automation worker preserves ACTIVE / ARCHIVED without resetting non-normative status
  const arch = await execDoc(db, 'UID_PRES', {
    action: 'DOC_ARCHIVE_OR_REVOKE',
    boardId: f.boardId,
    instrumentId: 'DOC_TERMOS_USO',
    expectedInstrumentRevision: 7,
    outcome: 'ARCHIVED',
    summary: 'Substituído por nova política consolidada.'
  }, f.now + 7000, f.provider);
  a.equal(arch.execute.lifecycleState, 'ARCHIVED');
  a.equal(f.docs['publicDocuments/DOC_TERMOS_USO'].published, false);
  a.equal(f.docs['publicDocuments/DOC_TERMOS_USO'].status, 'ARQUIVADA');

  const dueRes = await runDue({ db, now: f.now + 8000 });
  a.equal(f.docs['institutionalNormInstruments/DOC_TERMOS_USO'].lifecycleState, 'ARCHIVED');
  a(Array.isArray(dueRes));
});

test('GUIDANCE & REFERENCE proportional publishing, MEMBERS_ONLY isolation, negative authz, XSS & blocking guard', async () => {
  const f = setupCatalogFixture();
  const db = makeMemoryDb(f.docs);

  // GUIDANCE can publish MATERIAL directly without approvalReference; STRUCTURED_TEXT with link works
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER',
    boardId: f.boardId,
    instrumentId: 'DOC_GUIA_USO',
    documentCategory: 'GUIDANCE',
    documentSubtype: 'GUIA_EIXOS_REF',
    code: 'GUIA-USO',
    title: 'Guia de Uso e Eixos',
    description: 'Orientação sobre recursos e referência aos eixos.',
    accessLevel: 'PUBLIC',
    publicOrder: 20,
    canonicalFormat: 'STRUCTURED_TEXT',
    publicSlug: 'guia-de-uso',
    externalAuthorityRef: { kind: 'THEMATIC_AXES', route: 'eixos-tematicos' },
    initialDraft: {
      summary: 'Guia orientativo inicial.',
      structuredContent: {
        schemaVersion: 'institutional-doc-content-v1',
        format: 'SECTIONS_V1',
        sections: [{ id: 's1', heading: 'Introdução', body: 'Consulte o guia oficial de eixos.', links: [{ label: 'Abrir Eixos', href: '#/eixos-tematicos' }] }]
      },
      effectiveFrom: '2026-12-15'
    }
  }, f.now, f.provider);
  const pubG = await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_GUIA_USO', expectedInstrumentRevision: 1 }, f.now + 1000, f.provider);
  a.equal(pubG.execute.versionNumber, '1.0');
  a.equal(f.docs['publicDocuments/DOC_GUIA_USO'].documentCategory, 'GUIDANCE');

  // MEMBERS_ONLY REFERENCE never creates a publicDocuments entry
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER',
    boardId: f.boardId,
    instrumentId: 'DOC_ATA_MODELO',
    documentCategory: 'REFERENCE',
    documentSubtype: 'MODELO',
    code: 'MOD-01',
    title: 'Modelo Interno de Ata',
    description: 'Modelo restrito aos membros.',
    accessLevel: 'MEMBERS_ONLY',
    publicOrder: 30,
    canonicalFormat: 'STRUCTURED_TEXT',
    initialDraft: {
      summary: 'Modelo interno.',
      structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 's1', heading: 'Estrutura', body: 'Cabeçalho institucional padrão.' }] },
      effectiveFrom: '2026-12-15'
    }
  }, f.now + 2000, f.provider);
  const pubR = await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_ATA_MODELO', expectedInstrumentRevision: 1 }, f.now + 3000, f.provider);
  a.equal(pubR.execute.publicUpdate, false);
  a.equal(f.docs['publicDocuments/DOC_ATA_MODELO'], undefined);

  // Reader view returns all categories cleanly including REGIMENTO_GEAPA as NORMATIVE
  const readRes = await readAct({
    db, auth: makeAuth('UID_ADMIN', f.now + 4000), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'actRead', request: { route: '/admin/gestao-institucional', params: { section: 'norms', view: 'instruments', instrument: '', query: '', visibility: 'VISIBLE', page: 1 } } }
  });
  const instruments = readRes.result.data.normManagement.instruments;
  a.equal(instruments.find(x => x.id === 'REGIMENTO_GEAPA').documentCategory, 'NORMATIVE');
  a.equal(instruments.find(x => x.id === 'DOC_GUIA_USO').documentCategory, 'GUIDANCE');
  a.equal(instruments.find(x => x.id === 'DOC_ATA_MODELO').documentCategory, 'REFERENCE');

  // Normative workflow refused on GUIDANCE; DOC_* refused on NORMATIVE
  await a.rejects(execDoc(db, 'UID_ADMIN', { action: 'NORM_INSTRUMENT_REVOKE', boardId: f.boardId, instrumentId: 'DOC_GUIA_USO', expectedInstrumentRevision: 2, summary: 'Tentativa indevida via fluxo normativo.', approvedOn: '2026-12-15', effectiveFrom: '2026-12-15', minutesEvidence: { mode: 'UPLOADED_ATTACHMENT', accessLevel: 'BOARD_RESTRICTED', file: makePdf('ATA') } }, f.now + 5000, f.provider), /PROCEDURE_STATE_INVALID/);
  await a.rejects(execDoc(db, 'UID_ADMIN', { action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'REGIMENTO_GEAPA', expectedInstrumentRevision: 1, title: 'Tentativa indevida em norma.' }, f.now + 5000, f.provider), /PROCEDURE_STATE_INVALID/);

  // Negative security: blockingEnforced: true and unsafe XSS/javascript: links rejected
  await a.rejects(execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_GUIA_USO', expectedInstrumentRevision: 2,
    manifestationConfig: { mode: 'ACCEPTANCE', targetAudiences: ['ACTIVE_MEMBER'], blockingEnforced: true }
  }, f.now + 5500, f.provider), /COMMAND_PAYLOAD_INVALID/);

  await a.rejects(execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_GUIA_USO', expectedInstrumentRevision: 2,
    structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 's1', heading: 'XSS', body: '<script>alert(1)</script>' }] }
  }, f.now + 5600, f.provider), /COMMAND_PAYLOAD_INVALID/);

  await a.rejects(execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_GUIA_USO', expectedInstrumentRevision: 2,
    structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 's1', heading: 'Link', body: 'Texto', links: [{ label: 'Bad', href: 'javascript:alert(1)' }] }] }
  }, f.now + 5700, f.provider), /COMMAND_PAYLOAD_INVALID/);

  // Unauthorized roles: Diretor de Comunicação, Assessor, Membro, and Vice without vacancy are denied
  for (const [uid, rx] of [['UID_COM', /AUTHORIZATION_DENIED/], ['UID_ASS', /AUTHORIZATION_DENIED/], ['UID_MEM', /AUTHORIZATION_DENIED/], ['UID_VICE', /PRESIDENTIAL_SUBSTITUTION_REQUIRED/]]) {
    await a.rejects(execDoc(db, uid, {
      action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_GUIA_USO', expectedInstrumentRevision: 2, description: 'Tentativa não autorizada.'
    }, f.now + 5800, f.provider), rx);
  }

  // Codex P2 regressions:
  // (a) Partial DOC_DRAFT_SAVE preserves previously saved draft title/description
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_DRAFT_KEEP', documentCategory: 'GUIDANCE', documentSubtype: 'MANUAL',
    code: 'MAN-KEEP', title: 'Título Original Publicado', description: 'Descrição Original Publicada', accessLevel: 'MEMBERS_ONLY', publicOrder: 50,
    canonicalFormat: 'OFFICIAL_PDF', initialDraft: { summary: 'Rascunho inicial sem publicação.', officialPdf: makePdf('MAN_KEEP_V1') }
  }, f.now + 6000, f.provider);
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_DRAFT_KEEP', expectedInstrumentRevision: 1,
    title: 'Título Editado em Rascunho', description: 'Descrição Editada em Rascunho'
  }, f.now + 6100, f.provider);
  const partialSave = await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_DRAFT_KEEP', expectedInstrumentRevision: 2,
    summary: 'Salvamento parcial mantendo título e descrição do rascunho.'
  }, f.now + 6200, f.provider);
  a.equal(partialSave.execute.state, 'COMPLETED');
  a.equal(f.docs['institutionalNormInstruments/DOC_DRAFT_KEEP'].activeDraft.title, 'Título Editado em Rascunho');
  a.equal(f.docs['institutionalNormInstruments/DOC_DRAFT_KEEP'].activeDraft.description, 'Descrição Editada em Rascunho');

  // (b) PUBLIC OFFICIAL_PDF without publicUrl is rejected at publish time
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_PUB_NO_URL', documentCategory: 'GUIDANCE', documentSubtype: 'MANUAL',
    code: 'MAN-PUB', title: 'Manual Público PDF', description: 'Sem publicUrl definida ainda.', accessLevel: 'PUBLIC', publicOrder: 51,
    canonicalFormat: 'OFFICIAL_PDF', initialDraft: { summary: 'Rascunho PDF sem link público.', officialPdf: makePdf('MAN_PUB_V1') }
  }, f.now + 6300, f.provider);
  await a.rejects(execDoc(db, 'UID_ADMIN', {
    action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_PUB_NO_URL', expectedInstrumentRevision: 1
  }, f.now + 6400, f.provider), /DOCUMENT_FILE_INVALID/);
});

test('compose-editorial-rules admits new publicDocuments optional fields without touching prefix/suffix', () => {
  const sample = fs.readFileSync(path.join(__dirname, 'fixtures/synthetic-full-base.rules'), 'utf8');
  const legacySample = sample
    .replace("['id','schemaVersion','published','sanitized','year','date','title','description','imageUrl','order','sourceHash','updatedAt','revision']", "['id','schemaVersion','published','sanitized','year','date','title','description','imageUrl','order','sourceHash','updatedAt','revision']")
    .replace("published(resource.data,'geapa-public-document-v1',\n        ['id','schemaVersion','published','sanitized','type','title','summary','status','year','publicUrl','order'])", "published(resource.data,'geapa-public-document-v1',['id','schemaVersion','published','sanitized','type','title','summary','status','year','publicUrl','order'])");
  const baseWithLegacyDoc = sample.replace(
    /match \/publicDocuments\/\{id\} \{[\s\S]*?\n    \}/,
    "match /publicDocuments/{id} {\n      allow get: if resource.data.id == id && resource.data.status == 'VIGENTE' && published(resource.data,'geapa-public-document-v1',['id','schemaVersion','published','sanitized','type','title','summary','status','year','publicUrl','order']);\n    }"
  );
  const res = transformEditorialRules(baseWithLegacyDoc, { release: 'synthetic-base', ruleset: 'synthetic-composed' });
  a(res.rules.includes("'documentCategory','documentSubtype','publicSlug','canonicalFormat','structuredContent','manifestationMode','parentDocumentId','annexLabel','versionNumber'"));
  a(res.rules.includes("status in ['VIGENTE','VIGENCIA_FUTURA']"));

  const baseWith26KeyDoc = sample.replace(
    /match \/publicDocuments\/\{id\} \{[\s\S]*?\n    \}/,
    "match /publicDocuments/{id} {\n      allow get: if database == '(default)' && resource.data.id == id && resource.data.status in ['VIGENTE','VIGENCIA_FUTURA']\n        && published(resource.data,'geapa-public-document-v1',['id','schemaVersion','published','sanitized','type','code','title','summary','status','validityState','year','publicUrl','order','versionId','versionLabel','officialDenomination','editorialRevision','approvedOn','effectiveFrom','publishedAt','officialSha256','officialFileIntegrity','pendingEffectiveUpdate','upcomingVersion','historicalVersions','replacedInstruments']);\n      allow list: if database == '(default)' && boundedQuery(101) && resource.data.status in ['VIGENTE','VIGENCIA_FUTURA'] && resource.data.published == true && resource.data.sanitized == true && resource.data.schemaVersion == 'geapa-public-document-v1';\n      allow write: if false;\n    }"
  );
  const res26 = transformEditorialRules(baseWith26KeyDoc, { release: 'synthetic-2b2d', ruleset: 'synthetic-composed-2b2d' });
  a(res26.rules.includes("'documentCategory','documentSubtype','publicSlug','canonicalFormat','structuredContent','manifestationMode','parentDocumentId','annexLabel','versionNumber'"));
  a.equal(res26.manifest.unchangedPrefixSha256, res.manifest.unchangedPrefixSha256);
  a.equal(res26.manifest.unchangedSuffixSha256, res.manifest.unchangedSuffixSha256);
});

test('Per-version visibility transitions, mixed history, linked documents, attachments & policy editorial guard', async () => {
  const f = setupCatalogFixture();
  const db = makeMemoryDb(f.docs);

  // 1) Restricted (MEMBERS_ONLY) current version (with parent + annexLabel) followed by PUBLIC future-effective version removing parent linkage & updating deferred metadata
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_MIXED_A',
    documentCategory: 'GUIDANCE', documentSubtype: 'MANUAL', code: 'MIX-A',
    title: 'Manual Interno V1 Secreto', shortName: 'Manual V1 Priv', description: 'Versão interna v1.', accessLevel: 'MEMBERS_ONLY', publicOrder: 10,
    canonicalFormat: 'STRUCTURED_TEXT', parentDocumentId: 'REGIMENTO_GEAPA', annexLabel: 'Anexo Privado V1',
    initialDraft: {
      summary: 'Resumo interno confidencial v1.',
      effectiveFrom: '2026-12-15',
      structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 'priv1', heading: 'Uso Interno', body: 'Conteúdo restrito aos membros.' }] }
    }
  }, f.now, f.provider);
  await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_MIXED_A', expectedInstrumentRevision: 1 }, f.now + 1000, f.provider);
  a.equal(f.docs['publicDocuments/DOC_MIXED_A'], undefined);

  // Draft v2 PUBLIC effective in future (2026-12-22), clearing parentDocumentId and changing shortName/description/publicOrder/canonicalFormat
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_MIXED_A', expectedInstrumentRevision: 2,
    title: 'Manual Público V2 Futuro', shortName: 'Manual V2 Pub', description: 'Versão pública programada v2.', accessLevel: 'PUBLIC',
    publicOrder: 7, publicSlug: 'manual-publico-futuro', parentDocumentId: null, annexLabel: null, changeNature: 'MATERIAL',
    summary: 'Nova edição pública futura v2.', effectiveFrom: '2026-12-22',
    structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 'pub2', heading: 'Seção Pública', body: 'Conteúdo aprovado apenas para v2.' }] }
  }, f.now + 2000, f.provider);
  await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_MIXED_A', expectedInstrumentRevision: 3 }, f.now + 3000, f.provider);

  const pubFutureOnly = f.docs['publicDocuments/DOC_MIXED_A'];
  a.ok(pubFutureOnly, 'Future PUBLIC version may be announced without exposing restricted v1');
  a.equal(pubFutureOnly.status, 'VIGENCIA_FUTURA');
  a.equal(pubFutureOnly.title, 'Manual V2 Pub');
  a.equal(pubFutureOnly.order, 7);
  a.equal(pubFutureOnly.parentDocumentId, undefined);
  a.equal(pubFutureOnly.annexLabel, undefined);
  a.equal(pubFutureOnly.summary, 'Nova edição pública futura v2.');
  a.equal(pubFutureOnly.historicalVersions.length, 0);
  a(!JSON.stringify(pubFutureOnly).includes('Conteúdo restrito aos membros'));
  a(!JSON.stringify(pubFutureOnly).includes('Resumo interno confidencial v1'));
  a(!JSON.stringify(pubFutureOnly).includes('Anexo Privado V1'));
  a.equal(f.docs['institutionalNormInstruments/DOC_MIXED_A'].publicAccess, 'MEMBERS_ONLY');
  a.equal(f.docs['institutionalNormInstruments/DOC_MIXED_A'].shortName, 'Manual V1 Priv');

  // When 2026-12-22 arrives, reconcileValidity promotes v2 to VIGENTE, restores deferred metadata, and avoids leaking v1
  const futureClock = Date.parse('2026-12-22T14:00:00-04:00');
  await runDue({ db, hooks: { clock: () => futureClock } });
  const pubPromoted = f.docs['publicDocuments/DOC_MIXED_A'];
  a.equal(pubPromoted.status, 'VIGENTE');
  a.equal(pubPromoted.published, true);
  a.equal(pubPromoted.versionNumber, '2.0');
  a.equal(pubPromoted.title, 'Manual V2 Pub');
  a.equal(pubPromoted.order, 7);
  a.equal(pubPromoted.parentDocumentId, undefined);
  a.equal(pubPromoted.historicalVersions.length, 0);
  a.equal(f.docs['institutionalNormInstruments/DOC_MIXED_A'].publicAccess, 'PUBLIC');
  a.equal(f.docs['institutionalNormInstruments/DOC_MIXED_A'].shortName, 'Manual V2 Pub');
  a.equal(f.docs['institutionalNormInstruments/DOC_MIXED_A'].description, 'Versão pública programada v2.');
  a.equal(f.docs['institutionalNormInstruments/DOC_MIXED_A'].publicOrder, 7);
  a.equal(f.docs['institutionalNormInstruments/DOC_MIXED_A'].parentDocumentId, null);
  a.equal(f.docs['institutionalNormInstruments/DOC_MIXED_A'].annexLabel, null);

  // 2) PUBLIC current followed by MEMBERS_ONLY future-effective -> must NOT leak future restricted in upcomingVersion, and MUST hide on effectiveFrom
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_MIXED_A', expectedInstrumentRevision: 5,
    title: 'Manual Fechado V3 Restrito', accessLevel: 'MEMBERS_ONLY', changeNature: 'MATERIAL',
    summary: 'Edição restrita secreta v3.', effectiveFrom: '2026-12-28',
    structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 'priv3', heading: 'Restrito V3', body: 'Texto confidencial v3.' }] }
  }, futureClock + 1000, f.provider);
  await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_MIXED_A', expectedInstrumentRevision: 6 }, futureClock + 2000, f.provider);

  const pubDuringPendingRestricted = f.docs['publicDocuments/DOC_MIXED_A'];
  a.equal(pubDuringPendingRestricted.status, 'VIGENTE');
  a.equal(pubDuringPendingRestricted.versionNumber, '2.0');
  a.equal(pubDuringPendingRestricted.upcomingVersion, null);
  a(!JSON.stringify(pubDuringPendingRestricted).includes('Restrito V3'));
  a(!JSON.stringify(pubDuringPendingRestricted).includes('Edição restrita secreta v3'));

  // Advance clock to 2026-12-28 -> reconcileValidity unpublishes & clears publicDocuments
  const hideClock = Date.parse('2026-12-28T14:00:00-04:00');
  await runDue({ db, hooks: { clock: () => hideClock } });
  const pubHidden = f.docs['publicDocuments/DOC_MIXED_A'];
  a.equal(pubHidden.published, false);
  a.equal(pubHidden.status, 'RESTRITO');
  a.equal(pubHidden.summary, '');
  a.equal(pubHidden.structuredContent, undefined);
  a.deepEqual(pubHidden.historicalVersions, []);
  a.equal(f.docs['institutionalNormInstruments/DOC_MIXED_A'].publicAccess, 'MEMBERS_ONLY');

  // Publish v4 PUBLIC immediately -> historicalVersions includes ONLY v2 (PUBLIC), omitting v1 and v3 (MEMBERS_ONLY)
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_MIXED_A', expectedInstrumentRevision: 8,
    title: 'Manual Público V4 Consolidado', accessLevel: 'PUBLIC', changeNature: 'MATERIAL',
    summary: 'Retorno ao público v4.', effectiveFrom: '2026-12-28',
    structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 'pub4', heading: 'V4 Pública', body: 'Conteúdo público v4.' }] }
  }, hideClock + 1000, f.provider);
  await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_MIXED_A', expectedInstrumentRevision: 9 }, hideClock + 2000, f.provider);

  const pubV4 = f.docs['publicDocuments/DOC_MIXED_A'];
  a.equal(pubV4.status, 'VIGENTE');
  a.equal(pubV4.versionNumber, '4.0');
  a.equal(pubV4.historicalVersions.length, 1);
  a.equal(pubV4.historicalVersions[0].versionNumber, '2.0');
  a(!JSON.stringify(pubV4).includes('confidencial v1'));
  a(!JSON.stringify(pubV4).includes('confidencial v3'));

  // Immediate PUBLIC -> MEMBERS_ONLY hides immediately
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_MIXED_A', expectedInstrumentRevision: 10,
    title: 'Manual Recolhido V5', accessLevel: 'MEMBERS_ONLY', changeNature: 'MATERIAL',
    summary: 'Recolhimento imediato.', effectiveFrom: '2026-12-28',
    structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 'priv5', heading: 'V5', body: 'Recolhido.' }] }
  }, hideClock + 3000, f.provider);
  await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_MIXED_A', expectedInstrumentRevision: 11 }, hideClock + 4000, f.provider);
  a.equal(f.docs['publicDocuments/DOC_MIXED_A'].published, false);
  a.equal(f.docs['publicDocuments/DOC_MIXED_A'].status, 'RESTRITO');

  // 3) Linked child document omits parentDocumentId if parent is not currently public, and BOARD_ONLY PDF blocks non-director
  const boardPdf = makePdf('ANEXO_BOARD');
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_LINKED_PRIV',
    documentCategory: 'REFERENCE', documentSubtype: 'DOCUMENTO_INSTITUCIONAL'.includes('X') ? 'X' : 'REFERENCIA_INSTITUCIONAL',
    code: 'ANX-PRIV', title: 'Anexo Público de Pai Restrito', description: 'Teste vínculo.', accessLevel: 'PUBLIC', publicOrder: 11,
    canonicalFormat: 'STRUCTURED_TEXT', parentDocumentId: 'DOC_MIXED_A', annexLabel: 'Anexo I',
    initialDraft: { summary: 'Anexo público v1.', effectiveFrom: '2026-12-15', structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 'a1', heading: 'Anexo', body: 'Texto público do anexo.' }] } }
  }, f.now + 7000, f.provider);
  await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_LINKED_PRIV', expectedInstrumentRevision: 1 }, f.now + 7100, f.provider);
  a.equal(f.docs['publicDocuments/DOC_LINKED_PRIV'].parentDocumentId, undefined);
  a.equal(f.docs['publicDocuments/DOC_LINKED_PRIV'].annexLabel, undefined);

  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_BOARD_PDF',
    documentCategory: 'REFERENCE', documentSubtype: 'DOCUMENTO_HISTORICO', code: 'BRD-PDF',
    title: 'Dossiê Diretoria PDF', description: 'Acesso restrito diretoria.', accessLevel: 'BOARD_ONLY', publicOrder: 12,
    canonicalFormat: 'OFFICIAL_PDF',
    initialDraft: { summary: 'Somente diretoria.', effectiveFrom: '2026-12-15', officialPdf: boardPdf }
  }, f.now + 7200, f.provider);
  const pubBoard = await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_BOARD_PDF', expectedInstrumentRevision: 1 }, f.now + 7300, f.provider);
  const boardVer = f.docs['institutionalNormVersions/' + pubBoard.execute.publishedVersionId];
  await a.rejects(manageNorms({
    db, auth: makeAuth('UID_MEM', f.now + 7400), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'institutionalNormAttachment', request: { sourceKind: 'VERSION', id: boardVer.id, fileId: boardVer.officialFile.fileId } },
    hooks: { clock: () => f.now + 7400, pdfProvider: f.provider }
  }), /AUTHORIZATION_DENIED|M13_AUTHZ_DENIED/);
  await a.rejects(manageNorms({
    db, auth: makeAuth('UID_ASS', f.now + 7400), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'institutionalNormAttachment', request: { sourceKind: 'VERSION', id: boardVer.id, fileId: boardVer.officialFile.fileId } },
    hooks: { clock: () => f.now + 7400, pdfProvider: f.provider }
  }), /AUTHORIZATION_DENIED|M13_AUTHZ_DENIED/);
  const dirDl = await manageNorms({
    db, auth: makeAuth('UID_ADMIN', f.now + 7400), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'institutionalNormAttachment', request: { sourceKind: 'VERSION', id: boardVer.id, fileId: boardVer.officialFile.fileId } },
    hooks: { clock: () => f.now + 7400, pdfProvider: f.provider }
  });
  a.equal(dirDl.result.mime, 'application/pdf');
  a(Buffer.from(dirDl.result.contentBase64, 'base64').toString('utf8').includes('ANEXO_BOARD'));

  // 4) Policy structural safeguard: changing visibility, manifestation mode, targetAudiences, or parentDocumentId under EDITORIAL is rejected with BASIS_REQUIRED
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_POL_GUARD',
    documentCategory: 'POLICY', documentSubtype: 'POLITICA_PRIVACIDADE', code: 'POL-GRD',
    title: 'Política de Privacidade Teste', description: 'Política protegida.', accessLevel: 'PUBLIC', publicOrder: 15,
    canonicalFormat: 'STRUCTURED_TEXT', publicSlug: 'privacidade-teste',
    manifestationConfig: { mode: 'ACCEPTANCE', targetAudiences: ['ACTIVE_MEMBER'], blockingEnforced: false },
    initialDraft: {
      summary: 'Aprovada pela diretoria v1.', effectiveFrom: '2026-12-15', approvalReference: 'ATA-POL-01',
      structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 'p1', heading: 'Dados', body: 'Tratamento autorizado.' }] }
    }
  }, f.now + 7500, f.provider);
  await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_POL_GUARD', expectedInstrumentRevision: 1 }, f.now + 7600, f.provider);

  const polBaseSc = { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 'p1', heading: 'Dados', body: 'Tratamento autorizado.' }] };
  const structuralAttempts = [
    { accessLevel: 'MEMBERS_ONLY', structuredContent: polBaseSc, summary: 'Mudando visibilidade sem aprovação material.' },
    { accessLevel: 'PUBLIC', manifestationConfig: { mode: 'NONE', targetAudiences: [], blockingEnforced: false }, structuredContent: polBaseSc, summary: 'Removendo modalidade sem aprovação.' },
    { accessLevel: 'PUBLIC', manifestationConfig: { mode: 'ACCEPTANCE', targetAudiences: ['ACTIVE_MEMBER', 'CANDIDATE'], blockingEnforced: false }, structuredContent: polBaseSc, summary: 'Mudando público-alvo sem aprovação.' },
    { accessLevel: 'PUBLIC', manifestationConfig: { mode: 'ACCEPTANCE', targetAudiences: ['ACTIVE_MEMBER'], blockingEnforced: false }, parentDocumentId: 'DOC_LINKED_PRIV', structuredContent: polBaseSc, summary: 'Mudando vínculo sem aprovação.' }
  ];
  let rev = 2;
  for (const patch of structuralAttempts) {
    await execDoc(db, 'UID_ADMIN', {
      action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_POL_GUARD', expectedInstrumentRevision: rev,
      changeNature: 'EDITORIAL', ...patch
    }, f.now + 7700 + rev * 100, f.provider);
    rev += 1;
    await a.rejects(execDoc(db, 'UID_ADMIN', {
      action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_POL_GUARD', expectedInstrumentRevision: rev
    }, f.now + 7750 + rev * 100, f.provider), /BASIS_REQUIRED/);
  }

  // Purely textual edit under EDITORIAL without structural change STILL works without new approvalReference
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_POL_GUARD', expectedInstrumentRevision: rev,
    accessLevel: 'PUBLIC', manifestationConfig: { mode: 'ACCEPTANCE', targetAudiences: ['ACTIVE_MEMBER'], blockingEnforced: false },
    parentDocumentId: null, changeNature: 'EDITORIAL', summary: 'Ajuste puramente textual mantendo estrutura.',
    structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 'p1', heading: 'Dados', body: 'Tratamento autorizado (texto revisado).' }] }
  }, f.now + 8500, f.provider);
  rev += 1;
  const polEd = await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_POL_GUARD', expectedInstrumentRevision: rev }, f.now + 8600, f.provider);
  a.equal(polEd.execute.versionNumber, '1.1');
});

test('officialVersionNumber preserves 1.1 / 2.2 with internalSequenceNumber 1.0 and BOARD_ONLY stays hidden in readView', async () => {
  const f = setupCatalogFixture();
  const db = makeMemoryDb(f.docs);

  // Invalid officialVersionNumber rejected
  await a.rejects(execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_BAD_VER',
    documentCategory: 'POLICY', documentSubtype: 'TERMOS_DE_USO', code: 'TER-BAD',
    title: 'Termos Inválidos Teste', description: 'Versão fora do padrão.', accessLevel: 'PUBLIC', publicOrder: 20,
    canonicalFormat: 'STRUCTURED_TEXT',
    initialDraft: {
      summary: 'Versão inválida para teste.', effectiveFrom: '2026-12-15', officialVersionNumber: '0.1',
      structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 's1', heading: 'Item', body: 'Corpo válido.' }] }
    }
  }, f.now + 100, f.provider), /COMMAND_PAYLOAD_INVALID/);

  // Termos 1.1 (PUBLIC) with officialVersionNumber: '1.1'
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_TERMOS_11',
    documentCategory: 'POLICY', documentSubtype: 'TERMOS_DE_USO', code: 'TER-11',
    title: 'Termos de Uso do Portal GEAPA', description: 'Regras de uso do Portal.', accessLevel: 'PUBLIC', publicOrder: 11,
    canonicalFormat: 'STRUCTURED_TEXT', publicSlug: 'termos-uso-11',
    manifestationConfig: { mode: 'ACCEPTANCE', targetAudiences: ['ACTIVE_MEMBER'], blockingEnforced: false },
    initialDraft: {
      summary: 'Publicação oficial aprovada pela Diretoria.', effectiveFrom: '2026-12-15',
      approvalReference: 'ATA-TESTE-11', officialVersionNumber: '1.1',
      structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 't1', heading: 'Uso', body: 'Texto dos termos.' }] }
    }
  }, f.now + 200, f.provider);
  const pubT = await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_TERMOS_11', expectedInstrumentRevision: 1 }, f.now + 300, f.provider);
  a.equal(pubT.execute.versionNumber, '1.1');
  a.equal(pubT.execute.internalSequenceNumber, '1.0');
  const tv = f.docs['institutionalNormVersions/' + pubT.execute.publishedVersionId];
  a.equal(tv.version, 'v1.1');
  a.equal(tv.versionNumber, '1.1');
  a.equal(tv.internalSequenceNumber, '1.0');
  a.equal(tv.officialVersionNumber, '1.1');
  const pubDoc = f.docs['publicDocuments/DOC_TERMOS_11'];
  a.equal(pubDoc.published, true);
  a.equal(pubDoc.versionNumber, '1.1');
  a.equal(pubDoc.versionLabel, 'v1.1');
  a.equal(pubDoc.internalSequenceNumber, undefined);

  // Duplicate officialVersionNumber on same instrument rejected
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_TERMOS_11', expectedInstrumentRevision: 2,
    changeNature: 'EDITORIAL', officialVersionNumber: '1.1', summary: 'Tentando repetir versão oficial.',
    structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 't1', heading: 'Uso', body: 'Texto revisado.' }] }
  }, f.now + 400, f.provider);
  await a.rejects(execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_TERMOS_11', expectedInstrumentRevision: 3 }, f.now + 500, f.provider), /OPERATION_CONFLICT/);

  // Natural editorial increment 1.1 -> 1.2 (internal 1.0 -> 1.1)
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_TERMOS_11', expectedInstrumentRevision: 3,
    changeNature: 'EDITORIAL', officialVersionNumber: null, summary: 'Ajuste editorial pós 1.1.',
    structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 't1', heading: 'Uso', body: 'Texto revisado editorialmente.' }] }
  }, f.now + 600, f.provider);
  const pubT2 = await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_TERMOS_11', expectedInstrumentRevision: 4 }, f.now + 700, f.provider);
  a.equal(pubT2.execute.versionNumber, '1.2');
  a.equal(pubT2.execute.internalSequenceNumber, '1.1');

  // Auto-generated version collision after explicit lower override MUST be rejected
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_TERMOS_11', expectedInstrumentRevision: 5,
    changeNature: 'EDITORIAL', officialVersionNumber: '1.1'.replace('1.1', '1.0'), summary: 'Override menor para testar colisão.',
    structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 't1', heading: 'Uso', body: 'Override menor.' }] }
  }, f.now + 720, f.provider);
  await execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_TERMOS_11', expectedInstrumentRevision: 6 }, f.now + 740, f.provider);
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_TERMOS_11', expectedInstrumentRevision: 7,
    changeNature: 'EDITORIAL', officialVersionNumber: null, summary: 'Auto-incremento que colidiria com 1.1.',
    structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 't1', heading: 'Uso', body: 'Colisão automática.' }] }
  }, f.now + 760, f.provider);
  await a.rejects(execDoc(db, 'UID_ADMIN', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_TERMOS_11', expectedInstrumentRevision: 8 }, f.now + 780, f.provider), /OPERATION_CONFLICT/);

  // Política Interna 2.2 (BOARD_ONLY) with officialVersionNumber: '2.2' + PDF
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_POL_INT_22',
    documentCategory: 'POLICY', documentSubtype: 'POLITICA_GESTAO_DADOS', code: 'PGD-22',
    title: 'Política Interna de Gestão de Dados', description: 'Uso restrito à Diretoria.', accessLevel: 'BOARD_ONLY', publicOrder: 30,
    canonicalFormat: 'OFFICIAL_PDF',
    manifestationConfig: { mode: 'NONE', targetAudiences: [], blockingEnforced: false },
    initialDraft: {
      summary: 'Aprovada pela Diretoria.', effectiveFrom: '2026-12-15',
      approvalReference: 'ATA-TESTE-22', officialVersionNumber: '2.2', officialPdf: makePdf('POL_INT_22')
    }
  }, f.now + 800, f.provider);
  const pubP = await execDoc(db, 'UID_PRES', { action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_POL_INT_22', expectedInstrumentRevision: 1 }, f.now + 900, f.provider);
  a.equal(pubP.execute.versionNumber, '2.2');
  a.equal(pubP.execute.internalSequenceNumber, '1.0');
  a.equal(f.docs['publicDocuments/DOC_POL_INT_22'], undefined);

  // readView hides BOARD_ONLY instrument from non-director, exposes to director
  const { createDomain } = require('../src/domain.cjs');
  const { encode } = require('../src/firestore.cjs');
  const encodedDocs = {};
  for (const [k, v] of Object.entries(f.docs)) {
    if (v && typeof v === 'object') encodedDocs[k] = encode(v);
  }
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: EXECUTOR, settings: { commands: [], policyIds: [], jobs: [] } });
    if (x.kind === 'query') {
      const col = x.plan.collection;
      const rows = Object.entries(encodedDocs)
        .filter(([k]) => k.startsWith(col + '/') && !k.slice(col.length + 1).includes('/'))
        .sort(([k1], [k2]) => k1.localeCompare(k2))
        .filter(([k]) => (x.plan.filters || []).every(fl => fl.op === 'EQUAL' ? f.docs[k]?.[fl.field] === fl.value : true))
        .map(([path, data]) => ({ path, data, updateTime: new Date(f.now).toISOString() }));
      return JSON.stringify(rows);
    }
    return 'null';
  });
  const callReadView = uid => JSON.parse(domain.run(`(x)=>{
    const raw=x.docs, F=f4Firestore_(), cache={};
    const get=p=>{if(!Object.prototype.hasOwnProperty.call(raw,p))return undefined;if(!Object.prototype.hasOwnProperty.call(cache,p))cache[p]=F.decode(raw[p]);return cache[p];};
    return f4InstitutionalNormManagement_().readView(get,{config:nodeConfig,identity:{uid:x.uid,expiresAt:x.now+60000}},x.now);
  }`, { docs: encodedDocs, uid, now: f.now + 950 }));

  const memberView = callReadView('UID_MEM');
  a.equal(memberView.instruments.some(i => i.id === 'DOC_POL_INT_22'), false, 'BOARD_ONLY must be hidden from non-director in readView');
  a.equal(memberView.instruments.some(i => i.id === 'DOC_TERMOS_11'), true, 'PUBLIC document stays visible to member');
  a.equal(memberView.availableMinutes.length, 0);

  const dirView = callReadView('UID_ADMIN');
  const polView = dirView.instruments.find(i => i.id === 'DOC_POL_INT_22');
  a.ok(polView, 'BOARD_ONLY must be visible to active director in readView');
  a.equal(polView.versions[0].versionNumber, '2.2');
  a.equal(polView.versions[0].internalSequenceNumber, '1.0');

  // Non-director still receives pendingAlreadyEffective / supersededPendingPublication without update details
  const regInst = f.docs['institutionalNormInstruments/REGIMENTO_GEAPA'];
  const idxDoc = f.docs['institutionalNormInstruments/index'];
  encodedDocs['institutionalNormUpdates/UPD_EFF_TEST'] = encode({
    id: 'UPD_EFF_TEST', instrumentId: 'REGIMENTO_GEAPA', state: 'IN_CONFERENCE', nature: 'NORMATIVE',
    effectiveFrom: '2026-12-01', submittedAt: f.now - 1000, authorPersonId: 'PES_ADMIN', boardId: f.boardId,
    conference: { endsAt: f.now + 86400000 }
  });
  encodedDocs['institutionalNormInstruments/REGIMENTO_GEAPA'] = encode({ ...regInst, activeUpdateId: 'UPD_EFF_TEST' });
  encodedDocs['institutionalNormInstruments/index'] = encode({ ...idxDoc, updateIds: [...(idxDoc.updateIds || []), 'UPD_EFF_TEST'] });
  f.docs['institutionalNormUpdates/UPD_EFF_TEST'] = {
    id: 'UPD_EFF_TEST', instrumentId: 'REGIMENTO_GEAPA', state: 'IN_CONFERENCE', nature: 'NORMATIVE',
    effectiveFrom: '2026-12-01', submittedAt: f.now - 1000, authorPersonId: 'PES_ADMIN', boardId: f.boardId,
    conference: { endsAt: f.now + 86400000 }
  };
  const memberPendingView = callReadView('UID_MEM').instruments.find(i => i.id === 'REGIMENTO_GEAPA');
  a.equal(memberPendingView.pendingAlreadyEffective, true, 'non-director must still see pendingAlreadyEffective warning');
  a.equal(memberPendingView.versions.some(v => v.supersededPendingPublication === true), true, 'non-director must still see supersededPendingPublication');
  a.equal(memberPendingView.updates.length, 0, 'non-director must not receive private update details');
  delete encodedDocs['institutionalNormUpdates/UPD_EFF_TEST'];
  delete f.docs['institutionalNormUpdates/UPD_EFF_TEST'];
  encodedDocs['institutionalNormInstruments/REGIMENTO_GEAPA'] = encode(regInst);
  encodedDocs['institutionalNormInstruments/index'] = encode(idxDoc);

  // Ex-director (mandate ended) denied attachment access
  const exFn = { ...f.docs['memberFunctions/FN_PES_COM'], endDateReal: '2026-12-01' };
  f.docs['memberFunctions/FN_PES_COM'] = exFn;
  await a.rejects(manageNorms({
    db, auth: makeAuth('UID_COM', f.now + 1000), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
    body: { action: 'institutionalNormAttachment', request: { sourceKind: 'VERSION', id: pubP.execute.publishedVersionId, fileId: f.docs['institutionalNormVersions/' + pubP.execute.publishedVersionId].officialFile.fileId } },
    hooks: { clock: () => f.now + 1000, pdfProvider: f.provider }
  }), /AUTHORIZATION_DENIED|M13_AUTHZ_DENIED|ACCESS_REVOKED/);
});

test('DOC_PUBLISH distinguishes deliberation date, evidence recording, publication and vigência (and preserves null when indeterminate)', async () => {
  const f = setupCatalogFixture();
  const db = makeMemoryDb(f.docs);
  const pubNow = f.now; // 2026-12-15 (civil date in fixture)
  const expectedPubCivil = new Date(pubNow - 4 * 3600000).toISOString().slice(0, 10);

  // Case 1: Explicit historical deliberation date distinct from publication & future vigência
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_DATES_EXP',
    documentCategory: 'POLICY', documentSubtype: 'TERMOS_DE_USO', code: 'DAT-EXP',
    title: 'Política com Datas Distintas', description: 'Teste de separação temporal.',
    accessLevel: 'PUBLIC', publicOrder: 40, canonicalFormat: 'STRUCTURED_TEXT',
    publicSlug: 'datas-distintas',
    initialDraft: {
      summary: 'Publicação com deliberação em data histórica distinta.',
      approvalReference: 'ATA-HIST-01',
      approvedOn: '2026-12-01',
      effectiveFrom: '2027-01-15',
      officialVersionNumber: '1.1',
      structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 'd1', heading: 'Vigência', body: 'Texto de teste.' }] }
    }
  }, pubNow, f.provider);

  const pubExp = await execDoc(db, 'UID_PRES', {
    action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_DATES_EXP', expectedInstrumentRevision: 1
  }, pubNow + 1000, f.provider);
  const vExp = f.docs['institutionalNormVersions/' + pubExp.execute.publishedVersionId];
  const aprExp = f.docs['institutionalNormApprovals/' + vExp.approvalRef];
  a.equal(vExp.approvedOn, '2026-12-01');
  a.equal(vExp.approvalDateStatus, 'INFORMED');
  a.equal(vExp.evidenceRecordedAt, pubNow + 1000);
  a.equal(vExp.publishedAt, pubNow + 1000);
  a.equal(vExp.effectiveFrom, '2027-01-15');
  a.notEqual(vExp.approvedOn, expectedPubCivil);
  a.equal(aprExp.approvedOn, '2026-12-01');
  a.equal(aprExp.approvalDateStatus, 'INFORMED');
  a.equal(aprExp.recordedAt, pubNow + 1000);
  a.equal(aprExp.effectiveFrom, '2027-01-15');
  a.equal(f.docs['publicDocuments/DOC_DATES_EXP'].approvedOn, '2026-12-01');
  a.equal(f.docs['publicDocuments/DOC_DATES_EXP'].effectiveFrom, '2027-01-15');
  a.equal(f.docs['publicDocuments/DOC_DATES_EXP'].approvalDateStatus, undefined, 'must not add new key outside publicDocuments rules allowlist');

  // Case 2: Indeterminate historical deliberation date (approvalReference present, approvedOn absent/null)
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_REGISTER', boardId: f.boardId, instrumentId: 'DOC_DATES_IND',
    documentCategory: 'POLICY', documentSubtype: 'POLITICA_PRIVACIDADE', code: 'DAT-IND',
    title: 'Política com Data Indeterminada', description: 'Teste sem data histórica.',
    accessLevel: 'PUBLIC', publicOrder: 41, canonicalFormat: 'STRUCTURED_TEXT',
    publicSlug: 'data-indeterminada',
    initialDraft: {
      summary: 'Publicação com placeholder de deliberação.',
      approvalReference: 'ATA-PLACEHOLDER-02',
      effectiveFrom: '2027-02-01',
      officialVersionNumber: '1.1',
      structuredContent: { schemaVersion: 'institutional-doc-content-v1', format: 'SECTIONS_V1', sections: [{ id: 'd2', heading: 'Vigência', body: 'Texto de teste.' }] }
    }
  }, pubNow + 2000, f.provider);

  const pubInd = await execDoc(db, 'UID_PRES', {
    action: 'DOC_PUBLISH', boardId: f.boardId, instrumentId: 'DOC_DATES_IND', expectedInstrumentRevision: 1
  }, pubNow + 3000, f.provider);
  const vInd = f.docs['institutionalNormVersions/' + pubInd.execute.publishedVersionId];
  const aprInd = f.docs['institutionalNormApprovals/' + vInd.approvalRef];
  a.equal(vInd.approvedOn, null, 'must never substitute publication day for indeterminate deliberation date');
  a.equal(vInd.approvalDateStatus, 'INDETERMINATE');
  a.equal(vInd.evidenceRecordedAt, pubNow + 3000);
  a.equal(vInd.publishedAt, pubNow + 3000);
  a.equal(vInd.effectiveFrom, '2027-02-01');
  a.equal(aprInd.approvedOn, null, 'approval record must never substitute publication day for indeterminate deliberation date');
  a.equal(aprInd.approvalDateStatus, 'INDETERMINATE');
  a.equal(aprInd.recordedAt, pubNow + 3000);
  a.equal(f.docs['publicDocuments/DOC_DATES_IND'].approvedOn, null);

  // Case 3: DOC_DRAFT_SAVE can set and clear approvedOn, and rejects invalid dates
  await a.rejects(execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_DATES_IND', expectedInstrumentRevision: 2,
    approvedOn: '2026-02-30'
  }, pubNow + 4000, f.provider), /DOCUMENTARY_DATE_INVALID/);
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_DATES_IND', expectedInstrumentRevision: 2,
    changeNature: 'EDITORIAL', summary: 'Teste de limpeza de data.', approvedOn: '2026-12-10'
  }, pubNow + 4100, f.provider);
  a.equal(f.docs['institutionalNormInstruments/DOC_DATES_IND'].activeDraft.approvedOn, '2026-12-10');
  await execDoc(db, 'UID_ADMIN', {
    action: 'DOC_DRAFT_SAVE', boardId: f.boardId, instrumentId: 'DOC_DATES_IND', expectedInstrumentRevision: 3,
    approvedOn: null
  }, pubNow + 4200, f.provider);
  a.equal(f.docs['institutionalNormInstruments/DOC_DATES_IND'].activeDraft.approvedOn, null);

  // readView exposes approvalDateStatus and evidenceRecordedAt faithfully
  const { createDomain } = require('../src/domain.cjs');
  const { encode } = require('../src/firestore.cjs');
  const encodedDocs = {};
  for (const [k, v] of Object.entries(f.docs)) if (v && typeof v === 'object') encodedDocs[k] = encode(v);
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: EXECUTOR, settings: { commands: [], policyIds: [], jobs: [] } });
    if (x.kind === 'query') return '[]';
    return 'null';
  });
  const view = JSON.parse(domain.run(`(x)=>{
    const raw=x.docs, F=f4Firestore_(), cache={};
    const get=p=>{if(!Object.prototype.hasOwnProperty.call(raw,p))return undefined;if(!Object.prototype.hasOwnProperty.call(cache,p))cache[p]=F.decode(raw[p]);return cache[p];};
    return f4InstitutionalNormManagement_().readView(get,{config:nodeConfig,identity:{uid:x.uid,expiresAt:x.now+60000}},x.now);
  }`, { docs: encodedDocs, uid: 'UID_ADMIN', now: pubNow + 4300 }));
  const rvExp = view.instruments.find(i => i.id === 'DOC_DATES_EXP').versions[0];
  const rvInd = view.instruments.find(i => i.id === 'DOC_DATES_IND').versions[0];
  a.equal(rvExp.approvedOn, '2026-12-01');
  a.equal(rvExp.approvalDateStatus, 'INFORMED');
  a.equal(rvExp.evidenceRecordedAt, pubNow + 1000);
  a.equal(rvInd.approvedOn, null);
  a.equal(rvInd.approvalDateStatus, 'INDETERMINATE');
  a.equal(rvInd.evidenceRecordedAt, pubNow + 3000);
});
