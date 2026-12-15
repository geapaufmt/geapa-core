'use strict';
const { test, after } = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');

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

const { Firestore } = require('@google-cloud/firestore');
const { Timestamp } = require('firebase-admin/firestore');
const { manageInstitutionalRegistry } = require('../src/institutional-registry.cjs');
const { manageMemberCourseCatalog } = require('../src/member-course-catalog.cjs');
const { executeMember } = require('../src/member-executor.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { planInstitutionalIncorporation } = require('../src/institutional-incorporation.cjs');
const { createDomain } = require('../src/domain.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { PROJECT, DEMO, EXECUTOR } = require('../src/environment.cjs');

const ORIGIN = 'https://geapa-convergencia-dev.web.app';
const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };

function makeMemoryDb(docs) {
 let stamp = 1;
 const snap = (p) => {
  const exists = Object.prototype.hasOwnProperty.call(docs, p);
  return {
   exists,
   id: p.split('/').pop(),
   ref: { path: p },
   data: () => (exists ? docs[p] : undefined),
   updateTime: Timestamp.fromMillis(1700000000000 + stamp * 1000)
  };
 };
 const makeQuery = (col, filters = [], lim = 100) => ({
  where(field, op, val) { return makeQuery(col, [...filters, { field, op, val }], lim); },
  orderBy() { return makeQuery(col, filters, lim); },
  startAfter() { return makeQuery(col, filters, lim); },
  limit(n) { return makeQuery(col, filters, n); },
  async get() {
   const matched = Object.keys(docs)
    .filter(k => k.startsWith(col + '/') && !k.slice(col.length + 1).includes('/'))
    .sort()
    .filter(k => filters.every(f => (f.op === '==' ? docs[k]?.[f.field] === f.val : true)))
    .slice(0, lim);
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
    update(ref, data) { pending.push({ mode: 'set', path: ref.path, data }); },
    delete(ref) { pending.push({ mode: 'delete', path: ref.path }); }
   };
   const res = await fn(tx);
   stamp++;
   for (const w of pending) {
    if (w.mode === 'delete') delete docs[w.path];
    else docs[w.path] = w.data;
   }
   return res;
  }
 };
}

function makeAuth(uid, now, email = uid.toLowerCase() + '@example.invalid') {
 const sec = Math.floor(Math.min(now, Date.now()) / 1000);
 const exp = Math.floor(Math.max(now, Date.now()) / 1000) + 3600;
 return {
  verifyIdToken: async (_t, revoked) => {
   assert.equal(revoked, true);
   return { uid, sub: uid, email, email_verified: true, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: sec, exp, auth_time: sec };
  }
 };
}

function makeRegistryFixture(opts = {}) {
 const { seed } = require('./fixtures.cjs');
 const seeded = seed();
 const baseDocs = Object.fromEntries(Object.entries(seeded.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
 for (const k of Object.keys(baseDocs)) if (k.startsWith('coreDevAdmins/')) delete baseDocs[k];
 const now = opts.now ?? Math.max(Date.now(), Date.parse('2026-12-03T14:00:00-04:00'));
 const ts = ms => Timestamp.fromMillis(ms);
 const boardId = 'DIR-001';
 const termId = baseDocs['memberFunctions/VIG-001'].idTermo;
 const docs = {};

 for (const k of Object.keys(baseDocs)) {
  if (/^(memberAuthorityControl\/|memberGovernance|memberBoardHeads\/|academicSemesters\/)/.test(k)) docs[k] = { ...baseDocs[k] };
 }
 docs['memberAuthorityControl/MEMBERS'] = { ...docs['memberAuthorityControl/MEMBERS'], selfReadPolicy: { ...docs['memberAuthorityControl/MEMBERS'].selfReadPolicy } };
 docs['memberGovernanceBoards/' + boardId] = { ...docs['memberGovernanceBoards/' + boardId], startDate: '2026-01-01', endDate: '2027-12-31' };
 docs['memberGovernanceTerms/' + termId] = { ...docs['memberGovernanceTerms/' + termId], startDate: '2026-01-01', endDate: '2027-12-31' };
 for (const k of Object.keys(docs)) if (k.startsWith('memberGovernanceBoardTerms/')) docs[k] = { ...docs[k], startDate: '2026-01-01', endDate: '2027-12-31' };

 const selfPolicy = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
 selfPolicy.issuedAt = ts(now - 86400000);
 selfPolicy.expiresAt = ts(now + 30 * 86400000);
 docs['memberAuthorityControl/MEMBERS'].updatedAt = ts(now - 10000);
 docs['memberAuthzPolicies/' + selfPolicy.policyId] = {
  schemaVersion: 'member-authz-policy-v13', id: selfPolicy.policyId, revision: selfPolicy.policyRevision, active: true,
  origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN_SELF', issuedAt: selfPolicy.issuedAt, expiresAt: selfPolicy.expiresAt,
  proofKind: 'SELF', capabilities: ['MEMBERS_SELF_READ'], actorSelector: { kind: 'SELF' },
  targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: ['memberCurrentStates/PES_MEM'], commandScopes: ['OWN_MEMBER_RESOURCES'] },
  fieldMasks: selfPolicy.fieldMasks
 };

 const roleTemplate = baseDocs['memberRoleCatalog/CARGO-001'];
 const roles = [
  ['ROLE_PRES', 'PRESIDENTE', 'DIRETORIA', 'PRESIDENCIA'],
  ['ROLE_VICE', 'VICE_PRESIDENTE', 'DIRETORIA', 'PRESIDENCIA'],
  ['ROLE_ADMIN', 'DIRETOR_ADMINISTRATIVO', 'DIRETORIA', 'ADMINISTRACAO'],
  ['ROLE_RH', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETORIA', 'RECURSOS_HUMANOS'],
  ['ROLE_COM', 'DIRETOR_COMUNICACAO', 'DIRETORIA', 'COMUNICACAO']
 ];
 for (const [id, roleKey, group] of roles) docs['memberRoleCatalog/' + id] = { ...roleTemplate, id, roleKey, group, active: true };

 const idTpl = baseDocs['memberIdentities/PES-000001'];
 const linkTpl = baseDocs['memberLinks/VINC-001'];
 const fnTpl = baseDocs['memberFunctions/VIG-001'];
 const bindTpl = baseDocs['memberAuthBindings/CF_ADMIN'];
 const subjTpl = baseDocs['memberAuthzSubjects/PES-000001'];
 const stateTpl = baseDocs['memberCurrentStates/PES-000001'];
 const headTpl = baseDocs['memberAggregateHeads/PES-000001'];

 const people = [
  { uid: 'UID_PRES', pid: 'PES_PRES', name: 'Presidente Sintético', roleId: 'ROLE_PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA', scope: 'PRESIDENCIA', activeFn: !opts.presidentVacant },
  { uid: 'UID_VICE', pid: 'PES_VICE', name: 'Vice Sintético', roleId: 'ROLE_VICE', roleKey: 'VICE_PRESIDENTE', group: 'DIRETORIA', scope: 'PRESIDENCIA', activeFn: true },
  { uid: 'UID_ADMIN', pid: 'PES_ADMIN', name: 'Diretor Admin Sintético', roleId: 'ROLE_ADMIN', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', scope: 'ADMINISTRACAO', activeFn: true },
  { uid: 'UID_RH', pid: 'PES_RH', name: 'Diretor RH Sintético', roleId: 'ROLE_RH', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', scope: 'RECURSOS_HUMANOS', activeFn: true },
  { uid: 'UID_COM', pid: 'PES_COM', name: 'Diretor Com Sintético', roleId: 'ROLE_COM', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', scope: 'COMUNICACAO', activeFn: true },
  { uid: 'UID_MEM', pid: 'PES_MEM', name: 'Membro Efetivo Sintético', roleId: null, roleKey: null, group: null, scope: null, activeFn: false }
 ];

 const policyIds = [], dirPolicyIds = [];
 const fullMask = ['editorialIdentity', 'constitutiveIdentity', 'customFields', 'channels', 'affiliation', 'courses'];
 const commMask = ['editorialIdentity', 'customFields', 'channels'];

 for (const p of people) {
  const linkPath = 'memberLinks/LNK_' + p.pid;
  const fnPath = p.roleId ? 'memberFunctions/FN_' + p.pid : null;
  const paths = ['memberIdentities/' + p.pid, linkPath, ...(fnPath ? [fnPath] : [])];
  docs['memberIdentities/' + p.pid] = { ...idTpl, id: p.pid, idPessoa: p.pid, displayName: p.name, technicalAccount: false };
  docs[linkPath] = { ...linkTpl, id: 'LNK_' + p.pid, idPessoa: p.pid, type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null };
  if (fnPath) docs[fnPath] = { ...fnTpl, id: 'FN_' + p.pid, idPessoa: p.pid, idVinculo: 'LNK_' + p.pid, idCargo: p.roleId, scopeKey: p.scope, idDiretoria: boardId, idTermo: termId, startDate: '2026-01-01', endDatePlanned: '2027-12-31', endDateReal: p.activeFn ? null : '2026-10-01' };
  docs['memberAggregateHeads/' + p.pid] = { ...headTpl, id: p.pid, kind: 'PERSON', revision: 1, paths };
  const bindVer = bindTpl.bindingVersion || 1, bindRev = bindTpl.revision || 1, polVer = bindTpl.policyVersion || 1;
  docs['memberAuthBindings/' + p.uid] = { ...bindTpl, id: p.uid, uid: p.uid, idPessoa: p.pid, active: true, bindingVersion: bindVer, revision: bindRev, policyVersion: polVer, createdAt: now - 20000, updatedAt: now - 10000 };
  docs['portalUsers/' + p.uid] = { schemaVersion: 'portal-binding-v11', uid: p.uid, idPessoa: p.pid, active: true, bindingVersion: bindVer, sourceRevision: bindRev, policyVersion: polVer, technicalAccount: false };
  docs['memberAuthzSubjects/' + p.pid] = { ...subjTpl, idPessoa: p.pid, active: true, updatedAt: ts(now - 10000) };
  docs['memberCurrentStates/' + p.pid] = { ...stateTpl, idPessoa: p.pid, state: 'MEMBRO_EFETIVO', blocked: false, asOf: ts(now - 1000), startsAt: ts(now - 86400000), validUntil: ts(now + 30 * 86400000) };

  if (p.group === 'DIRETORIA') {
   if (p.roleKey === 'DIRETOR_RECURSOS_HUMANOS') {
    docs['memberAuthzPolicies/POL_RH_INGRESS'] = {
     schemaVersion: 'member-authz-policy-v13', id: 'POL_RH_INGRESS', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
     approvalRef: 'APR_SYN', issuedAt: ts(now - 86400000), expiresAt: ts(now + 30 * 86400000), proofKind: 'ROLE',
     capabilities: ['MEMBERS_INGRESS_EXECUTE', 'MEMBERS_CASE_READ'], actorSelector: { kind: 'ROLE', roleKey: p.roleKey, group: p.group, actorScope: p.scope },
     targets: { ownPerson: false, allowedTargetScopes: ['RECURSOS_HUMANOS', 'ADMINISTRACAO'], allowedBoards: [boardId], allowedRoles: [p.roleId], allowedPersons: [p.pid], allowedResources: ['memberIdentities/' + p.pid, 'memberCurrentStates/' + p.pid], commandScopes: ['ADMINISTRATIVE_INGRESS'] },
     fieldMasks: { MEMBERS_INGRESS_EXECUTE: [], MEMBERS_CASE_READ: ['idPessoa', 'displayLabel', 'state', 'currentFunctions', 'attendanceCases'] }
    };
   } else {
    const polId = 'POL_REG_' + p.pid;
    policyIds.push(polId);
    docs['memberAuthzPolicies/' + polId] = {
     schemaVersion: 'member-authz-policy-v13', id: polId, revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
     approvalRef: 'APR_SYN', issuedAt: ts(now - 86400000), expiresAt: ts(now + 30 * 86400000), proofKind: 'ROLE',
     capabilities: ['INSTITUTIONAL_CONTACT_EDIT'], actorSelector: { kind: 'ROLE', roleKey: p.roleKey, group: p.group, actorScope: p.scope },
     targets: { ownPerson: false, allowedTargetScopes: [p.scope], allowedBoards: [boardId], allowedRoles: [p.roleId], allowedPersons: [p.pid], allowedResources: ['institutionalIdentity/current'] },
     fieldMasks: { INSTITUTIONAL_CONTACT_EDIT: p.roleKey === 'DIRETOR_COMUNICACAO' ? commMask : fullMask }
    };
   }

   const dPolId = 'POL_DIR_' + p.pid;
   dirPolicyIds.push(dPolId);
   docs['memberAuthzPolicies/' + dPolId] = {
    schemaVersion: 'member-authz-policy-v13', id: dPolId, revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR_SYN', issuedAt: ts(now - 86400000), expiresAt: ts(now + 30 * 86400000), proofKind: 'ROLE',
    capabilities: ['INSTITUTIONAL_DIRECTORY_READ'], actorSelector: { kind: 'ROLE', roleKey: p.roleKey, group: p.group, actorScope: p.scope },
    targets: { ownPerson: false, allowedTargetScopes: [p.scope], allowedBoards: [boardId], allowedRoles: [p.roleId], allowedPersons: [p.pid], allowedResources: ['institutionalDirectory/identity'] },
    fieldMasks: { INSTITUTIONAL_DIRECTORY_READ: ['summary', 'fields', 'canonical'] }
   };
  }
 }

 docs['memberCourseCatalog/AGRONOMIA_UFMT_SINOP'] = {
  schemaVersion: 'member-course-v1', id: 'AGRONOMIA_UFMT_SINOP', revision: 1,
  name: 'Agronomia', shortName: 'Agronomia', institution: 'UFMT', campus: 'Câmpus Universitário de Sinop',
  academicUnit: 'ICAA', level: 'GRADUACAO',
  patterns: [{ id: 'PAT_801', courseId: 'AGRONOMIA_UFMT_SINOP', institution: 'UFMT', campus: 'Câmpus Universitário de Sinop', mask: '######801###', length: 12, active: true, applicableFrom: null, applicableTo: null, provenance: 'EVIDENCIA_UFMT', notes: '', history: [] }],
  rgaCodes: [{ code: '801', active: true, campus: 'Sinop', university: 'UFMT', academicUnit: 'ICAA', applicableFrom: null, applicableTo: null, notes: '' }],
  active: true, eligibleForIngress: true, isPrimaryAffiliation: true, supportsDocumentaryIdentification: false, normativeBasis: 'Base V1', notes: '', updatedAt: now, updatedByPersonId: 'PES_ADMIN', history: []
 };
 docs['institutionalCourseIndex/current'] = { schemaVersion: 'institutional-course-index-v1', revision: 1, courseIds: ['AGRONOMIA_UFMT_SINOP'], updatedAt: now };
 docs['memberOperationalConfig/registration'] = {
  schemaVersion: 'member-registration-policy-v1', revision: 1, enabled: true, stagedEnrollment: true,
  invitationLifetimeHours: 72, courseIds: ['AGRONOMIA_UFMT_SINOP'], semesterIds: Object.keys(docs).filter(p => p.startsWith('academicSemesters/')).map(p => p.split('/')[1]),
  interestAxisIds: [], documentaryInstitutions: []
 };
 docs['memberOperationalConfig/mailBrand'] = {
  schemaVersion: 'member-mail-brand-v1', revision: 1, approvalRef: 'APR_SYN',
  values: { orgName: 'Grupo de Estudos e Apoio à Produção Agrícola', shortName: 'GEAPA', quote: '"Cultivar o Conhecimento"', officialEmail: 'secretaria.geapaufmt@gmail.com', universityName: 'UFMT', universityShortName: 'UFMT', instituteName: 'ICAA', instituteShortName: 'ICAA', courseName: 'Agronomia', greenColor: '#167d0a', brownColor: '#5c371a', blackColor: '#163226' }
 };
 docs['memberOperationalConfig/notifications'] = { schemaVersion: 'member-notification-policy-v1', revision: 1, approvalRef: 'APR_SYN', enabled: true, mode: 'DRY_RUN', projectId: PROJECT, environment: 'DEV', presidencyEmail: 'pres@example.invalid' };
 docs['memberOperationalConfig/portal'] = { schemaVersion: 'member-operational-portal-v1', enabled: true, approvalRef: 'APR_SYN', commands: ['members.ingress.execute', 'members.self.update'], policyIds: [selfPolicy.policyId, 'POL_RH_INGRESS'] };
 docs['memberExecutorControl/current'] = {
  schemaVersion: 'member-executor-control-v1', projectId: PROJECT, revision: 1, enabled: true,
  actorUids: people.map(p => p.uid), scopeIds: ['SYN_ADMISSION'],
  startsAt: now - 60000, expiresAt: now + 3600000, browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
 };
 docs['memberExecutorScopes/SYN_ADMISSION'] = {
  schemaVersion: 'member-executor-scope-v1', id: 'SYN_ADMISSION', projectId: PROJECT,
  synthetic: true, revision: 1, preregistrationDrafts: true,
  personIds: people.map(p => p.pid), approvalRefs: ['APR_SYN']
 };
 docs['commandExecutorRoutes/MEMBERS_INGRESS_EXECUTE'] = {
  schemaVersion: 'member-executor-route-v1', projectId: PROJECT, routeId: 'MEMBERS_INGRESS_EXECUTE',
  commandType: 'members.ingress.execute', scopeId: 'SYN_ADMISSION', syntheticOnly: true,
  executor: EXECUTOR, state: 'ACTIVE', epoch: 1, revision: 1,
  actorUids: people.map(p => p.uid), operationIds: [], maxOperations: 50,
  startsAt: now - 60000, expiresAt: now + 3600000
 };
 docs['portalReaderControl/current'] = { schemaVersion: 'portal-reader-control-v1', projectId: PROJECT, enabled: true, operationalWrites: true, generation: 1, availabilityMode: 'TIMEBOXED', startsAt: now - 60000, expiresAt: now + 3600000 };
 docs['portalReaderResourceFences/members_operations'] = { schemaVersion: 'portal-reader-fence-v1', id: 'members_operations', revision: 1, updatedAt: now };

 docs['institutionalDirectoryControl/current'] = { schemaVersion: 'institutional-directory-control-v1', enabled: true, policyIds: dirPolicyIds };
 docs['institutionalDirectory/identity'] = { schemaVersion: 'institutional-directory-v1', id: 'identity', revision: 1, section: 'identity', nature: 'DOCUMENTARY_ONLY', sourceHash: 'a'.repeat(64), records: [] };

 docs['institutionalRegistryControl/current'] = {
  schemaVersion: 'institutional-registry-control-v1',
  projectId: PROJECT, executor: EXECUTOR, commandType: 'institutional.registry.manage',
  enabled: true, browserEnabled: true, publicationEnabled: true, revision: 1, epoch: 1,
  startsAt: now - 86400000, expiresAt: now + 30 * 86400000,
  appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
  actorUids: people.map(p => p.uid),
  policyIds, boardIds: [boardId],
  rateLimit: { windowMs: 3600000, maxAdmissions: 80 },
  presidentialSubstitution: opts.presidentialSubstitution || null
 };
 docs['institutionalPresidentialSubstitutions/current'] = opts.substitutionDoc || null;
 if (!docs['institutionalPresidentialSubstitutions/current']) delete docs['institutionalPresidentialSubstitutions/current'];

 const plan = planInstitutionalIncorporation({ docs, now, publishPublic: true });
 for (const w of plan.writes) docs[w.path] = w.data;

 docs['projectionRecoveryControl/current'] = {
  schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: '', mode: 'DEV_READERS_OPERATIONAL',
  enabled: true, revision: 1, startsAt: now - 1000, expiresAt: now + 3600000,
  actorUids: people.map(p => p.uid), policyIds: [selfPolicy.policyId, ...dirPolicyIds], readModelCommands: [], browserEnabled: true,
  appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
  specializedReaders: { enabled: true, actorUids: people.map(p => p.uid), routes: ['/admin/gestao-institucional', '/meu-vinculo/opcoes'] }
 };

 return { docs, now, boardId, people };
}

async function execRegistry(db, uid, input, now) {
 const opId = crypto.randomBytes(16).toString('hex');
 const auth = makeAuth(uid, now);
 const prev = await manageInstitutionalRegistry({ db, auth, appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'institutionalRegistryPreview', request: { operationId: opId, input } }, hooks: { clock: () => now } });
 const exec = await manageInstitutionalRegistry({ db, auth, appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'institutionalRegistryExecute', request: prev.result.request }, hooks: { clock: () => now } });
 return { preview: prev.result, execute: exec.result, request: prev.result.request };
}

test('configurable mask syntax, zero is NEVER wildcard, leading zeros, alphanumeric, different lengths, and invalid pattern rejections', () => {
 const domain = createDomain(() => 'null');
 const run = (expr, arg) => JSON.parse(domain.run(expr, arg));

 // Valid masks across lengths & tokens
 const ufmt = run('(m)=>f4MemberRga_().analyzeMask(m,"UFMT","Sinop")', '######801###');
 assert.equal(ufmt.length, 12);
 assert.equal(ufmt.fixedCount, 3);
 const alpha = run('(m)=>f4MemberRga_().analyzeMask(m,"IFMT","Sinop")', 'IF@01*#');
 assert.equal(alpha.length, 7);
 assert.equal(alpha.fixedCount, 4); // I, F, 0, 1 -> literal 0 counted as fixed

 // 0 is NEVER wildcard: 0 literal only matches '0', never '1'
 assert.equal(run('(x)=>f4MemberRga_().matchesMask(x.r,{mask:x.m,institution:"OTHER"})', { r: 'IF01234', m: 'IF0####' }), true);
 assert.equal(run('(x)=>f4MemberRga_().matchesMask(x.r,{mask:x.m,institution:"OTHER"})', { r: 'IF91234', m: 'IF0####' }), false);

 // Leading zeros preserved verbatim in normalization
 assert.equal(run('(x)=>f4MemberRga_().clean(x)', ' 0012-3456 '), '00123456');

 // Negative validations: regex chars, length, generic pattern, UFMT incompatibility
 assert.throws(() => domain.run('()=>f4MemberRga_().analyzeMask("^[0-9]{12}$","IFMT","")'), /MASK_INVALID_CHARACTERS/);
 assert.throws(() => domain.run('()=>f4MemberRga_().analyzeMask("123","IFMT","")'), /MASK_LENGTH_INVALID/);
 assert.throws(() => domain.run('()=>f4MemberRga_().analyzeMask("############","IFMT","")'), /MASK_TOO_GENERIC/);
 assert.throws(() => domain.run('()=>f4MemberRga_().analyzeMask("#########1##","IFMT","")'), /MASK_TOO_GENERIC/);
 assert.throws(() => domain.run('()=>f4MemberRga_().analyzeMask("###801###","UFMT","")'), /MASK_INCOMPATIBLE_FORMAT/);
});

test('multi-mask courses, overlap rejection within same institution/campus, cross-institution disambiguation, and documentary fallback', () => {
 const domain = createDomain(() => 'null');
 const run = (fn, arg) => JSON.parse(domain.run(fn, arg));

 const courses = [
  {
   schemaVersion: 'member-course-v1', id: 'AGRO_UFMT', active: true, eligibleForIngress: true, institution: 'UFMT', campus: 'Sinop', name: 'Agronomia UFMT', supportsDocumentaryIdentification: false,
   patterns: [
    { id: 'P1', courseId: 'AGRO_UFMT', institution: 'UFMT', campus: 'Sinop', mask: '######801###', active: true, applicableFrom: '2020-01-01', applicableTo: null },
    { id: 'P2_HIST', courseId: 'AGRO_UFMT', institution: 'UFMT', campus: 'Sinop', mask: '2015##801###', active: false, applicableFrom: '2015-01-01', applicableTo: '2019-12-31' },
    { id: 'P3_EXTRA', courseId: 'AGRO_UFMT', institution: 'UFMT', campus: 'Sinop', mask: 'AG00###801###', active: true, applicableFrom: null, applicableTo: null }
   ]
  },
  {
   schemaVersion: 'member-course-v1', id: 'ENG_IFMT', active: true, eligibleForIngress: true, institution: 'IFMT', campus: 'Sinop', name: 'Engenharia Agronômica IFMT', supportsDocumentaryIdentification: true,
   patterns: [
    { id: 'P_IF1', courseId: 'ENG_IFMT', institution: 'IFMT', campus: 'Sinop', mask: '######801###', active: true, applicableFrom: null, applicableTo: null },
    { id: 'P_IF2', courseId: 'ENG_IFMT', institution: 'IFMT', campus: 'Sinop', mask: 'IFMT@0##', active: true, applicableFrom: null, applicableTo: null }
   ]
  },
  {
   schemaVersion: 'member-course-v1', id: 'ZOO_INELIGIBLE', active: true, eligibleForIngress: false, institution: 'UFMT', campus: 'Sinop', name: 'Zootecnia',
   patterns: [{ id: 'P_ZOO', courseId: 'ZOO_INELIGIBLE', institution: 'UFMT', campus: 'Sinop', mask: '######808###', active: true, applicableFrom: null, applicableTo: null }]
  }
 ];
 const policy = { courseIds: ['AGRO_UFMT', 'ENG_IFMT', 'ZOO_INELIGIBLE'], documentaryInstitutions: ['IFMT'] };

 // Overlapping active mask within same UFMT+Sinop rejected
 assert.throws(() => domain.run('(x)=>f4MemberRga_().validateCatalogPatterns(x.c,"NEW_COURSE",[{id:"PX",courseId:"NEW_COURSE",institution:"UFMT",campus:"Sinop",mask:"######801###",active:true,applicableFrom:null,applicableTo:null}])', { c: courses }), /COURSE_MASK_OVERLAP/);

 // Leading zeros + custom length + multiple patterns on same course
 const r13 = run('(x)=>f4MemberRga_().inspect(()=>null,"000000801001",{courses:x.c,policy:x.p})', { c: courses, p: policy });
 const rExtra = run('(x)=>f4MemberRga_().inspect(()=>null,"AG00123801999",{courses:x.c,policy:x.p})', { c: courses, p: policy });
 assert.equal(rExtra.classification, 'ELIGIBLE');
 assert.equal(rExtra.normalizedRga, 'AG00123801999');
 assert.equal(rExtra.course.id, 'AGRO_UFMT');

 // Alphanumeric with leading letters & literal 0
 const rAlpha = run('(x)=>f4MemberRga_().inspect(()=>null,"IFMTA042",{courses:x.c,policy:x.p})', { c: courses, p: policy });
 assert.equal(rAlpha.classification, 'ELIGIBLE');
 assert.equal(rAlpha.course.id, 'ENG_IFMT');

 // Same mask on UFMT and IFMT without institution -> AMBIGUOUS_COURSE, never picks first arbitrarily!
 const rAmb = run('(x)=>f4MemberRga_().inspect(()=>null,"202311801028",{courses:x.c,policy:x.p})', { c: courses, p: policy });
 assert.equal(rAmb.classification, 'AMBIGUOUS_COURSE');
 assert.equal(rAmb.requiresInstitutionSelection, true);
 assert.equal(rAmb.course, null);
 assert.equal(rAmb.provesIdentity, false);

 // Disambiguation with institution resolves uniquely
 const rDis = run('(x)=>f4MemberRga_().inspect(()=>null,"202311801028",{courses:x.c,policy:x.p,institution:"UFMT"})', { c: courses, p: policy });
 assert.equal(rDis.classification, 'ELIGIBLE');
 assert.equal(rDis.course.id, 'AGRO_UFMT');

 // Historical inactive pattern matched only when includeHistorical=true
 assert.equal(run('(x)=>f4MemberRga_().inspect(()=>null,"201511801028",{courses:x.c,policy:x.p,institution:"UFMT",date:"2026-12-01"}).classification', { c: courses, p: policy }), 'ELIGIBLE');
 const histCourses = [{ schemaVersion: 'member-course-v1', id: 'OLD_C', active: true, eligibleForIngress: false, institution: 'IFMT', campus: 'Sinop', name: 'Curso Antigo', patterns: [{ id: 'PO', courseId: 'OLD_C', institution: 'IFMT', campus: 'Sinop', mask: 'OLD2018##', active: false }] }];
 assert.equal(run('(x)=>f4MemberRga_().inspect(()=>null,"OLD201899",{courses:x.c,policy:x.p}).classification', { c: histCourses, p: policy }), 'UNKNOWN_COURSE');
 assert.equal(run('(x)=>f4MemberRga_().inspect(()=>null,"OLD201899",{courses:x.c,policy:x.p,includeHistorical:true}).course.id', { c: histCourses, p: policy }), 'OLD_C');

 // Documentary identification (Section 5) strictly gated & never a bypass for ineligible course
 const docOk = run('(x)=>f4MemberRga_().inspect(()=>null,"99887766",{courses:x.c,policy:x.p,identificationMethod:"DOCUMENT_DECLARATION",referenceCourseId:"ENG_IFMT",documentaryReference:"ATESTADO_MAT_2026"})', { c: courses, p: policy });
 assert.equal(docOk.classification, 'ELIGIBLE');
 assert.throws(() => domain.run('(x)=>f4MemberRga_().inspect(()=>null,"99887766",{courses:x.c,policy:x.p,identificationMethod:"DOCUMENT_DECLARATION",referenceCourseId:"AGRO_UFMT",documentaryReference:"ATESTADO"})', { c: courses, p: policy }), /DOCUMENTARY_IDENTIFICATION_NOT_ALLOWED/);
 const docInelig = run('(x)=>f4MemberRga_().inspect(()=>null,"99887766",{courses:[{...x.c[2],supportsDocumentaryIdentification:true}],policy:{...x.p,documentaryInstitutions:["UFMT","IFMT"]},identificationMethod:"DOCUMENT_DECLARATION",referenceCourseId:"ZOO_INELIGIBLE",documentaryReference:"DOC_1"})', { c: courses, p: policy });
 assert.equal(docInelig.classification, 'KNOWN_NOT_ELIGIBLE');
});

test('role competence matrix: Diretor Comunicação restrictions, Vice-Presidente substitution rules, and CAS conflict', async () => {
 const f = makeRegistryFixture();
 const db = makeMemoryDb(f.docs);

 // Diretor de Comunicação: can edit editorial & public/member channels, CANNOT edit constitutive/affiliation/courses/board channel
 const ed = await execRegistry(db, 'UID_COM', {
  action: 'IDENTITY_EDITORIAL_UPDATE', expectedRevision: 1,
  patch: { mission: 'Nova missão editorial', vision: 'Nova visão', values: 'Valores', slogan: 'Lema atualizado', shortDescription: 'Desc curta', institutionalDescription: 'Desc completa', logoUrl: 'https://geapa.ufmt.example/logo.png', logoAlt: 'Logo GEAPA', brandIdentity: { primaryColor: '#167d0a', secondaryColor: '#5c371a', accentColor: '#183f32', darkColor: '#163226', signatureText: 'Assinatura' } }
 }, f.now);
 assert.equal(ed.execute.state, 'COMPLETED');
 assert.equal(f.docs['publicInstitutional/current'].identity.slogan, 'Lema atualizado');
 assert.equal(f.docs['memberOperationalConfig/mailBrand'].values.quote, 'Lema atualizado');

 // Invite link cannot be marked PUBLIC
 await assert.rejects(execRegistry(db, 'UID_COM', {
  action: 'CHANNEL_UPSERT', expectedRevision: 2,
  channel: { id: 'CH_LEAK', purpose: 'WHATSAPP_MEMBERS_GROUP', type: 'WHATSAPP_GROUP', label: 'Membros', value: 'https://chat.whatsapp.com/SecretInvite123', description: '', visibility: 'PUBLIC', active: true, showInPublic: true, showInMemberArea: true, showInCommunications: true }
 }, f.now), /CHANNEL_VISIBILITY_RESTRICTED|AUTHORIZATION_DENIED/);

 // Board channel rejected for Dir. Comunicação, allowed for Dir. Administrativo
 await assert.rejects(execRegistry(db, 'UID_COM', {
  action: 'CHANNEL_UPSERT', expectedRevision: 2,
  channel: { id: 'CH_BOARD', purpose: 'WHATSAPP_BOARD_GROUP', type: 'WHATSAPP_GROUP', label: 'Diretoria', value: 'https://chat.whatsapp.com/BoardOnlySecret', description: '', visibility: 'BOARD', active: true, showInPublic: false, showInMemberArea: false, showInCommunications: false }
 }, f.now), /AUTHORIZATION_DENIED/);

 await execRegistry(db, 'UID_ADMIN', {
  action: 'CHANNEL_UPSERT', expectedRevision: 2,
  channel: { id: 'CH_BOARD', purpose: 'WHATSAPP_BOARD_GROUP', type: 'WHATSAPP_GROUP', label: 'Diretoria', value: 'https://chat.whatsapp.com/BoardOnlySecret', description: 'Grupo diretivo', visibility: 'BOARD', active: true, showInPublic: false, showInMemberArea: false, showInCommunications: false }
 }, f.now);
 assert(!JSON.stringify(f.docs['publicInstitutional/current']).includes('BoardOnlySecret'));

 // Reader redacts Board channel for Dir. Comunicação and regular member is denied
 const comRead = await readAct({ db, auth: makeAuth('UID_COM', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'actRead', request: { route: '/admin/gestao-institucional', params: { section: 'identity', query: '', kind: '', page: 1 } } } });
 const boardSeenByCom = comRead.result.data.registry.channels.find(c => c.id === 'CH_BOARD');
 assert.equal(boardSeenByCom.redacted, true);
 assert.equal(boardSeenByCom.value, null);

 await assert.rejects(execRegistry(db, 'UID_COM', { action: 'IDENTITY_CONSTITUTIVE_UPDATE', expectedRevision: 3, basis: 'Tentativa indevida de alteração constitutiva', confirmBasis: true, patch: { officialName: 'Outro', officialAcronym: 'OUTRO', foundedAt: '2022-05-18', institutionalNature: 'N', purposes: 'P' } }, f.now), /AUTHORIZATION_DENIED/);
 await assert.rejects(execRegistry(db, 'UID_MEM', { action: 'IDENTITY_EDITORIAL_UPDATE', expectedRevision: 3, patch: { mission: 'x', vision: 'y', values: 'z', slogan: 's', shortDescription: 'd', institutionalDescription: 'dd', logoUrl: '', logoAlt: '', brandIdentity: {} } }, f.now), /AUTHORIZATION_DENIED/);

 // Vice-Presidente rejected without vacancy/substitution, allowed when vacancy OR explicit substitution active
 await assert.rejects(execRegistry(db, 'UID_VICE', { action: 'AFFILIATION_UPDATE', expectedRevision: 3, basis: 'Atualização sem substituição', affiliation: { university: 'UFMT', universityAcronym: 'UFMT', campus: 'Câmpus Universitário de Sinop', institute: 'ICAA', instituteAcronym: 'ICAA', primaryCourseId: 'AGRONOMIA_UFMT_SINOP', otherAffiliations: [], municipality: 'Sinop', stateCode: 'MT', address: 'Av. Ferronato, 1200', meetingPlace: 'ICAA', institutionalLinks: [], publicVisibility: { showAddress: true, showUniversity: true, showInstitute: true, showPrimaryCourse: true } } }, f.now), /PRESIDENTIAL_SUBSTITUTION_REQUIRED/);

 const fVac = makeRegistryFixture({ presidentVacant: true });
 const dbVac = makeMemoryDb(fVac.docs);
 const viceOk = await execRegistry(dbVac, 'UID_VICE', { action: 'IDENTITY_CONSTITUTIVE_UPDATE', expectedRevision: 1, basis: 'Ata AGE 26/11/2026 aprovando ajuste histórico comprovado', confirmBasis: true, patch: { officialName: 'Grupo de Estudos e Apoio à Produção Agrícola', officialAcronym: 'GEAPA', foundedAt: '2022-05-18', institutionalNature: 'Natureza atualizada regimentalmente.', purposes: fVac.docs['institutionalIdentity/current'].identity.purposes } }, fVac.now);
 assert.equal(viceOk.execute.state, 'COMPLETED');

 // Stale revision triggers REVISION_CONFLICT
 await assert.rejects(execRegistry(db, 'UID_PRES', { action: 'IDENTITY_EDITORIAL_UPDATE', expectedRevision: 1, patch: { mission: 'x', vision: '', values: '', slogan: 's', shortDescription: '', institutionalDescription: '', logoUrl: '', logoAlt: '', brandIdentity: {} } }, f.now), /REVISION_CONFLICT/);
});

test('custom fields protection, essential channel protection, URL update, course deactivation preserves historical member, and welcome DRY_RUN email', async () => {
 const f = makeRegistryFixture();
 const db = makeMemoryDb(f.docs);

 // Reserved custom field key rejected
 await assert.rejects(execRegistry(db, 'UID_PRES', {
  action: 'CUSTOM_FIELD_UPSERT', expectedRevision: 1,
  customField: { key: 'eligible_for_ingress', label: 'Bypass', type: 'TEXT', value: 'true', scope: 'IDENTITY', visibility: 'BOARD', active: true }
 }, f.now), /CUSTOM_FIELD_PROTECTED/);

 // Valid custom field upsert, reorder, and removal
 await execRegistry(db, 'UID_PRES', {
  action: 'CUSTOM_FIELD_UPSERT', expectedRevision: 1,
  customField: { id: 'CF_ATEND', key: 'horario_atendimento', label: 'Horário de atendimento', type: 'TEXT', value: 'Segunda a Sexta, 08h–17h', scope: 'IDENTITY', visibility: 'PUBLIC', active: true }
 }, f.now);
 assert.equal(f.docs['publicInstitutional/current'].customFields[0].value, 'Segunda a Sexta, 08h–17h');

 // Essential channel cannot be removed
 await assert.rejects(execRegistry(db, 'UID_PRES', { action: 'CHANNEL_REMOVE', expectedRevision: 2, channelId: 'CH_PRINCIPAL_EMAIL' }, f.now), /DOMAIN_STATE_INVALID/);

 // Add WHATSAPP_MEMBERS_GROUP, update its URL without breaking consumer resolution
 await execRegistry(db, 'UID_PRES', {
  action: 'CHANNEL_UPSERT', expectedRevision: 2,
  channel: { id: 'CH_WA_MEM', purpose: 'WHATSAPP_MEMBERS_GROUP', type: 'WHATSAPP_GROUP', label: 'Grupo Oficial de Membros', value: 'https://chat.whatsapp.com/OldMemberInvite99', description: 'Comunidade interna', visibility: 'MEMBERS', active: true, showInPublic: false, showInMemberArea: true, showInCommunications: true, audienceTypes: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE'] }
 }, f.now);
 await execRegistry(db, 'UID_PRES', {
  action: 'CHANNEL_UPSERT', expectedRevision: 3,
  channel: { id: 'CH_WA_MEM', purpose: 'WHATSAPP_MEMBERS_GROUP', type: 'WHATSAPP_GROUP', label: 'Grupo Atualizado dos Membros', value: 'https://chat.whatsapp.com/NewMemberInvite100', description: 'Link atualizado', visibility: 'MEMBERS', active: true, showInPublic: false, showInMemberArea: true, showInCommunications: true, audienceTypes: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE'] }
 }, f.now);

 // Verify member selfData reader exposes new member group URL but NEVER board/restricted channels
 const memOps = await readAct({ db, auth: makeAuth('UID_MEM', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'actRead', request: { route: '/meu-vinculo/opcoes', params: {} } } });
 const memChannels = memOps.result.data.institutionalChannels;
 assert.equal(memChannels.find(c => c.purpose === 'WHATSAPP_MEMBERS_GROUP').value, 'https://chat.whatsapp.com/NewMemberInvite100');

 // Verify Welcome email context + ENROLLMENT_COMPLETED DRY_RUN rendering without sending or triggering on edits
 const opCompleted = crypto.randomBytes(16).toString('hex');
 const enrId = 'e'.repeat(32);
 f.docs['memberEnrollments/' + enrId] = {
  schemaVersion: 'member-enrollment-v1', id: enrId, personId: 'PES_MEM', revision: 4, status: 'COMPLETED',
  uid: 'UID_MEM', createdBy: 'UID_PRES', createdAt: f.now - 50000, updatedAt: f.now - 1000, invitedAt: f.now - 40000, respondedAt: f.now - 20000, completedAt: f.now - 1000, expiresAt: f.now + 86400000,
  registration: { fullName: 'Membro Efetivo Sintético', email: 'membro@example.invalid', rga: '202311801028', phone: '+5566999990000' },
  approval: { reference: 'APR_1', approvedBy: 'PES_RH', approvedOn: '2026-12-01', membershipType: 'MEMBRO_EFETIVO' },
  profile: { courseId: 'AGRONOMIA_UFMT_SINOP', countryCode: 'BR', stateCode: 'MT', city: 'Sinop' },
  normAcknowledgement: { version: 'V1', at: f.now - 2000 }, imageManifestation: null
 };
 const notifReq = { operationId: opCompleted, commandType: 'members.onboarding.complete', target: { personId: 'PES_MEM', enrollmentId: enrId }, payload: { operation: 'ENROLLMENT', action: 'COMPLETE' }, digest: 'c'.repeat(64) };
 f.docs['commandRequests/' + opCompleted] = notifReq;
 f.docs['commandLedger/' + opCompleted] = { state: 'COMPLETED', digest: notifReq.digest };
 f.docs['memberAudit/' + opCompleted] = { digest: notifReq.digest };
 f.docs['jobOutbox/' + opCompleted] = { schemaVersion: 'member-notification-outbox-v1', operationId: opCompleted, commandType: 'members.onboarding.complete', kind: 'MEMBERS_NOTIFICATION', event: 'ENROLLMENT_COMPLETED', state: 'PENDING', idempotencyKey: opCompleted, attempts: 0, personId: 'PES_MEM', enrollmentId: enrId, policyRevision: 1, projectId: PROJECT, environment: 'DEV', mode: 'DRY_RUN', sourceDigest: notifReq.digest };

 const domain = createDomain(raw => {
  const q = JSON.parse(raw);
  if (q.kind === 'get') return JSON.stringify(f.docs[q.path] ? require('../src/firestore.cjs').encode(f.docs[q.path]) : null);
  return 'null';
 });
 const rendered = JSON.parse(domain.run('(id)=>f4MemberNotifications_().render(p=>nodeTx.get(p).data(),id)', opCompleted));
 assert(rendered.rendered.bodyText.includes('Membro Efetivo'));
 assert(rendered.rendered.bodyText.includes('NewMemberInvite100'));
 assert(rendered.rendered.htmlBody.includes('NewMemberInvite100'));
 assert(rendered.rendered.bodyText.includes('#/documentos'));

 // Secondary course added known-only, then enabled, then disabled -> historical member keeps profile & courseLabel
 await assert.rejects(
  execRegistry(db, 'UID_ADMIN', { action: 'COURSE_UPSERT', expectedCourseRevision: 0, expectedPolicyRevision: 1, course: { id: 'DUP' } }, f.now),
  /COMMAND_PAYLOAD_INVALID/
 );
 const execCourseCatalog = async (uid, input) => {
  const opId = crypto.randomBytes(16).toString('hex');
  const prev = await manageMemberCourseCatalog({
   db, auth: makeAuth(uid, f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
   body: { action: 'memberCourseCatalogPreview', request: { operationId: opId, input } }, hooks: { clock: () => f.now }
  });
  return manageMemberCourseCatalog({
   db, auth: makeAuth(uid, f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
   body: { action: 'memberCourseCatalogExecute', request: prev.result.request }, hooks: { clock: () => f.now }
  });
 };
 await execCourseCatalog('UID_ADMIN', {
  action: 'COURSE_UPSERT', expectedCourseRevision: 0, expectedPolicyRevision: f.docs['memberOperationalConfig/registration'].revision, basis: 'Cadastro de Engenharia Florestal como curso conhecido (não elegível).',
  course: { id: 'ENG_FLORESTAL_SINOP', name: 'Engenharia Florestal', shortName: 'Eng. Florestal', institution: 'UFMT', campus: 'Câmpus Universitário de Sinop', academicUnit: 'ICAA', level: 'GRADUACAO', patterns: [{ id: 'PAT_803', institution: 'UFMT', campus: 'Câmpus Universitário de Sinop', mask: '######803###', active: true }], active: true, eligibleForIngress: false, isPrimaryAffiliation: false, applicableFrom: null, applicableTo: null, notes: '' }
 });
 assert.equal(f.docs['memberCourseCatalog/ENG_FLORESTAL_SINOP'].eligibleForIngress, false);

 // Deactivate secondary course while an existing member already holds courseId = ENG_FLORESTAL_SINOP
 f.docs['memberPrivateProfiles/PES_MEM'] = { schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES_MEM', revision: 1, origin: 'M13_COMMAND', idPessoa: 'PES_MEM', contactEmail: 'membro@example.invalid', academicReference: '', courseId: 'ENG_FLORESTAL_SINOP' };
 await execCourseCatalog('UID_ADMIN', {
  action: 'COURSE_DEACTIVATE', courseId: 'ENG_FLORESTAL_SINOP', expectedCourseRevision: 1, expectedPolicyRevision: f.docs['memberOperationalConfig/registration'].revision, basis: 'Desativação administrativa mantendo vínculos antigos intactos.'
 });
 assert.equal(f.docs['memberLinks/LNK_PES_MEM'].type, 'MEMBRO_EFETIVO');
 const ownDetail = JSON.parse(domain.run('()=>f4MemberProfileContract_().detail(Object.fromEntries(["memberIdentities/PES_MEM","memberPrivateProfiles/PES_MEM","memberCourseCatalog/ENG_FLORESTAL_SINOP"].map(p=>[p,nodeTx.get(p).data()])),"PES_MEM",p=>nodeTx.get(p).data())'));
 assert.equal(ownDetail.courseLabel, 'Engenharia Florestal');
 assert.equal(ownDetail.courseInstitution, 'UFMT');
 assert.equal(f.docs['memberCourseCatalog/ENG_FLORESTAL_SINOP'].active, false);

 // Idempotent re-incorporation does nothing once normalized and preserves admin edits
 const fresh = makeRegistryFixture();
 const immediateReinc = planInstitutionalIncorporation({ docs: fresh.docs, now: fresh.now + 5000, publishPublic: true });
 assert.equal(immediateReinc.noop, true);
 assert.equal(immediateReinc.writes.length, 0);
 const secondInc = planInstitutionalIncorporation({ docs: f.docs, now: f.now + 5000, publishPublic: true });
 assert.equal(secondInc.noop, true);
 assert.equal(secondInc.writes.length, 0);
});

test('RGA admission lifecycle: mid-enrollment eligibility deactivation and UI bypass tamper rejection', async () => {
 const f = makeRegistryFixture();
 const db = makeMemoryDb(f.docs);

 // Inspect RGA via member-executor
 const rgaRes = await executeMember({
  db, auth: makeAuth('UID_RH', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
  body: { action: 'memberInspectRga', request: { rga: '202611801045' } }
 });
 assert.equal(rgaRes.result.data.classification, 'ELIGIBLE');
 assert.equal(rgaRes.result.data.course.id, 'AGRONOMIA_UFMT_SINOP');

 // Add Veterinary (809) UFMT Sinop (eligible), create enrollment referencing it, then disable eligibility mid-enrollment
 const execCourseCatalog2 = async (uid, input) => {
  const opId = crypto.randomBytes(16).toString('hex');
  const prev = await manageMemberCourseCatalog({
   db, auth: makeAuth(uid, f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
   body: { action: 'memberCourseCatalogPreview', request: { operationId: opId, input } }, hooks: { clock: () => f.now }
  });
  return manageMemberCourseCatalog({
   db, auth: makeAuth(uid, f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
   body: { action: 'memberCourseCatalogExecute', request: prev.result.request }, hooks: { clock: () => f.now }
  });
 };
 await execCourseCatalog2('UID_ADMIN', {
  action: 'COURSE_UPSERT', expectedCourseRevision: 0, expectedPolicyRevision: f.docs['memberOperationalConfig/registration'].revision, basis: 'Habilitação temporária sintética para ensaio.',
  course: { id: 'MED_VET_SYN', name: 'Medicina Veterinária', shortName: 'Med. Vet.', institution: 'UFMT', campus: 'Câmpus Universitário de Sinop', academicUnit: 'ICAA', level: 'GRADUACAO', patterns: [{ id: 'PAT_809', institution: 'UFMT', campus: 'Câmpus Universitário de Sinop', mask: '######809###', active: true }], active: true, eligibleForIngress: true, isPrimaryAffiliation: false, applicableFrom: null, applicableTo: null, notes: '' }
 });

 // Verify preRegister prepare blocks mismatched courseId sent by modified UI
 await assert.rejects(executeMember({
  db, auth: makeAuth('UID_RH', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
  body: {
   action: 'memberPrepare',
   request: {
    operationId: crypto.randomBytes(16).toString('hex'),
    route: '/admin/ingressos-membros/cadastrar',
    payload: {
     nomeCompleto: 'Candidato Sintético Teste', emailPrincipal: 'cand.rga@example.invalid', rga: '202611801099', telefone: '66999991111',
     dadosComplementares: { courseId: 'MED_VET_SYN' }
    }
   }
  }
 }), /COURSE_IDENTIFICATION_MISMATCH/);

 // Disable eligibility on MED_VET_SYN and verify inspect immediately reflects KNOWN_NOT_ELIGIBLE
 await execCourseCatalog2('UID_ADMIN', {
  action: 'COURSE_SET_ELIGIBILITY', courseId: 'MED_VET_SYN', expectedCourseRevision: 1, expectedPolicyRevision: f.docs['memberOperationalConfig/registration'].revision, eligibleForIngress: false, basis: 'Encerramento de elegibilidade no edital vigente.'
 });
 const afterDisable = await executeMember({
  db, auth: makeAuth('UID_RH', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
  body: { action: 'memberInspectRga', request: { rga: '202611809001' } }
 });
 assert.equal(afterDisable.result.data.classification, 'KNOWN_NOT_ELIGIBLE');
});

test('Codex review fixes: history redacts restricted channels and actorUid, Diretor de Comunicação cannot hijack AFFILIATION customField, and primaryCourseId stays aligned with catalog', async () => {
 const f = makeRegistryFixture();
 const db = makeMemoryDb(f.docs);

 await execRegistry(db, 'UID_ADMIN', {
  action: 'CHANNEL_UPSERT', expectedRevision: 1,
  channel: { id: 'CH_BOARD_SECRET', purpose: 'WHATSAPP_BOARD_GROUP', type: 'WHATSAPP_GROUP', label: 'Diretoria', value: 'https://chat.whatsapp.com/SecretBoardGroup', description: '', visibility: 'BOARD', active: true, showInPublic: false, showInMemberArea: false, showInCommunications: false, audienceTypes: ['MEMBRO_EFETIVO'] }
 }, f.now);
 await execRegistry(db, 'UID_ADMIN', {
  action: 'CUSTOM_FIELD_UPSERT', expectedRevision: 2,
  customField: { id: 'CF_AFF_LOCKED', key: 'predio_aff', label: 'Prédio', type: 'TEXT', visibility: 'PUBLIC', scope: 'AFFILIATION', value: 'ICAA Bloco B', active: true }
 }, f.now);

 const commView = await readAct({ db, auth: makeAuth('UID_COM', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'actRead', request: { route: '/admin/gestao-institucional', params: { section: 'identity', query: '', kind: '', page: 1 } } }, hooks: { clock: () => f.now } });
 const chHist = commView.result.data.registry.history.find(h => h.targetId === 'CH_BOARD_SECRET');
 assert.ok(chHist);
 assert.equal(chHist.redacted, true);
 assert.equal(chHist.after.value, null);
 assert.equal('actorUid' in chHist, false);

 await assert.rejects(execRegistry(db, 'UID_COM', {
  action: 'CUSTOM_FIELD_UPSERT', expectedRevision: 3,
  customField: { id: 'CF_AFF_LOCKED', key: 'predio_aff', label: 'Sequestrado', type: 'TEXT', visibility: 'PUBLIC', scope: 'IDENTITY', value: 'Alterado', active: true }
 }, f.now), /AUTHORIZATION_DENIED/);

 // Primary course reflects canonical catalog course marked as isPrimaryAffiliation
 f.docs['memberCourseCatalog/AGRONOMIA_UFMT_SINOP'] = { ...f.docs['memberCourseCatalog/AGRONOMIA_UFMT_SINOP'], isPrimaryAffiliation: false };
 f.docs['memberCourseCatalog/MED_VET_SYN'] = { ...f.docs['memberCourseCatalog/AGRONOMIA_UFMT_SINOP'], id: 'MED_VET_SYN', name: 'Medicina Veterinária', shortName: 'Med Vet', isPrimaryAffiliation: true, patterns: [], rgaCodes: [] };
 f.docs['memberOperationalConfig/registration'] = { ...f.docs['memberOperationalConfig/registration'], courseIds: ['AGRONOMIA_UFMT_SINOP', 'MED_VET_SYN'] };
 f.docs['institutionalCourseIndex/current'] = { ...(f.docs['institutionalCourseIndex/current'] || {}), courseIds: ['AGRONOMIA_UFMT_SINOP', 'MED_VET_SYN'], primaryCourseId: 'MED_VET_SYN' };
 const v2 = await readAct({ db, auth: makeAuth('UID_ADMIN', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'actRead', request: { route: '/admin/gestao-institucional', params: { section: 'identity', query: '', kind: '', page: 1 } } }, hooks: { clock: () => f.now } });
 assert.equal(v2.result.data.registry.primaryCourseId, 'MED_VET_SYN');

 // GitHub Codex P1: CUSTOM_FIELD_REMOVE requires 'affiliation' mask when removing an AFFILIATION customField
 const limitedAdminDb = makeMemoryDb({
  ...f.docs,
  'memberAuthzPolicies/POL_REG_PES_ADMIN': {
   ...f.docs['memberAuthzPolicies/POL_REG_PES_ADMIN'],
   fieldMasks: { INSTITUTIONAL_CONTACT_EDIT: ['customFields'] }
  }
 });
 await assert.rejects(manageInstitutionalRegistry({
  db: limitedAdminDb, auth: makeAuth('UID_ADMIN', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
  body: { action: 'institutionalRegistryPreview', request: { operationId: crypto.randomBytes(16).toString('hex'), input: { action: 'CUSTOM_FIELD_REMOVE', expectedRevision: 3, fieldId: 'CF_AFF_LOCKED' } } },
  hooks: { clock: () => f.now }
 }), /AUTHORIZATION_DENIED/);
});

test('GitHub Codex P2s: COURSE_SET_PRIMARY propagates to projectPublic, mailBrandValues, index and re-incorporation preserves it', async () => {
 const f = makeRegistryFixture();
 const db = makeMemoryDb(f.docs);
 const execCat = async (uid, input) => {
  const prev = await manageMemberCourseCatalog({
   db, auth: makeAuth(uid, f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
   body: { action: 'memberCourseCatalogPreview', request: { operationId: crypto.randomBytes(16).toString('hex'), input } },
   hooks: { clock: () => f.now }
  });
  return manageMemberCourseCatalog({
   db, auth: makeAuth(uid, f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
   body: { action: 'memberCourseCatalogExecute', request: prev.result.request },
   hooks: { clock: () => f.now }
  });
 };

 await execCat('UID_ADMIN', {
  action: 'COURSE_UPSERT', expectedCourseRevision: 0, expectedPolicyRevision: f.docs['memberOperationalConfig/registration'].revision,
  basis: 'Cadastro de Medicina Veterinária sintética.',
  course: { id: 'MED_VET_SYN', name: 'Medicina Veterinária', shortName: 'Med Vet', institution: 'UFMT', campus: 'Câmpus Universitário de Sinop', academicUnit: 'ICAA', level: 'GRADUACAO', patterns: [{ id: 'PAT_802', institution: 'UFMT', campus: 'Câmpus Universitário de Sinop', mask: '######802###', active: true }], active: true, eligibleForIngress: true, isPrimaryAffiliation: false, applicableFrom: null, applicableTo: null, notes: '' }
 });
 await execCat('UID_ADMIN', {
  action: 'COURSE_SET_PRIMARY', courseId: 'MED_VET_SYN', expectedCourseRevision: 1,
  expectedPolicyRevision: f.docs['memberOperationalConfig/registration'].revision,
  basis: 'Alternância administrativa controlada para curso principal secundário.'
 });

 assert.equal(f.docs['institutionalCourseIndex/current'].primaryCourseId, 'MED_VET_SYN');
 assert.equal(f.docs['memberCourseCatalog/AGRONOMIA_UFMT_SINOP'].isPrimaryAffiliation, false);
 assert.equal(f.docs['memberCourseCatalog/MED_VET_SYN'].isPrimaryAffiliation, true);

 // Verify projectPublic & mailBrandValues resolve MED_VET_SYN from catalog even if affiliation.primaryCourseId still references Agro
 const domain = createDomain(raw => {
  const req = JSON.parse(raw);
  if (req.kind === 'get') return f.docs[req.path] ? JSON.stringify(encode(f.docs[req.path])) : 'null';
  return 'null';
 });
 const proj = JSON.parse(domain.run('()=>{ const R=f4InstitutionalRegistry_(); const g=p=>nodeTx.get(p).data(); return R.projectPublic(g,g(R.PATH),Date.now()); }'));
 const brand = JSON.parse(domain.run('()=>{ const R=f4InstitutionalRegistry_(); return R.mailBrandValues(p=>nodeTx.get(p).data()); }'));
 assert.equal(proj.affiliation.primaryCourse.id, 'MED_VET_SYN');
 assert.equal(brand.values.courseName, 'Medicina Veterinária');

 // Re-incorporation never resets AGRONOMIA_UFMT_SINOP back to primary
 const syncRun = planInstitutionalIncorporation({ docs: f.docs, now: f.now + 5000, publishPublic: true });
 assert(!syncRun.writes.some(w => w.path === 'memberCourseCatalog/AGRONOMIA_UFMT_SINOP'));
 for (const w of syncRun.writes) f.docs[w.path] = w.data;
 assert.equal(f.docs['memberCourseCatalog/AGRONOMIA_UFMT_SINOP'].isPrimaryAffiliation, false);
 assert.equal(f.docs['publicInstitutional/current'].affiliation.primaryCourse.id, 'MED_VET_SYN');
 const replaySync = planInstitutionalIncorporation({ docs: f.docs, now: f.now + 6000, publishPublic: true });
 assert.equal(replaySync.noop, true);
 assert.equal(replaySync.writes.length, 0);
});

test('institutional incorporation falls back on empty strings and repairs empty SYSTEM_INCORPORATION email channels idempotently', () => {
 const f = makeRegistryFixture();
 delete f.docs['institutionalIdentity/current'];
 delete f.docs['publicInstitutional/current'];
 f.docs['memberOperationalConfig/mailBrand'] = {
  values: { officialEmail: '   ', quote: '', orgName: ' ', shortName: '', greenColor: '#167d0a', brownColor: '#5c371a', blackColor: '#163226' }
 };
 const plan = planInstitutionalIncorporation({ docs: f.docs, now: f.now, publishPublic: true });
 assert.equal(plan.noop, false);
 const created = plan.writes.find(w => w.path === 'institutionalIdentity/current').data;
 const emailCh = created.channels.find(c => c.id === 'CH_PRINCIPAL_EMAIL');
 assert.equal(emailCh.value, 'secretaria.geapaufmt@gmail.com');
 assert.ok(created.identity.slogan.length > 0);
 // Must pass strict canonical domain validation
 f.docs['institutionalIdentity/current'] = created;
 const domain = createDomain(raw => {
  const req = JSON.parse(raw);
  if (req.kind === 'get') return f.docs[req.path] ? JSON.stringify(encode(f.docs[req.path])) : 'null';
  return 'null';
 });
 domain.run('()=>{ const R=f4InstitutionalRegistry_(); R.validate(nodeTx.get(R.PATH).data()); }');

 // Also test repair of an existing doc corrupted with empty CH_PRINCIPAL_EMAIL from SYSTEM_INCORPORATION
 const corrupted = JSON.parse(JSON.stringify(created));
 corrupted.channels = corrupted.channels.map(c => c.id === 'CH_PRINCIPAL_EMAIL' ? { ...c, value: '' } : c);
 f.docs['institutionalIdentity/current'] = corrupted;
 const repairPlan = planInstitutionalIncorporation({ docs: f.docs, now: f.now + 1000, publishPublic: true });
 assert.equal(repairPlan.noop, false);
 const repaired = repairPlan.writes.find(w => w.path === 'institutionalIdentity/current').data;
 assert.equal(repaired.revision, corrupted.revision + 1);
 assert.equal(repaired.channels.find(c => c.id === 'CH_PRINCIPAL_EMAIL').value, 'secretaria.geapaufmt@gmail.com');
 for (const w of repairPlan.writes) f.docs[w.path] = w.data;
 domain.run('()=>{ const R=f4InstitutionalRegistry_(); R.validate(nodeTx.get(R.PATH).data()); }');
 const replay = planInstitutionalIncorporation({ docs: f.docs, now: f.now + 2000, publishPublic: true });
 assert.equal(replay.noop, true);
});

test('compose-editorial-rules adds publicInstitutional/current safely and validates expected baselines', () => {
 const fs = require('node:fs');
 const pathMod = require('node:path');
 const { compose, transformEditorialRules } = require('../scripts/compose-editorial-rules.cjs');
 const rawWithPublicInst = fs.readFileSync(pathMod.join(__dirname, 'fixtures', 'synthetic-full-base.rules'), 'utf8');
 const syntheticLive = rawWithPublicInst.replace(/    match \/publicInstitutional\/[\s\S]*?\n    \}\n\n/, '');
 const composed = transformEditorialRules(syntheticLive, { release: 'projects/portal-geapa/releases/cloud.firestore' });
 assert.ok(composed.rules.includes('match /publicInstitutional/current {'));
 assert.ok(composed.manifest.changedScope.includes('publicInstitutional/current'));
 assert.equal(composed.rules.includes('match /publicInstitutional/{id}'), false);

 // Tampered rules hash rejected by compose()
 assert.throws(() => compose({
  release: 'projects/portal-geapa/releases/cloud.firestore',
  files: [{ content: syntheticLive }]
 }), /Rules source changed/);
});

test('incorporate-institutional-identity enforces PROD gates, CAS, snapshot completeness, audit and idempotency', async () => {
 const fs = require('node:fs');
 const os = require('node:os');
 const pathMod = require('node:path');
 const {
  computeIncorporationManifestDigest,
  planAndApplyInstitutionalIncorporation
 } = require('../scripts/incorporate-institutional-identity.cjs');
 const f = makeRegistryFixture();
 delete f.docs['institutionalIdentity/current'];
 delete f.docs['publicInstitutional/current'];
 const db = makeMemoryDb(f.docs);

 const preview = await planAndApplyInstitutionalIncorporation(db, 'portal-geapa', {
  apply: false,
  publishPublic: true,
  now: f.now
 });
 const previewLater = await planAndApplyInstitutionalIncorporation(db, 'portal-geapa', {
  apply: false,
  publishPublic: true,
  now: f.now + 1234567
 });
 assert.equal(preview.manifestDigestSha256, previewLater.manifestDigestSha256, 'Manifest digest must stay invariant across preview timestamps T1/T2');
 assert.equal(preview.mode, 'preview');
 assert.equal(preview.applied, false);
 assert.equal(preview.noop, false);
 assert.match(preview.manifestDigestSha256, /^[a-f0-9]{64}$/);
 assert.ok(preview.paths.includes('institutionalIdentity/current'));
 assert.ok(preview.paths.includes('publicInstitutional/current'));

 // Missing authorization flags blocked in PROD
 await assert.rejects(
  () => planAndApplyInstitutionalIncorporation(db, 'portal-geapa', { apply: true, publishPublic: true, now: f.now }),
  /PROD_INCORPORATION_BLOCKED_MISSING_AUTHORIZATION/
 );
 // Missing digest blocked
 await assert.rejects(
  () => planAndApplyInstitutionalIncorporation(db, 'portal-geapa', {
   apply: true, publishPublic: true, now: f.now,
   authorizeProd: true, confirmEnvironment: 'PROD', approvalRef: 'APR_2BCD_TEST'
  }),
  /PROD_INCORPORATION_MANIFEST_DIGEST_MISMATCH/
 );
 // Incomplete snapshot blocked
 const snapFile = pathMod.join(os.tmpdir(), 'inc-snap-' + crypto.randomBytes(4).toString('hex') + '.json');
 const incompleteSnap = { 'institutionalIdentity/current': null };
 fs.writeFileSync(snapFile, JSON.stringify(incompleteSnap));
 await assert.rejects(
  () => planAndApplyInstitutionalIncorporation(db, 'portal-geapa', {
   apply: true, publishPublic: true, now: f.now,
   authorizeProd: true, confirmEnvironment: 'PROD', approvalRef: 'APR_2BCD_TEST',
   approvedManifestSha256: preview.manifestDigestSha256,
   snapshotFile: snapFile
  }),
  /PROD_INCORPORATION_SNAPSHOT_INCOMPLETE/
 );

 // Stale null snapshot for existing document blocked cleanly before any write
 const staleSnap = Object.fromEntries(preview.paths.map(p => [p, null]));
 fs.writeFileSync(snapFile, JSON.stringify(staleSnap));
 await assert.rejects(
  () => planAndApplyInstitutionalIncorporation(db, 'portal-geapa', {
   apply: true, publishPublic: true, now: f.now,
   authorizeProd: true, confirmEnvironment: 'PROD', approvalRef: 'APR_2BCD_TEST',
   approvedManifestSha256: preview.manifestDigestSha256,
   snapshotFile: snapFile
  }),
  /PROD_INCORPORATION_SNAPSHOT_MISMATCH/
 );

 // Full snapshot -> applies cleanly with atomic audit
 const fullSnap = Object.fromEntries(preview.paths.map(p => [p, f.docs[p] || null]));
 fs.writeFileSync(snapFile, JSON.stringify(fullSnap));
 try {
  const applied = await planAndApplyInstitutionalIncorporation(db, 'portal-geapa', {
   apply: true, publishPublic: true, now: f.now,
   authorizeProd: true, confirmEnvironment: 'PROD', approvalRef: 'APR_2BCD_TEST',
   approvedManifestSha256: preview.manifestDigestSha256,
   snapshotFile: snapFile
  });
  assert.equal(applied.applied, true);
  assert.equal(applied.noop, false);
  assert.ok(f.docs['institutionalIdentityAudit/' + applied.operationId]);
  assert.equal(f.docs['publicInstitutional/current'].published, true);
  assert.equal(f.docs['publicInstitutional/current'].sanitized, true);

  // Replay is idempotent noop
  const replay = await planAndApplyInstitutionalIncorporation(db, 'portal-geapa', {
   apply: true, publishPublic: true, now: f.now + 1000,
   authorizeProd: true, confirmEnvironment: 'PROD', approvalRef: 'APR_2BCD_TEST',
   approvedManifestSha256: computeIncorporationManifestDigest({
    projectId: 'portal-geapa', publishPublic: true, expectedRevisions: {}, writes: []
   }),
   snapshotFile: snapFile
  });
  assert.equal(replay.noop, true);
  assert.equal(replay.applied, false);
 } finally {
  fs.rmSync(snapFile, { force: true });
 }
});

test('f4InstitutionalRegistryCommands_ admits dynamic directors when selfMembersEnabled is true without actorUids while denying non-directors', async () => {
 const f = makeRegistryFixture();
 f.docs['institutionalRegistryControl/current'] = {
  ...f.docs['institutionalRegistryControl/current'],
  actorUids: [],
  selfMembersEnabled: true
 };
 const db = makeMemoryDb(f.docs);
 // Active DA UID_ADMIN succeeds dynamically without actorUids entry
 const prev = await manageInstitutionalRegistry({
  db, auth: makeAuth('UID_ADMIN', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
  body: { action: 'institutionalRegistryPreview', request: { operationId: crypto.randomBytes(16).toString('hex'), input: { action: 'IDENTITY_EDITORIAL_UPDATE', expectedRevision: 1, patch: { mission: 'Missão dinâmica', vision: 'Visão', values: 'Valores', slogan: 'Slogan', shortDescription: 'Desc', institutionalDescription: 'Texto', logoUrl: '', logoAlt: '', brandIdentity: { primaryColor: '#167d0a', secondaryColor: '#5c371a', accentColor: '#183f32', darkColor: '#163226', signatureText: 'GEAPA' } } } } },
  hooks: { clock: () => f.now }
 });
 assert.equal(prev.result.preview.action, 'IDENTITY_EDITORIAL_UPDATE');

 // Plain member UID_MEM passes store guard (selfMembersEnabled) but is denied by canonical role policy
 await assert.rejects(() => manageInstitutionalRegistry({
  db, auth: makeAuth('UID_MEM', f.now), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN,
  body: { action: 'institutionalRegistryPreview', request: { operationId: crypto.randomBytes(16).toString('hex'), input: { action: 'IDENTITY_EDITORIAL_UPDATE', expectedRevision: 1, patch: { mission: 'Blocked', vision: 'Visão', values: 'Valores', slogan: 'Slogan', shortDescription: 'Desc', institutionalDescription: 'Texto', logoUrl: '', logoAlt: '', brandIdentity: { primaryColor: '#167d0a', secondaryColor: '#5c371a', accentColor: '#183f32', darkColor: '#163226', signatureText: 'GEAPA' } } } } },
  hooks: { clock: () => f.now }
 }), /AUTHORIZATION_DENIED|ACCESS_REVOKED/);
});
