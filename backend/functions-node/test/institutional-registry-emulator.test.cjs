'use strict';
Object.assign(process.env, {
 GEAPA_RUNTIME: 'EMULATOR',
 GEAPA_PILOT_MODE: 'SHARED_DEV',
 GCLOUD_PROJECT: 'demo-geapa-functions-local',
 FUNCTIONS_EMULATOR: 'true',
 FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
 FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});

const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { initializeApp, getApps } = require('firebase-admin/app');
const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { manageInstitutionalRegistry } = require('../src/institutional-registry.cjs');
const { executeMember } = require('../src/member-executor.cjs');
const { planInstitutionalIncorporation } = require('../src/institutional-incorporation.cjs');
const { PROJECT, DEMO, EXECUTOR, ROOT } = require('../src/environment.cjs');
const { fixture } = require('./institutional-fixture.cjs');

const ORIGIN = 'https://geapa-convergencia-dev.web.app';
const rulesHost = process.env.FIRESTORE_EMULATOR_HOST || '127.0.0.1:8187';
const authHost = process.env.FIREBASE_AUTH_EMULATOR_HOST || '127.0.0.1:9197';

async function loadRules(rulesFilePath = path.join(__dirname, 'fixtures', 'synthetic-full-base.rules')) {
 const rulesText = fs.readFileSync(rulesFilePath, 'utf8');
 const res = await fetch(`http://${rulesHost}/emulator/v1/projects/${DEMO}:securityRules`, {
  method: 'PUT',
  headers: { 'Content-Type': 'application/json' },
  body: JSON.stringify({ rules: { files: [{ name: 'firestore.rules', content: rulesText }] } })
 });
 assert.equal(res.status, 200, 'Failed to load security rules onto Firestore emulator');
}

async function createAuthUserAndToken(email) {
 const signUp = await fetch(`http://${authHost}/identitytoolkit.googleapis.com/v1/accounts:signUp?key=fake-key`, {
  method: 'POST',
  headers: { 'Content-Type': 'application/json' },
  body: JSON.stringify({ email, password: 'Password!123', returnSecureToken: true })
 });
 const data = await signUp.json();
 assert(data.idToken, 'Expected idToken from Auth emulator: ' + JSON.stringify(data));
 return data;
}

async function restGet(docPath, token = null) {
 const res = await fetch(`http://${rulesHost}/v1/projects/${DEMO}/databases/(default)/documents/${docPath}`, {
  headers: token ? { Authorization: `Bearer ${token}` } : {}
 });
 return res;
}

async function restList(colPath, token = null) {
 const res = await fetch(`http://${rulesHost}/v1/projects/${DEMO}/databases/(default)/documents/${colPath}?pageSize=10`, {
  headers: token ? { Authorization: `Bearer ${token}` } : {}
 });
 return res;
}

test('institutional registry emulator: atomic commit, publicInstitutional projection, receipt recovery & Firestore security rules', { skip: process.env.GEAPA_INSTITUTIONAL_EMULATOR_TEST !== '1' }, async t => {
 await loadRules();
 const db = new Firestore({ projectId: DEMO });
 const ref = p => db.doc((ROOT ? ROOT + '/' : '') + p);
 const now = Date.now();
 const ts = ms => Timestamp.fromMillis(ms);

 const auth = {
  verifyIdToken: async (token, check) => {
   assert.equal(check, true);
   return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, exp: Math.floor(now / 1000) + 3600, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000) };
  }
 };
 const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
 const call = (action, request, hooks = {}) => manageInstitutionalRegistry({ db, auth, appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action, request }, hooks: { clock: () => now, ...hooks } });

 async function seed() {
  const h = fixture('DIRETOR_ADMINISTRATIVO');
  const fullMask = ['editorialIdentity', 'constitutiveIdentity', 'customFields', 'channels', 'affiliation', 'courses'];
  const p = { ...h.policy, id: 'REG_POLICY', capabilities: ['INSTITUTIONAL_CONTACT_EDIT'], targets: { ...h.policy.targets, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: ['DIR-001'], allowedResources: ['institutionalIdentity/current'] }, fieldMasks: { INSTITUTIONAL_CONTACT_EDIT: fullMask } };
  const c = {
   schemaVersion: 'institutional-registry-control-v1', projectId: PROJECT, executor: EXECUTOR, commandType: 'institutional.registry.manage',
   enabled: true, browserEnabled: true, publicationEnabled: true, revision: 1, epoch: 1,
   startsAt: now - 60000, expiresAt: now + 3600000, rateLimit: { windowMs: 3600000, maxAdmissions: 40 },
   actorUids: ['CF_ADMIN'], policyIds: ['REG_POLICY'], boardIds: ['DIR-001'], appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };
  const baseDocs = {
   ...h.docs,
   'memberAuthzPolicies/REG_POLICY': p,
   'institutionalRegistryControl/current': c,
   'memberCourseCatalog/AGRONOMIA_UFMT_SINOP': {
    schemaVersion: 'member-course-v1', id: 'AGRONOMIA_UFMT_SINOP', revision: 1, name: 'Agronomia', shortName: 'Agronomia',
    institution: 'UFMT', campus: 'Câmpus Universitário de Sinop', academicUnit: 'ICAA', level: 'GRADUACAO',
    active: true, eligibleForIngress: true, isPrimaryAffiliation: true, updatedAt: now, updatedByPersonId: 'PES-000001'
   },
   'memberOperationalConfig/registration': { schemaVersion: 'member-registration-policy-v1', revision: 1, enabled: true, stagedEnrollment: true, invitationLifetimeHours: 72, courseIds: ['AGRONOMIA_UFMT_SINOP'], semesterIds: [], interestAxisIds: [] },
   'memberOperationalConfig/portal': { schemaVersion: 'member-operational-portal-v1', enabled: true, approvalRef: 'APR_SYN', commands: ['members.ingress.execute', 'members.self.update'], policyIds: ['REG_POLICY'] },
   'memberExecutorControl/current': { schemaVersion: 'member-executor-control-v1', projectId: PROJECT, revision: 1, enabled: true, actorUids: ['CF_ADMIN'], scopeIds: ['SYN_REG'], startsAt: now - 60000, expiresAt: now + 3600000, browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] } },
   'memberExecutorScopes/SYN_REG': { schemaVersion: 'member-executor-scope-v1', id: 'SYN_REG', projectId: PROJECT, synthetic: true, revision: 1, personIds: ['PES-000001'], approvalRefs: [] },
   'memberOperationalConfig/mailBrand': { schemaVersion: 'member-mail-brand-v1', revision: 1, approvalRef: 'APR_SYN', values: { orgName: 'Grupo de Estudos e Apoio à Produção Agrícola', shortName: 'GEAPA', quote: '"Cultivar"', officialEmail: 'secretaria.geapaufmt@gmail.com', universityName: 'UFMT', universityShortName: 'UFMT', instituteName: 'ICAA', instituteShortName: 'ICAA', courseName: 'Agronomia', greenColor: '#167d0a', brownColor: '#5c371a', blackColor: '#163226' } }
  };
  const inc = planInstitutionalIncorporation({ docs: baseDocs, now, publishPublic: true });
  for (const w of inc.writes) baseDocs[w.path] = w.data;

  const b = db.batch();
  for (const [docPath, v] of Object.entries(baseDocs)) b.set(ref(docPath), v);
  await b.commit();
 }

 try {
  await t.test('atomic registry commit updates identity, publicInstitutional, mailBrand, history, receipt and supports replay', async () => {
   await seed();
   const opId = crypto.randomBytes(16).toString('hex');
   const input = {
    action: 'IDENTITY_EDITORIAL_UPDATE', expectedRevision: 1,
    patch: { mission: 'Missão emulador', vision: 'Visão emulador', values: 'Valores', slogan: 'Slogan Emulador V1', shortDescription: 'Resumo', institutionalDescription: 'Descrição', logoUrl: '', logoAlt: 'Logo', brandIdentity: { primaryColor: '#167d0a', secondaryColor: '#5c371a', accentColor: '#183f32', darkColor: '#163226', signatureText: 'GEAPA UFMT' } }
   };
   const prev = await call('institutionalRegistryPreview', { operationId: opId, input });
   assert.equal(prev.metrics.writes, 0);
   const exec = await call('institutionalRegistryExecute', prev.result.request);
   assert.equal(exec.result.state, 'COMPLETED');
   assert.equal(exec.result.publicUpdate, true);
   const replay = await call('institutionalRegistryExecute', prev.result.request);
   assert.equal(replay.metrics.writes, 0);

   const pub = (await ref('publicInstitutional/current').get()).data();
   assert.equal(pub.identity.slogan, 'Slogan Emulador V1');
   assert.equal(pub.sanitized, true);

   const brand = (await ref('memberOperationalConfig/mailBrand').get()).data();
   assert.equal(brand.values.quote, 'Slogan Emulador V1');

   const rgaOut = await executeMember({ db, auth, appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'memberInspectRga', request: { rga: '202311801028' } } });
   assert.equal(rgaOut.result.data.classification, 'ELIGIBLE');
   assert.equal(rgaOut.result.data.course.id, 'AGRONOMIA_UFMT_SINOP');
  });

  await t.test('Firestore security rules allow public get on sanitized publicInstitutional/current and fail closed on list/private', async () => {
   // Write direct root publicInstitutional & private docs in Firestore to test synthetic-full-base.rules directly
   await db.doc('publicInstitutional/current').set({
    schemaVersion: 'geapa-public-institutional-v1', id: 'current', published: true, sanitized: true,
    identity: { officialName: 'GEAPA', officialAcronym: 'GEAPA' }, channels: []
   });
   await db.doc('publicInstitutional/other').set({
    schemaVersion: 'geapa-public-institutional-v1', id: 'other', published: true, sanitized: true
   });
   await db.doc('institutionalIdentity/current').set({ schemaVersion: 'institutional-identity-v1', revision: 1 });
   await db.doc('institutionalIdentityHistory/current').set({ schemaVersion: 'institutional-identity-history-v1', revision: 1, events: [] });
   await db.doc('institutionalRegistryControl/current').set({ enabled: true });
   await db.doc('institutionalCourseIndex/current').set({ courseIds: ['AGRONOMIA_UFMT_SINOP'] });
   await db.doc('memberCourseCatalog/AGRONOMIA_UFMT_SINOP').set({ id: 'AGRONOMIA_UFMT_SINOP', active: true });

   const user = await createAuthUserAndToken(`emu-${crypto.randomBytes(4).toString('hex')}@example.invalid`);

   const anonGetPublic = await restGet('publicInstitutional/current', null);
   assert.equal(anonGetPublic.status, 200);

   const anonGetOther = await restGet('publicInstitutional/other', null);
   assert.equal(anonGetOther.status, 403);

   const anonListPublic = await restList('publicInstitutional', null);
   assert.equal(anonListPublic.status, 403);

   const authedPrivateIdentity = await restGet('institutionalIdentity/current', user.idToken);
   assert.equal(authedPrivateIdentity.status, 403);

   const authedHistory = await restGet('institutionalIdentityHistory/current', user.idToken);
   assert.equal(authedHistory.status, 403);

   const authedCourses = await restGet('memberCourseCatalog/AGRONOMIA_UFMT_SINOP', user.idToken);
   assert.equal(authedCourses.status, 403);

   const anonPrivateCtrl = await restGet('institutionalRegistryControl/current', null);
   assert.equal(anonPrivateCtrl.status, 403);

   const patchPublic = await fetch(`http://${rulesHost}/v1/projects/${DEMO}/databases/(default)/documents/publicInstitutional/current`, {
    method: 'PATCH',
    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${user.idToken}` },
    body: JSON.stringify({ fields: { published: { booleanValue: false } } })
   });
   assert.equal(patchPublic.status, 403);
  });
 } finally {
  await db.terminate().catch(() => {});
  await loadRules(path.join(__dirname, 'firestore.rules')).catch(() => {});
 }
});
