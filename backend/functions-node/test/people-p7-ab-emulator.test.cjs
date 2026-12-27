'use strict';

// Real Firestore + Auth Emulator integration suite for P7-A (DIV-23), P7-B (18-field mask),
// Config 1 (installed PROD without P7-A), Config 3 (corrected P7-A), joint operation, and
// safe rollback without reopening generic RGA or academicReference.
// Gated by GEAPA_P7_EMULATOR_TEST=1 (run via `firebase emulators:exec`).
const test = require('node:test');
const assert = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');
const { Firestore } = require('@google-cloud/firestore');

Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});

const enabled = process.env.GEAPA_P7_EMULATOR_TEST === '1';
const { seed } = require('./fixtures.cjs');
const { decode } = require('../src/firestore.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { PROJECT, ROOT, DEMO } = require('../src/environment.cjs');

const SYNTHETIC_RGA = '2025110991';
const MASK_18 = [
  'displayName', 'givenNames', 'familyNames', 'preferredName', 'nickname',
  'socialName', 'contactEmail', 'phone', 'phoneConfirmationStatus',
  'course', 'entrySemester', 'accountBindingStatus', 'profileCompleteness',
  'cpfMasked', 'birthDate', 'naturalness', 'sex', 'individualAuthorizations'
];
const DIR_7 = ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'];
const DIR_9 = [...DIR_7, 'academicSummary', 'rga'];

test('P7-A + P7-B (18 campos) Emulator real: Config 1 (sem P7-A), Config 3 (corrigida), conjunta, rollback sem reabrir ficha genérica', { skip: !enabled }, async () => {
  const db = new Firestore({ projectId: DEMO });
  const ref = p => db.doc(ROOT ? `${ROOT}/${p}` : p);
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];

  const now = Date.now();
  const today = new Date(now - 4 * 3600000).toISOString().slice(0, 10);
  const year = Number(today.slice(0, 4));
  const half = Number(today.slice(5, 7)) <= 6 ? 1 : 2;
  const entrySem = (year - 1) + '/' + half;
  const issuedAt = Timestamp.fromMillis(now - 86400000);
  const expiresAt = Timestamp.fromMillis(now + 86400000 * 30);

  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberRoleCatalog/CARGO-001'].group = 'DIRETORIA';
  docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  docs['memberCourseCatalog/CRS_AGRO'] = { schemaVersion: 'member-course-v1', id: 'CRS_AGRO', revision: 1, active: true, name: 'Agronomia', shortName: 'Agro', institution: 'UFMT', campus: 'Sinop', academicUnit: 'ICAA' };
  docs['academicSemesters/SEM_CUR'] = { schemaVersion: 'academic-semester-v1', id: 'SEM_CUR', revision: 1, label: year + '/' + half, civilStart: year + (half === 1 ? '-01-01' : '-07-01'), civilEnd: year + (half === 1 ? '-06-30' : '-12-31') };
  docs['memberOperationalConfig/registration'] = { schemaVersion: 'member-registration-policy-v1', revision: 1, enabled: true, courseIds: ['CRS_AGRO'], semesterIds: ['SEM_CUR'] };

  const addPerson = (id, kind, code, rgaVal) => {
    docs['memberIdentities/' + id] = { ...docs['memberIdentities/PES-000001'], id, idPessoa: id, displayName: 'Pessoa ' + id, institutionalCode: code, active: true, technicalAccount: false };
    const paths = ['memberIdentities/' + id];
    if (kind === 'EFETIVO' || kind === 'INGRESSANTE') {
      const t = kind === 'EFETIVO' ? 'MEMBRO_EFETIVO' : 'MEMBRO_INGRESSANTE';
      docs['memberLinks/L_' + id] = { ...docs['memberLinks/VINC-001'], id: 'L_' + id, revision: 1, idPessoa: id, type: t, startDate: '2025-03-01', endDate: null, exitDate: null };
      paths.push('memberLinks/L_' + id);
      docs['memberCurrentStates/' + id] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: id, state: t, blocked: false };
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
    docs['memberIdentifiers/R_' + id] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'R_' + id, revision: 1, origin: 'SYNTHETIC_M1', idPessoa: id, kind: 'RGA', value: rgaVal, active: true };
    docs['memberIdentifiers/C_' + id] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'C_' + id, revision: 1, origin: 'SYNTHETIC_M1', idPessoa: id, kind: 'CPF', value: '12345678901', active: true };
    docs['memberPrivateProfiles/' + id] = { schemaVersion: 'm1-memberPrivateProfiles-v2', id, idPessoa: id, revision: 1, origin: 'M13_COMMAND', contactEmail: id.toLowerCase() + '@example.invalid', courseId: 'CRS_AGRO', entrySemester: entrySem, entrySemesterSource: 'DECLARED', academicReference: rgaVal };
    paths.push('memberIdentifiers/R_' + id, 'memberIdentifiers/C_' + id, 'memberPrivateProfiles/' + id);
    docs['memberAggregateHeads/' + id] = { schemaVersion: 'm11-head-v1', id, kind: 'PERSON', revision: 1, paths };
  };

  addPerson('EMU_EF_IN', 'EFETIVO', 'GEAPA-998101', SYNTHETIC_RGA);
  addPerson('EMU_EG_IN', 'EGRESSO', 'GEAPA-998102', '2025110992');
  addPerson('EMU_DE_IN', 'DESLIGADO', 'GEAPA-998103', '2025110993');
  const staticIds = ['EMU_EF_IN', 'EMU_EG_IN', 'EMU_DE_IN'];

  docs['memberAuthzPolicies/EMU_DIR_DA'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'EMU_DIR_DA', revision: 2, active: true,
    origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'EMU_SYN', issuedAt, expiresAt,
    proofKind: 'ROLE', capabilities: ['PEOPLE_DIRECTORY_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: staticIds, allowedResources: staticIds.map(i => 'memberIdentities/' + i), commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_DIRECTORY_READ: DIR_7 }
  };
  docs['memberAuthzPolicies/EMU_CAD_DA'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'EMU_CAD_DA', revision: 2, active: true,
    origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'EMU_SYN', issuedAt, expiresAt,
    proofKind: 'ROLE', capabilities: ['PEOPLE_CADASTRAL_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_CADASTRAL_READ: MASK_18 }
  };
  docs['peopleCadastralControl/current'] = {
    schemaVersion: 'people-cadastral-control-v1', projectId: PROJECT, revision: 1, enabled: true, browserEnabled: true,
    cpfRevealEnabled: false, approvalRef: 'EMU_SYN', appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    policyIds: ['EMU_CAD_DA'], updatedAt: now
  };
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1', revision: 8, enabled: true, approvalRef: 'EMU_SYN', commands: [], policyIds: ['EMU_DIR_DA']
  };
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: ROOT,
    mode: 'DEV_READERS_OPERATIONAL', revision: 27, enabled: true, operationalWrites: false, browserEnabled: true,
    startsAt: now - 86400000, expiresAt: now + 86400000, actorUids: ['CF_ADMIN'], readModelCommands: [],
    policyIds: ['EMU_DIR_DA'], appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    specializedReaders: { enabled: true, actorUids: ['CF_ADMIN'], routes: ['/admin/pessoas', '/admin/pessoas/detalhe', '/admin/pessoas/dados-cadastrais'] }
  };

  const auth = { async verifyIdToken(t, check) { assert.equal(check, true); return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: Math.floor(now / 1000) - 5, auth_time: Math.floor(now / 1000) - 5, exp: Math.floor(now / 1000) + 3600 }; } };
  const appCheck = { async verifyToken() { return { appId: 'SYN_APP' }; } };
  const call = (route, params) => readAct({ db, auth, appCheck, token: 'emu', appCheckToken: 'emu', origin: 'https://geapa-convergencia-dev.web.app', body: { action: 'actRead', request: { route, params } } });

  try {
    const entries = Object.entries(docs);
    for (let i = 0; i < entries.length; i += 250) {
      const b = db.batch();
      for (const [p, d] of entries.slice(i, i + 250)) b.set(ref(p), d);
      await b.commit();
    }

    // 1. Config 1 (installed PROD without P7-A) + P7-B 18-field active
    const c1Det = (await call('/admin/pessoas/detalhe', { personId: 'EMU_EF_IN' })).result.data;
    assert.equal(c1Det.academicSummary, undefined);
    assert.equal(c1Det.rgaConsultationAvailable, false);
    await assert.rejects(() => call('/admin/pessoas/rga', { personId: 'EMU_EF_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Config 1 sem rota ampliada.' }), /PILOT_DISABLED/);

    const c1Cad = (await call('/admin/pessoas/dados-cadastrais', { personId: 'EMU_EF_IN' })).result.data;
    assert.equal(c1Cad.authorizedFields.length, 18);
    assert.equal(JSON.stringify(c1Cad).includes(SYNTHETIC_RGA), false);

    // 2. Enable P7-A (Config 3 corrected) JOINTLY with 18-field P7-B
    await ref('memberAuthzPolicies/EMU_DIR_DA').update({ revision: 3, 'fieldMasks.PEOPLE_DIRECTORY_READ': DIR_9 });
    await ref('projectionRecoveryControl/current').update({ revision: 28, 'specializedReaders.routes': ['/admin/pessoas', '/admin/pessoas/detalhe', '/admin/pessoas/dados-cadastrais', '/admin/pessoas/rga'] });

    // Active member: P7-A works with audit; P7-B stays strictly 18-field (zero RGA/academicReference!)
    const c3EfDet = (await call('/admin/pessoas/detalhe', { personId: 'EMU_EF_IN' })).result.data;
    assert.ok(c3EfDet.academicSummary);
    assert.equal(c3EfDet.rgaConsultationAvailable, true);
    const c3EfRga = (await call('/admin/pessoas/rga', { personId: 'EMU_EF_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Homologacao emulador membro ativo.' })).result.data;
    assert.equal(c3EfRga.rga, SYNTHETIC_RGA);
    const c3Cad = (await call('/admin/pessoas/dados-cadastrais', { personId: 'EMU_EF_IN' })).result.data;
    assert.equal(c3Cad.authorizedFields.length, 18);
    assert.equal(JSON.stringify(c3Cad).includes(SYNTHETIC_RGA), false);

    // Static-listed EGRESSO and DESLIGADO: zero P7-A, ACCESS_REVOKED on /admin/pessoas/rga
    for (const id of ['EMU_EG_IN', 'EMU_DE_IN']) {
      const det = (await call('/admin/pessoas/detalhe', { personId: id })).result.data;
      assert.equal(det.academicSummary, undefined);
      assert.equal(det.rgaConsultationAvailable, false);
      assert.equal(JSON.stringify(det.history || {}).includes('202511099'), false);
      await assert.rejects(() => call('/admin/pessoas/rga', { personId: id, purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Tentativa emulador sobre ex-integrante.' }), /ACCESS_REVOKED/);
    }

    // 3. Reverse rollback of P7-A: remove route + restore 7-field mask; P7-B MUST stay 18-field!
    await ref('projectionRecoveryControl/current').update({ revision: 29, 'specializedReaders.routes': ['/admin/pessoas', '/admin/pessoas/detalhe', '/admin/pessoas/dados-cadastrais'] });
    await ref('memberAuthzPolicies/EMU_DIR_DA').update({ revision: 4, 'fieldMasks.PEOPLE_DIRECTORY_READ': DIR_7 });

    await assert.rejects(() => call('/admin/pessoas/rga', { personId: 'EMU_EF_IN', purpose: 'INSTITUTIONAL_ACADEMIC_VERIFICATION', justification: 'Pos-rollback da rota P7-A.' }), /PILOT_DISABLED/);
    const afterRbCad = (await call('/admin/pessoas/dados-cadastrais', { personId: 'EMU_EF_IN' })).result.data;
    assert.equal(afterRbCad.authorizedFields.length, 18);
    assert.equal(JSON.stringify(afterRbCad).includes(SYNTHETIC_RGA), false);
    assert.equal(afterRbCad.canRevealCpf, false);
  } finally {
    await db.terminate();
  }
});
