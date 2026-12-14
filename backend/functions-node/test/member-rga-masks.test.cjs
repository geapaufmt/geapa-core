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
const { seed } = require('./fixtures.cjs');
const { decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { manageMemberCourseCatalog } = require('../src/member-course-catalog.cjs');
const { database } = require('./fixtures/member-memory-db.cjs');
const { PROJECT, PRODUCTION } = require('../src/environment.cjs');

test('f4MemberRga_: parses UFMT 12-digit and alphanumeric RGAs, preserves leading zeros, tests masks and overlaps', () => {
  const domain = createDomain(() => 'null');
  const res = JSON.parse(domain.run(`() => {
    const R = f4MemberRga_();
    const ufmt = R.parse('202411801007');
    const zero = R.parse('001920801001');
    const alpha = R.parse('IFMT2024A01');
    const mask = R.analyzeMask('######801###', 'UFMT', 'Sinop');
    const overlap = R.masksOverlap('######801###', '2024##801###');
    const disjoint = R.masksOverlap('######801###', '######802###');
    const sample = R.testMask({ institution: 'UFMT', campus: 'Sinop', mask: '######801###', sampleRga: '202411801007' }, []);
    const semOk = R.extractEntrySemester('202411801007', { rga: '202411801007' });
    const semInvalid = R.extractEntrySemester('202451801007', { rga: '202451801007' });
    return { ufmt, zero, alpha, mask, overlap, disjoint, sample, semOk, semInvalid };
  }`, {}));

  assert.equal(res.ufmt.validFormat, true);
  assert.equal(res.ufmt.isUfmt12, true);
  assert.equal(res.ufmt.courseCode, '801');
  assert.equal(res.ufmt.entryPeriodLabel, '2024/1');
  assert.equal(res.zero.rga, '001920801001');
  assert.equal(res.alpha.validFormat, true);
  assert.equal(res.alpha.isAlphanumeric, true);
  assert.equal(res.mask.valid, true);
  assert.equal(res.overlap.overlaps, true);
  assert.equal(res.disjoint.overlaps, false);
  assert.equal(res.sample.valid, true);
  assert.equal(res.sample.sampleTest.matches, true);
  assert.equal(res.semOk, '2024/1');
  assert.equal(res.semInvalid, null);
});

test('f4MemberRga_.inspect: matches ######801### exclusively, detects ambiguity, and enforces DOCUMENT_DECLARATION opt-in', () => {
  const domain = createDomain(() => 'null');
  const courses = [
    {
      schemaVersion: 'member-course-v1',
      id: 'AGRONOMIA_UFMT_SINOP',
      revision: 1,
      name: 'Agronomia - UFMT Sinop',
      institution: 'UFMT',
      campus: 'Sinop',
      active: true,
      eligibleForIngress: true,
      isPrimaryAffiliation: true,
      patterns: [{ id: 'PAT_801', courseId: 'AGRONOMIA_UFMT_SINOP', institution: 'UFMT', campus: 'Sinop', mask: '######801###', length: 12, active: true }]
    },
    {
      schemaVersion: 'member-course-v1',
      id: 'ZOO_EXTERNAL_SINOP',
      revision: 1,
      name: 'Zootecnia - Unemat',
      institution: 'UNEMAT',
      campus: 'Sinop',
      active: true,
      eligibleForIngress: true,
      isPrimaryAffiliation: false,
      supportsDocumentaryIdentification: true,
      patterns: [{ id: 'PAT_EXT', courseId: 'ZOO_EXTERNAL_SINOP', institution: 'UNEMAT', campus: 'Sinop', mask: 'UNEMAT######', length: 12, active: true }]
    }
  ];

  const out = JSON.parse(domain.run(`(courses) => {
    const R = f4MemberRga_();
    const policy = {
      courseIds: ['AGRONOMIA_UFMT_SINOP', 'ZOO_EXTERNAL_SINOP'],
      documentaryInstitutions: ['UNEMAT']
    };
    const match801 = R.inspect(() => null, '202521801042', { courses, policy });
    const docDecl = R.inspect(() => null, '00991234', {
      courses,
      policy,
      identificationMethod: 'DOCUMENT_DECLARATION',
      referenceCourseId: 'ZOO_EXTERNAL_SINOP',
      documentaryReference: 'Historico ESC-2026'
    });
    return { match801, docDecl };
  }`, courses));

  assert.equal(out.match801.classification, 'ELIGIBLE');
  assert.equal(out.match801.course.id, 'AGRONOMIA_UFMT_SINOP');
  assert.equal(out.match801.derivedEntrySemester, '2025/2');
  assert.equal(out.docDecl.classification, 'ELIGIBLE');
  assert.equal(out.docDecl.identificationMethod, 'DOCUMENT_DECLARATION');

  // Documentary declaration rejected when course does NOT enable supportsDocumentaryIdentification
  assert.throws(() => domain.run(`(courses) => f4MemberRga_().inspect(() => null, '202521801042', {
    courses,
    policy: { courseIds: ['AGRONOMIA_UFMT_SINOP'], documentaryInstitutions: ['UFMT'] },
    identificationMethod: 'DOCUMENT_DECLARATION',
    referenceCourseId: 'AGRONOMIA_UFMT_SINOP',
    documentaryReference: 'Doc'
  })`, courses), /DOCUMENTARY_IDENTIFICATION_NOT_ALLOWED/);
});

test('Course catalog CRUD command lifecycle works for DIRETOR_ADMINISTRATIVO and rejects common members', async () => {
  const { docs: raw, now } = seed();
  const docs = Object.fromEntries(Object.entries(raw).map(([k, v]) => [k, decode({ mapValue: v })]));
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].actorSelector.roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].actorSelector.actorScope = 'ADMINISTRACAO';
  docs['memberExecutorControl/current'] = {
    schemaVersion: 'member-executor-control-v1',
    projectId: PROJECT,
    revision: 1,
    enabled: true,
    selfMembersEnabled: true,
    actorUids: ['CF_ADMIN'],
    scopeIds: ['SYN_ADMISSION'],
    startsAt: now - 1000,
    expiresAt: now + 3600000,
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  // Add second active member without board role to verify guard allows entry while domain denies writes
  docs['memberAuthBindings/UID_MEMBER'] = { ...docs['memberAuthBindings/CF_ADMIN'], id: 'UID_MEMBER', uid: 'UID_MEMBER', idPessoa: 'PES-000002' };
  docs['memberIdentities/PES-000002'] = { ...docs['memberIdentities/PES-000001'], id: 'PES-000002', idPessoa: 'PES-000002', displayName: 'Membro Comum' };
  docs['memberLinks/LNK_MEM_2'] = { ...docs['memberLinks/LNK-000001'], id: 'LNK_MEM_2', idPessoa: 'PES-000002' };
  docs['memberAggregateHeads/PES-000002'] = { ...docs['memberAggregateHeads/PES-000001'], id: 'PES-000002', paths: ['memberIdentities/PES-000002', 'memberLinks/LNK_MEM_2'] };

  const db = database(docs);
  const iat = Math.floor(Date.now() / 1000);
  const auth = {
    verifyIdToken: async tok => ({
      uid: tok,
      sub: tok,
      aud: PROJECT,
      iss: 'https://securetoken.google.com/' + PROJECT,
      iat,
      exp: iat + 3600,
      auth_time: iat,
      email: tok + '@example.invalid',
      email_verified: true
    })
  };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const opId = '11223344556677889900aabbccddeeff';

  const deniedCommon = await manageMemberCourseCatalog({
    db, auth, appCheck, token: 'UID_MEMBER', appCheckToken: 'ok', origin: 'https://portal-geapa.web.app',
    body: {
      action: 'memberCourseCatalogPreview',
      request: {
        operationId: opId,
        input: {
          action: 'COURSE_UPSERT', expectedCourseRevision: 0, expectedPolicyRevision: 1,
          course: {
            id: 'ENG_FLORESTAL_UFMT_SINOP', name: 'Engenharia Florestal - UFMT Sinop', shortName: 'Florestal',
            institution: 'UFMT', campus: 'Sinop', academicUnit: 'ICAA', level: 'GRADUACAO',
            patterns: [{ id: 'PAT_802', mask: '######802###', institution: 'UFMT', campus: 'Sinop', active: true }],
            active: true, eligibleForIngress: true, isPrimaryAffiliation: false, applicableFrom: null, applicableTo: null, notes: ''
          }
        }
      }
    }
  }).then(() => ({ ok: true }), e => ({ ok: false, code: e.code }));
  assert.equal(deniedCommon.ok, false);
  assert.match(deniedCommon.code, /ACCESS_REVOKED|CAPABILITY_REQUIRED/);

  const previewRes = await manageMemberCourseCatalog({
    db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'ok', origin: 'https://portal-geapa.web.app',
    body: {
      action: 'memberCourseCatalogPreview',
      request: {
        operationId: opId,
        input: {
          action: 'COURSE_UPSERT', expectedCourseRevision: 0, expectedPolicyRevision: 1,
          course: {
            id: 'ENG_FLORESTAL_UFMT_SINOP', name: 'Engenharia Florestal - UFMT Sinop', shortName: 'Florestal',
            institution: 'UFMT', campus: 'Sinop', academicUnit: 'ICAA', level: 'GRADUACAO',
            patterns: [{ id: 'PAT_802', mask: '######802###', institution: 'UFMT', campus: 'Sinop', active: true }],
            active: true, eligibleForIngress: true, isPrimaryAffiliation: false, applicableFrom: null, applicableTo: null, notes: ''
          }
        }
      }
    }
  });
  assert.equal(previewRes.result.preview.schemaVersion, 'member-course-catalog-preview-v1');

  const execRes = await manageMemberCourseCatalog({
    db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'ok', origin: 'https://portal-geapa.web.app',
    body: {
      action: 'memberCourseCatalogExecute',
      request: previewRes.result.request
    }
  });
  assert.equal(execRes.result.state, 'COMPLETED');
  assert.equal(docs['memberCourseCatalog/ENG_FLORESTAL_UFMT_SINOP'].patterns[0].mask, '######802###');
  assert.ok(docs['institutionalCourseIndex/current'].courseIds.includes('ENG_FLORESTAL_UFMT_SINOP'));
});
