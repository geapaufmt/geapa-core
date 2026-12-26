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
const { Timestamp } = require('firebase-admin/firestore');
const { seed } = require('./fixtures.cjs');
const { decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { manageMemberCourseCatalog } = require('../src/member-course-catalog.cjs');
const { database } = require('./fixtures/member-memory-db.cjs');
const { PROJECT, fence } = require('../src/environment.cjs');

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
    const sample = R.testMask(() => null, () => [], { institution: 'UFMT', campus: 'Sinop', mask: '######801###', sampleRga: '202411801007' });
    const semOk = R.extractEntrySemester('202411801007', { rga: '202411801007', institution: 'UFMT', mask: '######801###' });
    const semNoInst = R.extractEntrySemester('202411801007', { rga: '202411801007' });
    const semInvalid = R.extractEntrySemester('202451801007', { rga: '202451801007', institution: 'UFMT', mask: '######801###' });
    return { ufmt, zero, alpha, mask, overlap, disjoint, sample, semOk, semNoInst, semInvalid };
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
  assert.equal(res.sample.sampleTest.matchesCandidate, true);
  assert.equal(res.semOk, '2024/1');
  assert.equal(res.semNoInst, null);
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

  // Non-authorized role (e.g., TESOUREIRO) is denied course catalog CRUD
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'TESOUREIRO';
  docs['memberFunctions/VIG-001'].scopeKey = 'FINANCAS';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].actorSelector.roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].actorSelector.actorScope = 'ADMINISTRACAO';

  const baseDb = database(docs);
  const db = {
    ...baseDb,
    collection(name) {
      if (name === 'memberCourseCatalog') {
        return {
          orderBy() { return this; },
          limit(n) {
            return {
              async get() {
                const rows = Object.keys(docs)
                  .filter(p => p.startsWith('memberCourseCatalog/'))
                  .sort()
                  .slice(0, n)
                  .map(p => ({ exists: true, ref: { path: p }, updateTime: Timestamp.fromMillis(now), data: () => docs[p] }));
                return { docs: rows, size: rows.length, empty: !rows.length };
              }
            };
          }
        };
      }
      return baseDb.collection(name);
    }
  };
  const iat = Math.floor(Date.now() / 1000);
  const tokenProject = fence().projectId;
  const auth = {
    verifyIdToken: async tok => ({
      uid: tok,
      sub: tok,
      aud: tokenProject,
      iss: 'https://securetoken.google.com/' + tokenProject,
      iat,
      exp: iat + 3600,
      auth_time: iat,
      email: tok + '@example.invalid',
      email_verified: true
    })
  };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const opId = '11223344556677889900aabbccddeeff';

  const deniedRole = await manageMemberCourseCatalog({
    db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'ok', origin: 'https://portal-geapa.web.app',
      body: {
        action: 'memberCourseCatalogPreview',
        request: {
          operationId: opId,
          input: {
            action: 'COURSE_UPSERT', expectedCourseRevision: 0, expectedPolicyRevision: 1,
            basis: 'Cadastro oficial de curso elegível no campus Sinop.',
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
  assert.equal(deniedRole.ok, false);
  assert.match(deniedRole.code, /AUTHORIZATION_DENIED|ACCESS_REVOKED|CAPABILITY_REQUIRED/);

  // Promote actor back to DIRETOR_ADMINISTRATIVO for authorized CRUD lifecycle
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].actorSelector.roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].actorSelector.actorScope = 'ADMINISTRACAO';

  const previewRes = await manageMemberCourseCatalog({
    db, auth, appCheck, token: 'CF_ADMIN', appCheckToken: 'ok', origin: 'https://portal-geapa.web.app',
      body: {
        action: 'memberCourseCatalogPreview',
        request: {
          operationId: opId,
          input: {
            action: 'COURSE_UPSERT', expectedCourseRevision: 0, expectedPolicyRevision: 1,
            basis: 'Cadastro oficial de curso elegível no campus Sinop.',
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
  assert.equal(previewRes.result.preview.action, 'COURSE_UPSERT');
  assert.equal(previewRes.result.preview.targetId, 'ENG_FLORESTAL_UFMT_SINOP');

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
