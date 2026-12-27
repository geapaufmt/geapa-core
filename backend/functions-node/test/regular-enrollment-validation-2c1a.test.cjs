'use strict';
// Onda 2C.1-A — Dedicated test suite for hardened evaluateRegularEnrollment
// course-binding and content-integrity rules (members/108_member_board_effects.gs).
// Pure Node 22 + synthetic fixtures; zero external calls, zero attestation issuer activated.
const { test } = require('node:test');
const a = require('node:assert/strict');
const { createDomain } = require('../src/domain.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { Timestamp } = require('firebase-admin/firestore');

function makeFixture(now) {
  const docs = {};
  const io = (raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'guard') return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: [], jobs: [] } });
    if (x.kind === 'get') {
      const v = docs[x.path];
      return v === undefined ? 'null' : JSON.stringify(encode(v));
    }
    if (x.kind === 'getAll') return 'null';
    if (x.kind === 'query') {
      const p = x.plan;
      const prefix = p.collection + '/';
      const matches = Object.entries(docs)
        .filter(([k, v]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/') && v)
        .filter(([, v]) => (p.filters || []).every((f) => v[f.field] === decode(f.value)))
        .sort(([k1], [k2]) => k1.localeCompare(k2))
        .slice(0, p.limit || 20)
        .map(([k, v]) => ({ path: k, data: encode(v) }));
      return JSON.stringify(matches);
    }
    if (x.kind === 'inspect') return JSON.stringify({ reads: 0 });
    return 'null';
  };
  const domain = createDomain(io);
  const hashOf = (obj) => JSON.parse(domain.run('(x)=>f4Core_().hash(x.v)', { v: obj }));
  const evalEnroll = (personId, basis, opts = {}) => JSON.parse(domain.run(
    '(x)=>f4MemberBoardEffects_().evaluateRegularEnrollment(p=>nodeTx.get(p).data(),nodeConfig,x.pid,x.basis,x.now,x.opts)',
    { pid: personId, basis, now, opts }
  ));

  const basis = {
    schemaVersion: 'member-board-effect-basis-v4',
    normativeRegime: 'REGIMENTO_2026_11_26',
    agronomyCourseIds: ['AGRONOMIA']
  };
  const personId = 'PES_ENR_2C1A';
  docs['memberPrivateProfiles/' + personId] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: personId,
    revision: 1,
    origin: 'FIX',
    idPessoa: personId,
    contactEmail: 'enr@example.invalid',
    academicReference: 'SYN',
    courseId: 'AGRONOMIA',
    entrySemester: '2023/1'
  };

  const addAttestation = (id, { holderId = personId, contentHash, content = null, targetResourceIds = null, verifiedAt = now - 3600000, expiresAt = now + 86400000 * 30, active = true } = {}) => {
    const ch = contentHash || (content ? hashOf(content) : 'a'.repeat(64));
    if (content) docs['memberEvidenceContents/' + ch] = content;
    docs['memberEvidenceAttestations/' + id] = {
      schemaVersion: 'member-evidence-attestation-v13',
      id,
      revision: 1,
      active,
      kind: 'CADASTRAL_EVIDENCE',
      holderId,
      linkId: null,
      targetResourceIds: targetResourceIds || ['memberIdentities/' + holderId],
      effect: 'REGULAR_ENROLLMENT_VERIFIED',
      effectiveDate: '2026-12-27',
      issuerRef: 'RH_SYN',
      approvalRef: 'APV_ENR',
      contentHash: ch,
      verifiedAt: Timestamp.fromMillis(verifiedAt),
      expiresAt: Timestamp.fromMillis(expiresAt)
    };
    return ch;
  };

  return { docs, domain, hashOf, evalEnroll, basis, personId, addAttestation };
}

test('2C.1-A: missing memberEvidenceContents without course binding routes to NEEDS_REVIEW (no auto-accept)', () => {
  const now = Date.parse('2026-12-27T16:00:00Z');
  const f = makeFixture(now);
  f.addAttestation('EV_NO_CONTENT', { contentHash: 'b'.repeat(64) });
  const r = f.evalEnroll(f.personId, f.basis);
  a.equal(r.required, true);
  a.equal(r.status, 'NEEDS_REVIEW');
  a.equal(r.evidenceRef, null);
  a.match(r.guidance, /revisão administrativa/i);
});

test('2C.1-A: content present with missing or non-string courseId routes to NEEDS_REVIEW', () => {
  const now = Date.parse('2026-12-27T16:00:00Z');
  for (const [label, courseField] of [
    ['missing', {}],
    ['null', { courseId: null }],
    ['number', { courseId: 123 }],
    ['object', { courseId: { id: 'AGRONOMIA' } }],
    ['empty', { courseId: '' }]
  ]) {
    const f = makeFixture(now);
    f.addAttestation('EV_' + label.toUpperCase(), {
      content: { schemaVersion: 'regular-enrollment-content-v1', holderId: f.personId, ...courseField }
    });
    const r = f.evalEnroll(f.personId, f.basis);
    a.equal(r.status, 'NEEDS_REVIEW', 'Expected NEEDS_REVIEW for courseId=' + label);
    a.equal(r.evidenceRef, null);
  }
});

test('2C.1-A: tampered memberEvidenceContents (digest mismatch) routes to NEEDS_REVIEW', () => {
  const now = Date.parse('2026-12-27T16:00:00Z');
  const f = makeFixture(now);
  const ch = f.addAttestation('EV_TAMPER', {
    content: { schemaVersion: 'regular-enrollment-content-v1', holderId: f.personId, courseId: 'AGRONOMIA' }
  });
  // Tamper content without changing contentHash
  f.docs['memberEvidenceContents/' + ch].courseId = 'ZOOTECNIA';
  a.equal(f.evalEnroll(f.personId, f.basis).status, 'NEEDS_REVIEW');
});

test('2C.1-A: holder mismatch inside memberEvidenceContents routes to NEEDS_REVIEW', () => {
  const now = Date.parse('2026-12-27T16:00:00Z');
  const f = makeFixture(now);
  f.addAttestation('EV_HOLDER_DIFF', {
    content: { schemaVersion: 'regular-enrollment-content-v1', holderId: 'OUTRA_PESSOA', courseId: 'AGRONOMIA' }
  });
  a.equal(f.evalEnroll(f.personId, f.basis).status, 'NEEDS_REVIEW');
});

test('2C.1-A: divergent courseId and course change between proposal and enactment fail safely', () => {
  const now = Date.parse('2026-12-27T16:00:00Z');
  const f = makeFixture(now);
  f.addAttestation('EV_ZOO', {
    content: { schemaVersion: 'regular-enrollment-content-v1', holderId: f.personId, courseId: 'ZOOTECNIA' }
  });
  a.equal(f.evalEnroll(f.personId, f.basis).status, 'NEEDS_REVIEW');

  // Now add valid AGRONOMIA proof, verify VALID, then change person's course to ZOOTECNIA
  f.docs['memberEvidenceAttestations/EV_ZOO'].active = false;
  f.addAttestation('EV_AGRO', {
    content: { schemaVersion: 'regular-enrollment-content-v1', holderId: f.personId, courseId: 'AGRONOMIA' }
  });
  a.equal(f.evalEnroll(f.personId, f.basis).status, 'VALID');
  // Simulate course change prior to BP_ENACT
  f.docs['memberPrivateProfiles/' + f.personId].courseId = 'ZOOTECNIA';
  const afterChange = f.evalEnroll(f.personId, f.basis);
  a.equal(afterChange.status, 'NEEDS_REVIEW');
  a.equal(afterChange.courseEligible, false);
  a.equal(afterChange.evidenceRef, null);
});

test('2C.1-A: conflicting targetResourceIds course catalog reference routes to NEEDS_REVIEW', () => {
  const now = Date.parse('2026-12-27T16:00:00Z');
  const f = makeFixture(now);
  f.addAttestation('EV_CONFLICT', {
    content: { schemaVersion: 'regular-enrollment-content-v1', holderId: f.personId, courseId: 'AGRONOMIA' },
    targetResourceIds: ['memberIdentities/' + f.personId, 'memberCourseCatalog/ZOOTECNIA']
  });
  a.equal(f.evalEnroll(f.personId, f.basis).status, 'NEEDS_REVIEW');
});

test('2C.1-A: expired attestation with coherent content classifies as EXPIRED', () => {
  const now = Date.parse('2026-12-27T16:00:00Z');
  const f = makeFixture(now);
  f.addAttestation('EV_EXP', {
    content: { schemaVersion: 'regular-enrollment-content-v1', holderId: f.personId, courseId: 'AGRONOMIA' },
    verifiedAt: now - 86400000 * 120,
    expiresAt: now - 1000
  });
  const r = f.evalEnroll(f.personId, f.basis);
  a.equal(r.status, 'EXPIRED');
  a.equal(r.evidenceRef, null);
});

test('2C.1-A: intact coherent attestation returns VALID and explicit legacy target binding only works when explicitly enabled', () => {
  const now = Date.parse('2026-12-27T16:00:00Z');
  const f = makeFixture(now);
  f.addAttestation('EV_OK', {
    content: { schemaVersion: 'regular-enrollment-content-v1', holderId: f.personId, courseId: 'AGRONOMIA', referencePeriod: '2026/2' }
  });
  const ok = f.evalEnroll(f.personId, f.basis);
  a.equal(ok.status, 'VALID');
  a.equal(ok.courseEligible, true);
  a.equal(ok.evidenceRef, 'EV_OK');

  // Legacy doc without memberEvidenceContents, WITH memberCourseCatalog/AGRONOMIA in targetResourceIds:
  const f2 = makeFixture(now);
  f2.addAttestation('EV_LEGACY_TARGET', {
    contentHash: 'c'.repeat(64),
    targetResourceIds: ['memberIdentities/' + f2.personId, 'memberCourseCatalog/AGRONOMIA']
  });
  // Default: strictly rejected to NEEDS_REVIEW
  a.equal(f2.evalEnroll(f2.personId, f2.basis).status, 'NEEDS_REVIEW');
  // Only when explicit compatibility flag is demonstrated:
  const compat = f2.evalEnroll(f2.personId, { ...f2.basis, allowLegacyEnrollmentCourseBinding: true });
  a.equal(compat.status, 'VALID');
  a.equal(compat.evidenceRef, 'EV_LEGACY_TARGET');
});

test('2C.1-A: semester calculation stays strictly decoupled from regular enrollment proof', () => {
  const now = Date.parse('2026-12-27T16:00:00Z');
  const f = makeFixture(now);
  f.docs['memberOperationalConfig/registration'] = {
    schemaVersion: 'member-registration-policy-v1', enabled: true, semesterIds: ['SEM_2026_2'], courseIds: ['AGRONOMIA'], revision: 1
  };
  f.docs['academicSemesters/SEM_2026_2'] = {
    schemaVersion: 'm1-academicSemesters-v1', id: 'SEM_2026_2', label: '2026/2', civilStart: '2026-08-01', civilEnd: '2027-01-31'
  };
  const semEval = JSON.parse(f.domain.run(
    '(x)=>f4AcademicPeriod_().evaluate(p=>nodeTx.get(p).data(),x.pid,{now:x.now,includeContestationStatus:false})',
    { pid: f.personId, now }
  ));
  a.equal(semEval.isRegularEnrollmentProof, false);
  // Semester calculation alone NEVER satisfies evaluateRegularEnrollment
  a.equal(f.evalEnroll(f.personId, f.basis).status, 'MISSING');
});
