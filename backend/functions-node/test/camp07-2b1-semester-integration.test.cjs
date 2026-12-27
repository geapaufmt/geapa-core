'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { fixture } = require('./institutional-fixture.cjs');

function setupElectoralFixture(opts = {}) {
  const h = fixture('MEMBRO_EFETIVO');
  const now = opts.now || Date.parse('2026-10-15T15:00:00Z');
  h.now = now;
  const Ts = h.docs['memberAuthzPolicies/PEOPLE_POLICY'].issuedAt.constructor;
  const pid = 'PES-000001';
  h.docs['memberLinks/VINC-001'].type = 'MEMBRO_EFETIVO';
  h.docs['memberLinks/VINC-001'].startDate = '2025-06-01';
  h.docs['memberLinks/VINC-001'].endDate = null;
  h.docs['memberCurrentStates/' + pid].state = 'MEMBRO_EFETIVO';
  h.docs['memberCurrentStates/' + pid].blocked = false;
  h.docs['memberCurrentStates/' + pid].asOf = Ts.fromMillis(now);
  h.docs['memberCurrentStates/' + pid].validUntil = Ts.fromMillis(now + 365 * 86400000);
  h.docs['memberFunctions/VIG-001'].endDateReal = '2026-01-10';
  h.docs['memberPrivateProfiles/' + pid] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: pid,
    revision: 1,
    origin: 'FIX',
    idPessoa: pid,
    contactEmail: 'cand@example.invalid',
    academicReference: 'REF_SYN',
    courseId: 'CRS_AGRONOMIA',
    entrySemester: opts.entrySemester === undefined ? '2023/1' : opts.entrySemester,
    entrySemesterSource: opts.entrySemesterSource === undefined ? 'RGA_DERIVED' : opts.entrySemesterSource,
    ...(opts.academicSemesterOverride ? { academicSemesterOverride: opts.academicSemesterOverride } : {})
  };
  h.docs['memberOperationalConfig/registration'] = {
    schemaVersion: 'member-registration-config-v1',
    semesterIds: ['SEM_2026_1', 'SEM_2026_2', 'SEM_2027_1']
  };
  h.docs['academicSemesters/SEM_2026_1'] = { id: 'SEM_2026_1', label: '2026/1', civilStart: '2026-02-01', civilEnd: '2026-07-15' };
  h.docs['academicSemesters/SEM_2026_2'] = { id: 'SEM_2026_2', label: '2026/2', civilStart: '2026-08-01', civilEnd: '2026-12-20' };
  h.docs['academicSemesters/SEM_2027_1'] = { id: 'SEM_2027_1', label: '2027/1', civilStart: '2027-02-01', civilEnd: '2027-07-15' };
  return { h, pid, now };
}

function evalRealProducer(h, pid, refDate, now) {
  return JSON.parse(h.domain.run(
    '(x)=>f4AcademicPeriod_().evaluate(p=>nodeTx.get(p).data(),x.pid,{referenceDate:x.refDate,now:x.now})',
    { pid, refDate, now }
  ));
}

function evalEligibility(h, input) {
  return JSON.parse(h.domain.run(
    '(x)=>f4BoardEligibility_().evaluateElectoralEligibility(p=>nodeTx.get(p).data(),x.input)',
    { input }
  ));
}

test('CAMP-07 real producer -> 2B.1 electoral consumer: full 12-scenario integration', async (t) => {
  await t.test('1. 8th calculated corrected to 7th via APPROVED_OVERRIDE in 2026/2 -> ELIGIBLE', () => {
    const refNow = Date.parse('2026-10-15T15:00:00Z');
    const { h, pid, now } = setupElectoralFixture({
      now: refNow,
      entrySemester: '2023/1', // 2026/2 is diff 7 -> 8th semester
      academicSemesterOverride: {
        schemaVersion: 'academic-semester-override-v1',
        baseSemester: 7,
        referencePeriod: '2026/2',
        decisionRef: 'COR_8_TO_7',
        approvedAt: refNow - 86400000
      }
    });
    const ev = evalRealProducer(h, pid, '2026-10-15', now);
    a.equal(ev.schemaVersion, 'academic-semester-evaluation-v1');
    a.equal(ev.calculatedSemester, 8);
    a.equal(ev.applicableSemester, 7);
    a.equal(ev.origin, 'VERIFIED_CONTESTATION_PROGRESSION');
    const res = evalEligibility(h, {
      personId: pid, roleKey: 'VICE_PRESIDENTE', boardId: 'DIR_NEXT',
      cutoffDate: '2026-10-15', posseDate: '2027-06-01', now,
      basis: { agronomyCourseIds: ['CRS_AGRONOMIA'] },
      regularEnrollmentVerified: true,
      useAcademicPeriodProducer: true
    });
    a.equal(res.electoralDetermination, 'ELIGIBLE');
    a.equal(res.eligible, true);
    a.equal(res.checks.academicSemester, 7);
    a.equal(res.checks.semesterSource, 'DEFERRED_CONTESTATION');
    a.equal(res.checks.academicEvaluationSource, 'PRODUCER_DIRECT');
  });

  await t.test('2. 7th calculated corrected to 8th via APPROVED_OVERRIDE in 2026/2 -> INELIGIBLE', () => {
    const refNow = Date.parse('2026-10-15T15:00:00Z');
    const { h, pid, now } = setupElectoralFixture({
      now: refNow,
      entrySemester: '2023/2', // 2026/2 is diff 6 -> 7th semester
      academicSemesterOverride: {
        schemaVersion: 'academic-semester-override-v1',
        baseSemester: 8,
        referencePeriod: '2026/2',
        decisionRef: 'COR_7_TO_8',
        approvedAt: refNow - 86400000
      }
    });
    const ev = evalRealProducer(h, pid, '2026-10-15', now);
    a.equal(ev.calculatedSemester, 7);
    a.equal(ev.applicableSemester, 8);
    const res = evalEligibility(h, {
      personId: pid, roleKey: 'VICE_PRESIDENTE', boardId: 'DIR_NEXT',
      cutoffDate: '2026-10-15', posseDate: '2027-06-01', now,
      basis: { agronomyCourseIds: ['CRS_AGRONOMIA'] },
      regularEnrollmentVerified: true,
      academicEvaluation: ev
    });
    a.equal(res.electoralDetermination, 'INELIGIBLE');
    a.equal(res.eligible, false);
    a.ok(res.reasons.some((r) => r.code === 'ACADEMIC_SEMESTER_OUT_OF_RANGE'));
  });

  await t.test('3. Automatic progression in next period (7th in 2026/2 -> 8th in 2027/1) -> INELIGIBLE', () => {
    const refNow = Date.parse('2026-10-15T15:00:00Z');
    const { h, pid } = setupElectoralFixture({
      now: refNow,
      entrySemester: '2023/1',
      academicSemesterOverride: {
        schemaVersion: 'academic-semester-override-v1',
        baseSemester: 7,
        referencePeriod: '2026/2',
        decisionRef: 'COR_PROG',
        approvedAt: refNow - 86400000
      }
    });
    const evNext = evalRealProducer(h, pid, '2027-03-10', Date.parse('2027-03-10T15:00:00Z'));
    a.equal(evNext.referencePeriod, '2027/1');
    a.equal(evNext.applicableSemester, 8);
    a.equal(evNext.deferredCorrection.correctedSemester, 8);
    const res = evalEligibility(h, {
      personId: pid, roleKey: 'VICE_PRESIDENTE', boardId: 'DIR_NEXT',
      cutoffDate: '2027-03-10', posseDate: '2027-06-01', now: Date.parse('2027-03-10T15:00:00Z'),
      basis: { agronomyCourseIds: ['CRS_AGRONOMIA'] },
      regularEnrollmentVerified: true,
      academicEvaluation: evNext
    });
    a.equal(res.electoralDetermination, 'INELIGIBLE');
    a.equal(res.eligible, false);
    a.equal(res.checks.academicSemester, 8);
  });

  await t.test('4 & 8. Open pending contestation holds automated electoral decision (electoralHoldRecommended)', () => {
    const { h, pid, now } = setupElectoralFixture({ entrySemester: '2023/1' }); // calc 8th
    h.docs['memberProfileCorrectionIndexes/' + pid] = {
      schemaVersion: 'member-profile-correction-index-v1',
      id: pid,
      revision: 1,
      activeByField: { academicSemester: 'REQ_OPEN_1' },
      requestIds: ['REQ_OPEN_1']
    };
    h.docs['memberProfileCorrections/REQ_OPEN_1'] = {
      schemaVersion: 'member-profile-correction-v1',
      id: 'REQ_OPEN_1',
      personId: pid,
      field: 'academicSemester',
      status: 'PENDENTE',
      evidenceNote: 'PRIVATE_NOTE_SENTINEL',
      justification: 'PRIVATE_JUSTIFICATION_SENTINEL'
    };
    const ev = evalRealProducer(h, pid, '2026-10-15', now);
    a.equal(ev.hasPendingContestation, true);
    a.equal(ev.electoralHoldRecommended, true);
    a.equal(JSON.stringify(ev).includes('PRIVATE_NOTE_SENTINEL'), false);
    a.equal(JSON.stringify(ev).includes('PRIVATE_JUSTIFICATION_SENTINEL'), false);
    const res = evalEligibility(h, {
      personId: pid, roleKey: 'VICE_PRESIDENTE', boardId: 'DIR_NEXT',
      cutoffDate: '2026-10-15', posseDate: '2027-06-01', now,
      basis: { agronomyCourseIds: ['CRS_AGRONOMIA'] },
      regularEnrollmentVerified: true,
      academicEvaluation: ev
    });
    a.equal(res.electoralDetermination, 'MANUAL_BOARD_REVIEW_REQUIRED');
    a.equal(res.eligible, null);
    a.equal(res.reviewRequired, true);
    a.ok(res.ambiguityNotices.includes('ACADEMIC_SEMESTER_CONTESTATION_PENDING'));
  });

  await t.test('5. Rejected contestation (INDEFERIDA) falls back to estimate and keeps manual review without formal rule', () => {
    const { h, pid, now } = setupElectoralFixture({ entrySemester: '2024/1' }); // 6th
    h.docs['memberProfileCorrectionIndexes/' + pid] = {
      schemaVersion: 'member-profile-correction-index-v1',
      id: pid,
      revision: 1,
      activeByField: {},
      requestIds: ['REQ_REJ_1']
    };
    h.docs['memberProfileCorrections/REQ_REJ_1'] = {
      schemaVersion: 'member-profile-correction-v1',
      id: 'REQ_REJ_1',
      personId: pid,
      field: 'academicSemester',
      status: 'INDEFERIDA'
    };
    const ev = evalRealProducer(h, pid, '2026-10-15', now);
    a.equal(ev.reviewStatus, 'REJECTED');
    a.equal(ev.applicableSemester, 6);
    a.equal(ev.deferredCorrection, null);
    const res = evalEligibility(h, {
      personId: pid, roleKey: 'VICE_PRESIDENTE', boardId: 'DIR_NEXT',
      cutoffDate: '2026-10-15', posseDate: '2027-06-01', now,
      basis: { agronomyCourseIds: ['CRS_AGRONOMIA'] },
      regularEnrollmentVerified: true,
      academicEvaluation: ev
    });
    a.equal(res.electoralDetermination, 'MANUAL_BOARD_REVIEW_REQUIRED');
    a.equal(res.eligible, null);
    a.equal(res.checks.calculatedWithin1to7, true);
  });

  await t.test('6. Missing academic calendar for election date -> INSUFFICIENT_BASIS / ACADEMIC_SEMESTER_REVIEW_REQUIRED', () => {
    const { h, pid, now } = setupElectoralFixture({ entrySemester: '2024/1' });
    const ev = evalRealProducer(h, pid, '2028-04-10', Date.parse('2028-04-10T15:00:00Z'));
    a.equal(ev.origin, 'INSUFFICIENT_BASIS');
    a.equal(ev.referencePeriod, null);
    a.equal(ev.applicableSemester, null);
    const res = evalEligibility(h, {
      personId: pid, roleKey: 'VICE_PRESIDENTE', boardId: 'DIR_NEXT',
      cutoffDate: '2028-04-10', posseDate: '2028-06-01', now: Date.parse('2028-04-10T15:00:00Z'),
      basis: { agronomyCourseIds: ['CRS_AGRONOMIA'] },
      regularEnrollmentVerified: true,
      academicEvaluation: ev
    });
    a.equal(res.electoralDetermination, 'INELIGIBLE');
    a.equal(res.reviewRequired, true);
    a.ok(res.reasons.some((r) => r.code === 'ACADEMIC_SEMESTER_REVIEW_REQUIRED'));
  });

  await t.test('7. Discarded RGA (RET-03) with preserved entrySemester emits DECLARED_ENTRY_ESTIMATE with zero RGA', () => {
    const { h, pid, now } = setupElectoralFixture({
      entrySemester: '2024/1',
      entrySemesterSource: 'DECLARED'
    });
    for (const k of Object.keys(h.docs)) {
      if (k.startsWith('memberIdentifiers/') && h.docs[k]?.kind === 'RGA') delete h.docs[k];
    }
    delete h.docs['memberPrivateProfiles/' + pid].rga;
    const ev = evalRealProducer(h, pid, '2026-10-15', now);
    a.equal(ev.origin, 'DECLARED_ENTRY_ESTIMATE');
    a.equal(ev.applicableSemester, 6);
    a.equal(Object.hasOwn(ev, 'rga'), false);
    const res = evalEligibility(h, {
      personId: pid, roleKey: 'VICE_PRESIDENTE', boardId: 'DIR_NEXT',
      cutoffDate: '2026-10-15', posseDate: '2027-06-01', now,
      basis: { agronomyCourseIds: ['CRS_AGRONOMIA'], electoralCalculatedSemesterAccepted: true },
      regularEnrollmentVerified: true,
      academicEvaluation: ev
    });
    a.equal(res.electoralDetermination, 'ELIGIBLE');
    a.equal(res.checks.academicSemester, 6);
  });

  await t.test('9. Missing regular enrollment proof ALWAYS blocks eligibility even with valid override', () => {
    const refNow = Date.parse('2026-10-15T15:00:00Z');
    const { h, pid, now } = setupElectoralFixture({
      now: refNow,
      entrySemester: '2024/1',
      academicSemesterOverride: {
        schemaVersion: 'academic-semester-override-v1',
        baseSemester: 5,
        referencePeriod: '2026/2',
        decisionRef: 'COR_VALID',
        approvedAt: refNow - 86400000
      }
    });
    const ev = evalRealProducer(h, pid, '2026-10-15', now);
    a.equal(ev.isRegularEnrollmentProof, false);
    const res = evalEligibility(h, {
      personId: pid, roleKey: 'VICE_PRESIDENTE', boardId: 'DIR_NEXT',
      cutoffDate: '2026-10-15', posseDate: '2027-06-01', now,
      basis: { agronomyCourseIds: ['CRS_AGRONOMIA'] },
      regularEnrollmentVerified: false,
      academicEvaluation: ev
    });
    a.equal(res.electoralDetermination, 'INELIGIBLE');
    a.equal(res.checks.regularEnrollmentVerified, false);
    a.ok(res.reasons.some((r) => r.code === 'AGRONOMY_COURSE_REQUIRED'));
  });

  await t.test('10. Election date selects exact period: override in 2026/2 does NOT retroactively alter 2026/1', () => {
    const refNow = Date.parse('2026-10-15T15:00:00Z');
    const { h, pid, now } = setupElectoralFixture({
      now: refNow,
      entrySemester: '2023/1', // 2026/1 = 7th, 2026/2 = 8th
      academicSemesterOverride: {
        schemaVersion: 'academic-semester-override-v1',
        baseSemester: 6,
        referencePeriod: '2026/2',
        decisionRef: 'COR_2026_2',
        approvedAt: refNow
      }
    });
    const evBefore = evalRealProducer(h, pid, '2026-05-10', Date.parse('2026-05-10T15:00:00Z'));
    a.equal(evBefore.referencePeriod, '2026/1');
    a.equal(evBefore.applicableSemester, 7);
    a.equal(evBefore.deferredCorrection, null);
    const evDuring = evalRealProducer(h, pid, '2026-10-15', now);
    a.equal(evDuring.referencePeriod, '2026/2');
    a.equal(evDuring.applicableSemester, 6);
    a.equal(evDuring.origin, 'VERIFIED_CONTESTATION_PROGRESSION');
  });

  await t.test('11. Everyday calculation preserved while election without formal rule stays in manual review', () => {
    const { h, pid, now } = setupElectoralFixture({ entrySemester: '2024/2' }); // 2026/2 = 5th
    const everyday = evalRealProducer(h, pid, '2026-10-15', now);
    a.equal(everyday.applicableSemester, 5);
    a.equal(everyday.applicableSemesterLabel, '5º semestre');
    const election = evalEligibility(h, {
      personId: pid, roleKey: 'VICE_PRESIDENTE', boardId: 'DIR_NEXT',
      cutoffDate: '2026-10-15', posseDate: '2027-06-01', now,
      basis: { agronomyCourseIds: ['CRS_AGRONOMIA'] },
      regularEnrollmentVerified: true,
      academicEvaluation: everyday
    });
    a.equal(election.electoralDetermination, 'MANUAL_BOARD_REVIEW_REQUIRED');
    a.equal(election.eligible, null);
    a.ok(election.ambiguityNotices.includes('ELECTORAL_SEMESTER_PROOF_RULE_PENDING_BOARD_DEFINITION'));
  });

  await t.test('12. Forbidden PII/evidence keys rejected recursively in consumer input and payloads', () => {
    const { h, pid, now } = setupElectoralFixture({ entrySemester: '2024/2' });
    const ev = evalRealProducer(h, pid, '2026-10-15', now);
    for (const key of ['rga', 'cpf', 'academicReference', 'evidenceType', 'evidenceReference', 'evidenceNote', 'justification', 'attachments', 'attachmentRef', 'medicalInfo']) {
      a.throws(() => evalEligibility(h, {
        personId: pid, roleKey: 'VICE_PRESIDENTE', boardId: 'DIR_NEXT',
        cutoffDate: '2026-10-15', posseDate: '2027-06-01', now,
        basis: { agronomyCourseIds: ['CRS_AGRONOMIA'] },
        regularEnrollmentVerified: true,
        academicEvaluation: { ...ev, [key]: 'FORBIDDEN' }
      }), /COMMAND_PAYLOAD_INVALID/);
    }
  });
});
