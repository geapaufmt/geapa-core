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

test('2C.1-A: holder binding when content omits holderId/personId, conflicting targetResourceIds person, and legacy compatibility guard', () => {
  const now = Date.parse('2026-12-27T16:00:00Z');

  // 1. Content omits holderId/personId WITH own person target -> VALID
  const f1 = makeFixture(now);
  f1.addAttestation('EV_NO_HOLDER_WITH_TARGET', {
    content: { schemaVersion: 'regular-enrollment-content-v1', courseId: 'AGRONOMIA', referencePeriod: '2026/2' },
    targetResourceIds: ['memberIdentities/' + f1.personId]
  });
  a.equal(f1.evalEnroll(f1.personId, f1.basis).status, 'VALID');
  a.equal(f1.evalEnroll(f1.personId, f1.basis).evidenceRef, 'EV_NO_HOLDER_WITH_TARGET');

  // 2. Content omits holderId/personId WITHOUT own person target -> NEEDS_REVIEW
  const f2 = makeFixture(now);
  f2.addAttestation('EV_NO_HOLDER_NO_TARGET', {
    content: { schemaVersion: 'regular-enrollment-content-v1', courseId: 'AGRONOMIA', referencePeriod: '2026/2' },
    targetResourceIds: ['memberCourseCatalog/AGRONOMIA']
  });
  a.equal(f2.evalEnroll(f2.personId, f2.basis).status, 'NEEDS_REVIEW');
  a.equal(f2.evalEnroll(f2.personId, f2.basis).evidenceRef, null);

  // 3. Conflicting person target in targetResourceIds even when content holderId matches -> NEEDS_REVIEW
  const f3 = makeFixture(now);
  f3.addAttestation('EV_CONFLICT_PERSON', {
    content: { schemaVersion: 'regular-enrollment-content-v1', holderId: f3.personId, courseId: 'AGRONOMIA' },
    targetResourceIds: ['memberIdentities/' + f3.personId, 'memberIdentities/OUTRA_PESSOA']
  });
  a.equal(f3.evalEnroll(f3.personId, f3.basis).status, 'NEEDS_REVIEW');

  // 4. Legacy compatibility flag WITHOUT own person target -> NEEDS_REVIEW
  const f4 = makeFixture(now);
  f4.addAttestation('EV_LEGACY_NO_PERSON', {
    contentHash: 'd'.repeat(64),
    targetResourceIds: ['memberCourseCatalog/AGRONOMIA']
  });
  a.equal(f4.evalEnroll(f4.personId, { ...f4.basis, allowLegacyEnrollmentCourseBinding: true }).status, 'NEEDS_REVIEW');
  // Legacy compatibility flag WITH own person target AND single course target -> VALID
  f4.docs['memberEvidenceAttestations/EV_LEGACY_NO_PERSON'].targetResourceIds = ['memberIdentities/' + f4.personId, 'memberCourseCatalog/AGRONOMIA'];
  a.equal(f4.evalEnroll(f4.personId, { ...f4.basis, allowLegacyEnrollmentCourseBinding: true }).status, 'VALID');
});

test('2C.1-A: nomination BP_ENACT resolve() enforces hardened holder/course/content binding', () => {
  const { seed } = require('./fixtures.cjs');
  const fSeed = seed();
  const docs = Object.fromEntries(Object.entries(fSeed.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  const now = Date.parse('2027-06-02T14:00:00Z');
  const boardId = 'DIR_ENR_2C1A';
  const normId = 'NORM_RI_2C1A';
  const apvId = 'APV_RI_2C1A';
  const io = (raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'guard') return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: [], jobs: [] } });
    if (x.kind === 'get') return docs[x.path] === undefined ? 'null' : JSON.stringify(encode(docs[x.path]));
    if (x.kind === 'getAll') return 'null';
    if (x.kind === 'query') {
      const p = x.plan, prefix = p.collection + '/';
      const rows = Object.entries(docs)
        .filter(([k, v]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/') && v)
        .filter(([, v]) => (p.filters || []).every((flt) => v[flt.field] === decode(flt.value)))
        .sort(([k1], [k2]) => k1.localeCompare(k2))
        .slice(0, p.limit || 20)
        .map(([k, v]) => ({ path: k, data: encode(v) }));
      return JSON.stringify(rows);
    }
    return 'null';
  };
  const domain = createDomain(io);
  const hashOf = (v) => JSON.parse(domain.run('(x)=>f4Core_().hash(x.v)', { v }));
  const encodeHash = (v) => JSON.parse(domain.run('(x)=>f4Core_().hash(f4Firestore_().encode(x.v))', { v }));

  docs['institutionalNormApprovals/' + apvId] = { id: apvId, active: true, normId, immutableVersionRef: 'v3' };
  docs['institutionalNormVersions/' + normId] = { id: normId, status: 'CURRENT', approvalRef: apvId, effectiveFrom: '2026-11-26', immutableVersionRef: 'v3' };
  const basisBody = {
    schemaVersion: 'member-board-effect-basis-v4',
    boardId,
    types: ['DIRECTOR_APPOINTMENT'],
    normativeReferences: [{ path: 'institutionalNormVersions/' + normId, sha256: encodeHash(docs['institutionalNormVersions/' + normId]), approvalHash: encodeHash(docs['institutionalNormApprovals/' + apvId]) }],
    termUnits: [],
    allowedRoleIds: ['ROLE_DIR_COM'],
    advisorRoleByScope: {},
    electronicProcedureEnabled: false,
    exceptionProcedureHashes: [],
    communicationProcedureHashes: [],
    sourceHash: '1'.repeat(64),
    procedureRequirements: {},
    defenseProcess: { allowProceedWithoutStatement: false, minimumDays: 7, verifiedNoticeOperationIds: [] },
    individualException: { enabled: false },
    normativeRegime: 'REGIMENTO_2026_11_26',
    decoupledFromTerms: true,
    agronomyCourseIds: ['AGRONOMIA'],
    freeDesignationRoleKeys: ['DIRETOR_COMUNICACAO'],
    transitionalPolicy: { pauseOnSuspension: true, countTransitionalDaysInLimit: false }
  };
  const basisHash = hashOf(basisBody);
  docs['memberEvidenceContents/' + basisHash] = basisBody;
  docs['memberEvidenceAttestations/EV_BASIS_2C1A'] = {
    schemaVersion: 'member-evidence-attestation-v13', id: 'EV_BASIS_2C1A', revision: 1, active: true,
    kind: 'BOARD_DECISION', holderId: boardId, linkId: null, targetResourceIds: ['memberGovernanceBoards/' + boardId],
    effect: 'BOARD_PROCEDURE_BASIS', effectiveDate: '2026-11-26', issuerRef: 'CF_ADMIN', approvalRef: apvId,
    contentHash: basisHash, verifiedAt: Timestamp.fromMillis(now - 86400000), expiresAt: Timestamp.fromMillis(now + 86400000 * 300)
  };
  docs['memberGovernanceBoards/' + boardId] = { schemaVersion: 'm1-memberGovernanceBoards-v1', id: boardId, revision: 1, origin: 'FIX', name: 'Gestão 2027-2028', startDate: '2027-06-01', endDate: '2028-05-31' };
  docs['memberBoardHeads/' + boardId] = { schemaVersion: 'm11-head-v1', id: boardId, kind: 'BOARD', revision: 1, paths: ['memberGovernanceBoards/' + boardId] };
  docs['memberRoleCatalog/ROLE_PRES'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'ROLE_PRES', revision: 1, origin: 'FIX', roleKey: 'PRESIDENTE', group: 'DIRETORIA', active: true };
  docs['memberRoleCatalog/ROLE_DIR_COM'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'ROLE_DIR_COM', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', active: true };
  docs['memberIdentities/PES-000001'].active = true;
  docs['memberIdentities/PES-000002'] = { ...docs['memberIdentities/PES-000001'], id: 'PES-000002', idPessoa: 'PES-000002', displayName: 'Candidata Sintética' };
  docs['memberLinks/L_P1'] = { ...docs['memberLinks/VINC-001'], id: 'L_P1', idPessoa: 'PES-000001', type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null, exitDate: null };
  docs['memberLinks/L_P2'] = { ...docs['memberLinks/VINC-001'], id: 'L_P2', idPessoa: 'PES-000002', type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null, exitDate: null };
  docs['memberFunctions/F_PRES'] = { schemaVersion: 'm1-memberFunctions-v4', id: 'F_PRES', revision: 1, origin: 'FIX', idPessoa: 'PES-000001', idVinculo: 'L_P1', idCargo: 'ROLE_PRES', scopeKey: 'PRESIDENCIA', idDiretoria: boardId, idTermo: null, startDate: '2027-06-01', endDatePlanned: '2028-05-31', endDateReal: null, occupationId: 'F_PRES', cancelled: false };
  docs['memberAggregateHeads/PES-000001'] = { schemaVersion: 'm11-head-v1', id: 'PES-000001', kind: 'PERSON', revision: 1, paths: ['memberIdentities/PES-000001', 'memberLinks/L_P1', 'memberFunctions/F_PRES'] };
  docs['memberAggregateHeads/PES-000002'] = { schemaVersion: 'm11-head-v1', id: 'PES-000002', kind: 'PERSON', revision: 1, paths: ['memberIdentities/PES-000002', 'memberLinks/L_P2'] };
  docs['memberPrivateProfiles/PES-000002'] = { schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES-000002', idPessoa: 'PES-000002', revision: 1, origin: 'FIX', contactEmail: 'cand@example.invalid', academicReference: 'SYN', courseId: 'AGRONOMIA', entrySemester: '2024/1' };
  docs['memberAuthorityControl/MEMBERS'] = { ...docs['memberAuthorityControl/MEMBERS'], mode: 'CANONICAL' };
  docs['memberCurrentStates/PES-000001'] = { schemaVersion: 'member-state-v1', idPessoa: 'PES-000001', state: 'MEMBRO_EFETIVO', blocked: false, stale: false, sourceRevision: 1, accessEpoch: 1, policyVersion: 1, asOf: Timestamp.fromMillis(now), startsAt: Timestamp.fromMillis(now - 1000), validUntil: Timestamp.fromMillis(now + 86400000 * 300), egressEndsAtExclusive: null, technicalAccount: false };
  docs['memberCurrentStates/PES-000002'] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: 'PES-000002' };

  docs['memberEvidenceAttestations/EV_CAND'] = {
    schemaVersion: 'member-evidence-attestation-v13', id: 'EV_CAND', revision: 1, active: true,
    kind: 'CADASTRAL_EVIDENCE', holderId: 'PES-000002', linkId: null, targetResourceIds: ['memberIdentities/PES-000002'],
    effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: '2027-06-01', issuerRef: 'RH_SYN', approvalRef: 'APV_C',
    contentHash: 'e'.repeat(64), verifiedAt: Timestamp.fromMillis(now - 3600000), expiresAt: Timestamp.fromMillis(now + 86400000 * 30)
  };
  const cfg = {
    boardProcedures: {
      enabled: true, actions: ['BP_CREATE', 'BP_ENACT'], types: ['DIRECTOR_APPOINTMENT'], boardIds: [boardId],
      targetPersonIds: ['PES-000002'], effectEvidenceByType: { DIRECTOR_APPOINTMENT: 'EV_BASIS_2C1A' }
    }
  };
  const rec = {
    id: 'GOV_' + 'f'.repeat(32), kind: 'BOARD_PROCEDURE', revision: 1, title: 'Nomeação 2C.1-A',
    procedure: {
      type: 'DIRECTOR_APPOINTMENT', rule: 'ADMINISTRATIVE', state: 'RECORDED', boardId,
      title: 'Nomeação 2C.1-A', object: 'Nomeação sintética.', basis: 'Art. 20', reason: 'Validação 2C.1-A.',
      documents: [], contentVersion: 1, createdAt: now,
      target: { personId: 'PES-000002', linkId: 'L_P2', roleId: 'ROLE_DIR_COM', startDate: '2027-06-02', endDate: '2028-05-31' },
      targetSnapshot: { personId: 'PES-000002', personRevision: 1, functionRevision: null, boardRevision: 1 },
      enactment: { state: 'NOT_ENACTED' }
    }
  };
  rec.procedure.contentHash = JSON.parse(domain.run('(x)=>f4BoardProcedures_().hash(f4BoardProcedures_().content(x.p))', { p: rec.procedure }));
  const authMock = { actor: { actor: { h: { id: 'PES-000001' } }, derived: { currentDirectors: [{ idDiretoria: boardId, roleKey: 'PRESIDENTE', idVigencia: 'F_PRES' }] } }, validUntil: now + 60000 };

  const runResolve = (op) => domain.run(
    '(x)=>f4MemberBoardEffects_().resolve(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:x.op},x.rec,x.auth,x.cfg)',
    { now, op, rec, auth: authMock, cfg }
  );
  // Missing content attestation -> rejects AGRONOMY_COURSE_REQUIRED
  a.throws(() => runResolve('1'.repeat(32)), /AGRONOMY_COURSE_REQUIRED/);

  // Coherent content omitting holderId (bound via targetResourceIds) -> resolves cleanly!
  const okBody = { schemaVersion: 'regular-enrollment-content-v1', courseId: 'AGRONOMIA', referencePeriod: '2027/1' };
  const okHash = hashOf(okBody);
  docs['memberEvidenceContents/' + okHash] = okBody;
  docs['memberEvidenceAttestations/EV_CAND'].contentHash = okHash;
  const resolved = JSON.parse(runResolve('2'.repeat(32)));
  a.equal(resolved.enrollmentEvidenceRef, 'EV_CAND');

  // Change course before enactment -> rejects AGRONOMY_COURSE_REQUIRED!
  docs['memberPrivateProfiles/PES-000002'].courseId = 'ZOOTECNIA';
  a.throws(() => runResolve('3'.repeat(32)), /AGRONOMY_COURSE_REQUIRED/);

  // Validated-workflow legacy compatibility via basis-v4.allowLegacyEnrollmentCourseBinding:
  docs['memberPrivateProfiles/PES-000002'].courseId = 'AGRONOMIA';
  docs['memberEvidenceAttestations/EV_CAND'].contentHash = 'd'.repeat(64);
  docs['memberEvidenceAttestations/EV_CAND'].targetResourceIds = ['memberIdentities/PES-000002', 'memberCourseCatalog/AGRONOMIA'];
  // Without flag on basis-v4 -> rejected with AGRONOMY_COURSE_REQUIRED
  a.throws(() => runResolve('4'.repeat(32)), /AGRONOMY_COURSE_REQUIRED/);

  // With non-boolean flag on basis-v4 -> rejected by basis() with M13_ACT_INVALID
  const badBasisBody = { ...basisBody, allowLegacyEnrollmentCourseBinding: 'yes' };
  const badBasisHash = hashOf(badBasisBody);
  docs['memberEvidenceContents/' + badBasisHash] = badBasisBody;
  docs['memberEvidenceAttestations/EV_BASIS_2C1A'].contentHash = badBasisHash;
  a.throws(() => runResolve('5'.repeat(32)), /M13_ACT_INVALID|SCHEMA_INVALID/);

  // With allowLegacyEnrollmentCourseBinding: true on validated basis-v4 -> passes basis() AND resolve()!
  const compatBasisBody = { ...basisBody, allowLegacyEnrollmentCourseBinding: true };
  const compatBasisHash = hashOf(compatBasisBody);
  docs['memberEvidenceContents/' + compatBasisHash] = compatBasisBody;
  docs['memberEvidenceAttestations/EV_BASIS_2C1A'].contentHash = compatBasisHash;
  const resolvedLegacy = JSON.parse(runResolve('6'.repeat(32)));
  a.equal(resolvedLegacy.enrollmentEvidenceRef, 'EV_CAND');
});
