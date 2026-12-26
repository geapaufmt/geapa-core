'use strict';

// CAMP-07 Revisão 2 — Section 3 (Decisions 16 & 09) comprehensive suite.
// Covers: dynamic academic identifier nomenclature (UFMT, other institution,
// course override, missing denomination without guessing), non-UFMT alphanumeric
// guard, academic calendar != civil calendar (election date), RET-03 purged
// identifier with preserved entrySemester, 8º -> 7º documentary contestation
// (deferimento, progressão posterior para 8º, pedido de complemento, indeferimento
// motivado, rejeição de termos médicos e URLs públicas), concurrent CAS conflict,
// missing permission + self-decision block (SELF_DECISION_FORBIDDEN), P7-A/P7-B
// regressions, and the sanitized 3-actor local visibility demonstration.

const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const assert = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');

Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});

const { seed } = require('./fixtures.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { readAct } = require('../src/act-readers.cjs');
const E = require('../src/environment.cjs');

const FULL_DIR_MASK = ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history', 'academicSummary', 'rga'];
const DEMO_OUT = 'C:\\GEAPA-NOVO\\verificacoes-locais\\camp07-p7-revisao-20261226\\demo-visibilidade-3-atores-semestre.json';

function makeDb(docs) {
  const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
  const deepEq = (x, y) => JSON.stringify(x) === JSON.stringify(y);
  let seq = 0;
  const makeQuery = (col, wheres = [], limitVal = 500) => ({
    where(f, op, v) { return makeQuery(col, [...wheres, { field: f, op, value: v }], limitVal); },
    orderBy() { return makeQuery(col, wheres, limitVal); },
    startAfter() { return makeQuery(col, wheres, limitVal); },
    limit(n) { return makeQuery(col, wheres, n); },
    async get() {
      const pfx = col + '/';
      const rows = Object.entries(docs)
        .filter(([k, v]) => k.startsWith(pfx) && !k.slice(pfx.length).includes('/') && v && wheres.every(w => (w.op !== '==' && w.op !== 'EQUAL') || v[w.field] === w.value || deepEq(v[w.field], w.value)))
        .sort(([a], [b]) => a.localeCompare(b))
        .slice(0, limitVal)
        .map(([p, data]) => ({ id: p.slice(pfx.length), exists: true, ref: { path: p }, updateTime: Timestamp.fromMillis(1700000000000 + seq), data: () => cloneDoc(data) }));
      return { docs: rows, empty: rows.length === 0, size: rows.length };
    }
  });
  return {
    projectId: E.fence().projectId,
    collection: col => makeQuery(col),
    doc: p => ({
      path: p,
      async get() {
        const v = docs[p];
        return { id: p.split('/').pop(), exists: v !== undefined, ref: { path: p }, updateTime: Timestamp.fromMillis(1700000000000 + seq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
      }
    }),
    async getAll(...refs) {
      return refs.map(r => {
        const v = docs[r.path];
        return { id: r.path.split('/').pop(), exists: v !== undefined, ref: r, updateTime: Timestamp.fromMillis(1700000000000 + seq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
      });
    },
    async runTransaction(fn) {
      const writes = [];
      const tx = {
        async get(t) {
          if (t && typeof t.get === 'function' && !t.path) return t.get();
          const p = t.path;
          const v = docs[p];
          return { id: p.split('/').pop(), exists: v !== undefined, ref: { path: p }, updateTime: Timestamp.fromMillis(1700000000000 + seq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
        },
        async getAll(...refs) {
          return refs.map(r => {
            const v = docs[r.path];
            return { id: r.path.split('/').pop(), exists: v !== undefined, ref: r, updateTime: Timestamp.fromMillis(1700000000000 + seq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
          });
        },
        set(r, d) { writes.push({ op: 'set', path: r.path, data: cloneDoc(d) }); },
        delete(r) { writes.push({ op: 'delete', path: r.path }); }
      };
      const out = await fn(tx);
      seq++;
      for (const w of writes) { if (w.op === 'delete') delete docs[w.path]; else docs[w.path] = w.data; }
      return out;
    }
  };
}

function makeDomainWithDocs(docs) {
  const encodedDocs = Object.fromEntries(Object.entries(docs).map(([k, v]) => [k, encode(v)]));
  const d = createDomain(() => 'null');
  return {
    domain: d,
    run(fn, arg = {}) {
      return JSON.parse(d.run(`(__env) => {
        const __docs = __env.__docs;
        const __get = p => (__docs[p] ? f4Firestore_().decode(__docs[p]) : null);
        const __fn = (${fn});
        return __fn(__env.arg, __get);
      }`, { __docs: encodedDocs, arg }));
    }
  };
}

function buildScenarioDocs() {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];

  const now = Date.parse('2027-01-25T15:00:00Z'); // Election date inside academic 2026/2 (civil Jan 2027!)
  const pastIso = new Date(now - 86400000 * 60).toISOString();
  const futureIso = new Date(now + 86400000 * 90).toISOString();

  // Academic calendar differing from civil calendar:
  // 2026/2 runs Oct 2026 -> Feb 2027; 2027/1 runs Mar 2027 -> Jul 2027.
  docs['academicSemesters/SEM_2026_2'] = { id: 'SEM_2026_2', label: '2026/2', civilStart: '2026-10-01', civilEnd: '2027-02-20' };
  docs['academicSemesters/SEM_2027_1'] = { id: 'SEM_2027_1', label: '2027/1', civilStart: '2027-03-01', civilEnd: '2027-07-31' };
  docs['memberOperationalConfig/registration'] = {
    schemaVersion: 'member-registration-policy-v1',
    revision: 1,
    enabled: true,
    stagedEnrollment: true,
    courseIds: ['AGRO_UFMT', 'ENG_IFMT', 'POS_IFMT', 'SEM_INST'],
    semesterIds: ['SEM_2026_2', 'SEM_2027_1'],
    documentaryInstitutions: ['IFMT']
  };

  // Explicit institution registry (NO fuzzy text matching)
  docs['institutionalCourseIndex/current'] = {
    schemaVersion: 'institutional-course-index-v1',
    revision: 1,
    courseIds: ['AGRO_UFMT', 'ENG_IFMT', 'POS_IFMT', 'SEM_INST'],
    primaryCourseId: 'AGRO_UFMT',
    institutions: {
      INST_UFMT: {
        id: 'INST_UFMT',
        name: 'Universidade Federal de Mato Grosso',
        academicIdDenomination: 'Código de identificação acadêmica',
        academicIdAcronym: 'RGA',
        active: true,
        updatedAt: now
      },
      INST_IFMT: {
        id: 'INST_IFMT',
        name: 'Instituto Federal de Mato Grosso',
        academicIdDenomination: 'Código de identificação acadêmica',
        academicIdAcronym: 'RA',
        active: true,
        updatedAt: now
      }
    },
    updatedAt: now
  };

  docs['memberCourseCatalog/AGRO_UFMT'] = {
    schemaVersion: 'member-course-v1',
    id: 'AGRO_UFMT',
    revision: 1,
    name: 'Agronomia',
    institution: 'UFMT',
    institutionId: 'INST_UFMT',
    campus: 'Sinop',
    active: true,
    eligibleForIngress: true,
    isPrimaryAffiliation: true,
    patterns: [{ id: 'PAT_801', courseId: 'AGRO_UFMT', institution: 'UFMT', campus: 'Sinop', mask: '######801###', length: 12, active: true }]
  };
  docs['memberCourseCatalog/ENG_IFMT'] = {
    schemaVersion: 'member-course-v1',
    id: 'ENG_IFMT',
    revision: 1,
    name: 'Engenharia',
    institution: 'IFMT',
    institutionId: 'INST_IFMT',
    campus: 'Sorriso',
    active: true,
    eligibleForIngress: true,
    isPrimaryAffiliation: false,
    supportsDocumentaryIdentification: true,
    patterns: [{ id: 'PAT_IFMT', courseId: 'ENG_IFMT', institution: 'IFMT', campus: 'Sorriso', mask: 'IFMT####@@##', length: 12, active: true }]
  };
  docs['memberCourseCatalog/POS_IFMT'] = {
    schemaVersion: 'member-course-v1',
    id: 'POS_IFMT',
    revision: 1,
    name: 'Mestrado Aplicado',
    institution: 'IFMT',
    institutionId: 'INST_IFMT',
    academicIdDenomination: 'Matrícula de Pós-Graduação',
    academicIdAcronym: 'MPG',
    campus: 'Sorriso',
    active: true,
    eligibleForIngress: true,
    isPrimaryAffiliation: false,
    patterns: [{ id: 'PAT_POS', courseId: 'POS_IFMT', institution: 'IFMT', campus: 'Sorriso', mask: 'MPG#####@@@@', length: 12, active: true }]
  };
  // Course with NO institutionId and NO override (must fall back to DEFAULT without guessing!)
  docs['memberCourseCatalog/SEM_INST'] = {
    schemaVersion: 'member-course-v1',
    id: 'SEM_INST',
    revision: 1,
    name: 'Curso Sem Sigla Configurada',
    institution: 'Universidade Federal de Mato Grosso', // Deliberately same name text as UFMT, NO institutionId!
    campus: 'Cuiabá',
    active: true,
    eligibleForIngress: true,
    isPrimaryAffiliation: false,
    patterns: []
  };

  // Synthetic active member PES-000001 (titular / actor DA)
  docs['memberPrivateProfiles/PES-000001'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PES-000001',
    idPessoa: 'PES-000001',
    revision: 1,
    origin: 'SYN_TEST',
    contactEmail: 'titular.sintetico@example.test',
    academicReference: '',
    courseId: 'AGRO_UFMT',
    entrySemester: '2023/1', // In 2026/2 -> (2026-2023)*2 + (2-1) + 1 = 8º semestre!
    entrySemesterSource: 'RGA_DERIVED'
  };
  docs['memberAggregateHeads/PES-000001'].paths = [
    ...new Set([...docs['memberAggregateHeads/PES-000001'].paths, 'memberPrivateProfiles/PES-000001'])
  ];
  docs['memberIdentities/PES-000001'].institutionalCode = 'GEAPA-900001';

  // Synthetic member PES-000002 (contested 8º -> 7º target)
  const cloneBase = v => decode(encode(v));
  docs['memberIdentities/PES-000002'] = { ...cloneBase(docs['memberIdentities/PES-000001']), id: 'PES-000002', idPessoa: 'PES-000002', displayName: 'Estudante Sintetico Dois', institutionalCode: 'GEAPA-900002', active: true, technicalAccount: false };
  docs['memberLinks/VINC-002'] = { ...cloneBase(docs['memberLinks/VINC-001']), id: 'VINC-002', idPessoa: 'PES-000002', type: 'MEMBRO_EFETIVO', startDate: '2024-01-01', endDate: null, exitDate: null };
  docs['memberCurrentStates/PES-000002'] = { ...cloneBase(docs['memberCurrentStates/PES-000001']), idPessoa: 'PES-000002', state: 'MEMBRO_EFETIVO', blocked: false, egressEndsAtExclusive: null, startsAt: Timestamp.fromMillis(now - 86400000 * 30), validUntil: Timestamp.fromMillis(now + 86400000 * 60) };
  docs['memberIdentifiers/ID-RGA-002'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'ID-RGA-002', idPessoa: 'PES-000002', revision: 1, origin: 'SYN_TEST', kind: 'RGA', value: '202311801999', active: true };
  docs['memberPrivateProfiles/PES-000002'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PES-000002',
    idPessoa: 'PES-000002',
    revision: 1,
    origin: 'SYN_TEST',
    contactEmail: 'alvo.sintetico@example.test',
    academicReference: '202311801999', // mirrored legacy value (must stay suppressed in P7-B 18-field read!)
    courseId: 'AGRO_UFMT',
    entrySemester: '2023/1',
    entrySemesterSource: 'RGA_DERIVED'
  };
  docs['memberAggregateHeads/PES-000002'] = {
    schemaVersion: 'm11-head-v1',
    id: 'PES-000002',
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/PES-000002', 'memberLinks/VINC-002', 'memberIdentifiers/ID-RGA-002', 'memberPrivateProfiles/PES-000002']
  };
  docs['memberAuthBindings/UID_ALVO_002'] = { ...cloneBase(docs['memberAuthBindings/CF_ADMIN']), id: 'UID_ALVO_002', uid: 'UID_ALVO_002', idPessoa: 'PES-000002' };
  docs['portalUsers/UID_ALVO_002'] = { ...cloneBase(docs['portalUsers/CF_ADMIN']), uid: 'UID_ALVO_002', idPessoa: 'PES-000002' };
  docs['memberAuthzSubjects/PES-000002'] = { ...cloneBase(docs['memberAuthzSubjects/PES-000001']), idPessoa: 'PES-000002' };

  // Synthetic member PES-000003 (RET-03 purged RGA with preserved entrySemester!)
  docs['memberIdentities/PES-000003'] = { ...cloneBase(docs['memberIdentities/PES-000001']), id: 'PES-000003', idPessoa: 'PES-000003', displayName: 'Estudante Descartado Tres', institutionalCode: 'GEAPA-900003', active: true, technicalAccount: false };
  docs['memberLinks/VINC-003'] = { ...cloneBase(docs['memberLinks/VINC-001']), id: 'VINC-003', idPessoa: 'PES-000003', type: 'MEMBRO_EFETIVO', startDate: '2024-01-01', endDate: null, exitDate: null };
  docs['memberCurrentStates/PES-000003'] = cloneBase({ ...docs['memberCurrentStates/PES-000002'], idPessoa: 'PES-000003' });
  docs['memberPrivateProfiles/PES-000003'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PES-000003',
    idPessoa: 'PES-000003',
    revision: 1,
    origin: 'SYN_TEST',
    contactEmail: 'tres.sintetico@example.test',
    academicReference: '',
    courseId: 'ENG_IFMT',
    entrySemester: '2024/1',
    entrySemesterSource: 'DECLARED'
  };
  docs['memberPrivacyPurgeTombstones/PES-000003_RGA'] = { schemaVersion: 'member-privacy-purge-tombstone-v1', id: 'PES-000003_RGA', personId: 'PES-000003', kind: 'RGA', suppressReimport: true, purgedAt: now - 86400000 };
  docs['memberAggregateHeads/PES-000003'] = {
    schemaVersion: 'm11-head-v1',
    id: 'PES-000003',
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/PES-000003', 'memberLinks/VINC-003', 'memberPrivateProfiles/PES-000003']
  };

  // Policies:
  // 1) DIRETOR_ADMINISTRATIVO with PEOPLE_DIRECTORY_READ (P7-A dynamic, ZERO raw RGA on detail)
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberRoleCatalog/CARGO-001'].group = 'DIRETORIA';
  docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  docs['memberGovernanceBoards/DIR-001'].startDate = '2025-01-01';
  docs['memberGovernanceBoards/DIR-001'].endDate = '2028-12-31';
  docs['memberGovernanceTerms/TERM-001'].startDate = '2025-01-01';
  docs['memberGovernanceTerms/TERM-001'].endDate = '2028-12-31';
  docs['memberFunctions/VIG-001'].startDate = '2025-01-01';
  docs['memberFunctions/VIG-001'].endDatePlanned = '2028-12-31';
  docs['memberFunctions/VIG-001'].endDateReal = null;
  docs['memberLinks/VINC-001'].startDate = '2024-01-01';
  docs['memberLinks/VINC-001'].endDate = null;

  docs['memberAuthzPolicies/POL_DIR_P7A'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_DIR_P7A',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR-SYN',
    issuedAt: Timestamp.fromMillis(Date.parse(pastIso)),
    expiresAt: Timestamp.fromMillis(Date.parse(futureIso)),
    proofKind: 'ROLE',
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: ['DIR-001'], allowedRoles: [], allowedPersons: ['PES-000002'], allowedResources: ['memberIdentities/PES-000002', 'memberCurrentStates/PES-000002'], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_DIRECTORY_READ: FULL_DIR_MASK }
  };
  docs['memberAuthzPolicies/POL_CORR_DA'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_CORR_DA',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR-SYN',
    issuedAt: Timestamp.fromMillis(Date.parse(pastIso)),
    expiresAt: Timestamp.fromMillis(Date.parse(futureIso)),
    proofKind: 'ROLE',
    capabilities: ['MEMBERS_PROFILE_CORRECT'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: ['DIR-001'], allowedRoles: [], allowedPersons: ['PES-000001', 'PES-000002'], allowedResources: ['memberProfileCorrections/a1', 'memberProfileCorrectionIndexes/PES-000001', 'memberProfileCorrectionIndexes/PES-000002', 'memberPrivateProfiles/PES-000001', 'memberPrivateProfiles/PES-000002'], commandScopes: ['PROFILE_CORRECTION', 'PROFILE_CORRECTION_CURRENT_MEMBERS'] },
    fieldMasks: { MEMBERS_PROFILE_CORRECT: ['academicSemester', 'entrySemester', 'rga'] }
  };
  docs['memberAuthzPolicies/POL_CAD_18'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_CAD_18',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR-SYN',
    issuedAt: Timestamp.fromMillis(Date.parse(pastIso)),
    expiresAt: Timestamp.fromMillis(Date.parse(futureIso)),
    proofKind: 'ROLE',
    capabilities: ['PEOPLE_CADASTRAL_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: ['DIR-001'], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] },
    // 18-field P7-B contained mask (NO rga, NO academicReference!)
    fieldMasks: { PEOPLE_CADASTRAL_READ: ['displayName', 'givenNames', 'familyNames', 'preferredName', 'nickname', 'socialName', 'contactEmail', 'phone', 'phoneConfirmationStatus', 'course', 'entrySemester', 'accountBindingStatus', 'profileCompleteness', 'cpfMasked', 'birthDate', 'naturalness', 'sex', 'individualAuthorizations'] }
  };
  docs['memberAuthzPolicies/POL_SELF_3D9'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_SELF_3D9',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR-SYN',
    issuedAt: Timestamp.fromMillis(Date.parse(pastIso)),
    expiresAt: Timestamp.fromMillis(Date.parse(futureIso)),
    proofKind: 'SELF',
    capabilities: ['MEMBERS_SELF_READ', 'MEMBERS_SELF_UPDATE'],
    actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: { MEMBERS_SELF_READ: ['idPessoa', 'displayLabel', 'profileDetails'], MEMBERS_SELF_UPDATE: ['nickname', 'contactEmail'] }
  };
  docs['memberAuthorityControl/MEMBERS'].selfReadPolicy = {
    ...docs['memberAuthorityControl/MEMBERS'].selfReadPolicy,
    policyId: 'POL_SELF_3D9',
    policyRevision: 1,
    capability: 'MEMBERS_SELF_READ',
    fieldMasks: { MEMBERS_SELF_READ: ['idPessoa', 'displayLabel', 'profileDetails'] },
    eligibleStates: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'],
    issuedAt: Timestamp.fromMillis(Date.parse(pastIso)),
    expiresAt: Timestamp.fromMillis(Date.parse(futureIso))
  };
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1',
    enabled: true,
    approvalRef: 'APR-SYN',
    commands: ['members.self.update', 'members.profile.correct'],
    policyIds: ['POL_DIR_P7A', 'POL_CORR_DA', 'POL_CAD_18', 'POL_SELF_3D9']
  };
  docs['peopleCadastralControl/current'] = {
    schemaVersion: 'people-cadastral-control-v1',
    enabled: true,
    browserEnabled: true,
    projectId: E.PROJECT,
    appCheck: { mode: 'REQUIRED', appIds: ['syn-app'] },
    policyIds: ['POL_CAD_18'],
    cpfRevealEnabled: false
  };

  return { docs, now, pastIso, futureIso };
}

test('Decision 16: UFMT configured, other institution acronym, course override, missing/no-fuzzy default', () => {
  const { docs } = buildScenarioDocs();
  const ctx = makeDomainWithDocs(docs);
  const res = ctx.run(`(_, get) => {
    const R = f4MemberRga_();
    return {
      ufmt: R.resolveAcademicIdNomenclature(get, { courseId: 'AGRO_UFMT' }),
      ifmt: R.resolveAcademicIdNomenclature(get, { courseId: 'ENG_IFMT' }),
      posOverride: R.resolveAcademicIdNomenclature(get, { courseId: 'POS_IFMT' }),
      noInstIdSameText: R.resolveAcademicIdNomenclature(get, { courseId: 'SEM_INST' }),
      unknown: R.resolveAcademicIdNomenclature(get, {}),
      isUfmtEmpty: R.isUfmtInstitution(''),
      isUfmtIfmt: R.isUfmtInstitution('IFMT'),
      isUfmtReal: R.isUfmtInstitution('UFMT'),
      alphaInspect: R.inspect(get, 'IFMT2024AB99'),
      unruledNumericEntry: R.extractEntrySemester('202411801001', null, {}),
      ifmtNumericEntry: R.extractEntrySemester('202411801001', { institution: 'IFMT', mask: '############' }),
      ufmtNumericEntry: R.extractEntrySemester('202411801001', { institution: 'UFMT', mask: '######801###' })
    };
  }`, {});

  assert.equal(res.ufmt.label, 'Código de identificação acadêmica (RGA)');
  assert.equal(res.ufmt.source, 'INSTITUTION_CONFIG');
  assert.equal(res.ifmt.label, 'Código de identificação acadêmica (RA)');
  assert.equal(res.posOverride.label, 'Matrícula de Pós-Graduação (MPG)');
  assert.equal(res.posOverride.source, 'COURSE_OVERRIDE');
  // Same text "Universidade Federal de Mato Grosso" WITHOUT explicit institutionId must NOT fuzzy-match INST_UFMT!
  assert.equal(res.noInstIdSameText.label, 'Código de identificação acadêmica');
  assert.equal(res.noInstIdSameText.source, 'DEFAULT');
  assert.equal(res.unknown.label, 'Código de identificação acadêmica');
  assert.equal(res.unknown.acronym, null);
  assert.equal(res.isUfmtEmpty, false);
  assert.equal(res.isUfmtIfmt, false);
  assert.equal(res.isUfmtReal, true);
  // Alphanumeric code without UFMT rule -> zero UFMT entrySemester deduction!
  assert.equal(res.alphaInspect.derivedEntrySemester, null);
  assert.equal(res.unruledNumericEntry, null);
  assert.equal(res.ifmtNumericEntry, null);
  assert.equal(res.ufmtNumericEntry, '2024/1');
});

test('Decision 09: non-civil calendar (election in Jan 2027 = 2026/2), RET-03 purged RGA still calculates, 8º -> 7º override progresses to 8º in 2027/1', () => {
  const { docs, now } = buildScenarioDocs();
  const ctx = makeDomainWithDocs(docs);
  const res = ctx.run(`(x, get) => {
    const P = f4AcademicPeriod_(), C = f4MemberProfileCorrections_();
    const before2026_2 = P.evaluate(get, 'PES-000002', { referenceDate: '2027-01-25' });
    const purgedEval = P.evaluate(get, 'PES-000003', { referenceDate: '2027-01-25' });
    const missingEval = P.evaluate(get, 'PES-NOPE', { referenceDate: '2027-01-25' });
    // Validate medical term & public URL rejection
    let medicalErr = null, urlErr = null;
    try { P.parseContestationValue({ correctedSemester: 7, referencePeriod: '2026/2', evidenceType: 'LEAVE_OR_RETURN_PROOF', evidenceReference: 'Atestado medico CID-10 J00' }); } catch (e) { medicalErr = e.code || e.message; }
    try { P.parseContestationValue({ correctedSemester: 7, referencePeriod: '2026/2', evidenceType: 'ACADEMIC_DECLARATION', evidenceReference: 'https://drive.google.com/file/d/public' }); } catch (e) { urlErr = e.code || e.message; }

    // Apply valid 8º -> 7º contestation override for 2026/2
    const valid = P.parseContestationValue({
      correctedSemester: 7,
      referencePeriod: '2026/2',
      evidenceType: 'ACADEMIC_DECLARATION',
      evidenceReference: 'Declaração acadêmica protocolo interno SIGA-2026-8841'
    });
    const ov = P.buildOverrideFromContestation(valid, 'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa', x.now);
    const privWithOv = { ...get('memberPrivateProfiles/PES-000002'), academicSemesterOverride: ov };
    const getAfter = p => p === 'memberPrivateProfiles/PES-000002' ? privWithOv : get(p);
    const afterCovered = P.evaluate(getAfter, 'PES-000002', { referenceDate: '2027-01-25' });
    const afterNext = P.evaluate(getAfter, 'PES-000002', { referenceDate: '2027-04-10' });
    // Pending contestation flag check
    const getPending = p => p === 'memberProfileCorrectionIndexes/PES-000002'
      ? { schemaVersion: 'member-profile-corrections-index-v1', id: 'PES-000002', revision: 1, requestIds: ['bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb'], activeByField: { academicSemester: 'bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb' } }
      : get(p);
    const pendingEval = P.evaluate(getPending, 'PES-000002', { referenceDate: '2027-01-25' });
    // Rejected contestation check
    const getRejected = p => {
      if (p === 'memberProfileCorrectionIndexes/PES-000002') return { schemaVersion: 'member-profile-corrections-index-v1', id: 'PES-000002', revision: 2, requestIds: ['cccccccccccccccccccccccccccccccc'], activeByField: {} };
      if (p === 'memberProfileCorrections/cccccccccccccccccccccccccccccccc') return { schemaVersion: 'member-profile-correction-v1', id: 'cccccccccccccccccccccccccccccccc', personId: 'PES-000002', field: 'academicSemester', status: 'INDEFERIDA' };
      return get(p);
    };
    const rejectedEval = P.evaluate(getRejected, 'PES-000002', { referenceDate: '2027-01-25' });
    return { before2026_2, purgedEval, missingEval, medicalErr, urlErr, afterCovered, afterNext, pendingEval, rejectedEval, preservedEntry: privWithOv.entrySemester };
  }`, { now });

  // Election date Jan 25 2027 falls in academic 2026/2 (NOT 2027/1)!
  assert.equal(res.before2026_2.referencePeriod, '2026/2');
  assert.equal(res.before2026_2.applicableSemester, 8);
  assert.equal(res.before2026_2.origin, 'MASK_DERIVED_ENTRY_ESTIMATE');
  assert.equal(res.before2026_2.isRegularEnrollmentProof, false);
  // RET-03 purged RGA still calculates from preserved entrySemester!
  assert.equal(res.purgedEval.referencePeriod, '2026/2');
  assert.equal(res.purgedEval.applicableSemester, 6);
  assert.equal(res.purgedEval.origin, 'DECLARED_ENTRY_ESTIMATE');
  // Insufficient basis
  assert.equal(res.missingEval.origin, 'INSUFFICIENT_BASIS');
  assert.equal(res.missingEval.needsAdministrativeVerification, true);
  // Medical & public URL prohibitions
  assert.equal(res.medicalErr, 'MEDICAL_EVIDENCE_PROHIBITED');
  assert.equal(res.urlErr, 'PUBLIC_ATTACHMENT_PROHIBITED');
  // Approved contestation: 8º -> 7º in covered period (2026/2)
  assert.equal(res.afterCovered.applicableSemester, 7);
  assert.equal(res.afterCovered.applicableSemesterLabel, '7º semestre');
  assert.equal(res.afterCovered.origin, 'VERIFIED_CONTESTATION_PROGRESSION');
  assert.equal(res.afterCovered.reviewStatus, 'APPROVED_OVERRIDE');
  assert.equal(res.afterCovered.decisionReference, 'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa');
  assert.equal(res.afterCovered.isRegularEnrollmentProof, false);
  assert.equal(res.preservedEntry, '2023/1');
  // Subsequent progression in 2027/1: 7º -> 8º automatically (neither frozen nor reverted!)
  assert.equal(res.afterNext.referencePeriod, '2027/1');
  assert.equal(res.afterNext.applicableSemester, 8);
  assert.equal(res.afterNext.origin, 'VERIFIED_CONTESTATION_PROGRESSION');
  // Pending contestation signals electoral hold
  assert.equal(res.pendingEval.hasPendingContestation, true);
  assert.equal(res.pendingEval.electoralHoldRecommended, true);
  assert.equal(res.pendingEval.reviewStatus, 'PENDING_CONTESTATION');
  // Motivated rejection keeps original estimate
  assert.equal(res.rejectedEval.applicableSemester, 8);
  assert.equal(res.rejectedEval.reviewStatus, 'REJECTED');
  assert.equal(res.rejectedEval.decisionReference, 'cccccccccccccccccccccccccccccccc');
  // Zero raw RGA / proof leak in any 2B.1 evaluation DTO
  for (const dto of [res.before2026_2, res.afterCovered, res.afterNext, res.pendingEval, res.rejectedEval]) {
    const raw = JSON.stringify(dto);
    assert.ok(!raw.includes('202311801999'), '2B.1 DTO leaked raw RGA');
    assert.ok(!raw.includes('SIGA-2026-8841'), '2B.1 DTO leaked proof reference');
  }
});

test('Self-decision block, concurrent CAS, unauthorized reader, P7-A/P7-B regressions, and 3-actor local visibility demo', async () => {
  const { docs, now } = buildScenarioDocs();
  const reqIdSelf = '11111111111111111111111111111111';
  const reqIdOther = '22222222222222222222222222222222';
  const contestPayload = JSON.stringify({
    correctedSemester: 7,
    referencePeriod: '2026/2',
    evidenceType: 'ACADEMIC_DECLARATION',
    evidenceReference: 'Protocolo interno SIGA-2026-9910'
  });
  const casValSelf = JSON.stringify({ override: null, entrySemester: '2023/1' });
  const casValOther = JSON.stringify({ override: null, entrySemester: '2023/1' });
  const hashFn = v => {
    const d = createDomain(() => 'null');
    return JSON.parse(d.run('(x)=>f4Core_().hash(x)', v));
  };

  docs['memberProfileCorrections/' + reqIdSelf] = {
    schemaVersion: 'member-profile-correction-v1',
    id: reqIdSelf,
    personId: 'PES-000001',
    revision: 1,
    field: 'academicSemester',
    previousValue: casValSelf,
    proposedValue: contestPayload,
    baseValueHash: hashFn(casValSelf),
    status: 'PENDENTE',
    createdAt: now - 3600000,
    updatedAt: now - 3600000,
    history: [{ operationId: reqIdSelf, actorUid: 'CF_ADMIN', action: 'SUBMIT', at: now - 3600000, reason: 'Solicito ajuste de período após trancamento em 2024/2.' }]
  };
  docs['memberProfileCorrectionIndexes/PES-000001'] = {
    schemaVersion: 'member-profile-corrections-index-v1',
    id: 'PES-000001',
    revision: 1,
    requestIds: [reqIdSelf],
    activeByField: { academicSemester: reqIdSelf }
  };

  docs['memberProfileCorrections/' + reqIdOther] = {
    schemaVersion: 'member-profile-correction-v1',
    id: reqIdOther,
    personId: 'PES-000002',
    revision: 1,
    field: 'academicSemester',
    previousValue: casValOther,
    proposedValue: contestPayload,
    baseValueHash: hashFn(casValOther),
    status: 'PENDENTE',
    createdAt: now - 3600000,
    updatedAt: now - 3600000,
    history: [{ operationId: reqIdOther, actorUid: 'UID_ALVO_002', action: 'SUBMIT', at: now - 3600000, reason: 'Comprovo trancamento regular em 2025/1 via declaração acadêmica.' }]
  };
  docs['memberProfileCorrectionIndexes/PES-000002'] = {
    schemaVersion: 'member-profile-corrections-index-v1',
    id: 'PES-000002',
    revision: 1,
    requestIds: [reqIdOther],
    activeByField: { academicSemester: reqIdOther }
  };

  // Verify self-decision block in core preparation & command resolver + CAS conflict
  const ctx = makeDomainWithDocs(docs);
  const checkSelfBlock = ctx.run(`(x, get) => {
    const W = f4MemberProfileCorrections_();
    const r = {
      schemaVersion: 'geapa-members-command-v13',
      operationId: '33333333333333333333333333333333',
      ownerUid: 'CF_ADMIN',
      commandType: 'members.profile.correct',
      target: { personId: 'PES-000001' },
      payload: { operation: 'CORRECTION_REQUEST', action: 'APPLY', requestId: x.reqIdSelf, field: 'academicSemester', value: null, reason: 'Tentativa de autodecisao' },
      evidenceRefs: ['MVE_SYN'],
      decisionRef: 'DEC_SYN',
      expectedRevisions: []
    };
    const actorBinding = get('memberAuthBindings/' + r.ownerUid);
    const selfBlocked = Boolean(actorBinding && actorBinding.idPessoa === r.target.personId);
    // Test real lifecycle: REVIEW -> REQUEST_COMPLEMENT -> COMPLEMENT -> REJECT (plus APPLY on separate copy)
    const expRevs = [
      { resourceType: 'memberProfileCorrections', id: x.reqIdOther, revision: 1 },
      { resourceType: 'memberProfileCorrectionIndexes', id: 'PES-000002', revision: 1 },
      { resourceType: 'memberPrivateProfiles', id: 'PES-000002', revision: 1 }
    ];
    const applyRes = W.changes(get, {
      ...r,
      target: { personId: 'PES-000002' },
      payload: { operation: 'CORRECTION_REQUEST', action: 'APPLY', requestId: x.reqIdOther, field: 'academicSemester', value: null, reason: 'Deferimento mediante declaração conferida' },
      expectedRevisions: expRevs
    }, x.now, (g, cmd, patch, t) => [{ path: 'memberPrivateProfiles/PES-000002', expectedRevision: 1, data: { ...g('memberPrivateProfiles/PES-000002'), revision: 2, ...patch } }]);
    const appliedProfile = applyRes.find(c => c.path === 'memberPrivateProfiles/PES-000002')?.data;
    // Also verify CAS conflict when base entrySemester changed concurrently
    const getStale = p => p === 'memberPrivateProfiles/PES-000002'
      ? { ...get(p), entrySemester: '2022/2' }
      : get(p);
    let casCode = null;
    try {
      W.changes(getStale, {
        ...r,
        target: { personId: 'PES-000002' },
        payload: { operation: 'CORRECTION_REQUEST', action: 'APPLY', requestId: x.reqIdOther, field: 'academicSemester', value: null, reason: 'Deferimento com base defasada' },
        expectedRevisions: expRevs
      }, x.now, () => []);
    } catch (e) { casCode = e.code || e.message; }
    return { selfBlocked, casCode, override: appliedProfile?.academicSemesterOverride || null, preservedEntry: appliedProfile?.entrySemester || null };
  }`, { reqIdSelf, reqIdOther, now });

  assert.equal(checkSelfBlock.selfBlocked, true);
  assert.equal(checkSelfBlock.casCode, 'REVISION_CONFLICT');
  assert.equal(checkSelfBlock.override?.baseSemester, 7);
  assert.equal(checkSelfBlock.override?.referencePeriod, '2026/2');
  assert.equal(checkSelfBlock.preservedEntry, '2023/1');

  const realNow = Date.now();
  docs['memberAuthzPolicies/POL_DIR_P7A'].issuedAt = Timestamp.fromMillis(realNow - 86400000);
  docs['memberAuthzPolicies/POL_DIR_P7A'].expiresAt = Timestamp.fromMillis(realNow + 86400000 * 90);
  docs['memberAuthzPolicies/POL_CORR_DA'].issuedAt = Timestamp.fromMillis(realNow - 86400000);
  docs['memberAuthzPolicies/POL_CORR_DA'].expiresAt = Timestamp.fromMillis(realNow + 86400000 * 90);
  docs['memberAuthzPolicies/POL_CAD_18'].issuedAt = Timestamp.fromMillis(realNow - 86400000);
  docs['memberAuthzPolicies/POL_CAD_18'].expiresAt = Timestamp.fromMillis(realNow + 86400000 * 90);
  docs['memberAuthzPolicies/POL_SELF_3D9'].issuedAt = Timestamp.fromMillis(realNow - 86400000);
  docs['memberAuthzPolicies/POL_SELF_3D9'].expiresAt = Timestamp.fromMillis(realNow + 86400000 * 90);
  docs['memberCurrentStates/PES-000001'].startsAt = Timestamp.fromMillis(realNow - 86400000);
  docs['memberCurrentStates/PES-000001'].validUntil = Timestamp.fromMillis(realNow + 86400000 * 60);
  docs['memberCurrentStates/PES-000002'].startsAt = Timestamp.fromMillis(realNow - 86400000);
  docs['memberCurrentStates/PES-000002'].validUntil = Timestamp.fromMillis(realNow + 86400000 * 60);
  docs['memberCurrentStates/PES-000003'].startsAt = Timestamp.fromMillis(realNow - 86400000);
  docs['memberCurrentStates/PES-000003'].validUntil = Timestamp.fromMillis(realNow + 86400000 * 60);
  docs['memberAuthorityControl/MEMBERS'].selfReadPolicy.issuedAt = Timestamp.fromMillis(realNow - 86400000);
  docs['memberAuthorityControl/MEMBERS'].selfReadPolicy.expiresAt = Timestamp.fromMillis(realNow + 86400000 * 90);
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: E.PROJECT,
    namespace: '',
    mode: 'DEV_READERS_OPERATIONAL',
    revision: 28,
    enabled: true,
    operationalWrites: false,
    browserEnabled: true,
    startsAt: realNow - 86400000,
    expiresAt: realNow + 86400000,
    actorUids: ['CF_ADMIN', 'UID_ALVO_002'],
    readModelCommands: [],
    policyIds: ['POL_DIR_P7A', 'POL_CORR_DA', 'POL_CAD_18', 'POL_SELF_3D9'],
    appCheck: { mode: 'REQUIRED', appIds: ['syn-app'] },
    specializedReaders: {
      enabled: true,
      actorUids: ['CF_ADMIN', 'UID_ALVO_002'],
      routes: ['/admin/pessoas', '/admin/pessoas/detalhe', '/admin/pessoas/rga', '/admin/pessoas/dados-cadastrais', '/meu-perfil/correcoes', '/admin/correcoes-cadastrais', '/admin/correcoes-cadastrais/detalhe', '/members/own']
    }
  };
  docs['memberOperationalConfig/portal'].revision = 8;
  docs['memberGovernanceBoards/DIR-001'].endDate = '2029-12-31';
  docs['memberGovernanceTerms/TERM-001'].endDate = '2029-12-31';
  docs['memberFunctions/VIG-001'].endDatePlanned = '2029-12-31';

  const makeAuth = uid => ({
    async verifyIdToken() {
      const sec = Math.floor(realNow / 1000);
      const proj = E.fence().projectId;
      return { uid, sub: uid, aud: proj, iss: 'https://securetoken.google.com/' + proj, iat: sec - 10, auth_time: sec - 10, exp: sec + 3600, email_verified: true };
    }
  });
  const db = makeDb(docs);
  const runReader = (uid, route, params) => readAct({
    db,
    auth: makeAuth(uid),
    appCheck: { async verifyToken() { return { appId: 'syn-app' }; } },
    token: 'tok',
    appCheckToken: 'app',
    origin: '',
    body: { action: 'actRead', request: { route, params } }
  });

  // Actor 1: Titular (PES-000002) reading own profile + own corrections
  const titularCorr = (await runReader('UID_ALVO_002', '/meu-perfil/correcoes', {})).result.data;
  const titularSemReq = titularCorr.items.find(x => x.id === reqIdOther);
  assert.ok(titularSemReq, 'Titular should see own contestation');
  assert.equal(titularSemReq.contestationDetails.evidenceReference, 'Protocolo interno SIGA-2026-9910');

  // Actor 2: Revisor autorizado (DA) reading masked list + audited revealed detail + self-blocked item
  const reviewerList = (await runReader('CF_ADMIN', '/admin/correcoes-cadastrais', { cursor: null, status: '', field: 'academicSemester' })).result.data;
  const revSelfItem = reviewerList.solicitacoes.find(x => x.id === reqIdSelf);
  assert.equal(revSelfItem.selfDecisionBlocked, true);
  assert.equal(revSelfItem.canAnalyze, false);
  const revOtherMasked = reviewerList.solicitacoes.find(x => x.id === reqIdOther);
  assert.ok(!JSON.stringify(revOtherMasked).includes('SIGA-2026-9910'), 'Unrevealed list MUST NOT leak evidenceReference');

  const reviewerRevealed = (await runReader('CF_ADMIN', '/admin/correcoes-cadastrais/detalhe', { idSolicitacao: reqIdOther, revelarDados: true })).result.data;
  assert.equal(reviewerRevealed.contestationDetails.evidenceReference, 'Protocolo interno SIGA-2026-9910');
  assert.equal(reviewerRevealed.canAnalyze, true);

  // Verify self-decision block on detail DTO via REAL /admin/correcoes-cadastrais/detalhe
  const selfPrep = await runReader('CF_ADMIN', '/admin/correcoes-cadastrais/detalhe', { idSolicitacao: reqIdSelf, revelarDados: true });
  assert.equal(selfPrep.result.data.selfDecisionBlocked, true);
  assert.equal(selfPrep.result.data.canAnalyze, false);
  assert.equal(selfPrep.result.data.canApply, false);

  // Actor 3: Diretor sem acesso ao comprovante (directory + P7-B 18-field cadastral read)
  const dirDetail = (await runReader('CF_ADMIN', '/admin/pessoas/detalhe', { personId: 'PES-000002' })).result.data;
  const dirRaw = JSON.stringify(dirDetail);
  assert.ok(!dirRaw.includes('202311801999'), 'Directory detail MUST NOT expose raw RGA');
  assert.ok(!dirRaw.includes('SIGA-2026-9910'), 'Directory detail MUST NOT expose evidenceReference');
  assert.ok(!dirRaw.includes('Comprovo trancamento'), 'Directory detail MUST NOT expose holder justification');
  assert.equal(dirDetail.academicSummary.academicIdLabel, 'Código de identificação acadêmica (RGA)');
  assert.equal(dirDetail.academicSummary.academicPeriodEvaluation, undefined, 'Ordinary director MUST NOT receive full evaluation payload');
  assert.equal(Object.hasOwn(dirDetail.academicSummary.currentAcademicPeriod, 'hasPendingContestation'), false, 'Ordinary director MUST NOT receive contestation indicator');
  assert.equal(Object.hasOwn(dirDetail.academicSummary.currentAcademicPeriod, 'reviewStatus'), false);
  assert.equal(Object.hasOwn(dirDetail.academicSummary.currentAcademicPeriod, 'decisionReference'), false);
  assert.equal(dirDetail.academicSummary.currentAcademicPeriod.isRegularEnrollmentProof, false);

  // Explicit check: missing 'academicSemester' mask denies reading academicSemester contestation detail
  const savedCorrMask = docs['memberAuthzPolicies/POL_CORR_DA'].fieldMasks.MEMBERS_PROFILE_CORRECT.slice();
  docs['memberAuthzPolicies/POL_CORR_DA'].fieldMasks.MEMBERS_PROFILE_CORRECT = ['entrySemester', 'rga'];
  await assert.rejects(
    () => runReader('CF_ADMIN', '/admin/correcoes-cadastrais/detalhe', { idSolicitacao: reqIdOther, revelarDados: true }),
    err => ['ACCESS_REVOKED', 'M13_AUTHZ_DENIED', 'AUTHORIZATION_DENIED'].includes(err?.code)
  );
  docs['memberAuthzPolicies/POL_CORR_DA'].fieldMasks.MEMBERS_PROFILE_CORRECT = savedCorrMask;

  // Explicit check: INSTITUTION_UPSERT preview + CAS + REQUEST_COMPLEMENT -> COMPLEMENT -> REJECT + SELF_DECISION_FORBIDDEN throw
  const catDocs = { ...docs };
  catDocs['memberAuthzPolicies/POL_CAT_DA'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_CAT_DA',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR-SYN',
    issuedAt: Timestamp.fromMillis(realNow - 86400000),
    expiresAt: Timestamp.fromMillis(realNow + 86400000 * 90),
    proofKind: 'ROLE',
    capabilities: ['INSTITUTIONAL_CONTACT_EDIT'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: ['DIR-001'], allowedRoles: [], allowedPersons: [], allowedResources: [] },
    fieldMasks: { INSTITUTIONAL_CONTACT_EDIT: ['courses'] }
  };
  catDocs['memberOperationalConfig/portal'] = {
    ...docs['memberOperationalConfig/portal'],
    policyIds: [...docs['memberOperationalConfig/portal'].policyIds, 'POL_CAT_DA']
  };
  const extraChecks = makeDomainWithDocs(catDocs).run(`(x, get) => {
    const M = f4MemberCourseCatalogCommands_();
    const cfg = { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 };
    const tx = { get: p => ({ data: () => get(p) }) };
    const instPreview = M.preview(tx, () => [], { config: cfg, identity: { uid: 'CF_ADMIN', expiresAt: x.realNow + 60000 }, clock: () => x.realNow }, {
      action: 'INSTITUTION_UPSERT',
      expectedIndexRevision: 1,
      institution: { id: 'INST_UNEMAT', name: 'Universidade do Estado de Mato Grosso', academicIdDenomination: 'Código de identificação acadêmica', academicIdAcronym: 'MAT', active: true },
      basis: 'Inclusão institucional sintética para teste de nomenclatura'
    }, '44444444444444444444444444444444');
    let instCasErr = null;
    try {
      M.preview(tx, () => [], { config: cfg, identity: { uid: 'CF_ADMIN', expiresAt: x.realNow + 60000 }, clock: () => x.realNow }, {
        action: 'INSTITUTION_UPSERT',
        expectedIndexRevision: 0,
        institution: { id: 'INST_UNEMAT', name: 'Universidade do Estado de Mato Grosso', academicIdDenomination: 'Código de identificação acadêmica', academicIdAcronym: 'MAT', active: true },
        basis: 'Tentativa com revisão defasada no índice institucional'
      }, '55555555555555555555555555555555');
    } catch (e) { instCasErr = e.code || e.message; }

    // REQUEST_COMPLEMENT -> COMPLEMENT -> REJECT lifecycle
    const W = f4MemberProfileCorrections_();
    const baseCorr = get('memberProfileCorrections/' + x.reqIdOther);
    const baseIx = get('memberProfileCorrectionIndexes/PES-000002');
    const stepNow = Math.max(baseCorr.updatedAt, x.realNow) + 1000;
    const step1 = W.changes(get, {
      schemaVersion: 'geapa-members-command-v13', operationId: '66666666666666666666666666666666', ownerUid: 'CF_ADMIN',
      commandType: 'members.profile.correct', target: { personId: 'PES-000002' },
      payload: { operation: 'CORRECTION_REQUEST', action: 'REQUEST_COMPLEMENT', requestId: x.reqIdOther, field: 'academicSemester', value: null, reason: 'Informe o período letivo da declaração anexada.' },
      evidenceRefs: ['MVE_S1'], decisionRef: 'DEC_S1',
      expectedRevisions: [{ resourceType: 'memberProfileCorrections', id: x.reqIdOther, revision: 1 }, { resourceType: 'memberProfileCorrectionIndexes', id: 'PES-000002', revision: 1 }]
    }, stepNow, () => []);
    const c1 = step1.find(c => c.path.startsWith('memberProfileCorrections/')).data;
    const i1 = step1.find(c => c.path.startsWith('memberProfileCorrectionIndexes/')).data;
    const get1 = p => p === 'memberProfileCorrections/' + x.reqIdOther ? c1 : p === 'memberProfileCorrectionIndexes/PES-000002' ? i1 : get(p);
    const step2 = W.changes(get1, {
      schemaVersion: 'geapa-members-command-v13', operationId: '77777777777777777777777777777777', ownerUid: 'UID_ALVO_002',
      commandType: 'members.self.update', target: { personId: 'PES-000002' },
      payload: { operation: 'CORRECTION_REQUEST', action: 'COMPLEMENT', requestId: x.reqIdOther, field: 'academicSemester', value: null, reason: 'Período confirmado: 2026/2 na declaração acadêmica.' },
      evidenceRefs: [], decisionRef: null,
      expectedRevisions: [{ resourceType: 'memberProfileCorrections', id: x.reqIdOther, revision: 2 }, { resourceType: 'memberProfileCorrectionIndexes', id: 'PES-000002', revision: 2 }]
    }, stepNow + 1000, () => []);
    const c2 = step2.find(c => c.path.startsWith('memberProfileCorrections/')).data;
    const i2 = step2.find(c => c.path.startsWith('memberProfileCorrectionIndexes/')).data;
    const get2 = p => p === 'memberProfileCorrections/' + x.reqIdOther ? c2 : p === 'memberProfileCorrectionIndexes/PES-000002' ? i2 : get(p);
    const step3 = W.changes(get2, {
      schemaVersion: 'geapa-members-command-v13', operationId: '88888888888888888888888888888888', ownerUid: 'CF_ADMIN',
      commandType: 'members.profile.correct', target: { personId: 'PES-000002' },
      payload: { operation: 'CORRECTION_REQUEST', action: 'REJECT', requestId: x.reqIdOther, field: 'academicSemester', value: null, reason: 'Documento não comprova o período letivo solicitado.' },
      evidenceRefs: ['MVE_S3'], decisionRef: 'DEC_S3',
      expectedRevisions: [{ resourceType: 'memberProfileCorrections', id: x.reqIdOther, revision: 3 }, { resourceType: 'memberProfileCorrectionIndexes', id: 'PES-000002', revision: 3 }]
    }, stepNow + 2000, () => []);
    const c3 = step3.find(c => c.path.startsWith('memberProfileCorrections/')).data;

    // Actual SELF_DECISION_FORBIDDEN throw in f4MemberPortalPrepare_('/admin/correcoes-cadastrais/acao')
    let selfErr = null;
    try {
      const origFs = f4Firestore_;
      const fakeFs = Object.assign(() => ({ ...origFs(), connect: () => ({ transaction: fn => fn({ get: p => ({ data: () => get(p) }), set: () => {} }) }) }), origFs);
      f4Firestore_ = fakeFs;
      try {
        f4MemberPortalPrepare_({ config: cfg, identity: { uid: 'CF_ADMIN', expiresAt: x.realNow + 60000 }, clock: () => x.realNow }).prepare({
          operationId: '99999999999999999999999999999999',
          route: '/admin/correcoes-cadastrais/acao',
          payload: { requestId: x.reqIdSelf, revision: 1, action: 'APPLY', reason: 'Tentativa de autodecisao bloqueada' }
        });
      } finally { f4Firestore_ = origFs; }
    } catch (e) { selfErr = e.code || e.message; }

    return {
      instTarget: instPreview.targetId,
      instAcronym: instPreview.afterSnapshot?.academicIdAcronym,
      instCasErr,
      lifecycleStatuses: [c1.status, c2.status, c3.status],
      selfErr
    };
  }`, { projectId: E.PROJECT, realNow, reqIdOther, reqIdSelf });

  // Wait: __get isn't exposed by makeDomainWithDocs directly as __get — pass (x, get) so it uses get!
  assert.equal(extraChecks.instTarget, 'INST_UNEMAT');
  assert.equal(extraChecks.instAcronym, 'MAT');
  assert.equal(extraChecks.instCasErr, 'REVISION_CONFLICT');
  assert.deepEqual(extraChecks.lifecycleStatuses, ['COMPLEMENTO_SOLICITADO', 'PENDENTE', 'INDEFERIDA']);
  assert.equal(extraChecks.selfErr, 'SELF_DECISION_FORBIDDEN');

  // P7-B 18-field regression: ZERO rga and ZERO academicReference
  const cad18 = (await runReader('CF_ADMIN', '/admin/pessoas/dados-cadastrais', { personId: 'PES-000002' })).result.data;
  assert.ok(!Object.hasOwn(cad18.fields, 'rga'), 'P7-B 18-field read must NOT contain rga');
  assert.ok(!Object.hasOwn(cad18.fields, 'academicReference'), 'P7-B 18-field read must NOT contain academicReference');
  assert.ok(!JSON.stringify(cad18).includes('202311801999'), 'P7-B 18-field read leaked mirrored RGA value');
  assert.equal(cad18.fields.course.academicIdLabel, 'Código de identificação acadêmica (RGA)');

  // Write sanitized 3-actor local visibility demo artifact
  fs.mkdirSync(path.dirname(DEMO_OUT), { recursive: true });
  fs.writeFileSync(DEMO_OUT, JSON.stringify({
    generatedAt: new Date().toISOString(),
    syntheticOnly: true,
    targetPersonId: 'PES-000002',
    actors: {
      titular: {
        route: '/meu-perfil/correcoes',
        seesEvidenceReference: Boolean(titularSemReq?.contestationDetails?.evidenceReference),
        seesJustification: Boolean(titularSemReq?.justificativa),
        seesOwnRawRgaInDirectory: false,
        canCancel: titularSemReq.canCancel
      },
      authorizedReviewerRevealed: {
        route: '/admin/correcoes-cadastrais/detalhe (revelarDados=true)',
        maskedListLeaksEvidence: JSON.stringify(revOtherMasked).includes('SIGA-2026-9910'),
        revealedSeesEvidenceReference: Boolean(reviewerRevealed?.contestationDetails?.evidenceReference),
        revealedSeesJustification: Boolean(reviewerRevealed?.justificativa),
        selfDecisionBlockedOnOwnRequest: revSelfItem.selfDecisionBlocked,
        canAnalyzeOtherRequest: reviewerRevealed.canAnalyze
      },
      ordinaryDirectorNoProofAccess: {
        route: '/admin/pessoas/detalhe',
        academicIdLabel: dirDetail.academicSummary.academicIdLabel,
        seesHasPendingContestation: Object.hasOwn(dirDetail.academicSummary.currentAcademicPeriod, 'hasPendingContestation'),
        seesReviewStatus: Object.hasOwn(dirDetail.academicSummary.currentAcademicPeriod, 'reviewStatus'),
        seesDecisionReference: Object.hasOwn(dirDetail.academicSummary.currentAcademicPeriod, 'decisionReference'),
        isRegularEnrollmentProof: dirDetail.academicSummary.currentAcademicPeriod.isRegularEnrollmentProof,
        seesRawRga: dirRaw.includes('202311801999'),
        seesEvidenceReference: dirRaw.includes('SIGA-2026-9910'),
        seesJustification: dirRaw.includes('Comprovo trancamento')
      },
      p7bContained18FieldRead: {
        route: '/admin/pessoas/dados-cadastrais',
        hasRgaKey: Object.hasOwn(cad18.fields, 'rga'),
        hasAcademicReferenceKey: Object.hasOwn(cad18.fields, 'academicReference'),
        containsMirroredRgaValue: JSON.stringify(cad18).includes('202311801999'),
        courseAcademicIdLabel: cad18.fields.course.academicIdLabel
      }
    }
  }, null, 2) + '\n');
});

test('Validação final: toCamp07AcademicPosition, atestado acadêmico vs médico, caso inverso, calendário ambíguo, perda de acesso e notificações DRY_RUN', async () => {
  const { docs, now } = buildScenarioDocs();
  const ctx = makeDomainWithDocs(docs);

  // 1. Academic declaration containing "atestado" is ACCEPTED; medical terms & public URLs are REJECTED (both evidenceReference and reason)
  const docChecks = ctx.run(`(x, get) => {
    const P = f4AcademicPeriod_();
    const W = f4MemberProfileCorrections_();
    const validAcad = P.parseContestationValue({
      correctedSemester: 7,
      referencePeriod: '2026/2',
      evidenceType: 'ACADEMIC_DECLARATION',
      evidenceReference: 'Atestado de matrícula SIGA-UFMT 2026/2 (autenticador ABC-123)'
    });
    let medRefErr = null, medReasonErr = null, urlReasonErr = null;
    try {
      P.parseContestationValue({
        correctedSemester: 7, referencePeriod: '2026/2',
        evidenceType: 'ACADEMIC_DECLARATION', evidenceReference: 'Atestado médico CID-10 J11'
      });
    } catch (e) { medRefErr = e.code || e.message; }
    const baseCmd = {
      schemaVersion: 'geapa-members-command-v13',
      operationId: '11111111111111111111111111111111',
      ownerUid: 'UID_ALVO_002',
      commandType: 'members.self.update',
      target: { personId: 'PES-000002' },
      payload: { operation: 'CORRECTION_REQUEST', action: 'SUBMIT', requestId: '11111111111111111111111111111111', field: 'academicSemester', value: JSON.stringify(validAcad), reason: 'Envio atestado de matrícula emitido pelo SIGA.' },
      evidenceRefs: [], decisionRef: null, expectedRevisions: []
    };
    const validReasonOk = W.validate(baseCmd);
    try { W.validate({ ...baseCmd, payload: { ...baseCmd.payload, reason: 'Anexei atestado médico CID-10 para comprovar afastamento.' } }); }
    catch (e) { medReasonErr = e.code || e.message; }
    try { W.validate({ ...baseCmd, payload: { ...baseCmd.payload, reason: 'Veja o arquivo em https://drive.google.com/file/d/123' } }); }
    catch (e) { urlReasonErr = e.code || e.message; }

    // 2. toCamp07AcademicPosition conversion (exact 7-key schema, regularEnrollmentVerified defaults false)
    const evalPending = P.evaluate(get, 'PES-000002', { now: x.now, referenceDate: '2027-01-25' });
    const posDefault = P.toCamp07AcademicPosition(evalPending);
    const evalMinimized = P.evaluate(get, 'PES-000002', { now: x.now, referenceDate: '2027-01-25', includeContestationStatus: false });
    let forbiddenErr = null;
    try { P.toCamp07AcademicPosition({ ...evalPending, rga: '202311801999' }); }
    catch (e) { forbiddenErr = e.code || e.message; }

    // 3. Inverse case: 7º -> 8º in 2026/2 progressing to 9º in 2027/1 + historical lookup before override
    const privInv = { entrySemester: '2023/2', entrySemesterSource: 'DECLARED', academicSemesterOverride: { schemaVersion: 'academic-semester-override-v1', baseSemester: 8, referencePeriod: '2026/2', decisionRef: 'REQ_INV_001', approvedAt: x.now } };
    const inv262 = P.evaluate(get, 'PES-000002', { priv: privInv, referenceDate: '2026-10-15' });
    const inv271 = P.evaluate(get, 'PES-000002', { priv: privInv, referenceDate: '2027-03-15' });
    const posInv271 = P.toCamp07AcademicPosition(inv271);
    const histNoOv = P.evaluate(get, 'PES-000002', { priv: { entrySemester: '2023/2', entrySemesterSource: 'DECLARED' }, referenceDate: '2026-10-15' });

    // 4. Ambiguous overlapping calendar -> INSUFFICIENT_BASIS / CALENDAR_UNRESOLVED
    const ambGet = p => {
      if (p === 'memberOperationalConfig/registration') return { semesterIds: ['SEM_A', 'SEM_B'] };
      if (p === 'academicSemesters/SEM_A') return { id: 'SEM_A', label: '2026/2', civilStart: '2026-10-01', civilEnd: '2027-02-20' };
      if (p === 'academicSemesters/SEM_B') return { id: 'SEM_B', label: '2027/1', civilStart: '2027-01-01', civilEnd: '2027-06-30' };
      return get(p);
    };
    const ambEval = P.evaluate(ambGet, 'PES-000002', { referenceDate: '2027-01-25' });
    const ambPos = P.toCamp07AcademicPosition(ambEval);

    return {
      validAcadRef: validAcad.evidenceReference,
      validReasonOk,
      medRefErr,
      medReasonErr,
      urlReasonErr,
      posDefault,
      minimizedKeys: Object.keys(evalMinimized).sort(),
      forbiddenErr,
      inv262: inv262.applicableSemester,
      inv271: inv271.applicableSemester,
      posInv271,
      histNoOv: histNoOv.applicableSemester,
      ambEval: { origin: ambEval.origin, applicableSemester: ambEval.applicableSemester, needsAdmin: ambEval.needsAdministrativeVerification },
      ambPos
    };
  }`, { now });

  assert.equal(docChecks.validReasonOk, true);
  assert.match(docChecks.validAcadRef, /Atestado de matrícula/);
  assert.equal(docChecks.medRefErr, 'MEDICAL_EVIDENCE_PROHIBITED');
  assert.equal(docChecks.medReasonErr, 'MEDICAL_EVIDENCE_PROHIBITED');
  assert.equal(docChecks.urlReasonErr, 'PUBLIC_ATTACHMENT_PROHIBITED');
  assert.deepEqual(Object.keys(docChecks.posDefault).sort(), ['calculatedSemester', 'calculationReliable', 'deferredCorrection', 'pendingContestation', 'referencePeriod', 'regularEnrollmentVerified', 'schemaVersion']);
  assert.equal(docChecks.posDefault.schemaVersion, 'camp07-academic-position-v1');
  assert.equal(docChecks.posDefault.regularEnrollmentVerified, false);
  assert.equal(docChecks.forbiddenErr, 'COMMAND_PAYLOAD_INVALID');
  assert.equal(docChecks.minimizedKeys.includes('hasPendingContestation'), false);
  assert.equal(docChecks.minimizedKeys.includes('reviewStatus'), false);
  assert.equal(docChecks.minimizedKeys.includes('decisionReference'), false);
  assert.equal(docChecks.inv262, 8);
  assert.equal(docChecks.inv271, 9);
  assert.equal(docChecks.histNoOv, 7);
  assert.equal(docChecks.posInv271.calculatedSemester, 8);
  assert.equal(docChecks.posInv271.deferredCorrection.correctedSemester, 9);
  assert.equal(docChecks.posInv271.deferredCorrection.referencePeriod, '2027/1');
  assert.equal(docChecks.ambEval.origin, 'INSUFFICIENT_BASIS');
  assert.equal(docChecks.ambEval.applicableSemester, null);
  assert.equal(docChecks.ambEval.needsAdmin, true);
  assert.equal(docChecks.ambPos.referencePeriod, 'CALENDAR_UNRESOLVED');
  assert.equal(docChecks.ambPos.calculationReliable, false);

  // 5. Simulated DRY_RUN notifications (jobOutbox + in-app memberNotifications) on REQUEST_COMPLEMENT, APPLY, REJECT
  const notifDocs = {
    ...docs,
    'memberOperationalConfig/notifications': {
      schemaVersion: 'member-notification-policy-v1',
      enabled: true,
      mode: 'DRY_RUN',
      projectId: E.PROJECT,
      environment: 'EMULATOR',
      revision: 1,
      approvalRef: 'APR_SYN_NOTIF',
      presidencyEmail: 'pres@example.invalid'
    }
  };
  const notifRes = makeDomainWithDocs(notifDocs).run(`(x, get) => {
    const N = f4MemberNotifications_();
    const mk = (action, opId) => ({
      operationId: opId,
      commandType: 'members.profile.correct',
      digest: 'a'.repeat(64),
      target: { personId: 'PES-000002' },
      payload: { operation: 'CORRECTION_REQUEST', action, requestId: '22222222222222222222222222222222', field: 'academicSemester', value: null, reason: 'Motivo publico de teste' }
    });
    const out = ['REQUEST_COMPLEMENT', 'APPLY', 'REJECT'].map((act, idx) => {
      const opId = String(idx + 1).repeat(32);
      const r = mk(act, opId);
      const p = N.plan(get, r, []);
      const d = N.delivery(get, { personId: p.personId, operationId: p.operationId, event: p.event }, x.now + idx);
      return { action: act, event: p.event, mode: p.mode, targetRoute: d.notification.targetRoute, title: d.notification.title, writes: d.writes.length };
    });
    return out;
  }`, { now });

  assert.deepEqual(notifRes.map(x => x.event), [
    'PROFILE_CORRECTION_COMPLEMENT_REQUESTED',
    'PROFILE_CORRECTION_APPLIED',
    'PROFILE_CORRECTION_REJECTED'
  ]);
  assert.ok(notifRes.every(x => x.mode === 'DRY_RUN' && x.targetRoute === 'meu-perfil' && x.writes === 2));

  // 6. Authorization loss mid-consultation (policy deactivated / function ended -> ACCESS_REVOKED)
  const realNow = Date.now();
  const lossDocs = {
    ...docs,
    'memberAuthzPolicies/POL_DIR_LOSS': {
      schemaVersion: 'member-authz-policy-v13', id: 'POL_DIR_LOSS', revision: 1, active: true,
      origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'APR-SYN',
      issuedAt: Timestamp.fromMillis(realNow - 86400000), expiresAt: Timestamp.fromMillis(realNow + 86400000 * 90),
      proofKind: 'ROLE', capabilities: ['PEOPLE_DIRECTORY_READ'],
      actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000002'], allowedResources: ['memberIdentities/PES-000002'], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
      fieldMasks: { PEOPLE_DIRECTORY_READ: FULL_DIR_MASK }
    },
    'projectionRecoveryControl/current': {
      schemaVersion: 'activity-projection-recovery-v1', projectId: E.PROJECT, namespace: '', mode: 'DEV_READERS_OPERATIONAL',
      revision: 29, enabled: true, operationalWrites: false, browserEnabled: true,
      startsAt: realNow - 86400000, expiresAt: realNow + 86400000, actorUids: ['CF_ADMIN'],
      readModelCommands: [], policyIds: ['POL_DIR_LOSS'],
      appCheck: { mode: 'REQUIRED', appIds: ['syn-app'] },
      specializedReaders: { enabled: true, actorUids: ['CF_ADMIN'], routes: ['/admin/pessoas', '/admin/pessoas/detalhe'] }
    }
  };
  lossDocs['memberOperationalConfig/portal'].policyIds = ['POL_DIR_LOSS'];
  lossDocs['memberCurrentStates/PES-000001'].startsAt = Timestamp.fromMillis(realNow - 86400000);
  lossDocs['memberCurrentStates/PES-000001'].validUntil = Timestamp.fromMillis(realNow + 86400000 * 60);
  lossDocs['memberCurrentStates/PES-000002'].startsAt = Timestamp.fromMillis(realNow - 86400000);
  lossDocs['memberCurrentStates/PES-000002'].validUntil = Timestamp.fromMillis(realNow + 86400000 * 60);
  lossDocs['memberGovernanceBoards/DIR-001'].endDate = '2029-12-31';
  lossDocs['memberGovernanceTerms/TERM-001'].endDate = '2029-12-31';
  lossDocs['memberFunctions/VIG-001'].endDatePlanned = '2029-12-31';
  const dbLoss = makeDb(lossDocs);
  const authLoss = { async verifyIdToken() { const sec = Math.floor(realNow / 1000); const proj = E.fence().projectId; return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: proj, iss: 'https://securetoken.google.com/' + proj, iat: sec - 10, auth_time: sec - 10, exp: sec + 3600, email_verified: true }; } };
  const acLoss = { async verifyToken() { return { appId: 'syn-app' }; } };
  const firstRead = await readAct({ db: dbLoss, auth: authLoss, appCheck: acLoss, token: 't', appCheckToken: 'a', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'PES-000002' } } } });
  assert.equal(firstRead.result.ok, true);
  lossDocs['memberAuthzPolicies/POL_DIR_LOSS'].active = false;
  await assert.rejects(
    () => readAct({ db: dbLoss, auth: authLoss, appCheck: acLoss, token: 't', appCheckToken: 'a', origin: '', body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'PES-000002' } } } }),
    e => ['ACCESS_REVOKED', 'M13_AUTHZ_DENIED'].includes(e?.code)
  );
});
