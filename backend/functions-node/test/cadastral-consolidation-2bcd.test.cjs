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
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { validateWrites } = require('../src/member-readers.cjs');

function createHarness() {
  const { docs: raw, now } = seed();
  const docs = Object.fromEntries(Object.entries(raw).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];
  const writes = [];
  const sp = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  sp.fieldMasks.MEMBERS_SELF_READ = ['idPessoa', 'displayLabel', 'profileDetails'];
  docs['memberAuthzPolicies/' + sp.policyId] = {
    schemaVersion: 'member-authz-policy-v13',
    id: sp.policyId,
    revision: sp.policyRevision,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_SELF',
    issuedAt: sp.issuedAt,
    expiresAt: sp.expiresAt,
    proofKind: 'SELF',
    capabilities: ['MEMBERS_SELF_READ'],
    actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: { ...sp.fieldMasks }
  };
  const io = msg => {
    const req = JSON.parse(msg);
    if (req.kind === 'guard' || req.kind === 'inspect') return 'null';
    if (req.kind === 'pilotConfig') {
      return JSON.stringify({
        root: '', shared: true, executor: 'CANONICAL_READ_ONLY',
        settings: { enabled: true, commands: ['members.self.update', 'members.profile.correct', 'members.onboarding.complete'], policyIds: ['FAST_MEMBER_ROLE', sp.policyId], jobs: [] }
      });
    }
    if (req.kind === 'auditClock') return JSON.stringify(now + 100);
    if (req.kind === 'get') {
      const v = docs[req.path];
      return JSON.stringify(v === undefined ? null : encode(v));
    }
    if (req.kind === 'getAll') {
      return JSON.stringify(req.paths.map(p => docs[p] === undefined ? null : encode(docs[p])));
    }
    if (req.kind === 'write') {
      const decoded = req.mode === 'delete' ? null : decode(req.data);
      if (req.mode === 'delete') delete docs[req.path];
      else docs[req.path] = decoded;
      writes.push({ path: req.path, mode: req.mode, data: req.data, decoded });
      return JSON.stringify({ ok: true });
    }
    if (req.kind === 'query') return JSON.stringify([]);
    throw new Error('UNEXPECTED_IO_' + req.kind);
  };
  const domain = createDomain(io);
  domain.run('(x)=>nodeIdentity(x)', { uid: 'CF_ADMIN', expiresAt: now + 60000 });
  return { docs, now, writes, domain };
}

test('3-tier cadastral completeness: essential vs complementary opt-out vs facultative independence', () => {
  const { docs, now, domain } = createHarness();
  const res = JSON.parse(domain.run(`() => {
    const P = f4MemberProfileContract_();
    const ident = { givenNames: 'Ana', familyNames: 'Costa' };
    const course = { id: 'AGRONOMIA_UFMT_SINOP', rgaRequired: true };
    const essentialOnly = P.computeCompleteness(ident, {
      contactEmail: 'ana@example.invalid', phone: '+5566999990000', courseId: 'AGRONOMIA_UFMT_SINOP', entrySemester: '2024/1'
    }, '12345678901', '202411801001', course);
    const declinedComp = P.computeCompleteness(ident, {
      contactEmail: 'ana@example.invalid', phone: '+5566999990000', courseId: 'AGRONOMIA_UFMT_SINOP', entrySemester: '2024/1',
      declinedComplementary: ['sex', 'birthDate', 'birthplace']
    }, '12345678901', '202411801001', course);
    const partial = P.computeCompleteness(ident, { contactEmail: 'ana@example.invalid' }, '', '', course);
    return { essentialOnly, declinedComp, partial };
  }`, {}));

  assert.equal(res.essentialOnly.status, 'VALID_COMPLEMENTARY_PENDING');
  assert.deepEqual(res.essentialOnly.essentialMissing, []);
  assert.deepEqual(res.essentialOnly.complementaryMissing, ['sex', 'birthDate', 'birthplace']);
  assert.equal(res.declinedComp.status, 'COMPLETE');
  assert.deepEqual(res.partial.status, 'ESSENTIAL_PENDING');
  assert.ok(res.partial.essentialMissing.includes('cpf'));
  assert.ok(res.partial.essentialMissing.includes('entrySemester'));
  assert.ok(res.partial.essentialMissing.includes('phone'));

  // Enrollment contract accepts registration without demographics or with opted-out complementary
  const enroll = JSON.parse(domain.run(`() => f4MemberEnrollmentContract_().profile({
    cpf: '52998224725',
    courseId: 'AGRONOMIA_UFMT_SINOP',
    entrySemester: '2026/1',
    declinedComplementary: ['sex', 'birthDate'],
    birthplace: { countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909' },
    socialName: 'Caio Luz',
    nickname: 'Caio',
    academicHistory: 'Monitoria em Fitotecnia (2025).'
  }, '2026-12-14')`, {}));
  assert.equal(enroll.countryCode, 'BR');
  assert.equal(enroll.city, 'Sinop');
  assert.equal(enroll.socialName, 'Caio Luz');
  assert.equal(enroll.academicHistory, 'Monitoria em Fitotecnia (2025).');
  assert.deepEqual(enroll.declinedComplementary, ['birthDate', 'sex']);
});

test('f4MemberProfileContract_: SELF patch with socialName, birthplace flat sync, 1-click phone confirm, and atomic fieldMask invariant', () => {
  const { docs, domain } = createHarness();
  const res = JSON.parse(domain.run(`() => {
    const P = f4MemberProfileContract_();
    const patch = P.patch({
      socialName: 'Caio Luz',
      nickname: 'Luz',
      birthplace: { countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909' },
      phoneConfirmationStatus: 'CONFIRMED',
      declinedComplementary: ['sex', 'birthDate'],
      academicHistory: 'Pesquisa em Solos'
    }, true, '2026-12-14');
    return { patchKeys: Object.keys(patch).sort(), patch };
  }`, {}));

  // CRITICAL invariant: P.patch() keys strictly match requested SELF keys (no unrequested flat leakage breaking fieldMask)
  assert.deepEqual(res.patchKeys, ['academicHistory', 'birthplace', 'declinedComplementary', 'nickname', 'phoneConfirmationStatus', 'socialName']);
  assert.equal(res.patch.socialName, 'Caio Luz');
  assert.equal(res.patch.birthplace.municipalityCode, '5107909');
});

test('socialName masking prevents civil name leakage in attendance, frequency, and presentation compat DTOs', () => {
  const { docs, now, domain } = createHarness();
  docs['memberIdentities/PES-000001'] = {
    ...docs['memberIdentities/PES-000001'],
    givenNames: 'Lucas Civil',
    familyNames: 'Silva',
    displayName: 'Lucas Civil Silva'
  };
  docs['memberPrivateProfiles/PES-000001'] = {
    ...docs['memberPrivateProfiles/PES-000001'],
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    socialName: 'Samira Luz',
    preferredName: 'Lucas Pref'
  };
  docs['memberPortalProfiles/PES-000001'] = {
    ...docs['memberPortalProfiles/PES-000001'],
    sourceRevision: docs['memberAggregateHeads/PES-000001'].revision,
    displayLabel: 'Lucas Civil Silva',
    socialName: 'Samira Luz',
    preferredName: 'Lucas Pref'
  };
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'] = {
    ...docs['memberAuthzPolicies/FAST_MEMBER_ROLE'],
    capabilities: ['PEOPLE_DIRECTORY_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: ['memberIdentities/PES-000001'], commandScopes: [] },
    fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state'] }
  };
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1',
    id: 'portal',
    revision: 1,
    approvalRef: 'SYN_APP',
    enabled: true,
    commands: ['members.self.update'],
    policyIds: ['FAST_MEMBER_ROLE', docs['memberAuthorityControl/MEMBERS'].selfReadPolicy.policyId]
  };

  const out = JSON.parse(domain.run(`() => {
    const own = f4MemberOwnReader_().read(p => { const raw = nodeWire({ kind: 'get', path: p }); return raw === null ? undefined : codec.decode(raw); }, { uid: 'CF_ADMIN', expiresAt: ${now} + 60000 }, { view: 'profile' }, ${now});
    const dir = f4PeopleDirectory_({ config: nodeConfig, identity: nodeActor, clock: () => ${now} }).read({ route: '/admin/pessoas', params: { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 10 } });
    const dirCivilSearch = f4PeopleDirectory_({ config: nodeConfig, identity: nodeActor, clock: () => ${now} }).read({ route: '/admin/pessoas', params: { query: 'Lucas', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 10 } });
    const view = f4MemberNames_().present(
      { givenNames: 'Lucas Civil', familyNames: 'Silva', displayName: 'Lucas Civil Silva' },
      { socialName: 'Samira Luz', nickname: 'Lulu' }
    );
    return { ownSocial: own.data.socialName, ownPref: own.data.preferredName, dirRow: dir.data.items[0], dirCivilHits: dirCivilSearch.data.items.length, view };
  }`, {}));

  assert.equal(out.ownSocial, 'Samira Luz');
  assert.equal(out.ownPref, 'Lucas Pref');
  assert.equal(out.dirRow.displayLabel, 'Samira Luz');
  assert.equal(out.dirRow.everydayName, 'Samira Luz');
  assert.equal(Object.hasOwn(out.dirRow, 'givenNames'), false);
  assert.equal(out.dirCivilHits, 0);
  assert.equal(out.view.everydayName, 'Samira Luz');
  assert.equal(out.view.socialName, 'Samira Luz');
});

test('Correction reader CPF reveal shares rate-limit/audit controls and blocks RH on DA-only purpose', () => {
  const { docs, now, writes, domain } = createHarness();
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_RECURSOS_HUMANOS';
  docs['memberFunctions/VIG-001'].scopeKey = 'RECURSOS_HUMANOS';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'] = {
    ...docs['memberAuthzPolicies/FAST_MEMBER_ROLE'],
    capabilities: ['MEMBERS_PROFILE_CORRECT', 'PEOPLE_CADASTRAL_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
    targets: { ownPerson: false, allowedTargetScopes: ['RECURSOS_HUMANOS'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: ['memberIdentities/PES-000001'], commandScopes: ['PROFILE_CORRECTION', 'PEOPLE_CADASTRAL_CURRENT_MEMBERS'] },
    fieldMasks: { MEMBERS_PROFILE_CORRECT: ['cpf', 'entrySemester'], PEOPLE_CADASTRAL_READ: ['displayName', 'cpfMasked', 'cpfReveal'] }
  };
  docs['memberAuthzPolicies/POL_SELF_OWN'] = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  docs['memberProfileCorrections/' + 'a'.repeat(32)] = {
    schemaVersion: 'member-profile-correction-v1',
    id: 'a'.repeat(32),
    revision: 1,
    personId: 'PES-000001',
    field: 'cpf',
    previousValue: '11122233344',
    proposedValue: '52998224725',
    baseValueHash: JSON.parse(domain.run(`() => f4Core_().hash('11122233344')`, {})),
    status: 'PENDENTE',
    createdAt: now,
    updatedAt: now,
    history: [{ operationId: 'b'.repeat(32), actorUid: 'CF_ADMIN', action: 'SUBMIT', at: now, reason: 'Correcao de CPF' }]
  };
  docs['memberProfileCorrectionIndexes/PES-000001'] = {
    schemaVersion: 'member-profile-corrections-index-v1',
    id: 'PES-000001',
    revision: 1,
    requestIds: ['a'.repeat(32)],
    activeByField: { cpf: 'a'.repeat(32) }
  };
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1',
    id: 'portal',
    revision: 1,
    approvalRef: 'SYN_APP',
    enabled: true,
    commands: ['members.profile.correct', 'members.self.update'],
    policyIds: ['FAST_MEMBER_ROLE']
  };

  // Without purpose -> fails COMMAND_PAYLOAD_INVALID
  assert.throws(() => domain.run(`() => f4MemberProfileCorrectionReader_({ config: nodeConfig, identity: nodeActor, clock: () => ${now} }).read({
    route: '/admin/correcoes-cadastrais/detalhe', params: { idSolicitacao: '${'a'.repeat(32)}', revelarDados: true }
  })`, {}), /COMMAND_PAYLOAD_INVALID/);

  // RH with DA-only purpose -> fails AUTHORIZATION_DENIED
  assert.throws(() => domain.run(`() => f4MemberProfileCorrectionReader_({ config: nodeConfig, identity: nodeActor, clock: () => ${now} }).read({
    route: '/admin/correcoes-cadastrais/detalhe', params: { idSolicitacao: '${'a'.repeat(32)}', revelarDados: true, purpose: 'DOCUMENT_AND_CERTIFICATE_ISSUANCE' }
  })`, {}), /AUTHORIZATION_DENIED/);

  // RH with common purpose -> succeeds and writes atomic audit + counter passing validateWrites
  writes.length = 0;
  const ok = JSON.parse(domain.run(`() => f4MemberProfileCorrectionReader_({ config: nodeConfig, identity: nodeActor, clock: () => ${now} }).read({
    route: '/admin/correcoes-cadastrais/detalhe', params: { idSolicitacao: '${'a'.repeat(32)}', revelarDados: true, purpose: 'CADASTRAL_REGULARIZATION' }
  })`, {}));
  assert.equal(ok.data.dadosRevelados, true);
  assert.equal(ok.data.valorSolicitado, '52998224725');
  assert.equal(writes.length, 2);
  validateWrites(
    { writes: writes.map(w => ({ path: w.path, mode: w.mode, data: w.data })) },
    { route: '/admin/correcoes-cadastrais/detalhe', params: { idSolicitacao: 'a'.repeat(32), revelarDados: true, purpose: 'CADASTRAL_REGULARIZATION' } },
    'CF_ADMIN'
  );

  // Verify assessor / non-DA-RH role is denied CPF reveal even with a valid purpose (rejected by policy contract or reader gate)
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'ASSESSOR_ADMINISTRATIVO_1';
  docs['memberRoleCatalog/CARGO-001'].group = 'ASSESSORIA';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].actorSelector.roleKey = 'ASSESSOR_ADMINISTRATIVO_1';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].actorSelector.group = 'ASSESSORIA';
  assert.throws(() => domain.run(`() => f4MemberProfileCorrectionReader_({ config: nodeConfig, identity: nodeActor, clock: () => ${now} }).read({
    route: '/admin/correcoes-cadastrais/detalhe', params: { idSolicitacao: '${'a'.repeat(32)}', revelarDados: true, purpose: 'CADASTRAL_REGULARIZATION' }
  })`, {}), /CAPABILITY_REQUIRED|M13_AUTHZ_DENIED/);
});

test('Review fixes: readerQuery allows memberCourseCatalog, foreign subdivision persists, stale portal projection still masks socialName, and PEOPLE_DIRECTORY_READ cannot write courses', () => {
  const { readerQuery } = require('../src/reader-query.cjs');
  const fakeDb = {
    collection(col) {
      const state = { col, order: [], limitVal: null };
      const q = {
        orderBy(f, d) { state.order.push([f, d]); return q; },
        limit(n) { state.limitVal = n; return q; },
        getState() { return state; }
      };
      return q;
    }
  };
  const q = readerQuery(fakeDb, {
    collection: 'memberCourseCatalog',
    filters: [],
    limit: 100,
    order: [{ field: '__name__', direction: 'ASCENDING' }]
  }, decode);
  assert.equal(q.getState().limitVal, 100);

  const { docs, domain, now } = createHarness();
  const pid = docs['memberAuthBindings/CF_ADMIN'].idPessoa;
  const headRev = (docs['memberAggregateHeads/' + pid] && docs['memberAggregateHeads/' + pid].revision) || 1;
  docs['memberPrivateProfiles/' + pid] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: pid,
    idPessoa: pid,
    revision: headRev,
    origin: 'M13_COMMAND',
    contactEmail: 'member@example.invalid',
    academicReference: '202411801001',
    socialName: 'Luna Clara Silva',
    birthplace: {
      countryCode: 'PT',
      stateCode: 'PT-11',
      subdivisionName: 'Lisboa',
      municipalityCode: null,
      municipalityName: 'Lisboa',
      regionCode: null,
      isCustom: false
    },
    countryCode: 'PT',
    stateCode: 'PT-11',
    city: 'Lisboa'
  };
  docs['memberPortalProfiles/' + pid] = {
    schemaVersion: 'member-portal-profile-v1',
    idPessoa: pid,
    sourceRevision: headRev + 999, // Stale mismatch vs head revision
    socialName: 'Luna Clara Silva',
    everydayName: 'Luna Silva',
    greetingName: 'Luna'
  };
  // Ensure profile validation allows foreign subdivision PT-11
  const profValid = JSON.parse(domain.run(`(doc) => f4MemberProfileContract_().validate(doc)`, docs['memberPrivateProfiles/' + pid]));
  assert.equal(profValid.stateCode, 'PT-11');

  // Ensure stale memberPortalProfiles does NOT leak civil displayName in people directory
  docs['memberIdentities/' + pid].displayName = 'Civil Secreto Rodrigues';
  docs['memberIdentities/' + pid].givenNames = 'Civil Secreto';
  docs['memberIdentities/' + pid].familyNames = 'Rodrigues';
  docs['memberIdentities/' + pid].institutionalCode = 'GEAPA-000010';
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].proofKind = 'ROLE';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].actorSelector = {
    kind: 'ROLE',
    roleKey: 'DIRETOR_ADMINISTRATIVO',
    group: 'DIRETORIA',
    actorScope: 'ADMINISTRACAO'
  };
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].capabilities = ['PEOPLE_DIRECTORY_READ'];
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].fieldMasks = {
    PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history']
  };
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].targets.ownPerson = false;
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].targets.allowedPersons = [pid];
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'].targets.allowedResources = ['memberIdentities/' + pid, 'memberCurrentStates/' + pid];
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1',
    id: 'portal',
    revision: 1,
    approvalRef: 'SYN_APP',
    enabled: true,
    commands: ['members.self.update'],
    policyIds: ['FAST_MEMBER_ROLE']
  };
  const dirOut = JSON.parse(domain.run(`() => f4PeopleDirectory_({ config: nodeConfig, identity: nodeActor, clock: () => ${now} }).read({
    route: '/admin/pessoas', params: { query: '', category: '', state: '', role: '', order: 'name-asc', page: 1, pageSize: 25 }
  })`, {}));
  const dirItem = dirOut.data.items.find(x => x.idPessoa === pid);
  assert.ok(dirItem);
  assert.equal(dirItem.displayLabel, 'Luna Clara Silva');
  assert.equal(dirItem.givenNames, undefined);

  // Read-only PEOPLE_DIRECTORY_READ policy must be denied manageCourses capability
  const courseAccess = JSON.parse(domain.run(`() => f4MemberCourseCatalogCommands_().permissionsSummary(p => f4Firestore_().connect(nodeConfig).get(p), nodeConfig, nodeActor, ${now})`, {}));
  assert.equal(courseAccess.canManageCourses, false);
});

test('Documentary-only course identification persists academicContext across PRE_REGISTER, E.validate, SAVE, and COMPLETE', () => {
  const { docs, domain, now } = createHarness();
  const docCourseId = 'DOC_COURSE_IFMT_SORRISO';
  docs['memberCourseCatalog/' + docCourseId] = {
    schemaVersion: 'member-course-v1',
    id: docCourseId,
    revision: 1,
    name: 'Agronomia IFMT Sorriso',
    shortName: 'Agro IFMT',
    institution: 'IFMT',
    campus: 'Sorriso',
    academicUnit: 'IFMT Sorriso',
    level: 'GRADUACAO',
    patterns: [],
    supportsDocumentaryIdentification: true,
    active: true,
    eligibleForIngress: true,
    isPrimaryAffiliation: false,
    applicableFrom: null,
    applicableTo: null,
    notes: ''
  };
  docs['memberCourseCatalog/AGRONOMIA_UFMT_SINOP'] = {
    schemaVersion: 'member-course-v1',
    id: 'AGRONOMIA_UFMT_SINOP',
    revision: 1,
    name: 'Agronomia - UFMT Sinop',
    shortName: 'Agronomia',
    institution: 'UFMT',
    campus: 'Sinop',
    academicUnit: 'ICAA',
    level: 'GRADUACAO',
    patterns: [{ id: 'PAT_801', mask: '######801###', institution: 'UFMT', campus: 'Sinop', active: true }],
    supportsDocumentaryIdentification: false,
    active: true,
    eligibleForIngress: true,
    isPrimaryAffiliation: true,
    applicableFrom: null,
    applicableTo: null,
    notes: ''
  };
  docs['institutionalCourseIndex/current'] = {
    schemaVersion: 'institutional-course-index-v1',
    id: 'current',
    revision: 1,
    courseIds: ['AGRONOMIA_UFMT_SINOP', docCourseId],
    patternsByCourse: { AGRONOMIA_UFMT_SINOP: ['######801###'] }
  };
  docs['memberOperationalConfig/registration'] = {
    schemaVersion: 'member-registration-policy-v1',
    id: 'registration',
    revision: 1,
    enabled: true,
    stagedEnrollment: true,
    invitationLifetimeHours: 72,
    courseIds: ['AGRONOMIA_UFMT_SINOP', docCourseId],
    interestAxisIds: [],
    documentaryInstitutions: ['IFMT'],
    fallbackToLegacyNoCourseCode: false
  };
  const preRes = JSON.parse(domain.run(`() => {
    const E = f4MemberEnrollmentContract_();
    const enr = E.create({
      id: '${'c'.repeat(32)}',
      personId: 'PES-DOC-001',
      registration: E.quick({ fullName: 'Lucas Martins Silva', email: 'lucas.doc@example.invalid', rga: 'IFMT998877', phone: '+5566999887766' }),
      approval: null,
      actorUid: 'CF_ADMIN',
      now: ${now},
      expiresAt: ${now + 3600000}
    });
    const get = (p) => f4Firestore_().connect(nodeConfig).get(p);
    const policy = get('memberOperationalConfig/registration');
    const today = '2026-12-14';
    const inspected = f4MemberRga_().inspect(get, enr.registration.rga, {
      policy, date: today, institution: 'IFMT', campus: 'Sorriso',
      identificationMethod: 'DOCUMENT_DECLARATION', referenceCourseId: '${docCourseId}', documentaryReference: 'DECL-MAT-2026-009'
    });
    enr.profile.courseId = '${docCourseId}';
    enr.academicContext = {
      institution: 'IFMT',
      campus: 'Sorriso',
      identificationMethod: 'DOCUMENT_DECLARATION',
      documentaryReference: 'DECL-MAT-2026-009'
    };
    E.validate(enr);
    const hasDoc = enr.academicContext?.identificationMethod === 'DOCUMENT_DECLARATION' &&
      typeof enr.academicContext?.documentaryReference === 'string' &&
      enr.academicContext.documentaryReference.trim().length >= 4;
    // Without academicContext, inspect falls back and rejects unmatched RGA when documentary fallback is disabled
    const noDocInspected = f4MemberRga_().inspect(get, enr.registration.rga, { policy, date: today, institution: 'IFMT', campus: 'Sorriso' });
    const noDocNumeric = f4MemberRga_().inspect(get, '202611999001', { policy, date: today, institution: 'IFMT', campus: 'Sorriso' });
    return { inspected, validatedRev: enr.revision, academicContext: enr.academicContext, hasDoc, noDocClassification: noDocInspected.classification, noDocNumericClassification: noDocNumeric.classification };
  }`, {}));

  assert.equal(preRes.inspected.classification, 'ELIGIBLE');
  assert.equal(preRes.hasDoc, true);
  assert.equal(preRes.academicContext.identificationMethod, 'DOCUMENT_DECLARATION');
  assert.equal(preRes.academicContext.documentaryReference, 'DECL-MAT-2026-009');
  assert.equal(preRes.noDocClassification, 'UNKNOWN_COURSE');
  assert.equal(preRes.noDocNumericClassification, 'UNKNOWN_COURSE');

  // Verify E.validate rejects invalid documentary discriminator or short reference
  assert.throws(() => domain.run(`() => {
    const E = f4MemberEnrollmentContract_();
    const enr = E.create({
      id: '${'d'.repeat(32)}',
      personId: 'PES-DOC-002',
      registration: E.quick({ fullName: 'Ana Paula Souza', email: 'ana.doc@example.invalid', rga: 'IFMT998878', phone: '+5566999887755' }),
      approval: null,
      actorUid: 'CF_ADMIN',
      now: ${now},
      expiresAt: ${now + 3600000}
    });
    enr.academicContext = { institution: 'IFMT', campus: 'Sorriso', identificationMethod: 'DOCUMENTARY', documentaryReference: 'DECL-MAT-2026-009' };
    E.validate(enr);
  }`, {}), /SCHEMA_INVALID/);
});

test('planMutation M13 allows derived memberPrivateProfiles fields while blocking tampered values with M13_AUTHZ_DENIED', () => {
  const { docs: baseDocs, now } = createHarness();
  const docs = { ...baseDocs };
  const touched = new Set();
  const domain = createDomain((msg) => {
    const req = JSON.parse(msg);
    if (req.kind === 'guard') return 'null';
    if (req.kind === 'inspect') {
      return JSON.stringify({
        environment: 'SYNTHETIC_LOCAL',
        projectId: 'demo-geapa-functions-local',
        database: '(default)',
        readSet: [...touched].map((p) => ({ path: p, exists: docs[p] !== undefined, updateTime: null, revision: docs[p]?.revision ?? docs[p]?.sourceRevision ?? null }))
      });
    }
    if (req.kind === 'preview') return JSON.stringify({ transaction: 'NODE_SDK', writes: (req.effects || []).map((w) => ({ update: { name: w.path, fields: {} } })) });
    if (req.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'CANONICAL_READ_ONLY', settings: { enabled: true, commands: ['members.self.update', 'members.profile.correct'], policyIds: ['FAST_MEMBER_ROLE', docs['memberAuthorityControl/MEMBERS'].selfReadPolicy.policyId], jobs: [] } });
    if (req.kind === 'auditClock') return JSON.stringify(now + 100);
    if (req.kind === 'get') {
      touched.add(req.path);
      return JSON.stringify(docs[req.path] === undefined ? null : encode(docs[req.path]));
    }
    if (req.kind === 'getAll') {
      req.paths.forEach((p) => touched.add(p));
      return JSON.stringify(req.paths.map((p) => (docs[p] === undefined ? null : encode(docs[p]))));
    }
    if (req.kind === 'write') {
      const decoded = req.mode === 'delete' ? null : decode(req.data);
      if (req.mode === 'delete') delete docs[req.path];
      else docs[req.path] = decoded;
      return JSON.stringify({ ok: true });
    }
    if (req.kind === 'query') return JSON.stringify([]);
    throw new Error('UNEXPECTED_IO_' + req.kind);
  });
  domain.run('(x)=>nodeIdentity(x)', { uid: 'CF_ADMIN', expiresAt: now + 60000 });
  const pid = 'PES-000001';
  const uid = 'CF_ADMIN';
  docs['memberPrivateProfiles/' + pid] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: pid,
    idPessoa: pid,
    revision: 1,
    origin: 'SYNTHETIC_M1',
    contactEmail: 'ana@example.invalid',
    academicReference: '202411801001',
    phone: '+5566999887766',
    phoneConfirmationStatus: 'HISTORICAL_UNCONFIRMED',
    sex: '',
    birthDate: '',
    countryCode: '',
    stateCode: '',
    city: '',
    municipalityCode: '',
    birthplace: null,
    declinedComplementary: ['sex'],
    socialName: ''
  };
  if (!docs['memberAggregateHeads/' + pid].paths.includes('memberPrivateProfiles/' + pid)) {
    docs['memberAggregateHeads/' + pid].paths.push('memberPrivateProfiles/' + pid);
  }
  const sp = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  docs['memberAuthzPolicies/' + sp.policyId] = {
    ...docs['memberAuthzPolicies/' + sp.policyId],
    capabilities: ['MEMBERS_SELF_UPDATE'],
    fieldMasks: {
      MEMBERS_SELF_UPDATE: ['socialName', 'sex', 'birthplace', 'phone', 'phoneConfirmationStatus', 'stateCode', 'city', 'municipalityCode', 'declinedComplementary']
    }
  };
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  docs['memberAuthzPolicies/FAST_MEMBER_ROLE'] = {
    ...docs['memberAuthzPolicies/FAST_MEMBER_ROLE'],
    capabilities: ['MEMBERS_PROFILE_CORRECT'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['ADMINISTRACAO'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: [pid],
      allowedResources: ['memberPrivateProfiles/' + pid],
      commandScopes: ['PROFILE_CORRECTION']
    },
    fieldMasks: {
      MEMBERS_PROFILE_CORRECT: ['entrySemester', 'phone']
    }
  };
  docs['memberEvidenceAttestations/EV_001'] = {
    schemaVersion: 'member-evidence-attestation-v13',
    id: 'EV_001',
    revision: 1,
    active: true,
    kind: 'CADASTRAL_EVIDENCE',
    holderId: pid,
    linkId: null,
    targetResourceIds: ['memberPrivateProfiles/' + pid],
    effect: 'PROFILE_CORRECTION',
    effectiveDate: '2026-12-14',
    issuerRef: 'ADM_001',
    approvalRef: 'APP_001',
    contentHash: 'a'.repeat(64),
    verifiedAt: sp.issuedAt,
    expiresAt: sp.expiresAt
  };

  // Contract patch preserves explicit flat geo fields while omitting unrequested countryCode
  const patchOut = JSON.parse(domain.run(`() => {
    const p = f4MemberProfileContract_().patch({
      socialName: 'Luna Sintética',
      sex: 'Feminino',
      birthplace: { countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909' },
      stateCode: 'MT',
      city: 'Sinop',
      municipalityCode: '5107909'
    }, true, '2026-12-14');
    return Object.keys(p).sort();
  }`, {}));
  assert.deepEqual(patchOut, ['birthplace', 'city', 'municipalityCode', 'sex', 'socialName', 'stateCode']);

  const runPlan = (kind, cap, sourceId, fnId, actorScope, fieldMask, mutatedData) => {
    touched.clear();
    return domain.run(`(inp) => {
    const F = f4Firestore_(), P = f4MemberMutationPlan_(), K = f4MemberAuthzContracts_();
    const db = F.connect(nodeConfig);
    return db.transaction(tx => {
      const get = p => tx.get(p).data();
      const head = get('memberAggregateHeads/${pid}');
      const ctrl = get('memberAuthorityControl/MEMBERS');
      const sub = get('memberAuthzSubjects/${pid}');
      const bnd = get('memberAuthBindings/${uid}');
      const authDoc = get('memberAuthzPolicies/' + inp.sourceId);
      const req = {
        schemaVersion: 'member-authz-request-v13',
        uid: '${uid}',
        kind: inp.kind,
        capability: inp.cap,
        sourceId: inp.sourceId,
        functionId: inp.fnId,
        actorScope: inp.actorScope,
        expected: {
          authorityEpoch: ctrl.epoch,
          policyEpoch: ctrl.policyEpoch,
          readAuthzEpoch: ctrl.readAuthzEpoch,
          subjectEpoch: sub.authzEpoch,
          bindingVersion: bnd.bindingVersion,
          personRevision: head.revision,
          authorizationRevision: authDoc.revision
        },
        tokenExpiresAt: authDoc.expiresAt,
        admissionExpiresAt: authDoc.expiresAt,
        target: {
          personId: '${pid}',
          scopeKey: inp.actorScope,
          boardId: null,
          roleKey: null,
          resources: ['memberPrivateProfiles/${pid}'],
          caseId: inp.kind === 'ROLE' ? 'CORR_001' : null,
          purpose: inp.kind === 'ROLE' ? 'PROFILE_CORRECTION' : null,
          fieldMask: inp.fieldMask,
          linkId: null,
          effect: inp.kind === 'ROLE' ? 'PROFILE_CORRECTION' : null,
          effectiveDate: inp.kind === 'ROLE' ? '2026-12-14' : null
        },
        evidenceRefs: inp.kind === 'ROLE' ? ['EV_001'] : []
      };
      const proof = f4MemberAuthz_().authorize(get, req, ${now + 50}).proof;
      return P.planMutation(tx, {
        id: '${pid}',
        expected: head.revision,
        changes: [{ path: 'memberPrivateProfiles/${pid}', expectedRevision: 1, data: inp.mutatedData }],
        now: ${now + 50},
        boardExpected: {},
        mode: 'M13',
        authorization: { request: req, proof },
        deadline: ${now + 60000}
      }).kind;
    });
  }`, { kind, cap, sourceId, fnId, actorScope, fieldMask, mutatedData });
  };

  const base = { ...docs['memberPrivateProfiles/' + pid], revision: 2 };
  // Positive 1: birthplace + sex with derived countryCode/stateCode/municipalityCode/city & auto-pruned declinedComplementary
  const bpBr = JSON.parse(domain.run(`() => f4MemberGeo_().normalizeBirthplace({ countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909' })`, {}));
  assert.equal(JSON.parse(runPlan('SELF', 'MEMBERS_SELF_UPDATE', sp.policyId, null, null, ['birthplace', 'sex', 'socialName'], {
    ...base,
    socialName: 'Luna Sintética',
    sex: 'Feminino',
    birthplace: bpBr,
    countryCode: 'BR',
    stateCode: 'MT',
    municipalityCode: '5107909',
    city: 'Sinop',
    declinedComplementary: []
  })), 'TP');

  // Positive 2: foreign PT-11 birthplace synced flat fields
  const bpPt = JSON.parse(domain.run(`() => f4MemberGeo_().normalizeBirthplace({ countryCode: 'PT', stateCode: 'PT-11', municipalityName: 'Lisboa' })`, {}));
  assert.equal(JSON.parse(runPlan('SELF', 'MEMBERS_SELF_UPDATE', sp.policyId, null, null, ['birthplace'], {
    ...base,
    birthplace: bpPt,
    countryCode: 'PT',
    stateCode: 'PT-11',
    municipalityCode: '',
    city: 'Lisboa'
  })), 'TP');

  // Positive 3: 1-click phone confirm deriving phoneConfirmedAt === now
  assert.equal(JSON.parse(runPlan('SELF', 'MEMBERS_SELF_UPDATE', sp.policyId, null, null, ['phoneConfirmationStatus'], {
    ...base,
    phoneConfirmationStatus: 'CONFIRMED',
    phoneConfirmedAt: now + 50
  })), 'TP');

  // Positive 4: entrySemester correction deriving entrySemesterSource === 'DECLARED'
  assert.equal(JSON.parse(runPlan('ROLE', 'MEMBERS_PROFILE_CORRECT', 'FAST_MEMBER_ROLE', 'VIG-001', 'ADMINISTRACAO', ['entrySemester'], {
    ...base,
    entrySemester: '2025/1',
    entrySemesterSource: 'DECLARED'
  })), 'TP');

  // Negative 1: tampered countryCode mismatched with birthplace -> M13_AUTHZ_DENIED
  assert.throws(() => runPlan('SELF', 'MEMBERS_SELF_UPDATE', sp.policyId, null, null, ['birthplace'], {
    ...base,
    birthplace: bpBr,
    countryCode: 'AR',
    stateCode: 'MT',
    municipalityCode: '5107909',
    city: 'Sinop'
  }), /M13_AUTHZ_DENIED/);

  // Negative 2: tampered phoneConfirmedAt !== x.now -> M13_AUTHZ_DENIED
  assert.throws(() => runPlan('SELF', 'MEMBERS_SELF_UPDATE', sp.policyId, null, null, ['phoneConfirmationStatus'], {
    ...base,
    phoneConfirmationStatus: 'CONFIRMED',
    phoneConfirmedAt: now + 999
  }), /M13_AUTHZ_DENIED/);

  // Negative 3: entrySemesterSource without entrySemester in fieldMask -> M13_AUTHZ_DENIED
  assert.throws(() => runPlan('ROLE', 'MEMBERS_PROFILE_CORRECT', 'FAST_MEMBER_ROLE', 'VIG-001', 'ADMINISTRACAO', ['phone'], {
    ...base,
    phone: '+5566999887700',
    phoneConfirmationStatus: 'CONFIRMED',
    phoneConfirmedAt: now + 50,
    entrySemesterSource: 'DECLARED'
  }), /M13_AUTHZ_DENIED/);

  // Negative 4: unrequested declinedComplementary addition -> M13_AUTHZ_DENIED
  assert.throws(() => runPlan('SELF', 'MEMBERS_SELF_UPDATE', sp.policyId, null, null, ['sex'], {
    ...base,
    sex: 'Feminino',
    declinedComplementary: ['birthDate']
  }), /M13_AUTHZ_DENIED/);
});

test('Stage 2B-2D closure adjustments: demographic gate, enriched course, legacy geo, socialName suppression & President catalog competencies', async () => {
  const { Timestamp } = require('firebase-admin/firestore');
  const { f4PeopleCadastralReader_Test, makeAuth, ORIGIN, appCheck } = (() => {
    const mod = require('../src/member-course-catalog.cjs');
    return {
      mod,
      makeAuth: (uid, now) => ({
        verifyIdToken: async (_t, revoked) => {
          assert.equal(revoked, true);
          return { uid, sub: uid, email: uid.toLowerCase() + '@example.invalid', email_verified: true, aud: 'demo-geapa-functions-local', iss: 'https://securetoken.google.com/demo-geapa-functions-local', iat: Math.floor(now / 1000), exp: Math.floor(now / 1000) + 3600, auth_time: Math.floor(now / 1000) };
        }
      }),
      ORIGIN: 'https://geapa-convergencia-dev.web.app',
      appCheck: { verifyToken: async () => ({ appId: 'SYN_APP' }) }
    };
  })();

  const { docs: baseDocs, now } = createHarness();
  const docs = { ...baseDocs };
  const domain = createDomain(raw => {
    const req = JSON.parse(raw);
    if (req.kind === 'guard') return 'null';
    if (req.kind === 'inspect') {
      return JSON.stringify({ environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-functions-local', database: '(default)', readSet: [] });
    }
    if (req.kind === 'pilotConfig') {
      return JSON.stringify({ root: '', shared: true, executor: 'CANONICAL_READ_ONLY', settings: { enabled: true, commands: ['members.self.update'], policyIds: ['POL_DA_CADASTRAL', 'POL_RH_CADASTRAL', 'POL_PRES_CAT', 'POL_VICE_CAT'] } });
    }
    if (req.kind === 'get') return JSON.stringify(docs[req.path] ? encode(docs[req.path]) : null);
    if (req.kind === 'getAll') return JSON.stringify(req.paths.map(p => (docs[p] ? encode(docs[p]) : null)));
    if (req.kind === 'query') {
      const col = req.plan.collection;
      const rows = Object.entries(docs)
        .filter(([p]) => p.startsWith(col + '/'))
        .map(([path, data]) => ({ path, data }));
      return JSON.stringify(rows.map(r => ({ path: r.path, data: encode(r.data) })));
    }
    return 'null';
  });

  // 1. Geo syncFlatFields includes birthCity & projectForCadastral preserves flat codes on legacy birthCity
  const bpBr = JSON.parse(domain.run(`() => f4MemberGeo_().normalizeBirthplace({ countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909' })`, {}));
  const synced = JSON.parse(domain.run(`(bp) => f4MemberGeo_().syncFlatFields(bp)`, bpBr));
  assert.equal(synced.birthCity, 'Sinop');
  assert.equal(synced.city, 'Sinop');
  const legacyProj = JSON.parse(domain.run(`() => f4MemberGeo_().projectForCadastral({ countryCode: 'BR', stateCode: 'MT', birthCity: 'Cuiabá' })`, {}));
  assert.deepEqual(legacyProj, { countryCode: 'BR', stateCode: 'MT', municipalityCode: null, city: 'Cuiabá', legacySource: 'birthCity' });

  // 2. SocialName suppression in f4MemberNames_().everydayLabel + f4PeopleDirectory_ + f4MemberDirectory_ + f4MemberOwnReader_
  docs['memberIdentities/PES-SOC'] = { ...docs['memberIdentities/PES-000001'], idPessoa: 'PES-SOC', displayName: 'Nome Civil Reservado', givenNames: 'Nome', familyNames: 'Civil Reservado', institutionalCode: 'GEAPA-000950' };
  docs['memberPortalProfiles/PES-SOC'] = { schemaVersion: 'member-portal-profile-v1', idPessoa: 'PES-SOC', sourceRevision: 99, displayLabel: 'Nome Civil Reservado', socialName: 'Nome Social Escolhido' };
  const label = JSON.parse(domain.run(`() => f4MemberNames_().everydayLabel(p => nodeTx.get(p).data(), 'PES-SOC', 'Fallback')`, {}));
  assert.equal(label, 'Nome Social Escolhido');

  // 3. PEOPLE_CADASTRAL_READ demographic gate, declinedComplementary, enriched course & PRESIDENTE vs RH catalog competencies
  docs['memberPrivateProfiles/PES-000001'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES-000001', revision: 2, origin: 'M13_COMMAND', idPessoa: 'PES-000001',
    contactEmail: 'admin@example.invalid', academicReference: '', courseId: 'AGRONOMIA_UFMT_SINOP',
    birthDate: '2001-04-12', birthplace: bpBr, countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909', city: 'Sinop', birthCity: 'Sinop',
    declinedComplementary: ['sex']
  };
  docs['memberCourseCatalog/AGRONOMIA_UFMT_SINOP'] = {
    schemaVersion: 'member-course-v1', id: 'AGRONOMIA_UFMT_SINOP', revision: 1, name: 'Agronomia', shortName: 'Agronomia',
    institution: 'UFMT', campus: 'Câmpus Universitário de Sinop', academicUnit: 'ICAA', level: 'GRADUACAO', active: true, eligibleForIngress: true
  };
  const daActor = { uid: 'UID_DA', personId: 'PES-DA', roleId: 'ROLE-DA', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', scope: 'ADMINISTRACAO', fnId: 'VIG-DA' };
  const rhActor = { uid: 'UID_RH', personId: 'PES-RH', roleId: 'ROLE-RH', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', scope: 'RECURSOS_HUMANOS', fnId: 'VIG-RH' };
  const presActor = { uid: 'UID_PRES', personId: 'PES-PRES', roleId: 'ROLE-PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA', scope: 'PRESIDENCIA', fnId: 'VIG-PRES' };
  const viceActor = { uid: 'UID_VICE', personId: 'PES-VICE', roleId: 'ROLE-VICE', roleKey: 'VICE_PRESIDENTE', group: 'DIRETORIA', scope: 'PRESIDENCIA', fnId: 'VIG-VICE' };
  for (const a of [presActor, viceActor]) {
    docs['memberRoleCatalog/' + a.roleId] = { ...docs['memberRoleCatalog/CARGO-001'], id: a.roleId, roleKey: a.roleKey, group: a.group };
    docs['memberIdentities/' + a.personId] = { ...docs['memberIdentities/PES-000001'], idPessoa: a.personId, id: a.personId, displayName: a.roleKey };
    docs['memberPrivateProfiles/' + a.personId] = { schemaVersion: 'm1-memberPrivateProfiles-v2', id: a.personId, revision: 1, origin: 'M13_COMMAND', idPessoa: a.personId, contactEmail: a.uid + '@example.invalid', academicReference: '' };
    docs['memberLinks/LNK-' + a.personId] = { ...docs['memberLinks/VINC-001'], id: 'LNK-' + a.personId, idPessoa: a.personId };
    docs['memberFunctions/' + a.fnId] = { ...docs['memberFunctions/VIG-001'], id: a.fnId, idPessoa: a.personId, idVinculo: 'LNK-' + a.personId, idCargo: a.roleId, scopeKey: a.scope };
    docs['memberAggregateHeads/' + a.personId] = { ...docs['memberAggregateHeads/PES-000001'], id: a.personId, revision: 1, paths: ['memberIdentities/' + a.personId, 'memberPrivateProfiles/' + a.personId, 'memberLinks/LNK-' + a.personId, 'memberFunctions/' + a.fnId] };
    docs['memberCurrentStates/' + a.personId] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: a.personId, sourceRevision: 1 };
    docs['memberAuthBindings/' + a.uid] = { ...docs['memberAuthBindings/CF_ADMIN'], id: a.uid, uid: a.uid, idPessoa: a.personId };
    docs['portalUsers/' + a.uid] = { ...docs['portalUsers/CF_ADMIN'], uid: a.uid, idPessoa: a.personId };
    docs['memberAuthzSubjects/' + a.personId] = { ...docs['memberAuthzSubjects/PES-000001'], idPessoa: a.personId };
  }
  const ts = Timestamp.fromMillis;
  docs['memberAuthzPolicies/POL_PRES_CAT'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_PRES_CAT', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR_2BCD', issuedAt: ts(now - 60000), expiresAt: ts(now + 86400000), proofKind: 'ROLE',
    capabilities: ['INSTITUTIONAL_CONTACT_EDIT'],
    actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
    targets: { ownPerson: false, allowedTargetScopes: ['PRESIDENCIA'], allowedBoards: ['DIR-001'], allowedRoles: ['ROLE-PRES'], allowedPersons: ['PES-PRES'], allowedResources: ['institutionalIdentity/current'] },
    fieldMasks: { INSTITUTIONAL_CONTACT_EDIT: ['courses', 'editorialIdentity'] }
  };
  docs['memberAuthzPolicies/POL_VICE_CAT'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_VICE_CAT', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR_2BCD', issuedAt: ts(now - 60000), expiresAt: ts(now + 86400000), proofKind: 'ROLE',
    capabilities: ['INSTITUTIONAL_CONTACT_EDIT'],
    actorSelector: { kind: 'ROLE', roleKey: 'VICE_PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
    targets: { ownPerson: false, allowedTargetScopes: ['PRESIDENCIA'], allowedBoards: ['DIR-001'], allowedRoles: ['ROLE-VICE'], allowedPersons: ['PES-VICE'], allowedResources: ['institutionalIdentity/current'] },
    fieldMasks: { INSTITUTIONAL_CONTACT_EDIT: ['courses'] }
  };
  docs['memberOperationalConfig/portal'] = { schemaVersion: 'member-operational-portal-v1', enabled: true, approvalRef: 'APR_2BCD', commands: ['members.ingress.execute', 'members.self.update'], policyIds: ['POL_PRES_CAT', 'POL_DA_CADASTRAL', 'POL_RH_CADASTRAL'] };
  docs['institutionalRegistryControl/current'] = { schemaVersion: 'institutional-registry-control-v1', projectId: 'demo-geapa-m04-local', executor: 'CANONICAL_READ_ONLY', commandType: 'institutional.registry.manage', enabled: true, browserEnabled: true, publicationEnabled: false, revision: 1, epoch: 1, startsAt: now - 60000, expiresAt: now + 86400000, appCheck: { mode: 'REQUIRED', appIds: ['SYN'] }, actorUids: ['UID_PRES', 'UID_VICE'], policyIds: ['POL_PRES_CAT', 'POL_VICE_CAT'], boardIds: ['DIR-001'], rateLimit: { windowMs: 3600000, maxAdmissions: 40 } };

  // PRESIDENTE permitted via INSTITUTIONAL_CONTACT_EDIT['courses'] + V-P denied without substitution (PRESIDENTIAL_SUBSTITUTION_REQUIRED)
  const presSummary = JSON.parse(domain.run(`() => f4MemberCourseCatalogCommands_().permissionsSummary(p => nodeTx.get(p).data(), { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }, { uid: 'UID_PRES', expiresAt: ${now + 3600000} }, ${now})`, {}));
  assert.equal(presSummary.canManageCourses, true);
  assert.equal(presSummary.roleKey, 'PRESIDENTE');

  const viceSummaryBlocked = JSON.parse(domain.run(`() => f4MemberCourseCatalogCommands_().permissionsSummary(p => nodeTx.get(p).data(), { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }, { uid: 'UID_VICE', expiresAt: ${now + 3600000} }, ${now})`, {}));
  assert.equal(viceSummaryBlocked.canManageCourses, false);
  assert.equal(viceSummaryBlocked.substitutionRequiredHint, true);

  // RH denied course catalog even with MEMBERS_INGRESS_EXECUTE
  docs['memberRoleCatalog/ROLE-RH'] = { ...docs['memberRoleCatalog/CARGO-001'], id: 'ROLE-RH', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA' };
  docs['memberIdentities/PES-RH'] = { ...docs['memberIdentities/PES-000001'], idPessoa: 'PES-RH', id: 'PES-RH', displayName: 'RH Actor' };
  docs['memberPrivateProfiles/PES-RH'] = { schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES-RH', revision: 1, origin: 'M13_COMMAND', idPessoa: 'PES-RH', contactEmail: 'rh@example.invalid', academicReference: '' };
  docs['memberLinks/LNK-PES-RH'] = { ...docs['memberLinks/VINC-001'], id: 'LNK-PES-RH', idPessoa: 'PES-RH' };
  docs['memberFunctions/VIG-RH'] = { ...docs['memberFunctions/VIG-001'], id: 'VIG-RH', idPessoa: 'PES-RH', idVinculo: 'LNK-PES-RH', idCargo: 'ROLE-RH', scopeKey: 'RECURSOS_HUMANOS' };
  docs['memberAggregateHeads/PES-RH'] = { ...docs['memberAggregateHeads/PES-000001'], id: 'PES-RH', revision: 1, paths: ['memberIdentities/PES-RH', 'memberPrivateProfiles/PES-RH', 'memberLinks/LNK-PES-RH', 'memberFunctions/VIG-RH'] };
  docs['memberCurrentStates/PES-RH'] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: 'PES-RH', sourceRevision: 1 };
  docs['memberAuthBindings/UID_RH'] = { ...docs['memberAuthBindings/CF_ADMIN'], id: 'UID_RH', uid: 'UID_RH', idPessoa: 'PES-RH' };
  docs['portalUsers/UID_RH'] = { ...docs['portalUsers/CF_ADMIN'], uid: 'UID_RH', idPessoa: 'PES-RH' };
  docs['memberAuthzSubjects/PES-RH'] = { ...docs['memberAuthzSubjects/PES-000001'], idPessoa: 'PES-RH' };
  docs['memberAuthzPolicies/POL_RH_ING'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_RH_ING', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR_2BCD', issuedAt: ts(now - 60000), expiresAt: ts(now + 86400000), proofKind: 'ROLE',
    capabilities: ['MEMBERS_INGRESS_EXECUTE'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
    targets: { ownPerson: false, allowedTargetScopes: ['RECURSOS_HUMANOS'], allowedBoards: ['DIR-001'], allowedRoles: ['ROLE-RH'], allowedPersons: ['PES-000001'], allowedResources: ['memberIdentities/PES-000001'], commandScopes: ['ADMINISTRATIVE_INGRESS'] },
    fieldMasks: { MEMBERS_INGRESS_EXECUTE: [] }
  };
  docs['memberOperationalConfig/portal'] = { schemaVersion: 'member-operational-portal-v1', enabled: true, approvalRef: 'APR_2BCD', commands: ['members.ingress.execute', 'members.self.update'], policyIds: ['POL_RH_ING', 'POL_PRES_CAT'] };
  const rhSummary = JSON.parse(domain.run(`() => f4MemberCourseCatalogCommands_().permissionsSummary(p => nodeTx.get(p).data(), { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }, { uid: 'UID_RH', expiresAt: ${now + 3600000} }, ${now})`, {}));
  assert.equal(rhSummary.canManageCourses, false);

  // 4. Direct f4PeopleCadastralReader_() test: demographic gate, enriched course, cpfReveal for DA & RH
  docs['memberRoleCatalog/ROLE-DA'] = { ...docs['memberRoleCatalog/CARGO-001'], id: 'ROLE-DA', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA' };
  docs['memberIdentities/PES-DA'] = { ...docs['memberIdentities/PES-000001'], idPessoa: 'PES-DA', id: 'PES-DA', displayName: 'DA Actor' };
  docs['memberPrivateProfiles/PES-DA'] = { schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES-DA', revision: 1, origin: 'M13_COMMAND', idPessoa: 'PES-DA', contactEmail: 'da@example.invalid', academicReference: '' };
  docs['memberLinks/LNK-PES-DA'] = { ...docs['memberLinks/VINC-001'], id: 'LNK-PES-DA', idPessoa: 'PES-DA' };
  docs['memberFunctions/VIG-DA'] = { ...docs['memberFunctions/VIG-001'], id: 'VIG-DA', idPessoa: 'PES-DA', idVinculo: 'LNK-PES-DA', idCargo: 'ROLE-DA', scopeKey: 'ADMINISTRACAO' };
  docs['memberAggregateHeads/PES-DA'] = { ...docs['memberAggregateHeads/PES-000001'], id: 'PES-DA', revision: 1, paths: ['memberIdentities/PES-DA', 'memberPrivateProfiles/PES-DA', 'memberLinks/LNK-PES-DA', 'memberFunctions/VIG-DA'] };
  docs['memberCurrentStates/PES-DA'] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: 'PES-DA', sourceRevision: 1 };
  docs['memberAuthBindings/UID_DA'] = { ...docs['memberAuthBindings/CF_ADMIN'], id: 'UID_DA', uid: 'UID_DA', idPessoa: 'PES-DA' };
  docs['portalUsers/UID_DA'] = { ...docs['portalUsers/CF_ADMIN'], uid: 'UID_DA', idPessoa: 'PES-DA' };
  docs['memberAuthzSubjects/PES-DA'] = { ...docs['memberAuthzSubjects/PES-000001'], idPessoa: 'PES-DA' };
  docs['memberIdentifiers/CPF_TARGET'] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'CPF_TARGET', revision: 1, origin: 'M13_COMMAND', idPessoa: 'PES-000001', kind: 'CPF', value: '12345678909', active: true };
  docs['memberAggregateHeads/PES-000001'] = { ...docs['memberAggregateHeads/PES-000001'], paths: [...docs['memberAggregateHeads/PES-000001'].paths, 'memberIdentifiers/CPF_TARGET'] };
  docs['memberAuthzPolicies/POL_DA_CADASTRAL'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_DA_CADASTRAL', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR_2BCD', issuedAt: ts(now - 60000), expiresAt: ts(now + 86400000), proofKind: 'ROLE',
    capabilities: ['PEOPLE_CADASTRAL_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: { ownPerson: false, allowedTargetScopes: ['ADMINISTRACAO'], allowedBoards: ['DIR-001'], allowedRoles: ['ROLE-DA'], allowedPersons: ['PES-000001'], allowedResources: ['memberIdentities/PES-000001'], commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_CADASTRAL_READ: ['displayName', 'course', 'cpfMasked', 'cpfReveal', 'birthDate', 'naturalness', 'sex', 'profileCompleteness'] }
  };
  docs['memberAuthzPolicies/POL_RH_CADASTRAL'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'POL_RH_CADASTRAL', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR_2BCD', issuedAt: ts(now - 60000), expiresAt: ts(now + 86400000), proofKind: 'ROLE',
    capabilities: ['PEOPLE_CADASTRAL_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', actorScope: 'RECURSOS_HUMANOS' },
    targets: { ownPerson: false, allowedTargetScopes: ['RECURSOS_HUMANOS'], allowedBoards: ['DIR-001'], allowedRoles: ['ROLE-RH'], allowedPersons: ['PES-000001'], allowedResources: ['memberIdentities/PES-000001'], commandScopes: ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] },
    fieldMasks: { PEOPLE_CADASTRAL_READ: ['displayName', 'course', 'cpfMasked', 'cpfReveal', 'birthDate', 'naturalness', 'sex', 'profileCompleteness'] }
  };
  docs['memberOperationalConfig/portal'] = { schemaVersion: 'member-operational-portal-v1', enabled: true, approvalRef: 'APR_2BCD', commands: ['members.ingress.execute', 'members.self.update'], policyIds: ['POL_DA_CADASTRAL', 'POL_RH_CADASTRAL'] };

  const readerDomain = createDomain(raw => {
    const req = JSON.parse(raw);
    if (req.kind === 'guard') return 'null';
    if (req.kind === 'inspect') return JSON.stringify({ environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-functions-local', database: '(default)', readSet: [] });
    if (req.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'CANONICAL_READ_ONLY', settings: { enabled: true, commands: ['members.self.update'], policyIds: ['POL_DA_CADASTRAL', 'POL_RH_CADASTRAL'] } });
    if (req.kind === 'auditClock') return JSON.stringify(now + 500);
    if (req.kind === 'get') return JSON.stringify(docs[req.path] ? encode(docs[req.path]) : null);
    if (req.kind === 'getAll') return JSON.stringify(req.paths.map(p => (docs[p] ? encode(docs[p]) : null)));
    if (req.kind === 'query') return JSON.stringify([]);
    if (req.kind === 'preview') return JSON.stringify({ transaction: 'NODE_SDK', writes: (req.effects || []).map(w => ({ update: { name: w.path, fields: {} } })) });
    return 'null';
  });

  // 4a. Default read hides individual demographics & enriches course
  const resDefault = JSON.parse(readerDomain.run(`() => f4PeopleCadastralReader_({ config: { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }, identity: { uid: 'UID_DA', expiresAt: ${now + 3600000} }, clock: () => ${now} }).read({ route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES-000001' } })`, {}));
  assert.equal(resDefault.ok, true);
  assert.equal(resDefault.data.demographicsDisclosed, false);
  assert.equal(resDefault.data.demographicsAccess.disclosed, false);
  assert.equal(resDefault.data.demographicsAccess.requiresAdministrativePurpose, true);
  assert.equal(resDefault.data.demographicsAccess.hasBirthDate, true);
  assert.equal(resDefault.data.demographicsAccess.hasNaturalness, true);
  assert.deepEqual(resDefault.data.demographicsAccess.declinedComplementary, ['sex']);
  assert.equal(resDefault.data.fields.birthDate, null);
  assert.equal(resDefault.data.fields.naturalness, null);
  assert.equal(resDefault.data.fields.sex, null);
  assert.equal(resDefault.data.fields.demographicsAccess.disclosed, false);
  assert.equal(resDefault.data.fields.demographicsAccess.requiresAdministrativePurpose, true);
  assert.equal(resDefault.data.fields.demographicsAccess.hasBirthDate, true);
  assert.equal(resDefault.data.fields.demographicsAccess.hasNaturalness, true);
  assert.deepEqual(resDefault.data.fields.demographicsAccess.declinedComplementary, ['sex']);
  assert.equal(resDefault.data.fields.course.institution, 'UFMT');
  assert.equal(resDefault.data.fields.course.campus, 'Câmpus Universitário de Sinop');
  assert.equal(resDefault.data.fields.course.academicUnit, 'ICAA');

  // 4b. includeDemographics: true without explicit purpose rejected
  assert.throws(() => readerDomain.run(`() => f4PeopleCadastralReader_({ config: { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }, identity: { uid: 'UID_DA', expiresAt: ${now + 3600000} }, clock: () => ${now} }).read({ route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES-000001', includeDemographics: true } })`, {}), /COMMAND_PAYLOAD_INVALID/);

  // 4c. includeDemographics: true with explicit purpose discloses demographics & audits includeDemographics: true
  const resDemog = JSON.parse(readerDomain.run(`() => f4PeopleCadastralReader_({ config: { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }, identity: { uid: 'UID_DA', expiresAt: ${now + 3600000} }, clock: () => ${now}, auditClock: () => ${now + 50} }).read({ route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES-000001', includeDemographics: true, purpose: 'CADASTRAL_REGULARIZATION' } })`, {}));
  assert.equal(resDemog.data.demographicsDisclosed, true);
  assert.equal(resDemog.data.demographicsAccess.disclosed, true);
  assert.equal(resDemog.data.fields.birthDate, '2001-04-12');
  assert.equal(resDemog.data.fields.naturalness.municipalityName, 'Sinop');
  assert.equal(resDemog.data.fields.demographicsAccess.disclosed, true);

  // 4d. cpfReveal preserved for both DA (6 purposes) and RH (5 common purposes, denied DA_ONLY)
  const daReveal = JSON.parse(readerDomain.run(`() => f4PeopleCadastralReader_({ config: { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }, identity: { uid: 'UID_DA', expiresAt: ${now + 3600000} }, clock: () => ${now}, auditClock: () => ${now + 60} }).read({ route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES-000001', revealCpf: true, purpose: 'DOCUMENT_AND_CERTIFICATE_ISSUANCE' } })`, {}));
  assert.equal(daReveal.data.fields.cpf, '12345678909');

  const rhRevealCommon = JSON.parse(readerDomain.run(`() => f4PeopleCadastralReader_({ config: { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }, identity: { uid: 'UID_RH', expiresAt: ${now + 3600000} }, clock: () => ${now}, auditClock: () => ${now + 70} }).read({ route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES-000001', revealCpf: true, purpose: 'CIVIL_IDENTITY_VERIFICATION' } })`, {}));
  assert.equal(rhRevealCommon.data.fields.cpf, '12345678909');

  assert.throws(() => readerDomain.run(`() => f4PeopleCadastralReader_({ config: { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 }, identity: { uid: 'UID_RH', expiresAt: ${now + 3600000} }, clock: () => ${now}, auditClock: () => ${now + 80} }).read({ route: '/admin/pessoas/dados-cadastrais', params: { personId: 'PES-000001', revealCpf: true, purpose: 'DOCUMENT_AND_CERTIFICATE_ISSUANCE' } })`, {}), /CAPABILITY_REQUIRED/);
});

test('Chained individual manifests collide on CAS while CONSOLIDATED_MULTI_FIELD commits atomically preserving declinedComplementary and HISTORICAL_UNCONFIRMED', async () => {
  const { Timestamp } = require('@google-cloud/firestore');
  const { docs, now } = createHarness();
  docs['memberPrivateProfiles/PES-000001'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PES-000001',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: 'PES-000001',
    contactEmail: 'pes1@example.invalid',
    academicReference: ''
  };
  docs['memberPrivateProfiles/PES-DECLINED'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PES-DECLINED',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: 'PES-DECLINED',
    contactEmail: 'declined@example.invalid',
    academicReference: '',
    declinedComplementary: ['birthplace']
  };
  docs['memberIdentities/PES-DECLINED'] = {
    ...docs['memberIdentities/PES-000001'],
    id: 'PES-DECLINED',
    idPessoa: 'PES-DECLINED',
    institutionalCode: 'GEAPA-000002'
  };
  docs['memberAggregateHeads/PES-DECLINED'] = {
    ...docs['memberAggregateHeads/PES-000001'],
    id: 'PES-DECLINED',
    revision: 1,
    paths: ['memberIdentities/PES-DECLINED', 'memberPrivateProfiles/PES-DECLINED']
  };
  docs['memberCurrentStates/PES-DECLINED'] = {
    ...docs['memberCurrentStates/PES-000001'],
    idPessoa: 'PES-DECLINED'
  };

  function makeFakeDb() {
    const ref = docPath => ({
      path: docPath,
      async get() {
        const d = docs[docPath];
        return d ? { exists: true, id: docPath.split('/').pop(), data: () => d } : { exists: false };
      }
    });
    return {
      doc: ref,
      async getAll(...refs) {
        return Promise.all(refs.map(r => r.get()));
      },
      async runTransaction(fn) {
        const staged = [];
        const tx = {
          get: r => r.get(),
          getAll: (...rs) => Promise.all(rs.map(r => r.get())),
          set: (r, val) => staged.push([r.path, val])
        };
        const out = await fn(tx);
        for (const [p, v] of staged) docs[p] = v;
        return out;
      }
    };
  }

  const db = makeFakeDb();
  const {
    computeCadastralManifestDigest,
    validateManifestContract,
    planCadastralDryRun,
    applyCadastralRegularization
  } = require('../scripts/member-cadastral-regularization-manifest.cjs');

  // Guardrail rejects CONFIRMED in historical manifest
  assert.throws(() => validateManifestContract({
    schemaVersion: 'geapa-historical-regularization-manifest-v1',
    kind: 'CONSOLIDATED_MULTI_FIELD',
    records: [{
      personId: 'PES-000001',
      expectedProfileRevision: 1,
      fields: [{ kind: 'PHONE_E164', classification: 'REQUIRES_CONFIRMATION', proposedPatch: { phone: '+5566999990001', phoneConfirmationStatus: 'CONFIRMED' } }]
    }]
  }), /CADASTRAL_MANIFEST_CONFIRMED_PHONE_FORBIDDEN/);

  // Guardrail catches CAS_REVISION_CONFLICT if running individual COURSE_RGA then ENTRY_SEMESTER at stale revision 1
  const mCourse = {
    schemaVersion: 'geapa-historical-regularization-manifest-v1',
    kind: 'COURSE_RGA',
    records: [{ personId: 'PES-000001', expectedProfileRevision: 1, classification: 'RECOVERABLE', proposedPatch: { courseId: 'AGRONOMIA_UFMT_SINOP' } }]
  };
  const mSem = {
    schemaVersion: 'geapa-historical-regularization-manifest-v1',
    kind: 'ENTRY_SEMESTER',
    records: [{ personId: 'PES-000001', expectedProfileRevision: 1, classification: 'RECOVERABLE', proposedPatch: { entrySemester: '2025/1', entrySemesterSource: 'MIGRATED' } }]
  };
  await applyCadastralRegularization(db, 'geapa-convergencia-dev', { approvedManifest: mCourse, now, Timestamp });
  assert.equal(docs['memberPrivateProfiles/PES-000001'].revision, 2);
  const chainedConflict = await applyCadastralRegularization(db, 'geapa-convergencia-dev', { approvedManifest: mSem, now: now + 100, Timestamp });
  assert.equal(chainedConflict.conflicts, 1);

  // Now reset PES-000001 to rev 1 and run CONSOLIDATED_MULTI_FIELD atomically (4 fields at once + PES-DECLINED protecting birthplace)
  docs['memberPrivateProfiles/PES-000001'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PES-000001',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: 'PES-000001',
    contactEmail: 'pes1@example.invalid',
    academicReference: ''
  };
  const consolidated = {
    schemaVersion: 'geapa-historical-regularization-manifest-v1',
    kind: 'CONSOLIDATED_MULTI_FIELD',
    records: [
      {
        personId: 'PES-000001',
        expectedProfileRevision: 1,
        fields: [
          { kind: 'COURSE_RGA', classification: 'RECOVERABLE', proposedPatch: { courseId: 'AGRONOMIA_UFMT_SINOP' } },
          { kind: 'ENTRY_SEMESTER', classification: 'RECOVERABLE', proposedPatch: { entrySemester: '2025/1', entrySemesterSource: 'MIGRATED' } },
          { kind: 'BIRTHPLACE_IBGE', classification: 'RECOVERABLE', proposedPatch: { birthplace: { countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909', municipalityName: 'Sinop' } } },
          { kind: 'PHONE_E164', classification: 'REQUIRES_CONFIRMATION', proposedPatch: { phone: '+5566999990001', phoneConfirmationStatus: 'HISTORICAL_UNCONFIRMED' } }
        ]
      },
      {
        personId: 'PES-DECLINED',
        expectedProfileRevision: 1,
        fields: [
          { kind: 'COURSE_RGA', classification: 'RECOVERABLE', proposedPatch: { courseId: 'AGRONOMIA_UFMT_SINOP' } },
          { kind: 'BIRTHPLACE_IBGE', classification: 'RECOVERABLE', proposedPatch: { birthplace: { countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909', municipalityName: 'Sinop' } } }
        ]
      }
    ]
  };
  const dry = await planCadastralDryRun(db, consolidated);
  assert.equal(dry.counts.apply, 2);
  assert.equal(dry.counts.casConflict, 0);
  assert.deepEqual(dry.appliedFieldCounts, { COURSE_RGA: 2, ENTRY_SEMESTER: 1, BIRTHPLACE_IBGE: 1, PHONE_E164: 1 });

  const applied = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: consolidated,
    approvedManifestSha256: computeCadastralManifestDigest(consolidated),
    now: now + 500,
    Timestamp
  });
  assert.equal(applied.applied, 2);
  assert.equal(applied.conflicts, 0);
  assert.equal(docs['memberPrivateProfiles/PES-000001'].revision, 2);
  assert.equal(docs['memberPrivateProfiles/PES-000001'].phoneConfirmationStatus, 'HISTORICAL_UNCONFIRMED');
  assert.equal(docs['memberPrivateProfiles/PES-000001'].phoneConfirmedAt, undefined);
  assert.equal(docs['memberPrivateProfiles/PES-000001'].birthplace.municipalityCode, '5107909');
  assert.equal(docs['memberPrivateProfiles/PES-DECLINED'].revision, 2);
  assert.equal(docs['memberPrivateProfiles/PES-DECLINED'].courseId, 'AGRONOMIA_UFMT_SINOP');
  assert.equal(docs['memberPrivateProfiles/PES-DECLINED'].birthplace, undefined);

  // Idempotent replay
  const replay = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: consolidated,
    approvedManifestSha256: computeCadastralManifestDigest(consolidated),
    now: now + 900,
    Timestamp
  });
  assert.equal(replay.applied, 0);
  assert.equal(replay.conflicts, 0);
  assert.equal(replay.noop, 2);
  assert.deepEqual(docs['memberAudit/' + applied.auditId].appliedFieldCounts, {
    COURSE_RGA: 2,
    ENTRY_SEMESTER: 1,
    BIRTHPLACE_IBGE: 1,
    PHONE_E164: 1
  });
});

test('apply-operational-config-manifest enforces guardrails, CAS, PROD gates, fence bump and idempotency', async () => {
  const fs = require('node:fs');
  const os = require('node:os');
  const pathMod = require('node:path');
  const crypto = require('node:crypto');
  const { Timestamp } = require('@google-cloud/firestore');
  const {
    MANIFEST_SCHEMA,
    computeOperationalConfigManifestDigest,
    validateOperationalConfigManifest,
    applyOperationalConfigManifest
  } = require('../scripts/apply-operational-config-manifest.cjs');

  assert.throws(() => validateOperationalConfigManifest({
    schemaVersion: MANIFEST_SCHEMA,
    projectId: 'portal-geapa',
    docs: [{ path: 'memberAuthzPolicies/PEOPLE_CADASTRAL_ADMIN', expectedRevision: 0, after: { revision: 1, capabilities: ['PEOPLE_CADASTRAL_READ'] } }]
  }, 'portal-geapa'), /OP_CONFIG_FORBIDDEN_CADASTRAL_POLICY/);

  assert.throws(() => validateOperationalConfigManifest({
    schemaVersion: MANIFEST_SCHEMA,
    projectId: 'portal-geapa',
    docs: [{ path: 'projectionRecoveryControl/current', expectedRevision: 25, after: { revision: 26, specializedReaders: { routes: ['/admin/pessoas/dados-cadastrais'] } } }]
  }, 'portal-geapa'), /OP_CONFIG_FORBIDDEN_CADASTRAL_ROUTE/);

  // Reject omitted after.revision
  const missingAfterRevManifest = {
    schemaVersion: MANIFEST_SCHEMA,
    projectId: 'portal-geapa',
    docs: [{ path: 'memberOperationalConfig/portal', expectedRevision: 8, after: { policyIds: ['PROD_MEMBERS_PROFILE_SELF'] } }]
  };
  await assert.rejects(
    () => applyOperationalConfigManifest(
      { doc: p => ({ path: p, async get() { return { exists: true, data: () => ({ revision: 8, policyIds: [] }) }; } }), getAll: () => Promise.resolve([{ exists: true, data: () => ({ revision: 8, policyIds: [] }) }]) },
      'portal-geapa',
      { approvedManifest: missingAfterRevManifest, apply: false }
    ),
    /CAS_REVISION_CONFLICT/
  );

  const validPortalPolicy = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'PROD_MEMBERS_PROFILE_SELF',
    revision: 2,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR_2BCD_CONFIG',
    issuedAt: Timestamp.fromMillis(1767225600000),
    expiresAt: Timestamp.fromMillis(1893456000000),
    proofKind: 'SELF',
    capabilities: ['MEMBERS_SELF_UPDATE'],
    actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: ['memberIdentities/PES-000001'] },
    fieldMasks: { MEMBERS_SELF_UPDATE: ['contactEmail', 'phone', 'nickname'] }
  };
  const basePortalConfig = {
    schemaVersion: 'member-operational-portal-v1',
    enabled: true,
    approvalRef: 'APR_2BCD_CONFIG',
    commands: ['members.self.update'],
    policyIds: ['PROD_MEMBERS_PROFILE_SELF']
  };
  const validPresRegPolicy = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'PROD_INST_REG_PRESIDENTE',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR_2BCD_CONFIG',
    issuedAt: { __timestampMs: 1767225600000 },
    expiresAt: { _seconds: 1893456000, _nanoseconds: 0 },
    proofKind: 'ROLE',
    capabilities: ['INSTITUTIONAL_CONTACT_EDIT'],
    actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
    targets: { ownPerson: false, allowedTargetScopes: ['PRESIDENCIA'], allowedBoards: ['2026-2027'], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: ['institutionalIdentity/current'] },
    fieldMasks: { INSTITUTIONAL_CONTACT_EDIT: ['editorialIdentity', 'constitutiveIdentity', 'customFields', 'channels', 'affiliation', 'courses'] }
  };
  const store = {
    'memberOperationalConfig/portal': basePortalConfig,
    'memberAuthzPolicies/PROD_MEMBERS_PROFILE_SELF': validPortalPolicy,
    'portalReaderResourceFences/members_operations': { schemaVersion: 'portal-reader-resource-fence-v1', id: 'members_operations', revision: 266 }
  };
  const ref = p => ({
    path: p,
    async get() {
      return store[p] ? { exists: true, data: () => store[p] } : { exists: false };
    }
  });
  const db = {
    doc: ref,
    getAll: (...rs) => Promise.all(rs.map(r => r.get())),
    async runTransaction(fn) {
      const writes = [];
      const tx = { get: r => r.get(), set: (r, v) => writes.push([r.path, v]) };
      const res = await fn(tx);
      for (const [p, v] of writes) store[p] = v;
      return res;
    }
  };
  const manifest = {
    schemaVersion: MANIFEST_SCHEMA,
    projectId: 'portal-geapa',
    docs: [
      {
        path: 'memberAuthzPolicies/PROD_INST_REG_PRESIDENTE',
        expectedRevision: 0,
        after: validPresRegPolicy
      },
      {
        path: 'institutionalRegistryControl/current',
        expectedRevision: 0,
        after: {
          schemaVersion: 'institutional-registry-control-v1',
          projectId: 'portal-geapa',
          executor: 'CF_GEN2_PROD_V1',
          commandType: 'institutional.registry.manage',
          enabled: true,
          browserEnabled: true,
          publicationEnabled: true,
          selfMembersEnabled: true,
          revision: 1,
          epoch: 1,
          startsAt: 1767225600000,
          expiresAt: 1893456000000,
          rateLimit: { windowMs: 3600000, maxAdmissions: 40 },
          actorUids: [],
          policyIds: ['PROD_INST_REG_PRESIDENTE'],
          boardIds: ['2026-2027'],
          appCheck: { mode: 'REQUIRED', appIds: ['1:1:web:abc'] }
        }
      }
    ]
  };
  const digest = computeOperationalConfigManifestDigest(manifest);
  const dry = await applyOperationalConfigManifest(db, 'portal-geapa', { approvedManifest: manifest, apply: false });
  assert.equal(dry.counts.apply, 2);
  assert.equal(dry.counts.casConflict, 0);
  assert.equal(dry.semanticChecks.passed, true);
  assert.equal(dry.semanticChecks.portalPolicyCount, 1);
  assert.equal(dry.semanticChecks.registryPolicyCount, 1);

  await assert.rejects(
    () => applyOperationalConfigManifest(db, 'portal-geapa', { approvedManifest: manifest, apply: true }),
    /PROD_OP_CONFIG_BLOCKED_MISSING_AUTHORIZATION/
  );

  const snapPath = pathMod.join(os.tmpdir(), 'inc-op-snap-' + crypto.randomBytes(4).toString('hex') + '.json');
  fs.writeFileSync(snapPath, JSON.stringify({
    'memberAuthzPolicies/PROD_INST_REG_PRESIDENTE': { revision: 99 },
    'institutionalRegistryControl/current': null
  }));
  await assert.rejects(
    () => applyOperationalConfigManifest(db, 'portal-geapa', {
      approvedManifest: manifest,
      apply: true,
      authorizeProd: true,
      confirmEnvironment: 'PROD',
      approvalRef: 'APR_2BCD_CONFIG',
      approvedManifestSha256: digest,
      snapshotFile: snapPath,
      now: Date.now(),
      Timestamp
    }),
    /PROD_OP_CONFIG_SNAPSHOT_MISMATCH/
  );
  fs.writeFileSync(snapPath, JSON.stringify({
    'memberAuthzPolicies/PROD_INST_REG_PRESIDENTE': null,
    'institutionalRegistryControl/current': null
  }));
  try {
    const applied = await applyOperationalConfigManifest(db, 'portal-geapa', {
      approvedManifest: manifest,
      apply: true,
      authorizeProd: true,
      confirmEnvironment: 'PROD',
      approvalRef: 'APR_2BCD_CONFIG',
      approvedManifestSha256: digest,
      snapshotFile: snapPath,
      now: Date.now(),
      Timestamp
    });
    assert.equal(applied.applied, true);
    assert.equal(applied.semanticChecks.passed, true);
    assert.equal(typeof store['memberAuthzPolicies/PROD_INST_REG_PRESIDENTE'].issuedAt.toMillis, 'function');
    assert.equal(store['memberAuthzPolicies/PROD_INST_REG_PRESIDENTE'].issuedAt.toMillis(), 1767225600000);
    assert.equal(typeof store['memberAuthzPolicies/PROD_INST_REG_PRESIDENTE'].expiresAt.toMillis, 'function');
    assert.equal(store['memberAuthzPolicies/PROD_INST_REG_PRESIDENTE'].expiresAt.toMillis(), 1893456000000);
    assert.equal(store['portalReaderResourceFences/members_operations'].revision, 267);
    assert.ok(store['memberAudit/' + applied.auditId]);

    const replay = await applyOperationalConfigManifest(db, 'portal-geapa', {
      approvedManifest: manifest, apply: true, authorizeProd: true, confirmEnvironment: 'PROD',
      approvalRef: 'APR_2BCD_CONFIG', approvedManifestSha256: digest, snapshotFile: snapPath, Timestamp
    });
    assert.equal(replay.noop, true);
    assert.equal(replay.applied, false);
    assert.equal(store['portalReaderResourceFences/members_operations'].revision, 267);
  } finally {
    fs.rmSync(snapPath, { force: true });
  }
});

test('CONSOLIDATED_MULTI_FIELD cleanly upgrades legacy m1-memberPrivateProfiles-v1 profile to v2 with CAS and idempotency', async () => {
  const { Timestamp } = require('@google-cloud/firestore');
  const { docs, now } = createHarness();
  docs['memberPrivateProfiles/PES-V1'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v1',
    id: 'PES-V1',
    revision: 1,
    origin: 'PESSOAS_BASE',
    idPessoa: 'PES-V1',
    contactEmail: 'v1@example.invalid',
    academicReference: ''
  };
  docs['memberIdentities/PES-V1'] = {
    ...docs['memberIdentities/PES-000001'],
    id: 'PES-V1',
    idPessoa: 'PES-V1',
    institutionalCode: 'GEAPA-000099'
  };
  docs['memberAggregateHeads/PES-V1'] = {
    ...docs['memberAggregateHeads/PES-000001'],
    id: 'PES-V1',
    revision: 1,
    paths: ['memberIdentities/PES-V1', 'memberPrivateProfiles/PES-V1']
  };
  docs['memberCurrentStates/PES-V1'] = {
    ...docs['memberCurrentStates/PES-000001'],
    idPessoa: 'PES-V1'
  };

  const db = {
    doc: docPath => ({
      path: docPath,
      async get() {
        const d = docs[docPath];
        return d ? { exists: true, id: docPath.split('/').pop(), data: () => d } : { exists: false };
      }
    }),
    async getAll(...refs) {
      return Promise.all(refs.map(r => r.get()));
    },
    async runTransaction(fn) {
      const staged = [];
      const tx = {
        get: r => r.get(),
        getAll: (...rs) => Promise.all(rs.map(r => r.get())),
        set: (r, val) => staged.push([r.path, val])
      };
      const out = await fn(tx);
      for (const [p, v] of staged) docs[p] = v;
      return out;
    }
  };

  const {
    computeCadastralManifestDigest,
    planCadastralDryRun,
    applyCadastralRegularization
  } = require('../scripts/member-cadastral-regularization-manifest.cjs');

  const manifest = {
    schemaVersion: 'geapa-historical-regularization-manifest-v1',
    kind: 'CONSOLIDATED_MULTI_FIELD',
    records: [{
      personId: 'PES-V1',
      institutionalCode: 'GEAPA-000099',
      expectedProfileRevision: 1,
      fields: [{
        kind: 'COURSE_RGA',
        classification: 'RECOVERABLE',
        proposedPatch: { courseId: 'AGRONOMIA_UFMT_SINOP' }
      }]
    }]
  };

  const dry = await planCadastralDryRun(db, manifest);
  assert.equal(dry.counts.apply, 1);
  assert.equal(dry.counts.casConflict, 0);

  const res = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: manifest,
    approvedManifestSha256: computeCadastralManifestDigest(manifest),
    approvalRef: 'APR_TEST_V1_UPGRADE',
    apply: true,
    now,
    Timestamp
  });
  assert.equal(res.applied, 1);
  assert.equal(res.conflicts, 0);
  assert.equal(docs['memberPrivateProfiles/PES-V1'].schemaVersion, 'm1-memberPrivateProfiles-v2');
  assert.equal(docs['memberPrivateProfiles/PES-V1'].revision, 2);
  assert.equal(docs['memberPrivateProfiles/PES-V1'].courseId, 'AGRONOMIA_UFMT_SINOP');

  const replay = await applyCadastralRegularization(db, 'geapa-convergencia-dev', {
    approvedManifest: manifest,
    approvedManifestSha256: computeCadastralManifestDigest(manifest),
    approvalRef: 'APR_TEST_V1_UPGRADE',
    apply: true,
    now,
    Timestamp
  });
  assert.equal(replay.applied, 0);
  assert.equal(replay.conflicts, 0);
  assert.equal(replay.noop, 1);
  assert.equal(docs['memberPrivateProfiles/PES-V1'].revision, 2);
});

test('Regression: portal.policyIds > 16 is rejected while binding 4 PROD_INSTITUTIONAL_REGISTRY_* exclusively to institutionalRegistryControl passes and preserves all consumers + dynamic revocation', async () => {
  const { Timestamp } = require('@google-cloud/firestore');
  const { encode } = require('../src/firestore.cjs');
  const {
    MANIFEST_SCHEMA,
    validateOperationalConfigManifest,
    validateOperationalConfigSemantics,
    planOperationalConfigDryRun
  } = require('../scripts/apply-operational-config-manifest.cjs');

  // 1. Static guardrail blocks 18-policy portal manifest (reproducing invalidated 4279cee5 bug)
  const overLimit18 = Array.from({ length: 18 }, (_, i) => `POL_${i + 1}`);
  assert.throws(
    () => validateOperationalConfigManifest({
      schemaVersion: MANIFEST_SCHEMA,
      projectId: 'portal-geapa',
      docs: [{ path: 'memberOperationalConfig/portal', expectedRevision: 8, after: { revision: 9, policyIds: overLimit18 } }]
    }, 'portal-geapa'),
    /OP_CONFIG_PORTAL_POLICY_LIMIT_EXCEEDED:18/
  );

  // 2. Semantic validator also rejects 18-policy portal via canonical f4MemberPortalPrepare_().configuration() -> ACCESS_REVOKED
  assert.throws(
    () => validateOperationalConfigSemantics(
      { schemaVersion: MANIFEST_SCHEMA, projectId: 'portal-geapa', docs: [] },
      {
        'memberOperationalConfig/portal': {
          schemaVersion: 'member-operational-portal-v1',
          enabled: true,
          approvalRef: 'APR_TEST',
          commands: ['members.self.update'],
          policyIds: overLimit18
        },
        ...Object.fromEntries(overLimit18.map(id => ['memberAuthzPolicies/' + id, {
          schemaVersion: 'member-authz-policy-v13',
          id,
          revision: 1,
          active: true,
          origin: 'F4_M621_INSTITUTIONAL',
          approvalRef: 'APR_TEST',
          issuedAt: Timestamp.fromMillis(1767225600000),
          expiresAt: Timestamp.fromMillis(1893456000000),
          proofKind: 'SELF',
          capabilities: ['MEMBERS_SELF_UPDATE'],
          actorSelector: { kind: 'SELF' },
          targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: ['memberIdentities/PES-000001'] },
          fieldMasks: { MEMBERS_SELF_UPDATE: ['contactEmail'] }
        }]))
      },
      'portal-geapa',
      1767225605000
    ),
    /ACCESS_REVOKED/
  );

  // 3. Semantic validator rejects COMUNICACAO with constitutiveIdentity or invalid registry executor or unknown PRC route
  const invalidCommManifest = {
    schemaVersion: MANIFEST_SCHEMA,
    projectId: 'portal-geapa',
    docs: [{
      path: 'memberAuthzPolicies/PROD_INSTITUTIONAL_REGISTRY_DIRETOR_COMUNICACAO',
      expectedRevision: 0,
      after: {
        schemaVersion: 'member-authz-policy-v13',
        id: 'PROD_INSTITUTIONAL_REGISTRY_DIRETOR_COMUNICACAO',
        revision: 1,
        active: true,
        origin: 'F4_M621_INSTITUTIONAL',
        approvalRef: 'APR_TEST',
        issuedAt: { __timestampMs: 1767225600000 },
        expiresAt: { __timestampMs: 1893456000000 },
        proofKind: 'ROLE',
        capabilities: ['INSTITUTIONAL_CONTACT_EDIT'],
        actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', actorScope: 'COMUNICACAO' },
        targets: { ownPerson: false, allowedTargetScopes: ['COMUNICACAO'], allowedBoards: ['2026-2027'], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: ['institutionalIdentity/current'] },
        fieldMasks: { INSTITUTIONAL_CONTACT_EDIT: ['editorialIdentity', 'constitutiveIdentity'] }
      }
    }]
  };
  assert.throws(
    () => validateOperationalConfigSemantics(invalidCommManifest, {
      'memberAuthzPolicies/PROD_INSTITUTIONAL_REGISTRY_DIRETOR_COMUNICACAO': {
        ...invalidCommManifest.docs[0].after,
        issuedAt: Timestamp.fromMillis(1767225600000),
        expiresAt: Timestamp.fromMillis(1893456000000)
      }
    }, 'portal-geapa', 1767225605000),
    /M13_AUTHZ_DENIED|SCHEMA_INVALID/
  );

  assert.throws(
    () => validateOperationalConfigManifest({
      schemaVersion: MANIFEST_SCHEMA,
      projectId: 'portal-geapa',
      docs: [{ path: 'projectionRecoveryControl/current', expectedRevision: 25, after: { revision: 26, specializedReaders: { routes: ['/rota/inexistente'] } } }]
    }, 'portal-geapa'),
    /OP_CONFIG_PRC_ROUTE_INVALID/
  );

  // 3b. Over-48-char policy ID is rejected cleanly
  assert.throws(
    () => validateOperationalConfigManifest({
      schemaVersion: MANIFEST_SCHEMA,
      projectId: 'portal-geapa',
      docs: [{ path: 'memberAuthzPolicies/PROD_INSTITUTIONAL_REGISTRY_DIRETOR_ADMINISTRATIVO', expectedRevision: 0, after: { revision: 1 } }]
    }, 'portal-geapa'),
    /OP_CONFIG_POLICY_ID_INVALID/
  );

  // 4. Full 14 portal policies (untouched) + 4 PROD_INST_REG_* solely in institutionalRegistryControl/current
  const ts = ms => Timestamp.fromMillis(ms);
  const { docs, now, domain } = createHarness();
  const base14Ids = Array.from({ length: 14 }, (_, i) => `BASE_PORTAL_POL_${i + 1}`);
  for (const id of base14Ids) {
    docs['memberAuthzPolicies/' + id] = {
      schemaVersion: 'member-authz-policy-v13',
      id,
      revision: 1,
      active: true,
      origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'APR_BASE',
      issuedAt: ts(now - 60000),
      expiresAt: ts(now + 86400000),
      proofKind: 'SELF',
      capabilities: ['MEMBERS_SELF_UPDATE'],
      actorSelector: { kind: 'SELF' },
      targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: ['memberIdentities/PES-000001'] },
      fieldMasks: { MEMBERS_SELF_UPDATE: ['contactEmail', 'nickname'] }
    };
  }
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1',
    enabled: true,
    approvalRef: 'APR_BASE',
    commands: ['members.self.update'],
    policyIds: base14Ids
  };

  const makeRegPol = (id, roleKey, scope, mask, pid = 'PES-000001') => ({
    schemaVersion: 'member-authz-policy-v13',
    id,
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'APR_2BCD',
    issuedAt: { __timestampMs: now - 60000 },
    expiresAt: { __timestampMs: now + 86400000 },
    proofKind: 'ROLE',
    capabilities: ['INSTITUTIONAL_CONTACT_EDIT'],
    actorSelector: { kind: 'ROLE', roleKey, group: 'DIRETORIA', actorScope: scope },
    targets: { ownPerson: false, allowedTargetScopes: [scope], allowedBoards: ['DIR-001'], allowedRoles: [], allowedPersons: [pid], allowedResources: ['institutionalIdentity/current'] },
    fieldMasks: { INSTITUTIONAL_CONTACT_EDIT: mask }
  });
  const regIds = [
    'PROD_INST_REG_PRESIDENTE',
    'PROD_INST_REG_DIRETOR_ADMINISTRATIVO',
    'PROD_INST_REG_VICE_PRESIDENTE',
    'PROD_INST_REG_DIRETOR_COMUNICACAO'
  ];
  const regManifest = {
    schemaVersion: MANIFEST_SCHEMA,
    projectId: 'portal-geapa',
    docs: [
      { path: 'memberAuthzPolicies/' + regIds[0], expectedRevision: 0, after: makeRegPol(regIds[0], 'PRESIDENTE', 'PRESIDENCIA', ['editorialIdentity', 'constitutiveIdentity', 'customFields', 'channels', 'affiliation', 'courses']) },
      { path: 'memberAuthzPolicies/' + regIds[1], expectedRevision: 0, after: makeRegPol(regIds[1], 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', ['editorialIdentity', 'constitutiveIdentity', 'customFields', 'channels', 'affiliation', 'courses'], 'PES-DA') },
      { path: 'memberAuthzPolicies/' + regIds[2], expectedRevision: 0, after: makeRegPol(regIds[2], 'VICE_PRESIDENTE', 'PRESIDENCIA', ['editorialIdentity', 'constitutiveIdentity', 'customFields', 'channels', 'affiliation', 'courses'], 'PES-VICE') },
      { path: 'memberAuthzPolicies/' + regIds[3], expectedRevision: 0, after: makeRegPol(regIds[3], 'DIRETOR_COMUNICACAO', 'COMUNICACAO', ['editorialIdentity', 'customFields', 'channels'], 'PES-COM') },
      {
        path: 'institutionalRegistryControl/current',
        expectedRevision: 0,
        after: {
          schemaVersion: 'institutional-registry-control-v1',
          projectId: 'portal-geapa',
          executor: 'CF_GEN2_PROD_V1',
          commandType: 'institutional.registry.manage',
          enabled: true,
          browserEnabled: true,
          publicationEnabled: true,
          selfMembersEnabled: true,
          revision: 1,
          epoch: 1,
          startsAt: now - 60000,
          expiresAt: now + 86400000,
          rateLimit: { windowMs: 3600000, maxAdmissions: 40 },
          actorUids: [],
          policyIds: regIds,
          boardIds: ['DIR-001'],
          appCheck: { mode: 'REQUIRED', appIds: ['1:1:web:abc'] }
        }
      }
    ]
  };

  const dbMock = {
    doc: p => ({ path: p, async get() { return docs[p] ? { exists: true, data: () => docs[p] } : { exists: false }; } }),
    getAll: (...rs) => Promise.all(rs.map(r => r.get()))
  };
  const dryRes = await planOperationalConfigDryRun(dbMock, regManifest, 'portal-geapa', { now, Timestamp });
  assert.equal(dryRes.counts.casConflict, 0);
  assert.equal(dryRes.semanticChecks.passed, true);
  assert.equal(dryRes.semanticChecks.portalPolicyCount, 14);
  assert.equal(dryRes.semanticChecks.registryPolicyCount, 4);

  // Materialize in harness docs and verify consumers (PRESIDENTE active vs ended)
  docs['memberRoleCatalog/CARGO-001'] = { ...docs['memberRoleCatalog/CARGO-001'], roleKey: 'PRESIDENTE', group: 'DIRETORIA' };
  docs['memberFunctions/VIG-001'] = { ...docs['memberFunctions/VIG-001'], scopeKey: 'PRESIDENCIA' };
  for (const e of regManifest.docs) {
    docs[e.path] = e.path.startsWith('memberAuthzPolicies/')
      ? { ...e.after, issuedAt: ts(e.after.issuedAt.__timestampMs), expiresAt: ts(e.after.expiresAt.__timestampMs) }
      : { ...e.after, projectId: 'demo-geapa-m04-local', executor: 'CF_GEN2_DEV_EDIT_V1' };
  }
  const synthCfg = { environment: 'SYNTHETIC_LOCAL', projectId: 'demo-geapa-m04-local', database: '(default)', host: '127.0.0.1', port: 8184 };
  const presPerms = JSON.parse(domain.run(`() => {
    const get = p => nodeTx.get(p).data();
    const prep = f4MemberPortalPrepare_({ config: ${JSON.stringify(synthCfg)}, identity: { uid: 'CF_ADMIN', expiresAt: ${now + 60000} }, clock: () => ${now} }).configuration(get);
    const reg = f4InstitutionalRegistryCommands_().permissionsSummary(get, ${JSON.stringify(synthCfg)}, { uid: 'CF_ADMIN', expiresAt: ${now + 60000} }, ${now});
    return { portalPolicyCount: prep.policyIds.length, reg };
  }`, {}));
  assert.equal(presPerms.portalPolicyCount, 14);
  assert.equal(presPerms.reg.canEditEditorialIdentity, true);
  assert.equal(presPerms.reg.canEditConstitutiveIdentity, true);
  assert.equal(presPerms.reg.canManageCourses, true);

  // Dynamic revocation upon ending PRESIDENTE function immediately revokes both registry and courses
  docs['memberFunctions/VIG-001'] = { ...docs['memberFunctions/VIG-001'], endDateReal: '2026-10-01', endDatePlanned: '2026-10-01', revision: 2 };
  const revokedPerms = JSON.parse(domain.run(`() => f4InstitutionalRegistryCommands_().permissionsSummary(p => nodeTx.get(p).data(), ${JSON.stringify(synthCfg)}, { uid: 'CF_ADMIN', expiresAt: ${now + 60000} }, ${now})`, {}));
  assert.equal(revokedPerms.canEditEditorialIdentity, false);
  assert.equal(revokedPerms.canEditConstitutiveIdentity, false);
  assert.equal(revokedPerms.canManageCourses, false);
});
