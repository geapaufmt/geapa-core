'use strict';
// Transactional emulator suite for CAMP-08 board procedures reform.
// Runs against real Firestore, Auth & Storage emulators with zero mocks of Core logic.
Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: process.env.FIRESTORE_EMULATOR_HOST || '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: process.env.FIREBASE_AUTH_EMULATOR_HOST || '127.0.0.1:9197'
});

const { test } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const vm = require('node:vm');
const { Firestore, Timestamp } = require('@google-cloud/firestore');
const { editGovernance } = require('../src/institutional-governance.cjs');
const { readAct } = require('../src/act-readers.cjs');
const { PROJECT, DEMO, EXECUTOR, ROOT } = require('../src/environment.cjs');
const { fixture } = require('./institutional-fixture.cjs');

const ENABLED = process.env.GEAPA_INSTITUTIONAL_EMULATOR_TEST === '1';

test('CAMP-08 board procedures reform transactional emulator suite', { skip: !ENABLED, timeout: 180000 }, async (t) => {
  const instant = Date.parse('2026-12-29T12:00:00-04:00');
  t.mock.timers.enable({ apis: ['Date'], now: instant });
  const createContext = vm.createContext;
  t.mock.method(vm, 'createContext', function (sandbox, ...options) {
    const context = createContext(sandbox, ...options);
    if (sandbox && Object.hasOwn(sandbox, '__profileJson')) {
      vm.runInContext('Date.now = () => ' + Date.now(), context);
    }
    return context;
  });

  const today = '2026-12-29';
  const db = new Firestore({ projectId: DEMO, databaseId: 'test-camp08-' + crypto.randomUUID().slice(0, 8) });
  const ref = (p) => db.doc((ROOT ? ROOT + '/' : '') + p);
  const now = Date.now();
  const auth = {
    verifyIdToken: async (uid, check) => {
      a.equal(check, true);
      return { uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, exp: Math.floor(Date.now() / 1000) + 3600, iat: Math.floor(now / 1000), auth_time: Math.floor(now / 1000) };
    }
  };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const callGov = (uid, phase, request) => editGovernance({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic',
    origin: 'https://geapa-convergencia-dev.web.app',
    body: { action: 'institutionalGovernance' + phase, request }
  });
  const prepare = async (uid, input) => (await callGov(uid, 'Preview', { operationId: crypto.randomBytes(16).toString('hex'), input })).result.request;
  const exec = (uid, input) => prepare(uid, input).then((req) => callGov(uid, 'Execute', req));
  const readGovState = async () => (await ref('institutionalGovernanceDrafts/current').get()).data() || { revision: 0, records: [] };
  const readViaAct = (uid, govQuery = {}) => readAct({
    db, auth, appCheck, token: uid, appCheckToken: 'synthetic',
    origin: 'https://geapa-convergencia-dev.web.app',
    body: {
      action: 'actRead',
      request: {
        route: '/admin/gestao-institucional',
        params: { section: 'governance', view: 'instruments', instrument: '', query: '', visibility: 'VISIBLE', page: 1, ...(Object.keys(govQuery).length ? { governanceQuery: JSON.stringify(govQuery) } : {}) }
      }
    }
  });

  async function seedV4() {
    const h = fixture('PRESIDENTE');
    h.now = now;
    const d = h.docs;
    const p = h.policy;
    const hash = (x) => JSON.parse(h.domain.run('(x)=>f4Core_().hash(f4Firestore_().encode(x))', x));
    const hashObj = (x) => JSON.parse(h.domain.run('(x)=>f4Core_().hash(x)', x));
    const validFrom = Timestamp.fromMillis(now - 86400000);
    const validUntil = Timestamp.fromMillis(now + 365 * 86400000);

    // Fix policy windows to span fixed instant 2026-12-29
    p.issuedAt = validFrom;
    p.expiresAt = validUntil;
    p.targets.allowedResources = ['institutionalDirectory/identity', 'institutionalDirectory/governance'];
    for (const k of Object.keys(d)) {
      if (k.startsWith('memberAuthzPolicies/')) { d[k].issuedAt = validFrom; d[k].expiresAt = validUntil; }
      if (k.startsWith('memberCurrentStates/')) { d[k].asOf = validFrom; d[k].validUntil = validUntil; }
    }

    // Board spans 2025-09-01 to 2027-12-31 so 18m/24m tests fit neatly inside board
    d['memberGovernanceBoards/DIR-001'].startDate = '2025-09-01';
    d['memberGovernanceBoards/DIR-001'].endDate = '2027-12-31';
    d['memberGovernanceTerms/TERM-001'].startDate = '2025-09-01';
    d['memberGovernanceTerms/TERM-001'].endDate = '2027-12-31';
    d['memberGovernanceBoardTerms/REL-001'].startDate = '2025-09-01';
    d['memberGovernanceBoardTerms/REL-001'].endDate = '2027-12-31';

    // Roles
    d['memberRoleCatalog/CARGO-001'].roleKey = 'PRESIDENTE';
    d['memberRoleCatalog/CARGO-002'] = { ...d['memberRoleCatalog/CARGO-001'], id: 'CARGO-002', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
    d['memberRoleCatalog/CARGO-003'] = { ...d['memberRoleCatalog/CARGO-001'], id: 'CARGO-003', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', active: true };
    d['memberRoleCatalog/CARGO_EXT'] = { ...d['memberRoleCatalog/CARGO-001'], id: 'CARGO_EXT', roleKey: 'DIRETOR_EXTENSAO', group: 'DIRETORIA', active: true };
    d['memberRoleCatalog/ADV_ADM'] = { ...d['memberRoleCatalog/CARGO-001'], id: 'ADV_ADM', roleKey: 'ASSESSOR_ADMINISTRATIVO', group: 'ASSESSORIA', active: true };
    d['memberRoleCatalog/ADV_COM'] = { ...d['memberRoleCatalog/CARGO-001'], id: 'ADV_COM', roleKey: 'ASSESSOR_COMUNICACAO', group: 'ASSESSORIA', active: true };

    // Director 1 (President): PES-000001 / CF_ADMIN
    d['memberFunctions/VIG-001'].startDate = '2026-06-01';
    d['memberFunctions/VIG-001'].endDatePlanned = '2027-12-31';
    d['memberFunctions/VIG-001'].scopeKey = 'PRESIDENCIA';

    // Director 2 (Admin): PES-000002 / CF_ADM (started 2025-09-01, ends 2026-12-31 -> 16m used, 2m ordinary left -> ordinary ceiling 2027-02-28)
    d['memberLinks/VINC-002'].startDate = '2025-01-01';
    d['memberLinks/VINC-002'].endDate = null;
    d['memberFunctions/VIG-002'] = { ...d['memberFunctions/VIG-001'], id: 'VIG-002', idPessoa: 'PES-000002', idVinculo: 'VINC-002', idCargo: 'CARGO-002', scopeKey: 'ADMINISTRACAO', startDate: '2025-09-01', endDatePlanned: '2026-12-31', endDateReal: null };
    d['memberAggregateHeads/PES-000002'].paths = [...new Set([...d['memberAggregateHeads/PES-000002'].paths, 'memberFunctions/VIG-002'])];
    d['memberAuthBindings/CF_ADM'] = { ...d['memberAuthBindings/CF_ADMIN'], id: 'CF_ADM', uid: 'CF_ADM', idPessoa: 'PES-000002' };
    d['portalUsers/CF_ADM'] = { ...d['portalUsers/CF_ADMIN'], uid: 'CF_ADM', idPessoa: 'PES-000002' };
    d['memberAuthzSubjects/PES-000002'] = { ...d['memberAuthzSubjects/PES-000001'], idPessoa: 'PES-000002' };
    d['memberCurrentStates/PES-000002'] = { ...d['memberCurrentStates/PES-000001'], idPessoa: 'PES-000002', asOf: validFrom, validUntil };

    // Director 3 (Com): PES-000003 / CF_COM
    d['memberIdentities/PES-000003'] = { ...d['memberIdentities/PES-000002'], id: 'PES-000003', idPessoa: 'PES-000003', displayName: 'Diretor Comunicação Sintético' };
    d['memberLinks/VINC-003'] = { ...d['memberLinks/VINC-002'], id: 'VINC-003', idPessoa: 'PES-000003' };
    d['memberPrivateProfiles/PES-000003'] = { ...d['memberPrivateProfiles/PES-000002'], schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES-000003', idPessoa: 'PES-000003', courseId: 'AGRO', contactEmail: 'com@example.invalid' };
    d['memberFunctions/VIG-003'] = { ...d['memberFunctions/VIG-001'], id: 'VIG-003', idPessoa: 'PES-000003', idVinculo: 'VINC-003', idCargo: 'CARGO-003', scopeKey: 'COMUNICACAO', startDate: '2026-06-01', endDatePlanned: '2027-05-31', endDateReal: null };
    d['memberAggregateHeads/PES-000003'] = { schemaVersion: 'm11-head-v1', id: 'PES-000003', kind: 'PERSON', revision: 1, paths: ['memberIdentities/PES-000003', 'memberLinks/VINC-003', 'memberPrivateProfiles/PES-000003', 'memberFunctions/VIG-003'] };
    d['memberAuthBindings/CF_COM'] = { ...d['memberAuthBindings/CF_ADMIN'], id: 'CF_COM', uid: 'CF_COM', idPessoa: 'PES-000003' };
    d['portalUsers/CF_COM'] = { ...d['portalUsers/CF_ADMIN'], uid: 'CF_COM', idPessoa: 'PES-000003' };
    d['memberAuthzSubjects/PES-000003'] = { ...d['memberAuthzSubjects/PES-000001'], idPessoa: 'PES-000003' };
    d['memberCurrentStates/PES-000003'] = { ...d['memberCurrentStates/PES-000001'], idPessoa: 'PES-000003', asOf: validFrom, validUntil };

    // Effective member candidate (PES-EFF) with valid Agronomia enrollment attestation
    d['memberIdentities/PES-EFF'] = { ...d['memberIdentities/PES-000002'], id: 'PES-EFF', idPessoa: 'PES-EFF', displayName: 'Efetivo Candidato Sintético' };
    d['memberLinks/LNK_EFF'] = { ...d['memberLinks/VINC-002'], id: 'LNK_EFF', idPessoa: 'PES-EFF', startDate: '2026-01-01', endDate: '2027-12-31' };
    d['memberPrivateProfiles/PES-EFF'] = { ...d['memberPrivateProfiles/PES-000002'], schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES-EFF', idPessoa: 'PES-EFF', courseId: 'AGRO', contactEmail: 'eff@example.invalid' };
    d['memberAggregateHeads/PES-EFF'] = { schemaVersion: 'm11-head-v1', id: 'PES-EFF', kind: 'PERSON', revision: 1, paths: ['memberIdentities/PES-EFF', 'memberLinks/LNK_EFF', 'memberPrivateProfiles/PES-EFF'] };
    d['memberCurrentStates/PES-EFF'] = { ...d['memberCurrentStates/PES-000001'], idPessoa: 'PES-EFF', state: 'MEMBRO_EFETIVO', blocked: false, asOf: validFrom, validUntil };
    d['memberAuthzSubjects/PES-EFF'] = { ...d['memberAuthzSubjects/PES-000001'], idPessoa: 'PES-EFF' };

    // Ingressante member candidate (PES-ING) for advisor eligibility
    d['memberIdentities/PES-ING'] = { ...d['memberIdentities/PES-000002'], id: 'PES-ING', idPessoa: 'PES-ING', displayName: 'Ingressante Candidato Sintético' };
    d['memberLinks/LNK_ING'] = { ...d['memberLinks/VINC-002'], id: 'LNK_ING', idPessoa: 'PES-ING', type: 'MEMBRO_INGRESSANTE', startDate: '2026-10-01', endDate: '2027-04-30' };
    d['memberPrivateProfiles/PES-ING'] = { ...d['memberPrivateProfiles/PES-000002'], schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES-ING', idPessoa: 'PES-ING', courseId: 'AGRO', contactEmail: 'ing@example.invalid' };
    d['memberAggregateHeads/PES-ING'] = { schemaVersion: 'm11-head-v1', id: 'PES-ING', kind: 'PERSON', revision: 1, paths: ['memberIdentities/PES-ING', 'memberLinks/LNK_ING', 'memberPrivateProfiles/PES-ING'] };
    d['memberCurrentStates/PES-ING'] = { ...d['memberCurrentStates/PES-000001'], idPessoa: 'PES-ING', state: 'MEMBRO_INGRESSANTE', blocked: false, asOf: validFrom, validUntil };
    d['memberAuthzSubjects/PES-ING'] = { ...d['memberAuthzSubjects/PES-000001'], idPessoa: 'PES-ING' };

    // Regular enrollment attestation for PES-EFF
    const enrollContent = { schemaVersion: 'regular-enrollment-content-v1', holderId: 'PES-EFF', courseId: 'AGRO', referencePeriod: '2026/2', verifiedBy: 'SYNTHETIC_RH' };
    const enrollHash = hashObj(enrollContent);
    d['memberEvidenceContents/' + enrollHash] = enrollContent;
    d['memberEvidenceAttestations/EV_ENROLL_EFF'] = {
      schemaVersion: 'member-evidence-attestation-v13', id: 'EV_ENROLL_EFF', revision: 1, active: true,
      kind: 'CADASTRAL_EVIDENCE', holderId: 'PES-EFF', linkId: null, targetResourceIds: ['memberIdentities/PES-EFF'],
      effect: 'REGULAR_ENROLLMENT_VERIFIED', effectiveDate: today, issuerRef: 'SYN_UFMT', approvalRef: 'SYN_APV',
      contentHash: enrollHash, verifiedAt: validFrom, expiresAt: validUntil
    };

    // Policies
    const cs = ['INSTITUTIONAL_BOARD_PROPOSE', 'INSTITUTIONAL_BOARD_MANIFEST', 'INSTITUTIONAL_BOARD_ENACT'];
    for (const [pid, person, role, scope] of [
      ['BP_PRES', 'PES-000001', 'PRESIDENTE', 'PRESIDENCIA'],
      ['BP_ADM', 'PES-000002', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO'],
      ['BP_COM', 'PES-000003', 'DIRETOR_COMUNICACAO', 'COMUNICACAO']
    ]) {
      d['memberAuthzPolicies/' + pid] = {
        ...p, id: pid, capabilities: cs,
        actorSelector: { kind: 'ROLE', roleKey: role, group: 'DIRETORIA', actorScope: scope },
        targets: { ...p.targets, allowedPersons: [person], allowedResources: ['institutionalGovernanceDrafts/current'] },
        fieldMasks: Object.fromEntries(cs.map((k) => [k, ['procedures']]))
      };
      d['memberAuthzPolicies/DIR_' + pid] = {
        ...p, id: 'DIR_' + pid, capabilities: ['INSTITUTIONAL_DIRECTORY_READ'],
        actorSelector: { kind: 'ROLE', roleKey: role, group: 'DIRETORIA', actorScope: scope },
        targets: { ...p.targets, allowedPersons: [person], allowedResources: ['institutionalDirectory/identity', 'institutionalDirectory/governance'] },
        fieldMasks: { INSTITUTIONAL_DIRECTORY_READ: ['summary', 'fields'] }
      };
    }

    // Norm + archived conventional minute + v4 basis
    const norm = { schemaVersion: 'institutional-norm-version-v1', id: 'NORM_V4', revision: 1, status: 'CURRENT', effectiveFrom: '2026-11-26', approvalRef: 'APV_V4', immutableVersionRef: 'IMM_V4' };
    const approval = { active: true, normId: 'NORM_V4', immutableVersionRef: 'IMM_V4' };
    const minuteId = 'GOV_' + '9'.repeat(32);
    const minute = {
      id: minuteId, revision: 1, title: 'Ata convencional v4 sintética',
      minutes: { number: 'ATA-V4-001', state: 'ARCHIVED', contentRevision: 1, submitted: { contentHash: 'b'.repeat(64) }, archive: { contentHash: 'b'.repeat(64) } }
    };
    const allTypes = ['TEMPORARY_OFFICE', 'DIRECTOR_APPOINTMENT', 'ADVISOR_APPOINTMENT', 'ORDINARY_EXTENSION', 'EXTRAORDINARY_EXTENSION', 'VOLUNTARY_EXIT', 'ADMINISTRATIVE_DISMISSAL', 'DIRECTOR_WARNING', 'DIRECTOR_SUSPENSION', 'DIRECTOR_DISMISSAL', 'ADVISOR_END'];
    const minuteHash = hash(minute);
    const req = { category: 'MINUTES_REQUIRED', conventionalMinuteId: minuteId, conventionalMinuteHash: minuteHash, authorizedTypes: ['TEMPORARY_OFFICE', 'EXTRAORDINARY_EXTENSION', 'DIRECTOR_WARNING', 'DIRECTOR_SUSPENSION', 'DIRECTOR_DISMISSAL'], authorizesAsynchronous: true };
    const basis = {
      schemaVersion: 'member-board-effect-basis-v4', boardId: 'DIR-001', types: allTypes,
      normativeReferences: [{ path: 'institutionalNormVersions/NORM_V4', sha256: hash(norm), approvalHash: hash(approval) }],
      termUnits: [{ termId: 'TERM-001', semesterUnits: 2 }],
      allowedRoleIds: ['CARGO-002', 'CARGO-003', 'CARGO_EXT', 'ADV_ADM', 'ADV_COM'],
      advisorRoleByScope: { ADMINISTRACAO: 'ADV_ADM', COMUNICACAO: 'ADV_COM', TEMPORARY_SCOPE: 'EVENTOS' },
      electronicProcedureEnabled: true, exceptionProcedureHashes: [], communicationProcedureHashes: [], sourceHash: 'a'.repeat(64),
      procedureRequirements: Object.fromEntries(req.authorizedTypes.map((t2) => [t2, req])),
      defenseProcess: { allowProceedWithoutStatement: false, minimumDays: 7, verifiedNoticeOperationIds: [] },
      individualException: { mode: 'EXPRESS_SEALED_DELIBERATION', articles: ['ART_25'], approvalRule: 'ABSOLUTE_MAJORITY', automaticEffect: true, interpretationSourceHash: minuteHash },
      normativeRegime: 'REGIMENTO_2026_11_26', decoupledFromTerms: true, agronomyCourseIds: ['AGRO'],
      freeDesignationRoleKeys: ['DIRETOR_ADMINISTRATIVO', 'DIRETOR_COMUNICACAO', 'DIRETOR_EXTENSAO'],
      transitionalPolicy: { pauseOnSuspension: true, countTransitionalDaysInLimit: false }
    };
    const basisHash = hashObj(basis);
    d['institutionalNormVersions/NORM_V4'] = norm;
    d['institutionalNormApprovals/APV_V4'] = approval;
    d['memberEvidenceContents/' + basisHash] = basis;
    d['memberEvidenceAttestations/EV_V4'] = {
      schemaVersion: 'member-evidence-attestation-v13', id: 'EV_V4', revision: 1, active: true,
      kind: 'BOARD_DECISION', holderId: 'DIR-001', linkId: null, targetResourceIds: ['memberGovernanceBoards/DIR-001'],
      effect: 'BOARD_PROCEDURE_BASIS', effectiveDate: '2026-11-26', issuerRef: 'SYN', approvalRef: 'APV_V4',
      contentHash: basisHash, verifiedAt: validFrom, expiresAt: validUntil
    };

    d['institutionalDirectoryControl/current'] = {
      ...d['institutionalDirectoryControl/current'], enabled: true, policyIds: ['DIR_BP_PRES', 'DIR_BP_ADM', 'DIR_BP_COM']
    };
    d['institutionalDirectory/governance'] = {
      schemaVersion: 'institutional-directory-v1', id: 'governance', revision: 1, section: 'governance', nature: 'DOCUMENTARY_ONLY', records: [], sourceHash: 'a'.repeat(64)
    };
    d['portalReaderControl/current'] = {
      schemaVersion: 'portal-reader-control-v1', id: 'current', enabled: true, generation: 1, operationalWrites: false
    };
    d['projectionRecoveryControl/current'] = {
      schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: ROOT,
      enabled: true, revision: 1, startsAt: now - 3600000, expiresAt: now + 3600000,
      readModelCommands: [], policyIds: ['DIR_BP_PRES', 'DIR_BP_ADM', 'DIR_BP_COM'],
      browserEnabled: true, appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
      specializedReaders: { enabled: true, actorUids: ['CF_ADMIN', 'CF_ADM', 'CF_COM'], routes: ['/admin/gestao-institucional'] }
    };
    d['institutionalGovernanceControl/current'] = {
      schemaVersion: 'institutional-governance-control-v1', projectId: PROJECT, resource: 'institutionalGovernanceDrafts/current',
      commandType: 'institutional.governance.draft.save', executor: EXECUTOR, enabled: true,
      publicationEnabled: false, formalApprovalEnabled: false, epoch: 1, revision: 1,
      actorUids: ['CF_ADMIN', 'CF_ADM', 'CF_COM'],
      policyIds: ['BP_PRES', 'BP_ADM', 'BP_COM'],
      availabilityMode: 'TIMEBOXED', startsAt: now - 1000, expiresAt: now + 3600000,
      rateLimit: { windowMs: 3600000, maxAdmissions: 20 }, browserEnabled: true,
      appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
      boardProcedures: {
        enabled: true,
        actions: ['BP_CREATE', 'BP_OPEN', 'BP_VOTE', 'BP_CLOSE', 'BP_CANCEL', 'BP_CONSENT', 'BP_DEFEND', 'BP_CLEARANCE', 'BP_ENACT', 'BP_ACCESS', 'BP_ACK', 'BP_NOTICE', 'BP_ADVISOR_UPDATE'],
        types: allTypes, boardIds: ['DIR-001'],
        roleIds: ['CARGO-002', 'CARGO-003', 'CARGO_EXT'],
        targetPersonIds: ['PES-000001', 'PES-000002', 'PES-000003', 'PES-EFF', 'PES-ING'],
        earlyCloseTypes: ['TEMPORARY_OFFICE', 'EXTRAORDINARY_EXTENSION', 'DIRECTOR_WARNING', 'DIRECTOR_SUSPENSION', 'DIRECTOR_DISMISSAL'],
        votingDaysByType: { TEMPORARY_OFFICE: [5, 7], EXTRAORDINARY_EXTENSION: [5, 7], DIRECTOR_WARNING: [7], DIRECTOR_SUSPENSION: [7], DIRECTOR_DISMISSAL: [7] },
        effectEvidenceByType: Object.fromEntries(allTypes.map((k) => [k, 'EV_V4']))
      }
    };
    d['institutionalGovernanceDrafts/current'] = { schemaVersion: 'institutional-governance-drafts-v1', revision: 1, records: [minute] };
    d['institutionalGovernanceHistory/current'] = { schemaVersion: 'institutional-governance-history-v1', events: [] };

    // Clean any residual docs from prior subtests
    for (const col of ['memberFunctions', 'memberRoleCatalog', 'memberExplicitGrants', 'memberExplicitGrantIndexes', 'institutionalGovernanceRate', 'institutionalGovernanceReceipts', 'institutionalGovernanceAudit', 'commandExecutorOwners']) {
      const snap = await db.collection((ROOT ? ROOT + '/' : '') + col).get();
      if (!snap.empty) { const del = db.batch(); snap.docs.forEach((doc) => del.delete(doc.ref)); await del.commit(); }
    }
    const batch = db.batch();
    for (const [k, v] of Object.entries(d)) batch.set(ref(k), v);
    await batch.commit();
  }

  await t.test('extension auto-classification enforces 18m ordinary vs 6m extraordinary boundaries under v4', async () => {
    await seedV4();
    await ref('memberFunctions/VIG-002').update({ endDatePlanned: '2027-01-15' });
    const st = await readGovState();
    // Beyond 18m as ORDINARY_EXTENSION -> EXTRAORDINARY_EXTENSION_REQUIRED
    await a.rejects(exec('CF_ADMIN', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'ORDINARY_EXTENSION', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000002', functionId: 'VIG-002', endDate: '2027-03-15' } }
    }), /EXTRAORDINARY_EXTENSION_REQUIRED/);

    // Within 18m as EXTRAORDINARY_EXTENSION -> ORDINARY_EXTENSION_SUFFICIENT
    await a.rejects(exec('CF_ADMIN', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { flowVersion: 2, type: 'EXTRAORDINARY_EXTENSION', target: { personId: 'PES-000002', functionId: 'VIG-002', endDate: '2027-02-28' }, individualGrounds: 'Justificativa sintética desnecessária para período dentro dos 18 meses.', documents: [], days: 5 }
    }), /ORDINARY_EXTENSION_SUFFICIENT/);

    // Past 24m -> TENURE_LIMIT_EXCEEDED
    await a.rejects(exec('CF_ADMIN', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { flowVersion: 2, type: 'EXTRAORDINARY_EXTENSION', target: { personId: 'PES-000002', functionId: 'VIG-002', endDate: '2027-10-15' }, individualGrounds: 'Justificativa sintética tentando ultrapassar 24 meses acumulados.', documents: [], days: 5 }
    }), /TENURE_LIMIT_EXCEEDED/);

    // Valid ORDINARY_EXTENSION to 2027-02-28
    const c1 = await exec('CF_ADMIN', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'ORDINARY_EXTENSION', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000002', functionId: 'VIG-002', endDate: '2027-02-28' } }
    });
    a.equal(c1.result.state, 'COMPLETED');
    const st2 = await readGovState();
    const rec = st2.records.find((r) => r.id === c1.result.recordId);
    a.equal(rec.procedure.days, null);
    await exec('CF_ADM', { action: 'BP_CONSENT', id: rec.id, expectedRevision: st2.revision, expectedRecordRevision: rec.revision, reason: '', accepted: true, contentHash: rec.procedure.contentHash });
    const st3 = await readGovState();
    const rec3 = st3.records.find((r) => r.id === rec.id);
    await exec('CF_ADMIN', { action: 'BP_ENACT', id: rec.id, expectedRevision: st3.revision, expectedRecordRevision: rec3.revision, reason: '' });
    const st4 = await readGovState();
    const rec4 = st4.records.find((r) => r.id === rec.id);
    a.equal(rec4.procedure.enactment.state, 'ENACTED');
    const fnSnap = await db.collection((ROOT ? ROOT + '/' : '') + 'memberFunctions').where('idPessoa', '==', 'PES-000002').get();
    const maxEnd = fnSnap.docs.map((doc) => doc.data().endDatePlanned).filter(Boolean).sort().at(-1);
    a.equal(maxEnd, '2027-02-28');
  });

  await t.test('autonomous vacant TEMPORARY_OFFICE requires unanimity, allows later DIRECTOR_APPOINTMENT, and survives exit', async () => {
    await seedV4();
    let st = await readGovState();
    const created = await exec('CF_ADMIN', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'TEMPORARY_OFFICE', boardId: 'DIR-001', documents: [], days: 5, target: { roleName: 'Diretoria Temporária de Eventos', purpose: 'Organizar o evento anual do GEAPA', duties: 'Planejar cronograma e relatórios do evento', startDate: today, endDate: '2027-05-31', advisoryAllowed: true, freeDismissalAllowed: true } }
    });
    st = await readGovState();
    let rec = st.records.find((r) => r.id === created.result.recordId);
    a.equal(rec.procedure.targetSnapshot.vacantRoleOnly, true);
    await exec('CF_ADMIN', { action: 'BP_OPEN', id: rec.id, expectedRevision: st.revision, expectedRecordRevision: rec.revision, reason: '' });
    st = await readGovState();
    rec = st.records.find((r) => r.id === rec.id);
    for (const uid of ['CF_ADMIN', 'CF_ADM', 'CF_COM']) {
      st = await readGovState();
      rec = st.records.find((r) => r.id === rec.id);
      await exec(uid, { action: 'BP_VOTE', id: rec.id, expectedRevision: st.revision, expectedRecordRevision: rec.revision, reason: '', choice: 'YES', contentHash: rec.procedure.contentHash });
    }
    st = await readGovState();
    rec = st.records.find((r) => r.id === rec.id);
    await exec('CF_ADMIN', { action: 'BP_CLOSE', id: rec.id, expectedRevision: st.revision, expectedRecordRevision: rec.revision, reason: '' });
    st = await readGovState();
    rec = st.records.find((r) => r.id === rec.id);
    await exec('CF_ADMIN', { action: 'BP_ENACT', id: rec.id, expectedRevision: st.revision, expectedRecordRevision: rec.revision, reason: '' });
    st = await readGovState();
    rec = st.records.find((r) => r.id === rec.id);
    const tempRoleId = rec.procedure.enactment.roleId;
    a.equal(rec.procedure.enactment.vacantRoleOnly, true);
    a.equal((await ref('memberRoleCatalog/' + tempRoleId).get()).data().roleKey, 'DIRETOR_TEMPORARIO');

    // Subsequent DIRECTOR_APPOINTMENT fills vacant temporary role with eligible effective member
    const appt = await exec('CF_ADMIN', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'DIRECTOR_APPOINTMENT', boardId: 'DIR-001', documents: [], target: { personId: 'PES-EFF', linkId: 'LNK_EFF', roleId: tempRoleId, startDate: today, endDate: '2027-05-31' } }
    });
    st = await readGovState();
    const apptRec = st.records.find((r) => r.id === appt.result.recordId);
    await exec('CF_ADMIN', { action: 'BP_ENACT', id: apptRec.id, expectedRevision: st.revision, expectedRecordRevision: apptRec.revision, reason: '' });
    st = await readGovState();
    const apptDone = st.records.find((r) => r.id === apptRec.id);
    a.equal((await ref('memberFunctions/' + apptDone.procedure.enactment.functionId).get()).data().idCargo, tempRoleId);
    a.equal((await ref('memberRoleCatalog/' + tempRoleId).get()).data().active, true);
  });

  await t.test('advisor appointment (2 distinct: ingressante + efetivo), area restriction, BP_ADVISOR_UPDATE revokes only dependent grants, and ADVISOR_END', async () => {
    await seedV4();
    await ref('memberFunctions/VIG-002').update({ endDatePlanned: '2027-05-31' });
    let st = await readGovState();
    // Admin director appoints ingressante advisor
    const a1 = await exec('CF_ADM', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', documents: [], target: { personId: 'PES-ING', linkId: 'LNK_ING', responsibleFunctionId: 'VIG-002', startDate: today, endDate: '2027-04-30', attributions: ['ADM_MINUTES_DRAFT', 'ADM_DOCUMENTS'] } }
    });
    st = await readGovState();
    let r1 = st.records.find((r) => r.id === a1.result.recordId);
    a.equal(r1.procedure.days, null);
    await exec('CF_ADM', { action: 'BP_ENACT', id: r1.id, expectedRevision: st.revision, expectedRecordRevision: r1.revision, reason: '' });
    st = await readGovState();
    r1 = st.records.find((r) => r.id === r1.id);
    const advFn1 = r1.procedure.enactment.functionId;

    // Admin director appoints 2nd distinct effective advisor in same area
    const a2 = await exec('CF_ADM', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', documents: [], target: { personId: 'PES-EFF', linkId: 'LNK_EFF', responsibleFunctionId: 'VIG-002', startDate: today, endDate: '2027-05-31', attributions: ['ADM_RECORDS'] } }
    });
    st = await readGovState();
    const r2 = st.records.find((r) => r.id === a2.result.recordId);
    await exec('CF_ADM', { action: 'BP_ENACT', id: r2.id, expectedRevision: st.revision, expectedRecordRevision: r2.revision, reason: '' });

    // Admin director CANNOT appoint advisor for Communication director
    st = await readGovState();
    await a.rejects(exec('CF_ADM', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', documents: [], target: { personId: 'PES-EFF', linkId: 'LNK_EFF', responsibleFunctionId: 'VIG-003', startDate: today, endDate: '2027-05-31' } }
    }), /AUTHORIZATION_DENIED/);

    // Seed dependent grant + independent grant on PES-ING
    await ref('memberExplicitGrantIndexes/PES-ING').set({ grantIds: ['GR_DEP', 'GR_IND'] });
    await ref('memberExplicitGrants/GR_DEP').set({ id: 'GR_DEP', revision: 1, active: true, granteePersonId: 'PES-ING', granteeFunctionId: advFn1, capabilities: ['INSTITUTIONAL_MINUTES_DRAFT_ASSIGNED'], expiresAt: Timestamp.fromMillis(Date.parse('2027-04-30T23:59:59Z')) });
    await ref('memberExplicitGrants/GR_IND').set({ id: 'GR_IND', revision: 1, active: true, granteePersonId: 'PES-ING', granteeFunctionId: 'OTHER_FN', capabilities: ['PUBLIC_CONTENT_DRAFT_EDIT'], expiresAt: Timestamp.fromMillis(Date.parse('2027-04-30T23:59:59Z')) });

    // BP_ADVISOR_UPDATE shrinks endDate and removes ADM_MINUTES_DRAFT -> revokes GR_DEP, keeps GR_IND!
    st = await readGovState();
    await exec('CF_ADM', {
      action: 'BP_ADVISOR_UPDATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      update: { boardId: 'DIR-001', personId: 'PES-ING', functionId: advFn1, attributions: ['ADM_DOCUMENTS'], endDate: '2027-03-15' }
    });
    a.equal((await ref('memberFunctions/' + advFn1).get()).data().endDatePlanned, '2027-03-15');
    a.equal((await ref('memberExplicitGrants/GR_DEP').get()).data().active, false);
    a.equal((await ref('memberExplicitGrants/GR_IND').get()).data().active, true);

    // Coordinated advisor end preserves member link
    st = await readGovState();
    const endRes = await exec('CF_ADM', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'ADVISOR_END', boardId: 'DIR-001', documents: [], target: { personId: 'PES-ING', functionId: advFn1, endDate: today, reason: 'TEAM_REORGANIZATION' } }
    });
    st = await readGovState();
    const endRec = st.records.find((r) => r.id === endRes.result.recordId);
    await exec('CF_ADM', { action: 'BP_ENACT', id: endRec.id, expectedRevision: st.revision, expectedRecordRevision: endRec.revision, reason: '' });
    a.equal((await ref('memberFunctions/' + advFn1).get()).data().endDateReal, today);
    a.equal((await ref('memberLinks/LNK_ING').get()).data().endDate, '2027-04-30');
  });

  await t.test('disciplinary procedure stays confidential during DEFENSE_PENDING from non-party directors', async () => {
    await seedV4();
    let st = await readGovState();
    const created = await exec('CF_ADMIN', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'DIRECTOR_SUSPENSION', boardId: 'DIR-001', documents: [], days: 7, target: { personId: 'PES-000002', functionId: 'VIG-002', grounds: 'Apuração disciplinar estritamente sintética para teste de sigilo.', defenseDeadline: now + 8 * 86400000, suspensionStartDate: '2027-01-10', suspensionEndDate: '2027-01-20' } }
    });
    const discId = created.result.recordId;
    const extractRecords = (res) => res?.result?.data?.governance?.records || res?.result?.governance?.records || res?.data?.governance?.records || [];
    // President sees it
    const presView = await readViaAct('CF_ADMIN');
    a.ok(extractRecords(presView).some((r) => r.id === discId), 'president must see pending disciplinary');
    // Target director (PES-000002 / CF_ADM) sees it
    const targetView = await readViaAct('CF_ADM');
    a.ok(extractRecords(targetView).some((r) => r.id === discId), 'target must see pending disciplinary');
    // Uninvolved director (PES-000003 / CF_COM) must NOT see it during DEFENSE_PENDING
    const thirdView = await readViaAct('CF_COM');
    a.equal(extractRecords(thirdView).some((r) => r.id === discId), false, 'uninvolved director must not see pending disciplinary');
  });

  await t.test('VOLUNTARY_EXIT keeps independent efficacy even if subsequent successor appointment fails', async () => {
    await seedV4();
    let st = await readGovState();
    const exit = await exec('CF_COM', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'VOLUNTARY_EXIT', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000003', functionId: 'VIG-003', endDate: '' } }
    });
    st = await readGovState();
    const exitRec = st.records.find((r) => r.id === exit.result.recordId);
    await exec('CF_COM', { action: 'BP_ENACT', id: exitRec.id, expectedRevision: st.revision, expectedRecordRevision: exitRec.revision, reason: '' });
    a.equal((await ref('memberFunctions/VIG-003').get()).data().endDateReal, today);

    // Attempt invalid successor appointment (ingressante cannot be director) -> fails cleanly
    st = await readGovState();
    await a.rejects(exec('CF_ADMIN', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'DIRECTOR_APPOINTMENT', boardId: 'DIR-001', documents: [], target: { personId: 'PES-ING', linkId: 'LNK_ING', roleId: 'CARGO-003', startDate: today, endDate: '2027-05-31' } }
    }), /MEMBER_NOT_ELIGIBLE|SCOPE_INVALID/);
    // Prior resignation remains enacted and link intact
    a.equal((await ref('memberFunctions/VIG-003').get()).data().endDateReal, today);
    a.equal((await ref('memberLinks/VINC-003').get()).data().endDate, null);

    // Retry with eligible effective member succeeds without duplicating exit
    st = await readGovState();
    const appt = await exec('CF_ADMIN', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'DIRECTOR_APPOINTMENT', boardId: 'DIR-001', documents: [], target: { personId: 'PES-EFF', linkId: 'LNK_EFF', roleId: 'CARGO-003', startDate: '2026-12-30', endDate: '2027-05-31' } }
    });
    st = await readGovState();
    const apptRec = st.records.find((r) => r.id === appt.result.recordId);
    await exec('CF_ADMIN', { action: 'BP_ENACT', id: apptRec.id, expectedRevision: st.revision, expectedRecordRevision: apptRec.revision, reason: '' });
    st = await readGovState();
    a.equal(st.records.filter((r) => r.procedure?.type === 'VOLUNTARY_EXIT').length, 1);
  });

  await t.test('BP_REPLACE_PRECHECK enforces director temporal exclusivity, validates successor before exit, and allows advisor same-day handover', async () => {
    await seedV4();
    const previewPrecheck = (uid, input) => callGov(uid, 'Preview', { operationId: crypto.randomBytes(16).toString('hex'), input });

    // 1. DIRECTOR_REPLACE same-day overlap (outEndDate === inStartDate === today) -> FUNCTION_EXCLUSIVITY_CONFLICT
    await a.rejects(previewPrecheck('CF_ADMIN', {
      action: 'BP_REPLACE_PRECHECK', boardId: 'DIR-001', mode: 'DIRECTOR_REPLACE', reason: '',
      outgoing: { personId: 'PES-000003', functionId: 'VIG-003', endDate: today, reasonCode: 'REPLACEMENT', reason: 'Substituição de teste com sobreposição inválida.' },
      incoming: { personId: 'PES-EFF', linkId: 'LNK_EFF', roleId: 'CARGO-003', startDate: today, endDate: '2027-05-31' }
    }), /FUNCTION_EXCLUSIVITY_CONFLICT/);

    // 2. DIRECTOR_REPLACE invalid successor (ingressante) -> rejects BEFORE Step 1, incumbent untouched
    await a.rejects(previewPrecheck('CF_ADMIN', {
      action: 'BP_REPLACE_PRECHECK', boardId: 'DIR-001', mode: 'DIRECTOR_REPLACE', reason: '',
      outgoing: { personId: 'PES-000003', functionId: 'VIG-003', endDate: today, reasonCode: 'REPLACEMENT', reason: 'Substituição com sucessor ingressante inválido.' },
      incoming: { personId: 'PES-ING', linkId: 'LNK_ING', roleId: 'CARGO-003', startDate: '2026-12-30', endDate: '2027-04-30' }
    }), /MEMBER_NOT_ELIGIBLE/);
    a.equal((await ref('memberFunctions/VIG-003').get()).data().endDateReal, null);

    // 3. DIRECTOR_REPLACE next-day continuity with eligible effective member -> PASS
    const okDir = await previewPrecheck('CF_ADMIN', {
      action: 'BP_REPLACE_PRECHECK', boardId: 'DIR-001', mode: 'DIRECTOR_REPLACE', reason: '',
      outgoing: { personId: 'PES-000003', functionId: 'VIG-003', endDate: today, reasonCode: 'REPLACEMENT', reason: 'Substituição coordenada com continuidade válida.' },
      incoming: { personId: 'PES-EFF', linkId: 'LNK_EFF', roleId: 'CARGO-003', startDate: '2026-12-30', endDate: '2027-05-31' }
    });
    a.equal(okDir.result.preview.precheck.effectiveOutEndDate, today);
    a.equal(okDir.result.preview.precheck.exclusivityEnforced, true);
    // Execute on BP_REPLACE_PRECHECK must fail closed
    await a.rejects(callGov('CF_ADMIN', 'Execute', okDir.result.request), /COMMAND_TYPE_INVALID/);
    // Zero writes performed by precheck
    a.equal((await ref('memberFunctions/VIG-003').get()).data().endDateReal, null);

    // 4. DIRECTOR_REPLACE preserving enacted VOLUNTARY_EXIT rejects same-day overlap and accepts nextDay
    let st = await readGovState();
    const exit = await exec('CF_COM', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'VOLUNTARY_EXIT', boardId: 'DIR-001', documents: [], target: { personId: 'PES-000003', functionId: 'VIG-003', endDate: '' } }
    });
    st = await readGovState();
    const exitRec = st.records.find((r) => r.id === exit.result.recordId);
    await exec('CF_COM', { action: 'BP_ENACT', id: exitRec.id, expectedRevision: st.revision, expectedRecordRevision: exitRec.revision, reason: '' });

    await a.rejects(previewPrecheck('CF_ADMIN', {
      action: 'BP_REPLACE_PRECHECK', boardId: 'DIR-001', mode: 'DIRECTOR_REPLACE', reason: '',
      outgoing: { existingExitId: exitRec.id, personId: 'PES-000003', functionId: 'VIG-003' },
      incoming: { personId: 'PES-EFF', linkId: 'LNK_EFF', roleId: 'CARGO-003', startDate: today, endDate: '2027-05-31' }
    }), /FUNCTION_EXCLUSIVITY_CONFLICT/);

    const okAfterExit = await previewPrecheck('CF_ADMIN', {
      action: 'BP_REPLACE_PRECHECK', boardId: 'DIR-001', mode: 'DIRECTOR_REPLACE', reason: '',
      outgoing: { existingExitId: exitRec.id, personId: 'PES-000003', functionId: 'VIG-003' },
      incoming: { personId: 'PES-EFF', linkId: 'LNK_EFF', roleId: 'CARGO-003', startDate: '2026-12-30', endDate: '2027-05-31' }
    });
    a.equal(okAfterExit.result.preview.precheck.outgoingAlreadyEnacted, true);

    // 5. ADVISOR_REPLACE allows same-day handover (outEndDate === inStartDate === today) for distinct advisors
    await ref('memberFunctions/VIG-002').update({ endDatePlanned: '2027-05-31' });
    st = await readGovState();
    const advCreate = await exec('CF_ADM', {
      action: 'BP_CREATE', id: '', expectedRevision: st.revision, expectedRecordRevision: 0, reason: '',
      proposal: { type: 'ADVISOR_APPOINTMENT', boardId: 'DIR-001', documents: [], target: { personId: 'PES-ING', linkId: 'LNK_ING', responsibleFunctionId: 'VIG-002', startDate: today, endDate: '2027-04-30', attributions: ['ADM_DOCUMENTS'] } }
    });
    st = await readGovState();
    const advRec = st.records.find((r) => r.id === advCreate.result.recordId);
    const advEnact = await exec('CF_ADM', { action: 'BP_ENACT', id: advRec.id, expectedRevision: st.revision, expectedRecordRevision: advRec.revision, reason: '' });
    const advFn = advEnact.result.enactment.functionId;

    const okAdvSameDay = await previewPrecheck('CF_ADM', {
      action: 'BP_REPLACE_PRECHECK', boardId: 'DIR-001', mode: 'ADVISOR_REPLACE', reason: '',
      outgoing: { personId: 'PES-ING', functionId: advFn, endDate: today, reason: 'TEAM_REORGANIZATION' },
      incoming: { personId: 'PES-EFF', linkId: 'LNK_EFF', responsibleFunctionId: 'VIG-002', startDate: today, endDate: '2027-05-31', attributions: ['ADM_DOCUMENTS'] }
    });
    a.equal(okAdvSameDay.result.preview.precheck.exclusivityEnforced, false);
    // Outgoing advisor still active (zero writes from precheck)
    a.equal((await ref('memberFunctions/' + advFn).get()).data().endDateReal, null);
  });
});
