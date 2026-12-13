'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');
const { setup } = require('./people-fixture.cjs');
const {
  SCHEMA_VERSION,
  computeNameManifestDigest,
  planNameRegularization,
  validateProdNameApplyOptions,
  applyAuthorizedNameRegularization
} = require('../scripts/member-name-regularization-manifest.cjs');

test('/admin/pessoas/detalhe derives entryDate, canonical events, boardName/group, and assessor responsibleDirectorName without private reads', () => {
  const ctx = setup('DIRETOR_RECURSOS_HUMANOS', 4);
  const pid = 'PERSON_000';
  const dirPerson = 'PES-000001';
  ctx.docs['memberLinks/LINK_0'] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: 'LINK_0',
    revision: 1,
    origin: 'SYNTHETIC',
    idPessoa: pid,
    type: 'MEMBRO_INGRESSANTE',
    startDate: '2025-01-01',
    endDate: null,
    exitDate: null
  };
  ctx.docs['memberEvents/EVT_0'] = {
    schemaVersion: 'm1-memberEvents-v1',
    id: 'EVT_0',
    revision: 1,
    origin: 'SYNTHETIC',
    idPessoa: pid,
    idVinculo: 'LINK_0',
    type: 'INGRESSO',
    effect: 'INGRESSO',
    effectiveDate: '2025-01-01',
    endDate: null,
    supersedes: null,
    correctionPath: null,
    prior: null
  };
  ctx.docs['memberRoleCatalog/ROLE_ASSESSOR'] = {
    schemaVersion: 'm1-memberRoleCatalog-v1',
    id: 'ROLE_ASSESSOR',
    revision: 1,
    origin: 'SYNTHETIC',
    roleKey: 'ASSESSOR_ADMINISTRATIVO_1',
    group: 'ASSESSORIA',
    active: true
  };
  const existingFn = ctx.docs['memberFunctions/VIG-001'];
  ctx.docs['memberFunctions/VIG_ADV_0'] = {
    schemaVersion: 'm1-memberFunctions-v3',
    id: 'VIG_ADV_0',
    revision: 1,
    origin: 'BOARD_PROCEDURE',
    idPessoa: pid,
    idVinculo: 'LINK_0',
    idCargo: 'ROLE_ASSESSOR',
    scopeKey: 'ADMINISTRACAO',
    idDiretoria: existingFn.idDiretoria,
    idTermo: existingFn.idTermo,
    startDate: existingFn.startDate,
    endDatePlanned: existingFn.endDatePlanned,
    endDateReal: null,
    occupationId: 'VIG_ADV_0',
    cancelled: false
  };
  ctx.docs['memberAggregateHeads/' + pid].paths.push('memberEvents/EVT_0', 'memberFunctions/VIG_ADV_0');
  ctx.docs['institutionalGovernanceDrafts/current'] = {
    schemaVersion: 'institutional-governance-drafts-v1',
    revision: 1,
    records: [
      {
        id: 'GOV_11111111111111111111111111111111',
        kind: 'BOARD_PROCEDURE',
        procedure: {
          type: 'ADVISOR_APPOINTMENT',
          boardId: existingFn.idDiretoria,
          enactment: {
            state: 'ENACTED',
            functionId: 'VIG_ADV_0',
            responsibleFunctionId: 'VIG-001'
          }
        }
      }
    ]
  };
  const expectedDirName = ctx.docs['memberIdentities/' + dirPerson].displayName;

  ctx.reads.length = 0;
  const res = ctx.read({ personId: pid }, true);
  assert.equal(res.ok, true);
  assert.equal(res.data.entryDate, '2025-01-01');
  assert.equal(res.data.history.events.length, 1);
  assert.equal(res.data.history.events[0].type, 'INGRESSO');
  assert.equal(res.data.history.events[0].effectiveDate, '2025-01-01');
  assert.equal(res.data.functions.length, 1);
  assert.equal(res.data.functions[0].responsibleDirectorName, expectedDirName);
  assert.equal(res.data.presentation.tenures.length, 1);
  assert.equal(res.data.presentation.tenures[0].responsibleDirectorName, expectedDirName);
  assert.equal(ctx.reads.includes('memberPrivateProfiles/' + pid), false);
});

test('member-name-regularization-manifest: planner detects single-word names, preserves preferredName, enforces PROD gates, and writes PII-free audit', async () => {
  const ctx = setup('DIRETOR_RECURSOS_HUMANOS', 3);
  const store = new Map(Object.entries(ctx.docs));
  // Make PERSON_000 single-word with an existing preferredName
  const id0 = { ...store.get('memberIdentities/PERSON_000') };
  store.set('memberIdentities/PERSON_000', id0);
  id0.displayName = 'Mariana';
  id0.institutionalCode = 'GEAPA-000010';
  const priv0 = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PERSON_000',
    revision: 1,
    origin: 'SYNTHETIC',
    idPessoa: 'PERSON_000',
    preferredName: 'Mari',
    contactEmail: 'mari.syn@example.invalid',
    academicReference: '2024110000'
  };
  store.set('memberPrivateProfiles/PERSON_000', priv0);
  // PERSON_001 multi-word
  store.set('memberIdentities/PERSON_001', { ...store.get('memberIdentities/PERSON_001'), displayName: 'Carlos Henrique Souza' });
  // Synthetic >= 900000 excluded
  store.set('memberIdentities/PES-990001', { ...id0, id: 'PES-990001', idPessoa: 'PES-990001', displayName: 'Sintetico' });
  store.set('memberCurrentStates/PERSON_000', { idPessoa: 'PERSON_000', state: 'MEMBRO_EFETIVO' });
  store.set('memberCurrentStates/PERSON_001', { idPessoa: 'PERSON_001', state: 'MEMBRO_EFETIVO' });
  store.set('memberCurrentStates/PERSON_002', { idPessoa: 'PERSON_002', state: 'SEM_VINCULO' });

  const plan = planNameRegularization({
    projectId: 'portal-geapa',
    identities: new Map([...store.entries()].filter(([k]) => k.startsWith('memberIdentities/')).map(([k, v]) => [k.split('/')[1], v])),
    currentStates: new Map([...store.entries()].filter(([k]) => k.startsWith('memberCurrentStates/')).map(([k, v]) => [k.split('/')[1], v])),
    aggregateHeads: new Map([...store.entries()].filter(([k]) => k.startsWith('memberAggregateHeads/')).map(([k, v]) => [k.split('/')[1], v])),
    privateProfiles: new Map([...store.entries()].filter(([k]) => k.startsWith('memberPrivateProfiles/')).map(([k, v]) => [k.split('/')[1], v]))
  });

  assert.equal(plan.schemaVersion, SCHEMA_VERSION);
  assert.equal(plan.summary.incompleteCount, 1);
  assert.equal(plan.summary.incompleteByState.MEMBRO_EFETIVO, 1);
  assert.equal(plan.entries[0].idPessoa, 'PERSON_000');
  assert.equal(plan.entries[0].hasPreferredName, true);
  assert.equal(plan.entries[0].proposedDisplayName, null);

  // Fill authorized institutional source and compute digest
  const approved = structuredClone(plan);
  approved.entries[0].operation = 'REGULARIZE_DISPLAY_NAME';
  approved.entries[0].proposedDisplayName = 'Mariana Silva Duarte';
  approved.entries[0].sourceRef = 'FICHA_CADASTRAL_ATUALIZADA_001';
  const digest = computeNameManifestDigest(approved);

  // Refuses PROD apply without explicit authorization
  assert.throws(() => validateProdNameApplyOptions('portal-geapa', { approvedManifest: approved, approvedManifestSha256: digest }), /PROD_WRITE_FORBIDDEN_IN_CAMPAIGN/);
  assert.throws(() => validateProdNameApplyOptions('portal-geapa', { authorizeProd: true, confirmEnvironment: 'PROD', approvalRef: 'NAME_REG_001', approvedManifest: { ...approved, entries: [{ ...approved.entries[0], proposedDisplayName: 'Mariana' }] }, approvedManifestSha256: computeNameManifestDigest({ ...approved, entries: [{ ...approved.entries[0], proposedDisplayName: 'Mariana' }] }) }), /INVALID_PROPOSED_DISPLAY_NAME/);

  // Mock Firestore DB supporting CAS transaction without stripping Timestamp methods
  const fakeDb = {
    doc(p) { return { path: p, async set(d) { store.set(p, d); } }; },
    async runTransaction(fn) {
      const writes = [];
      const tx = {
        get: async r => ({ exists: store.has(r.path), data: () => store.get(r.path) }),
        getAll: async (...refs) => refs.map(r => ({ exists: store.has(r.path), data: () => store.get(r.path) })),
        set: (r, d) => writes.push([r.path, d])
      };
      const out = await fn(tx);
      writes.forEach(([p, d]) => store.set(p, d));
      return out;
    }
  };
  store.set('portalReaderResourceFences/members_operations', { schemaVersion: 'portal-reader-resource-fence-v1', id: 'members_operations', revision: 10 });

  const applyOut = await applyAuthorizedNameRegularization(fakeDb, 'portal-geapa', {
    authorizeProd: true,
    confirmEnvironment: 'PROD',
    approvalRef: 'NAME_REG_PROD_20261212',
    approvedManifest: approved,
    approvedManifestSha256: digest,
    Timestamp
  });

  assert.equal(applyOut.applied, 1);
  assert.equal(store.get('memberIdentities/PERSON_000').displayName, 'Mariana Silva Duarte');
  assert.equal(store.get('memberIdentities/PERSON_000').institutionalCode, 'GEAPA-000010');
  assert.equal(store.get('memberPortalProfiles/PERSON_000').displayLabel, 'Mariana Silva Duarte');
  assert.equal(store.get('memberPrivateProfiles/PERSON_000').preferredName, 'Mari');
  const audit = store.get('memberAudit/' + applyOut.auditId);
  assert.equal(audit.status, 'COMPLETED');
  assert.equal(JSON.stringify(audit).includes('Mariana'), false);
  assert.equal(JSON.stringify(audit).includes('Duarte'), false);
});

test('/admin/pessoas/detalhe gates entryDate behind history field mask and excludes superseded ingress events', () => {
  // (a) Superseded INGRESSO replaced by RETIFICACAO yields corrected entryDate and excludes superseded event
  const ctxWithHist = setup('DIRETOR_RECURSOS_HUMANOS', 4);
  const pid = 'PERSON_000';
  ctxWithHist.docs['memberLinks/LINK_0'] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: 'LINK_0',
    revision: 1,
    origin: 'SYNTHETIC',
    idPessoa: pid,
    type: 'MEMBRO_INGRESSANTE',
    startDate: '2025-02-15',
    endDate: null,
    exitDate: null
  };
  ctxWithHist.docs['memberEvents/EVT_OLD'] = {
    schemaVersion: 'm1-memberEvents-v1',
    id: 'EVT_OLD',
    revision: 1,
    origin: 'SYNTHETIC',
    idPessoa: pid,
    idVinculo: 'LINK_0',
    type: 'INGRESSO',
    effect: 'INGRESSO',
    effectiveDate: '2025-01-01',
    endDate: null,
    supersedes: null,
    correctionPath: null,
    prior: null
  };
  ctxWithHist.docs['memberEvents/EVT_FIX'] = {
    schemaVersion: 'm1-memberEvents-v1',
    id: 'EVT_FIX',
    revision: 1,
    origin: 'SYNTHETIC',
    idPessoa: pid,
    idVinculo: 'LINK_0',
    type: 'RETIFICACAO',
    effect: 'INGRESSO',
    effectiveDate: '2025-02-15',
    endDate: null,
    supersedes: 'EVT_OLD',
    correctionPath: null,
    prior: null
  };
  ctxWithHist.docs['memberAggregateHeads/' + pid].paths.push('memberEvents/EVT_OLD', 'memberEvents/EVT_FIX');

  const withHist = ctxWithHist.read({ personId: pid }, true);
  assert.equal(withHist.ok, true);
  assert.equal(withHist.data.entryDate, '2025-02-15');
  assert.equal(withHist.data.history.events.length, 1);
  assert.equal(withHist.data.history.events[0].id, 'EVT_FIX');

  // (b) Policy omitting history field mask does NOT expose entryDate
  const ctxNoHist = setup('DIRETOR_RECURSOS_HUMANOS', 4);
  ctxNoHist.docs['memberLinks/LINK_0'] = { ...ctxWithHist.docs['memberLinks/LINK_0'] };
  ctxNoHist.docs['memberEvents/EVT_FIX'] = { ...ctxWithHist.docs['memberEvents/EVT_FIX'], type: 'INGRESSO', effect: 'INGRESSO', supersedes: null };
  ctxNoHist.docs['memberAggregateHeads/' + pid].paths.push('memberEvents/EVT_FIX');
  ctxNoHist.docs['memberAuthzPolicies/PEOPLE_POLICY'].fieldMasks.PEOPLE_DIRECTORY_READ = ['idPessoa', 'displayLabel', 'state'];
  const noHist = ctxNoHist.read({ personId: pid }, true);
  assert.equal(noHist.ok, true);
  assert.equal(noHist.data.entryDate, undefined);
  assert.equal(noHist.data.history, undefined);
});

test('member-name-regularization-manifest: persists IN_PROGRESS resumable audit per mutation and preserves appliedPersonIds across conflict and retry', async () => {
  const ctx = setup('DIRETOR_RECURSOS_HUMANOS', 3);
  const store = new Map(Object.entries(ctx.docs));
  store.set('memberIdentities/PERSON_000', { ...store.get('memberIdentities/PERSON_000'), displayName: 'Ana', institutionalCode: 'GEAPA-000020' });
  store.set('memberIdentities/PERSON_001', { ...store.get('memberIdentities/PERSON_001'), displayName: 'Beto', institutionalCode: 'GEAPA-000021' });
  store.set('memberCurrentStates/PERSON_000', { idPessoa: 'PERSON_000', state: 'MEMBRO_EFETIVO' });
  store.set('memberCurrentStates/PERSON_001', { idPessoa: 'PERSON_001', state: 'MEMBRO_EFETIVO' });
  store.set('memberCurrentStates/PERSON_002', { idPessoa: 'PERSON_002', state: 'SEM_VINCULO' });

  const plan = planNameRegularization({
    projectId: 'portal-geapa',
    identities: new Map([...store.entries()].filter(([k]) => k.startsWith('memberIdentities/')).map(([k, v]) => [k.split('/')[1], v])),
    currentStates: new Map([...store.entries()].filter(([k]) => k.startsWith('memberCurrentStates/')).map(([k, v]) => [k.split('/')[1], v])),
    aggregateHeads: new Map([...store.entries()].filter(([k]) => k.startsWith('memberAggregateHeads/')).map(([k, v]) => [k.split('/')[1], v])),
    privateProfiles: new Map()
  });

  const approved = structuredClone(plan);
  for (const entry of approved.entries) {
    entry.operation = 'REGULARIZE_DISPLAY_NAME';
    entry.proposedDisplayName = entry.idPessoa === 'PERSON_000' ? 'Ana Clara Souza' : 'Beto Henrique Lima';
    entry.sourceRef = 'FICHA_CADASTRAL_002';
  }
  const digest = computeNameManifestDigest(approved);

  // Force transient revision conflict on PERSON_001 while keeping approved manifest & digest fixed
  const origRev1 = store.get('memberIdentities/PERSON_001').revision;
  store.get('memberIdentities/PERSON_001').revision = 999;

  const fakeDb = {
    doc(p) { return { path: p, async set(d) { store.set(p, d); } }; },
    async runTransaction(fn) {
      const writes = [];
      const tx = {
        get: async r => ({ exists: store.has(r.path), data: () => store.get(r.path) }),
        getAll: async (...refs) => refs.map(r => ({ exists: store.has(r.path), data: () => store.get(r.path) })),
        set: (r, d) => writes.push([r.path, d])
      };
      const out = await fn(tx);
      writes.forEach(([p, d]) => store.set(p, d));
      return out;
    }
  };

  await assert.rejects(
    () => applyAuthorizedNameRegularization(fakeDb, 'portal-geapa', {
      authorizeProd: true,
      confirmEnvironment: 'PROD',
      approvalRef: 'NAME_REG_RETRY_TEST',
      approvedManifest: approved,
      approvedManifestSha256: digest,
      Timestamp
    }),
    /IDENTITY_REVISION_CONFLICT/
  );

  // Mid-failure: audit must already exist as IN_PROGRESS with PERSON_000 preserved
  const audits = [...store.entries()].filter(([k]) => k.startsWith('memberAudit/') && store.get(k)?.kind === 'MEMBER_NAME_REGULARIZATION_APPLY');
  assert.equal(audits.length, 1);
  const [auditPath, midAudit] = audits[0];
  assert.equal(midAudit.status, 'IN_PROGRESS');
  assert.equal(midAudit.applied, 1);
  assert.deepEqual(midAudit.appliedPersonIds, ['PERSON_000']);

  // Restore PERSON_001 expected revision and resume with the exact same manifest & digest
  store.get('memberIdentities/PERSON_001').revision = origRev1;
  const resumeOut = await applyAuthorizedNameRegularization(fakeDb, 'portal-geapa', {
    authorizeProd: true,
    confirmEnvironment: 'PROD',
    approvalRef: 'NAME_REG_RETRY_TEST',
    approvedManifest: approved,
    approvedManifestSha256: digest,
    Timestamp
  });
  assert.equal(resumeOut.applied, 1);
  assert.equal(resumeOut.noop, 1);
  const resumedAudit = store.get(auditPath);
  assert.equal(resumedAudit.status, 'COMPLETED');
  assert.equal(resumedAudit.applied, 2);
  assert.deepEqual(resumedAudit.appliedPersonIds, ['PERSON_000', 'PERSON_001']);

  // Idempotent full re-run does NOT wipe previously recorded appliedPersonIds or applied count
  const rerunOut = await applyAuthorizedNameRegularization(fakeDb, 'portal-geapa', {
    authorizeProd: true,
    confirmEnvironment: 'PROD',
    approvalRef: 'NAME_REG_RETRY_TEST',
    approvedManifest: approved,
    approvedManifestSha256: digest,
    Timestamp
  });
  assert.equal(rerunOut.applied, 0);
  assert.equal(rerunOut.noop, 2);
  const rerunAudit = store.get(auditPath);
  assert.equal(rerunAudit.status, 'COMPLETED');
  assert.equal(rerunAudit.applied, 2);
  assert.deepEqual(rerunAudit.appliedPersonIds, ['PERSON_000', 'PERSON_001']);
});
