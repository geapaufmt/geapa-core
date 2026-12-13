'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');
const { createDomain } = require('../src/domain.cjs');
const { setup } = require('./people-fixture.cjs');
const {
  SCHEMA_VERSION_CONSOLIDATED,
  computeNameManifestDigest,
  parseAjusteDeNomesCsv,
  planNominalConsolidation,
  validateProdNameApplyOptions,
  applyAuthorizedNameRegularization
} = require('../scripts/member-name-regularization-manifest.cjs');

test('f4MemberNames_: handles compound names, particles, agnomes, compound surnames (São José), mononyms, nickname, legacy preferredName, passive socialName, and homonyms', () => {
  const domain = createDomain(() => {});
  const out = JSON.parse(domain.run(`() => {
    const N = f4MemberNames_();
    return {
      mononymNull: N.validateStructured('Cher', null, 'Cher'),
      mononymEmpty: N.composeFullName('Madonna', ''),
      everydayMononym: N.everydayName({ givenNames: 'Cher', familyNames: null, fullName: 'Cher' }),
      everydayCompoundGiven: N.everydayName({ givenNames: 'João Pedro', familyNames: 'da Silva Pereira' }),
      everydayCompoundSurname: N.everydayName({ givenNames: 'Beatriz', familyNames: 'Oliveira de São José' }),
      everydayAgnome: N.everydayName({ givenNames: 'Carlos Henrique', familyNames: 'Ferreira Neto' }),
      everydayAgnomeParticle: N.everydayName({ givenNames: 'Marcos', familyNames: 'da Silva Júnior' }),
      everydayNickname: N.everydayName({ givenNames: 'Gabriela', familyNames: 'de Souza', nickname: 'Gabi' }),
      everydayPrefSingle: N.everydayName({ givenNames: 'Gabriela', familyNames: 'de Souza', preferredName: 'Gabi' }),
      everydayPrefMulti: N.everydayName({ givenNames: 'Maria Eduarda', familyNames: 'Costa', preferredName: 'Duda Costa' }),
      everydaySocial: N.everydayName({ givenNames: 'Registro Civil', familyNames: 'Sobrenome', socialName: 'Lucas Andrade Silva' }),
      greetingNick: N.greetingName({ givenNames: 'Gabriel', familyNames: 'Almeida', nickname: 'Biel', preferredName: 'Outro' }),
      greetingPref: N.greetingName({ givenNames: 'Gabriel', familyNames: 'Almeida', preferredName: 'Gabe' }),
      disambiguated: N.disambiguateEverydayNames([
        { idPessoa: 'P_1', givenNames: 'Gabriel Henrique', familyNames: 'de Almeida', institutionalCode: 'GEAPA-000097' },
        { idPessoa: 'P_2', givenNames: 'Gabriel Augusto', familyNames: 'de Almeida', institutionalCode: 'GEAPA-000102' },
        { idPessoa: 'P_3', givenNames: 'Lucas', familyNames: 'Pereira Costa', institutionalCode: 'GEAPA-000103' },
        { idPessoa: 'P_4', givenNames: 'Mariana', familyNames: 'Souza', institutionalCode: 'GEAPA-000104' },
        { idPessoa: 'P_5', givenNames: 'Mariana', familyNames: 'Souza', institutionalCode: 'GEAPA-000105' },
        { idPessoa: 'P_6', givenNames: 'Lucas', familyNames: 'Silva', nickname: 'Lukinha', institutionalCode: 'GEAPA-000106' },
        { idPessoa: 'P_7', givenNames: 'Lucas', familyNames: 'Mendes', nickname: 'Lukinha', institutionalCode: 'GEAPA-000107' }
      ], { admin: true }),
      privacySafeDisambiguation: N.disambiguateEverydayNames([
        { idPessoa: 'P_S1', givenNames: 'CivilUm', familyNames: 'RegistroUm', socialName: 'Samira Andrade Costa', institutionalCode: 'GEAPA-000201' },
        { idPessoa: 'P_S2', givenNames: 'CivilDois', familyNames: 'RegistroDois', socialName: 'Samira Andrade Costa', institutionalCode: 'GEAPA-000202' },
        { idPessoa: 'P_S3', givenNames: 'CivilTres', familyNames: 'RegistroTres', socialName: 'Samira Ferreira Costa', institutionalCode: 'GEAPA-000203' },
        { idPessoa: 'P_N1', givenNames: 'João Civil', familyNames: 'Oliveira', nickname: 'Juca', institutionalCode: 'GEAPA-000204' },
        { idPessoa: 'P_N2', givenNames: 'Pedro Civil', familyNames: 'Oliveira', nickname: 'Juca', institutionalCode: 'GEAPA-000205' },
        { idPessoa: 'P_P1', givenNames: 'Maria Civil', familyNames: 'Costa Lima', preferredName: 'Duda Costa', institutionalCode: 'GEAPA-000206' },
        { idPessoa: 'P_P2', givenNames: 'Helena Civil', familyNames: 'Santos Silva', preferredName: 'Duda Costa', institutionalCode: 'GEAPA-000207' },
        { idPessoa: 'P_P3', givenNames: 'Gabriela Civil', familyNames: 'Almeida Souza', preferredName: 'Gabi', institutionalCode: 'GEAPA-000208' },
        { idPessoa: 'P_P4', givenNames: 'Giovana Civil', familyNames: 'Lima Souza', preferredName: 'Gabi', institutionalCode: 'GEAPA-000209' },
        { idPessoa: 'P_M1', givenNames: 'Cher', familyNames: null, institutionalCode: 'GEAPA-000210' },
        { idPessoa: 'P_M2', givenNames: 'Cher', familyNames: null, institutionalCode: 'GEAPA-000211' }
      ], { admin: true })
    };
  }`, {}));

  assert.equal(out.mononymNull.fullName, 'Cher');
  assert.equal(out.mononymEmpty, 'Madonna');
  assert.equal(out.everydayMononym, 'Cher');
  assert.equal(out.everydayCompoundGiven, 'João Pereira');
  assert.equal(out.everydayCompoundSurname, 'Beatriz São José');
  assert.equal(out.everydayAgnome, 'Carlos Ferreira Neto');
  assert.equal(out.everydayAgnomeParticle, 'Marcos Silva Júnior');
  assert.equal(out.everydayNickname, 'Gabi');
  assert.equal(out.everydayPrefSingle, 'Gabi Souza');
  assert.equal(out.everydayPrefMulti, 'Duda Costa');
  assert.equal(out.everydaySocial, 'Lucas Silva');
  assert.equal(out.greetingNick, 'Biel');
  assert.equal(out.greetingPref, 'Gabe');
  assert.equal(out.disambiguated[0], 'Gabriel Henrique Almeida');
  assert.equal(out.disambiguated[1], 'Gabriel Augusto Almeida');
  assert.equal(out.disambiguated[2], 'Lucas Costa');
  assert.equal(out.disambiguated[3], 'Mariana Souza · GEAPA-000104');
  assert.equal(out.disambiguated[4], 'Mariana Souza · GEAPA-000105');
  assert.equal(out.disambiguated[5], 'Lukinha (Silva)');
  assert.equal(out.disambiguated[6], 'Lukinha (Mendes)');
  assert.equal(out.privacySafeDisambiguation[0], 'Samira Andrade Costa · GEAPA-000201');
  assert.equal(out.privacySafeDisambiguation[1], 'Samira Andrade Costa · GEAPA-000202');
  assert.equal(out.privacySafeDisambiguation[2], 'Samira Ferreira Costa');
  assert.equal(out.privacySafeDisambiguation[3], 'Juca (Oliveira) · GEAPA-000204');
  assert.equal(out.privacySafeDisambiguation[4], 'Juca (Oliveira) · GEAPA-000205');
  assert.equal(out.privacySafeDisambiguation[5], 'Duda Costa · GEAPA-000206');
  assert.equal(out.privacySafeDisambiguation[6], 'Duda Costa · GEAPA-000207');
  assert.equal(out.privacySafeDisambiguation[7], 'Gabi Almeida Souza');
  assert.equal(out.privacySafeDisambiguation[8], 'Gabi Lima Souza');
  assert.equal(out.privacySafeDisambiguation[9], 'Cher · GEAPA-000210');
  assert.equal(out.privacySafeDisambiguation[10], 'Cher · GEAPA-000211');
  for (const label of out.privacySafeDisambiguation) {
    assert.equal(/CivilUm|CivilDois|CivilTres|João Civil|Pedro Civil|Maria Civil|Helena Civil|Gabriela Civil|Giovana Civil/.test(label), false);
  }
});

test('f4MemberModel_ & f4MemberProfileContract_: enforce structured name parity, support nickname and passive socialName, and preserve preferredName & required fields', () => {
  const domain = createDomain(() => {});
  const okRes = JSON.parse(domain.run(`() => {
    const M = f4MemberModel_(true);
    const P = f4MemberProfileContract_();
    const C = f4MemberEnrollmentContract_();
    const idOk = M.validate('memberIdentities', {
      schemaVersion: 'm1-memberIdentities-v1',
      id: 'PES-000010',
      revision: 1,
      origin: 'M13_COMMAND',
      idPessoa: 'PES-000010',
      givenNames: 'João Pedro',
      familyNames: 'da Silva',
      displayName: 'João Pedro da Silva',
      technicalAccount: false,
      active: true,
      institutionalCode: 'GEAPA-000010'
    });
    const monoOk = M.validate('memberIdentities', {
      schemaVersion: 'm1-memberIdentities-v1',
      id: 'PES-000011',
      revision: 1,
      origin: 'M13_COMMAND',
      idPessoa: 'PES-000011',
      givenNames: 'Kelsen',
      familyNames: null,
      displayName: 'Kelsen',
      technicalAccount: false,
      active: true
    });
    const privOk = M.validate('memberPrivateProfiles', {
      schemaVersion: 'm1-memberPrivateProfiles-v2',
      id: 'PES-000009',
      revision: 1,
      origin: 'M13_COMMAND',
      idPessoa: 'PES-000009',
      contactEmail: 'pes9@example.invalid',
      academicReference: '20250009',
      preferredName: 'Legado Preservado',
      nickname: 'Apelido Novo',
      socialName: 'Nome Social Passivo'
    });
    const selfPatch = P.patch({ nickname: '  Jota  ' }, true, '2026-12-13');
    const missingRequired = C.completeness(() => null, {}, '2026-12-13').missing;
    return { idOk, monoOk, privOk, selfPatch, missingRequired };
  }`, {}));

  assert.equal(okRes.idOk.displayName, 'João Pedro da Silva');
  assert.equal(okRes.monoOk.familyNames, null);
  assert.equal(okRes.privOk.preferredName, 'Legado Preservado');
  assert.equal(okRes.privOk.nickname, 'Apelido Novo');
  assert.equal(okRes.selfPatch.nickname, 'Jota');
  // Section 4 guardrail: required onboarding fields stay untouched
  assert.deepEqual(okRes.missingRequired, ['cpf', 'birthDate', 'countryCode', 'city', 'courseId']);

  // Divergent displayName or missing paired familyNames rejects
  assert.throws(() => domain.run(`() => f4MemberModel_(true).validate('memberIdentities', {
    schemaVersion: 'm1-memberIdentities-v1', id: 'PES-000010', revision: 1, origin: 'M13_COMMAND',
    idPessoa: 'PES-000010', givenNames: 'João', familyNames: 'Silva', displayName: 'Outro Nome', technicalAccount: false, active: true
  })`, {}), /M1_SCHEMA_INVALID/);

  assert.throws(() => domain.run(`() => f4MemberModel_(true).validate('memberIdentities', {
    schemaVersion: 'm1-memberIdentities-v1', id: 'PES-000010', revision: 1, origin: 'M13_COMMAND',
    idPessoa: 'PES-000010', givenNames: 'João', displayName: 'João', technicalAccount: false, active: true
  })`, {}), /M1_SCHEMA_INVALID/);
});

test('consolidated nominal manifest: handles 15+ dependency hops via batch preload, mononyms, preferredName preservation, historical duplicates exclusion, and idempotency', async () => {
  const ctx = setup('DIRETOR_RECURSOS_HUMANOS', 3);
  const store = new Map(Object.entries(ctx.docs));

  // Set up PERSON_000 with 15 function/board/term hops (which failed old hop<8 limit)
  const id0 = { ...store.get('memberIdentities/PERSON_000'), displayName: 'Beatriz', institutionalCode: 'GEAPA-000015' };
  store.set('memberIdentities/PERSON_000', id0);
  store.set('memberPrivateProfiles/PERSON_000', {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PERSON_000',
    revision: 2,
    origin: 'M13_COMMAND',
    idPessoa: 'PERSON_000',
    preferredName: 'Bia Legada',
    contactEmail: 'bia.syn@example.invalid',
    academicReference: '20250015'
  });
  // Mononym target PERSON_001
  store.set('memberIdentities/PERSON_001', { ...store.get('memberIdentities/PERSON_001'), displayName: 'Zumbi', institutionalCode: 'GEAPA-000016' });
  // Already portal-native PERSON_002 absent from CSV
  store.set('memberIdentities/PERSON_002', { ...store.get('memberIdentities/PERSON_002'), displayName: 'Portal Nativo Silva', institutionalCode: 'GEAPA-000102' });

  // Add 10 extra historical governance boards/terms/functions on PERSON_000 so naive hop loop > 8
  const head0 = store.get('memberAggregateHeads/PERSON_000');
  const link0 = store.get('memberLinks/LINK-000') || Object.values(ctx.docs).find(d => d.schemaVersion === 'm1-memberLinks-v1' && d.idPessoa === 'PERSON_000');
  const role0 = Object.values(ctx.docs).find(d => d.schemaVersion === 'm1-memberRoleCatalog-v1' && d.group === 'ASSESSORIA') || Object.values(ctx.docs).find(d => d.schemaVersion === 'm1-memberRoleCatalog-v1');
  if (link0 && role0) {
    const startMs = Date.parse(link0.startDate + 'T00:00:00Z');
    const maxEndMs = link0.endDate ? Date.parse(link0.endDate + 'T00:00:00Z') : startMs + 365 * 86400000;
    for (let i = 1; i <= 10; i++) {
      const bId = 'BRD_HIST_' + i;
      const tId = 'TRM_HIST_' + i;
      const relId = 'BT_HIST_' + i;
      const fnId = 'VIG_HIST_' + i;
      const sMs = Math.min(startMs + (i - 1) * 10 * 86400000, maxEndMs - 5 * 86400000);
      const eMs = Math.min(sMs + 4 * 86400000, maxEndMs);
      const start = new Date(sMs).toISOString().slice(0, 10);
      const end = new Date(eMs).toISOString().slice(0, 10);
      store.set('memberGovernanceBoards/' + bId, { schemaVersion: 'm1-memberGovernanceBoards-v1', id: bId, revision: 1, origin: 'SYNTHETIC', name: 'Dir ' + i, startDate: start, endDate: end });
      store.set('memberGovernanceTerms/' + tId, { schemaVersion: 'm1-memberGovernanceTerms-v1', id: tId, revision: 1, origin: 'SYNTHETIC', name: 'Term ' + i, startDate: start, endDate: end });
      store.set('memberGovernanceBoardTerms/' + relId, { schemaVersion: 'm1-memberGovernanceBoardTerms-v1', id: relId, revision: 1, origin: 'SYNTHETIC', idDiretoria: bId, idTermo: tId, startDate: start, endDate: end });
      store.set('memberBoardHeads/' + bId, { schemaVersion: 'm11-head-v1', id: bId, kind: 'BOARD', revision: 1, paths: ['memberGovernanceBoards/' + bId, 'memberGovernanceBoardTerms/' + relId] });
      store.set('memberFunctions/' + fnId, {
        schemaVersion: 'm1-memberFunctions-v1',
        id: fnId,
        revision: 1,
        origin: 'SYNTHETIC',
        idPessoa: 'PERSON_000',
        idVinculo: link0.id,
        idCargo: role0.id,
        scopeKey: 'ADMINISTRACAO',
        idDiretoria: bId,
        idTermo: tId,
        startDate: start,
        endDatePlanned: end,
        endDateReal: end
      });
      head0.paths.push('memberFunctions/' + fnId);
    }
  }

  const csvRows = parseAjusteDeNomesCsv(
    'Código GEAPA,Nome Completo,NOME,SOBRENOME\n' +
    'PERSON_000,Beatriz Oliveira de São José,Beatriz,Oliveira de São José\n' +
    'PERSON_001,Zumbi,Zumbi,\n' +
    'PES-000085,Duplicata Historica Teste,Duplicata Historica,Teste\n'
  );

  const plan = planNominalConsolidation({
    projectId: 'portal-geapa',
    identities: new Map([...store.entries()].filter(([k]) => k.startsWith('memberIdentities/')).map(([k, v]) => [k.split('/')[1], v])),
    currentStates: new Map([
      ['PERSON_000', { idPessoa: 'PERSON_000', state: 'MEMBRO_EFETIVO' }],
      ['PERSON_001', { idPessoa: 'PERSON_001', state: 'EGRESSO' }],
      ['PERSON_002', { idPessoa: 'PERSON_002', state: 'MEMBRO_INGRESSANTE' }]
    ]),
    aggregateHeads: new Map([...store.entries()].filter(([k]) => k.startsWith('memberAggregateHeads/')).map(([k, v]) => [k.split('/')[1], v])),
    privateProfiles: new Map([...store.entries()].filter(([k]) => k.startsWith('memberPrivateProfiles/')).map(([k, v]) => [k.split('/')[1], v])),
    sourceRows: csvRows
  });

  const expectedPending = [...store.entries()]
    .filter(([k, v]) => k.startsWith('memberIdentities/') && !v.technicalAccount && !['PERSON_000', 'PERSON_001'].includes(v.idPessoa))
    .map(([, v]) => v.idPessoa)
    .sort();
  assert.equal(plan.schemaVersion, SCHEMA_VERSION_CONSOLIDATED);
  assert.equal(plan.summary.readyToApplyCount, 2);
  assert.equal(plan.summary.pendingSourceCount, expectedPending.length);
  assert.ok(plan.summary.pendingSourceIds.includes('PERSON_002'));
  assert.deepEqual([...plan.summary.pendingSourceIds].sort(), expectedPending);
  assert.equal(plan.summary.excludedHistoricalDuplicatesCount, 1);
  assert.equal(plan.excludedHistoricalDuplicates[0].idPessoa, 'PES-000085');

  const digest = computeNameManifestDigest(plan);
  validateProdNameApplyOptions('portal-geapa', {
    authorizeProd: true,
    confirmEnvironment: 'PROD',
    approvalRef: 'NOMINAL_CONSOL_TEST_01',
    approvedManifest: plan,
    approvedManifestSha256: digest
  });

  const fakeDb = {
    doc(p) { return { path: p, async set(d) { store.set(p, d); } }; },
    async runTransaction(fn) {
      const writes = [];
      const deletes = [];
      const tx = {
        get: async r => ({ exists: store.has(r.path), data: () => store.get(r.path) }),
        getAll: async (...refs) => refs.map(r => ({ exists: store.has(r.path), data: () => store.get(r.path) })),
        set: (r, d) => writes.push([r.path, d]),
        delete: r => deletes.push(r.path)
      };
      const out = await fn(tx);
      deletes.forEach(p => store.delete(p));
      writes.forEach(([p, d]) => store.set(p, d));
      return out;
    }
  };
  store.set('portalReaderResourceFences/members_operations', { schemaVersion: 'portal-reader-resource-fence-v1', id: 'members_operations', revision: 10 });

  const applyOut = await applyAuthorizedNameRegularization(fakeDb, 'portal-geapa', {
    authorizeProd: true,
    confirmEnvironment: 'PROD',
    approvalRef: 'NOMINAL_CONSOL_TEST_01',
    approvedManifest: plan,
    approvedManifestSha256: digest,
    Timestamp
  });

  assert.equal(applyOut.applied, 2);
  assert.equal(store.get('memberIdentities/PERSON_000').displayName, 'Beatriz Oliveira de São José');
  assert.equal(store.get('memberIdentities/PERSON_000').givenNames, 'Beatriz');
  assert.equal(store.get('memberIdentities/PERSON_000').familyNames, 'Oliveira de São José');
  assert.equal(store.get('memberIdentities/PERSON_001').displayName, 'Zumbi');
  assert.equal(store.get('memberIdentities/PERSON_001').givenNames, 'Zumbi');
  assert.equal(store.get('memberIdentities/PERSON_001').familyNames, null);
  // Private profile and PES-000085 must remain intact / uncreated
  assert.equal(store.get('memberPrivateProfiles/PERSON_000').preferredName, 'Bia Legada');
  assert.equal(store.get('memberPrivateProfiles/PERSON_000').revision, 2);
  assert.equal(store.has('memberIdentities/PES-000085'), false);

  // Re-run is 100% NOOP
  const rerun = await applyAuthorizedNameRegularization(fakeDb, 'portal-geapa', {
    authorizeProd: true,
    confirmEnvironment: 'PROD',
    approvalRef: 'NOMINAL_CONSOL_TEST_01',
    approvedManifest: plan,
    approvedManifestSha256: digest,
    Timestamp
  });
  assert.equal(rerun.applied, 0);
  assert.equal(rerun.noop, 2);
});

test('f4MemberInvitation_.amendment & f4MemberProfileCorrections_: enforce structured nominal AMEND and correction SUBMIT invariants', () => {
  const domain = createDomain(() => {});
  const out = JSON.parse(domain.run(`() => {
    const I = f4MemberInvitation_();
    const W = f4MemberProfileCorrections_();
    const docs = {
      'memberIdentities/P_STR': { schemaVersion: 'm1-memberIdentities-v1', id: 'P_STR', revision: 1, origin: 'M13_COMMAND', idPessoa: 'P_STR', givenNames: 'Ana', familyNames: 'Silva', displayName: 'Ana Silva', technicalAccount: false, active: true },
      'memberIdentities/P_LEG': { schemaVersion: 'm1-memberIdentities-v1', id: 'P_LEG', revision: 1, origin: 'PESSOAS_BASE', idPessoa: 'P_LEG', displayName: 'Ana', technicalAccount: false, active: true },
      'memberAggregateHeads/P_STR': { schemaVersion: 'm11-head-v1', id: 'P_STR', kind: 'PERSON', revision: 1, paths: ['memberIdentities/P_STR'] },
      'memberAggregateHeads/P_LEG': { schemaVersion: 'm11-head-v1', id: 'P_LEG', kind: 'PERSON', revision: 1, paths: ['memberIdentities/P_LEG'] }
    };
    const get = p => docs[p] || null;
    const oldStruct = {
      personId: 'P_STR', status: 'PRE_REGISTERED', draft: true, approval: null,
      registration: { givenNames: 'Ana', familyNames: 'Silva', fullName: 'Ana Silva', email: 'ana@example.invalid', rga: '202610001', phone: '+5566999990000' }
    };
    const amendGiven = I.amendment(get, oldStruct, { field: 'givenNames', value: 'Ana Clara' }, 1763500000000);
    const amendMono = I.amendment(get, oldStruct, { field: 'familyNames', value: null }, 1763500000000);
    let rejectedLegacyFullName = false;
    try { I.amendment(get, oldStruct, { field: 'fullName', value: 'Outro Nome' }, 1763500000000); } catch (e) { rejectedLegacyFullName = e.code === 'COMMAND_PAYLOAD_INVALID'; }

    let rejectedStructDisplayCorr = false;
    const op = 'a'.repeat(32);
    try {
      W.changes(get, {
        operationId: op, commandType: 'members.self.update', ownerUid: 'U_1', target: { personId: 'P_STR' },
        payload: { operation: 'CORRECTION_REQUEST', action: 'SUBMIT', requestId: op, field: 'displayName', value: 'Ana Paula Silva', reason: 'Correção cadastral' },
        decisionRef: null, evidenceRefs: [], expected: { 'memberProfileCorrections/': 0, 'memberProfileCorrectionIndexes/P_STR': 0 }
      }, 1763500000000, () => []);
    } catch (e) { rejectedStructDisplayCorr = e.code === 'COMMAND_PAYLOAD_INVALID'; }

    let rejectedLegacyGivenCorr = false;
    let rejectedLegacyFamilyCorr = false;
    try {
      W.changes(get, {
        operationId: op, commandType: 'members.self.update', ownerUid: 'U_2', target: { personId: 'P_LEG' },
        payload: { operation: 'CORRECTION_REQUEST', action: 'SUBMIT', requestId: op, field: 'givenNames', value: 'Ana Clara', reason: 'Correção cadastral' },
        decisionRef: null, evidenceRefs: [], expected: { ['memberProfileCorrections/' + op]: 0, 'memberProfileCorrectionIndexes/P_LEG': 0 }
      }, 1763500000000, () => []);
    } catch (e) { rejectedLegacyGivenCorr = e.code === 'COMMAND_PAYLOAD_INVALID'; }
    try {
      W.changes(get, {
        operationId: op, commandType: 'members.self.update', ownerUid: 'U_2', target: { personId: 'P_LEG' },
        payload: { operation: 'CORRECTION_REQUEST', action: 'SUBMIT', requestId: op, field: 'familyNames', value: 'Silva', reason: 'Correção cadastral' },
        decisionRef: null, evidenceRefs: [], expected: { ['memberProfileCorrections/' + op]: 0, 'memberProfileCorrectionIndexes/P_LEG': 0 }
      }, 1763500000000, () => []);
    } catch (e) { rejectedLegacyFamilyCorr = e.code === 'COMMAND_PAYLOAD_INVALID'; }

    const allowedLegacyDisplayCorr = W.changes(get, {
      operationId: op, commandType: 'members.self.update', ownerUid: 'U_2', target: { personId: 'P_LEG' },
      payload: { operation: 'CORRECTION_REQUEST', action: 'SUBMIT', requestId: op, field: 'displayName', value: 'Ana Paula', reason: 'Correção cadastral' },
      decisionRef: null, evidenceRefs: [],
      expectedRevisions: [
        { resourceType: 'memberProfileCorrections', id: op, revision: 0 },
        { resourceType: 'memberProfileCorrectionIndexes', id: 'P_LEG', revision: 0 }
      ]
    }, 1763500000000, () => []);

    return {
      amendGiven,
      amendMono,
      rejectedLegacyFullName,
      rejectedStructDisplayCorr,
      rejectedLegacyGivenCorr,
      rejectedLegacyFamilyCorr,
      allowedLegacyDisplayField: allowedLegacyDisplayCorr[0].data.field
    };
  }`, {}));

  assert.equal(out.amendGiven.registration.fullName, 'Ana Clara Silva');
  assert.equal(out.amendGiven.data.givenNames, 'Ana Clara');
  assert.equal(out.amendGiven.data.displayName, 'Ana Clara Silva');
  assert.equal(out.amendMono.registration.familyNames, null);
  assert.equal(out.amendMono.registration.fullName, 'Ana');
  assert.equal(out.amendMono.data.familyNames, null);
  assert.equal(out.rejectedLegacyFullName, true);
  assert.equal(out.rejectedStructDisplayCorr, true);
  assert.equal(out.rejectedLegacyGivenCorr, true);
  assert.equal(out.rejectedLegacyFamilyCorr, true);
  assert.equal(out.allowedLegacyDisplayField, 'displayName');
});
