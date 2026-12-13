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
  assert.equal(out.disambiguated[5], 'Lukinha · GEAPA-000106');
  assert.equal(out.disambiguated[6], 'Lukinha · GEAPA-000107');
  assert.equal(out.privacySafeDisambiguation[0], 'Samira Andrade Costa · GEAPA-000201');
  assert.equal(out.privacySafeDisambiguation[1], 'Samira Andrade Costa · GEAPA-000202');
  assert.equal(out.privacySafeDisambiguation[2], 'Samira Ferreira Costa');
  assert.equal(out.privacySafeDisambiguation[3], 'Juca · GEAPA-000204');
  assert.equal(out.privacySafeDisambiguation[4], 'Juca · GEAPA-000205');
  assert.equal(out.privacySafeDisambiguation[5], 'Duda Costa · GEAPA-000206');
  assert.equal(out.privacySafeDisambiguation[6], 'Duda Costa · GEAPA-000207');
  assert.equal(out.privacySafeDisambiguation[7], 'Gabi Souza · GEAPA-000208');
  assert.equal(out.privacySafeDisambiguation[8], 'Gabi Souza · GEAPA-000209');
  assert.equal(out.privacySafeDisambiguation[9], 'Cher · GEAPA-000210');
  assert.equal(out.privacySafeDisambiguation[10], 'Cher · GEAPA-000211');
  for (const label of out.privacySafeDisambiguation) {
    assert.equal(/CivilUm|CivilDois|CivilTres|João Civil|Pedro Civil|Maria Civil|Helena Civil|Gabriela Civil|Giovana Civil|Oliveira|Almeida|Lima/.test(label), false);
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

test('f4MemberMutationPlan_.planMutation: allows APPLY of structured givenNames/familyNames corrections updating derived displayName while blocking tampering', () => {
  const { seed } = require('./fixtures.cjs');
  const { decode, encode } = require('../src/firestore.cjs');
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const now = f.now;
  docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  docs['memberIdentities/PES-000002'] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: 'PES-000002',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: 'PES-000002',
    givenNames: 'Ana',
    familyNames: 'Silva',
    displayName: 'Ana Silva',
    technicalAccount: false,
    active: true
  };
  const corrGivenId = 'c'.repeat(32);
  const corrFamId = 'd'.repeat(32);
  const basePolicy = docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'];
  docs['memberAuthzPolicies/PROFILE_CORRECT_POLICY'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'PROFILE_CORRECT_POLICY',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_APPROVED',
    issuedAt: basePolicy.issuedAt,
    expiresAt: basePolicy.expiresAt,
    proofKind: 'ROLE',
    capabilities: ['MEMBERS_PROFILE_CORRECT'],
    actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['ADMINISTRACAO'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: ['PES-000002'],
      allowedResources: [
        'memberIdentities/PES-000002',
        'memberProfileCorrectionIndexes/PES-000002',
        'memberProfileCorrections/' + corrGivenId,
        'memberProfileCorrections/' + corrFamId
      ]
    },
    fieldMasks: { MEMBERS_PROFILE_CORRECT: ['displayName', 'givenNames', 'familyNames'] }
  };
  for (const [evId, res] of [
    ['EV_1', ['memberProfileCorrections/' + corrGivenId, 'memberProfileCorrectionIndexes/PES-000002', 'memberIdentities/PES-000002']],
    ['EV_2', ['memberProfileCorrections/' + corrFamId, 'memberProfileCorrectionIndexes/PES-000002', 'memberIdentities/PES-000002']],
    ['EV_3', ['memberIdentities/PES-000002']]
  ]) {
    docs['memberEvidenceAttestations/' + evId] = {
      schemaVersion: 'member-evidence-attestation-v13',
      id: evId,
      revision: 1,
      active: true,
      kind: 'CADASTRAL_EVIDENCE',
      holderId: 'PES-000002',
      linkId: null,
      targetResourceIds: res,
      effect: 'PROFILE_CORRECTION',
      effectiveDate: '2026-12-13',
      issuerRef: 'CF_ADMIN',
      approvalRef: evId === 'EV_1' ? ('CORR_' + corrGivenId) : evId === 'EV_2' ? ('CORR_' + corrFamId) : 'SYN_APPROVED',
      contentHash: 'a'.repeat(64),
      verifiedAt: basePolicy.issuedAt,
      expiresAt: basePolicy.expiresAt
    };
  }
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-portal-v1',
    id: 'portal',
    revision: 1,
    enabled: true,
    approvalRef: 'SYN_APPROVED',
    commands: ['members.self.update', 'members.profile.correct'],
    policyIds: ['PROFILE_CORRECT_POLICY']
  };
  docs['memberProfileCorrectionIndexes/PES-000002'] = {
    schemaVersion: 'member-profile-corrections-index-v1',
    id: 'PES-000002',
    revision: 1,
    requestIds: [corrGivenId],
    activeByField: { givenNames: corrGivenId }
  };
  const touched = new Set();
  const domain = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') {
      touched.add(x.path);
      return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    }
    if (x.kind === 'getAll') {
      for (const p of (x.paths || [])) touched.add(p);
      return JSON.stringify((x.paths || []).map(p => (docs[p] ? encode(docs[p]) : null)));
    }
    if (x.kind === 'inspect') {
      return JSON.stringify({
        environment: 'SYNTHETIC_LOCAL',
        projectId: 'demo-geapa-functions-local',
        database: '(default)',
        readSet: [...touched].map((p) => ({
          path: p,
          exists: !!docs[p],
          updateTime: null,
          revision: docs[p]?.revision ?? docs[p]?.sourceRevision ?? null
        }))
      });
    }
    if (x.kind === 'preview') return JSON.stringify({ transaction: 'NODE_SDK', writes: [] });
    if (x.kind === 'guard') return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'SYN_EXECUTOR', settings: { commands: ['members.self.update', 'members.profile.correct'], policyIds: ['PROFILE_CORRECT_POLICY'], jobs: [] } });
    throw Error('UNEXPECTED_IO_' + x.kind);
  });

  function runApply(corrId, field, op, evId) {
    const ticketId = 'TKT_' + op.slice(0, 12);
    const baseCmd = {
      schemaVersion: 'geapa-members-command-v13',
      operationId: op,
      commandType: 'members.profile.correct',
      ownerUid: 'CF_ADMIN',
      target: { personId: 'PES-000002' },
      payload: { operation: 'CORRECTION_REQUEST', action: 'APPLY', requestId: corrId, field, value: null, reason: 'Documentação conferida' },
      evidenceRefs: [evId],
      decisionRef: 'CORR_' + corrId,
      expectedRevisions: [
        { resourceType: 'memberAggregateHeads', id: 'PES-000002', revision: 1 },
        { resourceType: 'memberIdentities', id: 'PES-000002', revision: 1 },
        { resourceType: 'memberProfileCorrectionIndexes', id: 'PES-000002', revision: 1 },
        { resourceType: 'memberProfileCorrections', id: corrId, revision: 1 }
      ]
    };
    const prep = JSON.parse(domain.run(`(x) => {
      const T = f4Firestore_().Timestamp, K = f4MemberCommandCatalog_(), C = f4Core_(), db = f4Firestore_().connect(nodeConfig), get = p => db.get(p);
      const body = {
        schemaVersion: 'member-act-content-v13',
        commandType: x.baseCmd.commandType,
        target: x.baseCmd.target,
        payload: x.baseCmd.payload,
        expectedRevisions: x.baseCmd.expectedRevisions,
        evidenceRefs: x.baseCmd.evidenceRefs,
        decisionRef: x.baseCmd.decisionRef,
        facts: {}
      };
      const contentHash = C.hash(body);
      const q = {
        schemaVersion: 'member-authz-request-v13',
        uid: 'CF_ADMIN',
        kind: 'ROLE',
        sourceId: 'PROFILE_CORRECT_POLICY',
        functionId: 'VIG-001',
        actorScope: 'ADMINISTRACAO',
        capability: 'MEMBERS_PROFILE_CORRECT',
        expected: { authorityEpoch: 1, policyEpoch: 1, readAuthzEpoch: 1, subjectEpoch: 1, bindingVersion: 1, personRevision: 1, authorizationRevision: 1 },
        tokenExpiresAt: T.fromMillis(x.now + 3600000),
        admissionExpiresAt: T.fromMillis(x.now + 3600000),
        target: {
          personId: 'PES-000002', scopeKey: 'ADMINISTRACAO', boardId: null, roleKey: null,
          resources: ['memberProfileCorrections/' + x.corrId, 'memberProfileCorrectionIndexes/PES-000002', 'memberIdentities/PES-000002'],
          caseId: x.corrId, purpose: 'PROFILE_CORRECTION', fieldMask: [x.field], linkId: null, effect: 'PROFILE_CORRECTION', effectiveDate: '2026-12-13'
        },
        evidenceRefs: [x.evId]
      };
      const digest = K.digest('demo-geapa-m13-local', x.baseCmd);
      const cmd = { ...x.baseCmd, ticketId: x.ticketId, digest, receivedAt: x.now, state: 'RECEIVED' };
      return { body, contentHash, cmd, q, digest };
    }`, { corrId, field, op, evId, ticketId, baseCmd, now }));
    docs['memberEvidenceContents/' + prep.contentHash] = prep.body;
    docs['memberEvidenceAttestations/' + evId].contentHash = prep.contentHash;
    const savedBundle = JSON.parse(domain.run(`(x) => {
      const T = f4Firestore_().Timestamp, K = f4MemberCommandCatalog_(), db = f4Firestore_().connect(nodeConfig), get = p => db.get(p);
      const q = { ...x.q, tokenExpiresAt: T.fromMillis(x.now + 3600000), admissionExpiresAt: T.fromMillis(x.now + 3600000) };
      const cmd = { ...x.cmd, receivedAt: T.fromMillis(x.now) };
      const proof = f4MemberAuthz_().authorize(get, q, x.now).proof;
      return {
        cmd,
        q,
        proof,
        proofExpMs: proof.expiresAt.toMillis(),
        digest: x.digest,
        ticketId: x.ticketId
      };
    }`, { q: prep.q, cmd: prep.cmd, digest: prep.digest, op, ticketId, now }));
    const tsExp = Timestamp.fromMillis(now + 3600000);
    const tsNow = Timestamp.fromMillis(now);
    const tsProof = Timestamp.fromMillis(savedBundle.proofExpMs);
    const liveCmd = { ...savedBundle.cmd, receivedAt: tsNow };
    const liveQ = { ...savedBundle.q, tokenExpiresAt: tsExp, admissionExpiresAt: tsExp };
    const liveProof = { ...savedBundle.proof, issuedAt: tsNow, expiresAt: tsProof };
    docs['commandRequests/' + op] = liveCmd;
    docs['commandProvenance/' + op] = { operationId: op, ownerUid: 'CF_ADMIN', digest: savedBundle.digest, ticketId, authRequests: [liveQ] };
    docs['memberAdmissionTickets/' + ticketId] = {
      ownerUid: 'CF_ADMIN',
      digest: savedBundle.digest,
      requestEnvelope: {
        schemaVersion: liveCmd.schemaVersion,
        operationId: liveCmd.operationId,
        ownerUid: liveCmd.ownerUid,
        commandType: liveCmd.commandType,
        target: liveCmd.target,
        expectedRevisions: liveCmd.expectedRevisions,
        payload: liveCmd.payload,
        evidenceRefs: liveCmd.evidenceRefs,
        decisionRef: liveCmd.decisionRef,
        digest: liveCmd.digest
      },
      authProofs: [liveProof]
    };
    return JSON.parse(domain.run(`(x) => {
      const db = f4Firestore_().connect(nodeConfig), get = p => db.get(p);
      const cmd = get('commandRequests/' + x.op);
      const plan = f4MemberProfileCommands_().resolve(get, cmd, x.now);
      const txPlan = db.transaction(tx => f4MemberMutationPlan_().planMutation(tx, plan));
      return { txKind: txPlan.kind, idChange: plan.changes.find(c => c.path === 'memberIdentities/PES-000002') };
    }`, { op, now }));
  }

  // 1. Seed a valid memberProfileCorrection-v1 for givenNames using Core's own hash/contract
  docs['memberProfileCorrections/' + corrGivenId] = JSON.parse(domain.run(`(x) => {
    const C = f4Core_();
    return {
      schemaVersion: 'member-profile-correction-v1',
      id: x.id,
      personId: 'PES-000002',
      revision: 1,
      field: 'givenNames',
      previousValue: 'Ana',
      proposedValue: 'Ana Clara',
      baseValueHash: C.hash('Ana'),
      status: 'EM_ANALISE',
      createdAt: x.now,
      updatedAt: x.now,
      history: [{ operationId: x.id, actorUid: 'U_REQ', action: 'SUBMIT', at: x.now, reason: 'Correção' }]
    };
  }`, { id: corrGivenId, now }));

  const outGiven = runApply(corrGivenId, 'givenNames', '1'.repeat(32), 'EV_1');
  assert.equal(outGiven.txKind, 'TP');
  assert.equal(outGiven.idChange.data.givenNames, 'Ana Clara');
  assert.equal(outGiven.idChange.data.familyNames, 'Silva');
  assert.equal(outGiven.idChange.data.displayName, 'Ana Clara Silva');

  // 2. familyNames -> null (mononym) updating derived displayName cleanly
  docs['memberProfileCorrectionIndexes/PES-000002'].activeByField = { familyNames: corrFamId };
  docs['memberProfileCorrectionIndexes/PES-000002'].requestIds = [corrGivenId, corrFamId];
  docs['memberProfileCorrections/' + corrFamId] = JSON.parse(domain.run(`(x) => {
    const C = f4Core_();
    return {
      schemaVersion: 'member-profile-correction-v1',
      id: x.id,
      personId: 'PES-000002',
      revision: 1,
      field: 'familyNames',
      previousValue: 'Silva',
      proposedValue: null,
      baseValueHash: C.hash('Silva'),
      status: 'PENDENTE',
      createdAt: x.now,
      updatedAt: x.now,
      history: [{ operationId: x.id, actorUid: 'U_REQ', action: 'SUBMIT', at: x.now, reason: 'Monônimo' }]
    };
  }`, { id: corrFamId, now }));

  const outFam = runApply(corrFamId, 'familyNames', '2'.repeat(32), 'EV_2');
  assert.equal(outFam.txKind, 'TP');
  assert.equal(outFam.idChange.data.givenNames, 'Ana');
  assert.equal(outFam.idChange.data.familyNames, null);
  assert.equal(outFam.idChange.data.displayName, 'Ana');

  // 3. Direct /admin/membros/corrigir-perfil with givenNames only & tampering rejection on mismatched displayName
  assert.throws(() => domain.run(`(x) => {
    const T = f4Firestore_().Timestamp;
    const db = f4Firestore_().connect(nodeConfig);
    const get = p => db.get(p);
    const q = {
      schemaVersion: 'member-authz-request-v13',
      uid: 'CF_ADMIN',
      kind: 'ROLE',
      sourceId: 'PROFILE_CORRECT_POLICY',
      functionId: 'VIG-001',
      actorScope: 'ADMINISTRACAO',
      capability: 'MEMBERS_PROFILE_CORRECT',
      expected: {
        authorityEpoch: 1, policyEpoch: 1, readAuthzEpoch: 1, subjectEpoch: 1,
        bindingVersion: 1, personRevision: 1, authorizationRevision: 1
      },
      tokenExpiresAt: T.fromMillis(x.now + 3600000),
      admissionExpiresAt: T.fromMillis(x.now + 3600000),
      target: {
        personId: 'PES-000002', scopeKey: 'ADMINISTRACAO', boardId: null, roleKey: null,
        resources: ['memberIdentities/PES-000002'],
        caseId: 'ADM_1', purpose: 'PROFILE_CORRECTION', fieldMask: ['givenNames'], linkId: null, effect: 'PROFILE_CORRECTION', effectiveDate: '2026-12-13'
      },
      evidenceRefs: ['EV_3']
    };
    const proof = f4MemberAuthz_().authorize(get, q, x.now).proof;
    const tampered = {
      id: 'PES-000002', expected: 1, now: x.now, boardExpected: {}, mode: 'M13', deadline: x.now + 3600000,
      authorization: { request: q, proof },
      changes: [{
        path: 'memberIdentities/PES-000002', expectedRevision: 1,
        data: { schemaVersion: 'm1-memberIdentities-v1', id: 'PES-000002', revision: 2, origin: 'M13_COMMAND', idPessoa: 'PES-000002', givenNames: 'Ana Clara', familyNames: 'Silva', displayName: 'Nome Adulterado', technicalAccount: false, active: true }
      }]
    };
    return db.transaction(tx => f4MemberMutationPlan_().planMutation(tx, tampered));
  }`, { now }), /M13_AUTHZ_DENIED/);
});
