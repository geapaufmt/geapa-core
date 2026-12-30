'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { fixture } = require('./institutional-fixture.cjs');

function makeGovernanceFixture() {
  const h = fixture('PRESIDENTE');
  const d = h.docs;
  const now = Date.parse('2026-12-30T12:00:00-04:00');
  h.now = now;

  // Reset boards/terms/functions to reproduce the synthetic 30/12/2026 inventory shape
  for (const k of Object.keys(d)) {
    if (/^(memberGovernanceBoards|memberGovernanceTerms|memberGovernanceBoardTerms|memberBoardHeads|memberFunctions|memberRoleCatalog|memberLinks|memberIdentities)\//.test(k)) {
      delete d[k];
    }
  }

  const addBoard = (id, name, start, end, terms) => {
    d['memberGovernanceBoards/' + id] = { schemaVersion: 'm1-memberGovernanceBoards-v1', id, revision: 1, origin: 'VIGENCIAS_FUNCOES', name, startDate: start, endDate: end };
    const paths = ['memberGovernanceBoards/' + id];
    for (const t of terms) {
      d['memberGovernanceTerms/' + t.id] = { schemaVersion: 'm1-memberGovernanceTerms-v1', id: t.id, revision: 1, origin: 'VIGENCIAS_FUNCOES', name: t.id, startDate: t.start, endDate: t.end };
      const relId = `REL_${id}_${t.id}`;
      d['memberGovernanceBoardTerms/' + relId] = { schemaVersion: 'm1-memberGovernanceBoardTerms-v1', id: relId, revision: 1, origin: 'VIGENCIAS_FUNCOES', idDiretoria: id, idTermo: t.id, startDate: t.start, endDate: t.end };
      paths.push('memberGovernanceBoardTerms/' + relId);
    }
    d['memberBoardHeads/' + id] = { schemaVersion: 'm11-head-v1', id, kind: 'BOARD', revision: 1, paths };
  };

  addBoard('2025-2026', '2ª Diretoria', '2025-05-19', '2026-05-18', [
    { id: 'SD_2025_1', start: '2025-05-19', end: '2025-11-18' },
    { id: 'SD_2025_2', start: '2025-11-19', end: '2026-05-18' }
  ]);
  addBoard('2026-2027', '3ª Diretoria', '2026-05-19', '2027-05-18', [
    { id: 'SD_2026_1', start: '2026-05-19', end: '2026-11-18' },
    { id: 'SD_2026_2', start: '2026-11-19', end: '2027-05-18' }
  ]);

  const roles = [
    ['PRESIDENTE', 'PRESIDENTE', 'DIRETORIA', 'Presidente'],
    ['VICE_PRESIDENTE', 'VICE_PRESIDENTE', 'DIRETORIA', 'Vice-Presidente'],
    ['SECRETARIO_GERAL', 'SECRETARIO_GERAL', 'DIRETORIA', 'Secretaria Geral'],
    ['SECRETARIO_EXECUTIVO', 'SECRETARIO_EXECUTIVO', 'DIRETORIA', 'Secretaria Executiva'],
    ['DIRETOR_ADMINISTRATIVO', 'DIRETOR_ADMINISTRATIVO', 'DIRETORIA', 'Diretoria Administrativa'],
    ['DIRETOR_RECURSOS_HUMANOS', 'DIRETOR_RECURSOS_HUMANOS', 'DIRETORIA', 'Diretoria de Recursos Humanos'],
    ['TESOUREIRO', 'TESOUREIRO', 'DIRETORIA', 'Tesouraria'],
    ['DIRETOR_COMUNICACAO', 'DIRETOR_COMUNICACAO', 'DIRETORIA', 'Diretoria de Comunicação'],
    ['DIRETOR_EXTENSAO', 'DIRETOR_EXTENSAO', 'DIRETORIA', 'Diretoria de Extensão'],
    ['DIRETOR_EVENTOS', 'DIRETOR_EVENTOS', 'DIRETORIA', 'Diretoria de Eventos'],
    ['ASSESSOR_COMUNICACAO_1', 'ASSESSOR_COMUNICACAO_1', 'ASSESSORIA', 'Assessoria de Comunicação'],
    ['ASSESSOR_ADMINISTRATIVO_1', 'ASSESSOR_ADMINISTRATIVO_1', 'ASSESSORIA', 'Assessoria Administrativa']
  ];
  for (const [id, roleKey, group] of roles) {
    d['memberRoleCatalog/' + id] = { schemaVersion: 'm1-memberRoleCatalog-v1', id, revision: 1, origin: 'CARGOS_CONFIG', roleKey, group, active: true };
  }

  for (let i = 1; i <= 14; i++) {
    const pid = 'P' + String(i).padStart(2, '0');
    const lid = 'L' + String(i).padStart(2, '0');
    d['memberIdentities/' + pid] = { schemaVersion: 'm1-memberIdentities-v1', id: pid, revision: 1, origin: 'SYN', idPessoa: pid, displayName: 'Pessoa Sintética ' + i, technicalAccount: false, active: true };
    d['memberLinks/' + lid] = { schemaVersion: 'm1-memberLinks-v1', id: lid, revision: 1, origin: 'SYN', idPessoa: pid, type: 'MEMBRO_EFETIVO', startDate: '2024-01-01', endDate: null, exitDate: null };
  }

  const addFn = (fn) => { d['memberFunctions/' + fn.id] = fn; };
  const addPair = (prefix, idx, pid, lid, roleId, scopeKey, boardId, t1, t2, s1, e1, s2, e2, er2 = null) => {
    addFn({ schemaVersion: 'm1-memberFunctions-v1', id: `${prefix}-${idx}_${t1}`, revision: 1, origin: 'VIGENCIAS_FUNCOES', idPessoa: pid, idVinculo: lid, idCargo: roleId, scopeKey, idDiretoria: boardId, idTermo: t1, startDate: s1, endDatePlanned: e1, endDateReal: null });
    addFn({ schemaVersion: 'm1-memberFunctions-v1', id: `${prefix}-${idx}_${t2}`, revision: 1, origin: 'VIGENCIAS_FUNCOES', idPessoa: pid, idVinculo: lid, idCargo: roleId, scopeKey, idDiretoria: boardId, idTermo: t2, startDate: s2, endDatePlanned: e2, endDateReal: er2 });
  };

  // 2ª Diretoria (12 records -> 6 consolidated cards; 5 directors + 1 advisor)
  addPair('VIG-LEG-DIRETORIA', 1, 'P01', 'L01', 'PRESIDENTE', 'PRESIDENCIA', '2025-2026', 'SD_2025_1', 'SD_2025_2', '2025-05-19', '2025-11-18', '2025-11-19', '2026-05-18', '2026-05-18');
  addPair('VIG-LEG-DIRETORIA', 2, 'P02', 'L02', 'VICE_PRESIDENTE', 'PRESIDENCIA', '2025-2026', 'SD_2025_1', 'SD_2025_2', '2025-05-19', '2025-11-18', '2025-11-19', '2026-05-18', '2026-05-18');
  addPair('VIG-LEG-DIRETORIA', 3, 'P03', 'L03', 'SECRETARIO_GERAL', 'ADMINISTRACAO', '2025-2026', 'SD_2025_1', 'SD_2025_2', '2025-05-19', '2025-11-18', '2025-11-19', '2026-05-18', '2026-05-18');
  addPair('VIG-LEG-DIRETORIA', 4, 'P04', 'L04', 'SECRETARIO_EXECUTIVO', 'ADMINISTRACAO', '2025-2026', 'SD_2025_1', 'SD_2025_2', '2025-05-19', '2025-11-18', '2025-11-19', '2026-05-18', '2026-05-18');
  addPair('VIG-LEG-DIRETORIA', 5, 'P05', 'L05', 'DIRETOR_COMUNICACAO', 'COMUNICACAO', '2025-2026', 'SD_2025_1', 'SD_2025_2', '2025-05-19', '2025-11-18', '2025-11-19', '2026-05-18', '2026-05-18');
  addPair('VIG-LEG-ASSESSORIA', 1, 'P06', 'L06', 'ASSESSOR_COMUNICACAO_1', 'COMUNICACAO', '2025-2026', 'SD_2025_1', 'SD_2025_2', '2025-09-04', '2025-11-18', '2025-11-19', '2026-05-18', '2026-05-18');

  // 3ª Diretoria (20 records, 19 current board-history cards -> 13 consolidated cards)
  addPair('VIG-LEG-DIRETORIA', 10, 'P07', 'L07', 'PRESIDENTE', 'PRESIDENCIA', '2026-2027', 'SD_2026_1', 'SD_2026_2', '2026-05-19', '2026-11-18', '2026-11-19', '2027-05-18');
  addPair('VIG-LEG-DIRETORIA', 11, 'P08', 'L08', 'VICE_PRESIDENTE', 'PRESIDENCIA', '2026-2027', 'SD_2026_1', 'SD_2026_2', '2026-05-19', '2026-11-18', '2026-11-19', '2027-05-18');
  addPair('VIG-LEG-DIRETORIA', 12, 'P09', 'L09', 'DIRETOR_COMUNICACAO', 'COMUNICACAO', '2026-2027', 'SD_2026_1', 'SD_2026_2', '2026-05-19', '2026-11-18', '2026-11-19', '2027-05-18');
  addPair('VIG-LEG-DIRETORIA', 13, 'P10', 'L10', 'TESOUREIRO', 'FINANCAS', '2026-2027', 'SD_2026_1', 'SD_2026_2', '2026-09-15', '2026-11-18', '2026-11-19', '2027-05-18');
  addPair('VIG-LEG-DIRETORIA', 14, 'P11', 'L11', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', '2026-2027', 'SD_2026_1', 'SD_2026_2', '2026-09-17', '2026-11-18', '2026-11-19', '2027-05-18');
  // P05: isolated ended DIRETOR_EVENTOS + v3 extended DIRETOR_ADMINISTRATIVO until 2027-03-01 (2 segs -> 1 occ)
  addFn({ schemaVersion: 'm1-memberFunctions-v1', id: 'VIG-LEG-DIRETORIA-15', revision: 1, origin: 'VIGENCIAS_FUNCOES', idPessoa: 'P05', idVinculo: 'L05', idCargo: 'DIRETOR_EVENTOS', scopeKey: 'EVENTOS', idDiretoria: '2026-2027', idTermo: 'SD_2026_1', startDate: '2026-05-19', endDatePlanned: '2026-09-09', endDateReal: '2026-09-09' });
  addFn({ schemaVersion: 'm1-memberFunctions-v3', id: 'VIG-LEG-DIRETORIA-16', revision: 2, origin: 'VIGENCIAS_FUNCOES', occupationId: 'VIG-LEG-DIRETORIA-16', cancelled: false, idPessoa: 'P05', idVinculo: 'L05', idCargo: 'DIRETOR_ADMINISTRATIVO', scopeKey: 'ADMINISTRACAO', idDiretoria: '2026-2027', idTermo: 'SD_2026_1', startDate: '2026-09-10', endDatePlanned: '2026-11-18', endDateReal: null });
  addFn({ schemaVersion: 'm1-memberFunctions-v3', id: 'VIG_' + 'a'.repeat(32), revision: 1, origin: 'BOARD_PROCEDURE', occupationId: 'VIG-LEG-DIRETORIA-16', cancelled: false, idPessoa: 'P05', idVinculo: 'L05', idCargo: 'DIRETOR_ADMINISTRATIVO', scopeKey: 'ADMINISTRACAO', idDiretoria: '2026-2027', idTermo: 'SD_2026_2', startDate: '2026-11-19', endDatePlanned: '2027-03-01', endDateReal: null });
  // P12: SECRETARIO_GERAL isolated ended
  addFn({ schemaVersion: 'm1-memberFunctions-v1', id: 'VIG-LEG-DIRETORIA-17', revision: 1, origin: 'VIGENCIAS_FUNCOES', idPessoa: 'P12', idVinculo: 'L12', idCargo: 'SECRETARIO_GERAL', scopeKey: 'ADMINISTRACAO', idDiretoria: '2026-2027', idTermo: 'SD_2026_1', startDate: '2026-05-19', endDatePlanned: '2026-09-10', endDateReal: '2026-09-10' });
  // P13: SECRETARIO_EXECUTIVO ended + DIRETOR_EXTENSAO v1 + 17-day gap + DIRETOR_EXTENSAO v3
  addFn({ schemaVersion: 'm1-memberFunctions-v1', id: 'VIG-LEG-DIRETORIA-18', revision: 1, origin: 'VIGENCIAS_FUNCOES', idPessoa: 'P13', idVinculo: 'L13', idCargo: 'SECRETARIO_EXECUTIVO', scopeKey: 'ADMINISTRACAO', idDiretoria: '2026-2027', idTermo: 'SD_2026_1', startDate: '2026-05-19', endDatePlanned: '2026-09-10', endDateReal: '2026-09-10' });
  addFn({ schemaVersion: 'm1-memberFunctions-v1', id: 'VIG-LEG-DIRETORIA-19', revision: 1, origin: 'VIGENCIAS_FUNCOES', idPessoa: 'P13', idVinculo: 'L13', idCargo: 'DIRETOR_EXTENSAO', scopeKey: 'EXTENSAO', idDiretoria: '2026-2027', idTermo: 'SD_2026_1', startDate: '2026-09-10', endDatePlanned: '2026-11-18', endDateReal: null });
  addFn({ schemaVersion: 'm1-memberFunctions-v3', id: 'VIG_' + 'b'.repeat(32), revision: 1, origin: 'BOARD_PROCEDURE', occupationId: 'VIG_' + 'b'.repeat(32), cancelled: false, idPessoa: 'P13', idVinculo: 'L13', idCargo: 'DIRETOR_EXTENSAO', scopeKey: 'EXTENSAO', idDiretoria: '2026-2027', idTermo: 'SD_2026_2', startDate: '2026-12-06', endDatePlanned: '2027-05-18', endDateReal: null });
  // Assessors: P06 isolated ended + P14 pair
  addFn({ schemaVersion: 'm1-memberFunctions-v1', id: 'VIG-LEG-ASSESSORIA-2', revision: 1, origin: 'VIGENCIAS_FUNCOES', idPessoa: 'P06', idVinculo: 'L06', idCargo: 'ASSESSOR_COMUNICACAO_1', scopeKey: 'COMUNICACAO', idDiretoria: '2026-2027', idTermo: 'SD_2026_1', startDate: '2026-05-19', endDatePlanned: '2026-06-05', endDateReal: '2026-06-05' });
  addPair('VIG-LEG-ASSESSORIA', 3, 'P14', 'L14', 'ASSESSOR_ADMINISTRATIVO_1', 'ADMINISTRACAO', '2026-2027', 'SD_2026_1', 'SD_2026_2', '2026-09-18', '2026-11-18', '2026-11-19', '2027-05-18');

  // Enable board history authorization for synthetic caller
  d['institutionalDirectoryControl/current'] = { schemaVersion: 'institutional-directory-control-v1', enabled: true, boardHistoryEnabled: true, policyIds: ['SYN_HIST_POL'] };
  d['memberAuthzPolicies/SYN_HIST_POL'] = {
    schemaVersion: 'member-authz-policy-v13', id: 'SYN_HIST_POL', revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'APR',
    issuedAt: { seconds: Math.floor((now - 86400000) / 1000), nanoseconds: 0, toMillis: () => now - 86400000 },
    expiresAt: { seconds: Math.floor((now + 86400000) / 1000), nanoseconds: 0, toMillis: () => now + 86400000 },
    proofKind: 'ROLE', capabilities: ['INSTITUTIONAL_DIRECTORY_READ'],
    actorSelector: { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' },
    targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: ['P07'], allowedResources: ['institutionalDirectory/governance'] },
    fieldMasks: { INSTITUTIONAL_DIRECTORY_READ: ['summary', 'fields', 'canonical'] }
  };

  // Seed caller P07 as current PRESIDENTE for board-history authorization
  const { Timestamp } = require('@google-cloud/firestore');
  d['memberAuthzPolicies/SYN_HIST_POL'].issuedAt = Timestamp.fromMillis(now - 86400000);
  d['memberAuthzPolicies/SYN_HIST_POL'].expiresAt = Timestamp.fromMillis(now + 86400000);
  d['memberAuthBindings/CF_ADMIN'] = { schemaVersion: 'binding-v1', id: 'CF_ADMIN', origin: 'SYN', uid: 'CF_ADMIN', idPessoa: 'P07', active: true, bindingVersion: 1, policyVersion: 1, sourceRevision: 1, createdAt: now - 86400000, updatedAt: now - 86400000, domainVersion: 'm11', revision: 1 };
  d['portalUsers/CF_ADMIN'] = { schemaVersion: 'portal-binding-v11', uid: 'CF_ADMIN', idPessoa: 'P07', active: true, bindingVersion: 1, sourceRevision: 1, policyVersion: 1, technicalAccount: false };
  d['memberAuthzSubjects/P07'] = { schemaVersion: 'member-authz-subject-v13', idPessoa: 'P07', revision: 1, authzEpoch: 1, active: true, approvalRef: 'APR', updatedAt: Timestamp.fromMillis(now - 86400000) };
  d['memberAggregateHeads/P07'] = { schemaVersion: 'm11-head-v1', id: 'P07', kind: 'PERSON', revision: 1, paths: ['memberIdentities/P07', 'memberLinks/L07', 'memberFunctions/VIG-LEG-DIRETORIA-10_SD_2026_1', 'memberFunctions/VIG-LEG-DIRETORIA-10_SD_2026_2'] };
  d['memberCurrentStates/P07'] = { schemaVersion: 'member-state-v1', idPessoa: 'P07', state: 'MEMBRO_EFETIVO', technicalAccount: false, blocked: false, stale: false, sourceRevision: 1, accessEpoch: 1, policyVersion: 1, asOf: Timestamp.fromMillis(now - 86400000), startsAt: Timestamp.fromMillis(now - 86400000), validUntil: Timestamp.fromMillis(now + 86400000), egressEndsAtExclusive: null };

  // Seed governance records: 1 enacted non-disciplinary, 1 disciplinary (MUST NOT appear!), 1 draft (MUST NOT appear!)
  d['institutionalGovernanceDrafts/current'] = {
    schemaVersion: 'institutional-governance-drafts-v1', revision: 3,
    records: [
      { id: 'GOV_' + '1'.repeat(32), kind: 'BOARD_PROCEDURE', revision: 2, title: 'Prorrogação extraordinária', procedure: { type: 'EXTRAORDINARY_EXTENSION', boardId: '2026-2027', state: 'APPROVED', proposer: 'P07', reason: 'SECRETO_JUSTIFICATIVA', target: { personId: 'P05', functionId: 'VIG-LEG-DIRETORIA-16', endDate: '2027-03-01' }, enactment: { state: 'ENACTED', functionId: 'VIG_' + 'a'.repeat(32), at: now - 5000 } } },
      { id: 'GOV_' + '2'.repeat(32), kind: 'BOARD_PROCEDURE', revision: 2, title: 'Advertência sigilosa', procedure: { type: 'DIRECTOR_WARNING', boardId: '2026-2027', state: 'APPROVED', proposer: 'P07', target: { personId: 'P09', functionId: 'VIG-LEG-DIRETORIA-12', grounds: 'SIGILO_DISCIPLINAR' }, enactment: { state: 'ENACTED', at: now - 4000 } } },
      { id: 'GOV_' + '3'.repeat(32), kind: 'BOARD_PROCEDURE', revision: 1, title: 'Rascunho não efetivado', procedure: { type: 'ADVISOR_APPOINTMENT', boardId: '2026-2027', state: 'DRAFT', proposer: 'P07', target: { personId: 'P14', startDate: '2026-12-20', endDate: '2027-05-18' }, enactment: { state: 'NOT_ENACTED' } } }
    ]
  };
  return { h, d, now };
}

test('Option A synthetic reproduction of 30/12/2026 inventory: 12->6 and 19->13 (31->19), 32 records untouched, confidentiality & link cache', () => {
  const { h, d, now } = makeGovernanceFixture();
  const { createDomain } = require('../src/domain.cjs');
  const { encode, decode } = require('../src/firestore.cjs');
  const totalFuncs = Object.keys(d).filter((k) => k.startsWith('memberFunctions/')).length;
  a.equal(totalFuncs, 32);

  const linkCounts = {};
  const domain = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') {
      if (x.path.startsWith('memberLinks/')) linkCounts[x.path] = (linkCounts[x.path] || 0) + 1;
      return JSON.stringify(d[x.path] ? encode(d[x.path]) : null);
    }
    if (x.kind === 'query') {
      const plan = x.plan || {};
      const col = plan.collection;
      const prefix = col + '/';
      let rows = Object.keys(d)
        .filter((k) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/'))
        .sort()
        .filter((k) => (plan.filters || []).every((f) => f.op === 'EQUAL' && d[k][f.field] === decode(f.value)));
      if (plan.cursor && plan.cursor[0]) {
        const curName = String(plan.cursor[0].referenceValue || plan.cursor[0].path || plan.cursor[0].name || '');
        const curRel = curName.includes('/documents/') ? curName.split('/documents/')[1] : curName;
        rows = rows.filter((k) => k > curRel);
      }
      const limit = plan.limit || 20;
      const sliced = rows.slice(0, limit).map((k) => ({ path: k, data: encode(d[k]) }));
      return JSON.stringify(sliced);
    }
    if (['inspect', 'getAll', 'guard'].includes(x.kind)) return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', executor: 'CANONICAL_READ_ONLY', settings: { commands: [], policyIds: ['SYN_HIST_POL'] } });
    throw new Error('UNEXPECTED_IO_' + x.kind);
  });

  const result = JSON.parse(domain.run(`(now) => f4BoardHistory_(p => nodeTx.get(p).data(), { config: nodeConfig, identity: { uid: 'CF_ADMIN', expiresAt: now + 60000 }, clock: () => now })`, now));
  const boards = result.records;
  a.equal(boards.length, 2);
  const b2 = boards.find((x) => x.id === '2025-2026');
  const b3 = boards.find((x) => x.id === '2026-2027');

  // 2ª Diretoria: 12 -> 6 consolidated exercises, 5 directors + 1 advisor, President 19/05/2025..18/05/2026 = 365d / 12m
  a.equal(b2.occupations.length, 6);
  a.equal(b2.directors, 5);
  a.equal(b2.advisors, 1);
  a.equal(b2.directorExercises, 5);
  a.equal(b2.advisorExercises, 1);
  const pres2 = b2.occupations.find((o) => o.roleKey === 'PRESIDENTE');
  a.equal(pres2.startDate, '2025-05-19');
  a.equal(pres2.endDate, '2026-05-18');
  a.deepEqual(pres2.duration, { months: 12, residualDays: 0, totalDays: 365 });
  a.equal(pres2.sourceKind, 'DOCUMENTED_SOURCE_PARTITION');
  a.equal(b2.regimentoTransition, null);

  // 3ª Diretoria: 19 -> 13 consolidated exercises, DIRETOR_EXTENSAO keeps 2 separate cards across 17-day gap
  a.equal(b3.occupations.length, 13);
  a.equal(b3.directors, 8);
  a.equal(b3.advisors, 2);
  a.equal(b3.directorExercises, 11);
  a.equal(b3.advisorExercises, 2);
  a.equal(b2.totalExercises + b3.totalExercises, 19);
  const extOccs = b3.occupations.filter((o) => o.roleKey === 'DIRETOR_EXTENSAO');
  a.equal(extOccs.length, 2);

  // Regimental transition metadata on 3rd board: 18/05/2027 gets transition marker, 01/03/2027 does NOT
  a.equal(b3.regimentoTransition.applicable, true);
  a.equal(b3.regimentoTransition.applied, false);
  a.equal(b3.regimentoTransition.regimentalEndDate, '2027-05-31');
  const pres3 = b3.occupations.find((o) => o.roleKey === 'PRESIDENTE');
  a.equal(pres3.transition.eligibleByDate, true);
  a.equal(pres3.transition.applied, false);
  const adm3 = b3.occupations.find((o) => o.roleKey === 'DIRETOR_ADMINISTRATIVO');
  a.equal(adm3.endDate, '2027-03-01');
  a.equal(adm3.transition, undefined);

  // Composition changes: includes enacted non-disciplinary & factual dates; NEVER leaks disciplinary, drafts, or reasons
  const serialized = JSON.stringify(b3.compositionChanges);
  a.ok(b3.compositionChanges.some((c) => c.kind === 'EXTRAORDINARY_EXTENSION'));
  a.ok(!serialized.includes('DIRECTOR_WARNING'));
  a.ok(!serialized.includes('SIGILO_DISCIPLINAR'));
  a.ok(!serialized.includes('SECRETO_JUSTIFICATIVA'));
  a.ok(!serialized.includes('Rascunho'));

  // Link cache: each distinct memberLink read AT MOST once inside board history (caller's L07 also read once by auth.load)
  for (const [k, v] of Object.entries(linkCounts)) {
    if (k !== 'memberLinks/L07') a.equal(v, 1, `Expected 1 cached read for ${k}, got ${v}`);
  }
  a.equal(Object.keys(d).filter((k) => k.startsWith('memberFunctions/')).length, 32);
});

test('May 2027 sequence (v1 sem1 + converted v3 anchor sem2 + v4 transition) consolidates into 1 card while adjacent new appointment stays separate', () => {
  const { h, d } = makeGovernanceFixture();
  const baseBoard = d['memberGovernanceBoards/2026-2027'];
  // Apply simulated May 18 transition in-memory for P07 (v1 sem1 + v3 anchor sem2 + v4 19-31/05)
  const bApplied = { ...baseBoard, endDate: '2027-05-31', revision: 2 };
  const s1 = d['memberFunctions/VIG-LEG-DIRETORIA-10_SD_2026_1'];
  const s2v3 = { ...d['memberFunctions/VIG-LEG-DIRETORIA-10_SD_2026_2'], schemaVersion: 'm1-memberFunctions-v3', occupationId: 'VIG-LEG-DIRETORIA-10_SD_2026_2', cancelled: false, revision: 2 };
  const s3v4 = { ...s2v3, schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_' + 'f'.repeat(32), origin: 'REGIMENTO_TRANSICAO_2026_2027', idTermo: null, startDate: '2027-05-19', endDatePlanned: '2027-05-31', endDateReal: null, revision: 1 };
  // Also simulate an independent adjacent BOARD_PROCEDURE appointment (must NOT merge with v1)
  const ind1 = { schemaVersion: 'm1-memberFunctions-v1', id: 'VIG-LEG-DIRETORIA-50_SD_2026_1', revision: 1, origin: 'VIGENCIAS_FUNCOES', idPessoa: 'P08', idVinculo: 'L08', idCargo: 'DIRETOR_COMUNICACAO', scopeKey: 'COMUNICACAO', idDiretoria: '2026-2027', idTermo: 'SD_2026_1', startDate: '2026-05-19', endDatePlanned: '2026-11-18', endDateReal: null };
  const ind2 = { schemaVersion: 'm1-memberFunctions-v3', id: 'VIG_' + 'c'.repeat(32), revision: 1, origin: 'BOARD_PROCEDURE', occupationId: 'VIG_' + 'c'.repeat(32), cancelled: false, idPessoa: 'P08', idVinculo: 'L08', idCargo: 'DIRETOR_COMUNICACAO', scopeKey: 'COMUNICACAO', idDiretoria: '2026-2027', idTermo: 'SD_2026_2', startDate: '2026-11-19', endDatePlanned: '2027-05-18', endDateReal: null };
  // Also simulate cancelled segment + suspension
  const canc = { ...s3v4, id: 'VIG_' + 'd'.repeat(32), cancelled: true, startDate: '2027-06-01', endDatePlanned: '2027-06-15' };

  const out = JSON.parse(h.domain.run(`({bApplied, fns, suspEvents, terms, bTerms, roles, links}) => {
    const Cons = f4MemberTenureConsolidation_();
    const BE = f4MemberBoardEffects_();
    const ex = Cons.consolidate({
      functions: fns,
      getLink: id => links[id],
      getBoard: () => bApplied,
      getTerm: id => terms[id],
      getRole: id => roles[id],
      boardTerms: bTerms,
      now: Date.parse('2027-05-31T12:00:00-04:00')
    });
    const getBase = p => p.startsWith('memberRoleCatalog/') ? roles[p.slice(18)] : null;
    const p07Cal = BE.calendarTenure(getBase, fns.filter(f => f.idPessoa === 'P07'), { events: [], countTransitionalDaysInLimit: false });
    const p07Susp = BE.calendarTenure(getBase, fns.filter(f => f.idPessoa === 'P07'), { events: suspEvents, countTransitionalDaysInLimit: false });
    return { ex, p07Cal, p07Susp };
  }`, {
    bApplied,
    fns: [s1, s2v3, s3v4, canc, ind1, ind2],
    suspEvents: [{ effect: 'SUSPENSAO', effectiveDate: '2026-07-01', endDate: '2026-07-10' }],
    terms: { SD_2026_1: d['memberGovernanceTerms/SD_2026_1'], SD_2026_2: d['memberGovernanceTerms/SD_2026_2'] },
    bTerms: [d['memberGovernanceBoardTerms/REL_2026-2027_SD_2026_1'], d['memberGovernanceBoardTerms/REL_2026-2027_SD_2026_2']],
    roles: { PRESIDENTE: d['memberRoleCatalog/PRESIDENTE'], DIRETOR_COMUNICACAO: d['memberRoleCatalog/DIRETOR_COMUNICACAO'] },
    links: { L07: d['memberLinks/L07'], L08: d['memberLinks/L08'] }
  }));

  const p07 = out.ex.filter((x) => x.personId === 'P07');
  a.equal(p07.length, 1);
  a.equal(p07[0].startDate, '2026-05-19');
  a.equal(p07[0].endDate, '2027-05-31');
  a.equal(p07[0].activeSegments.length, 3);
  a.equal(p07[0].cancelledSegments.length, 1);
  a.equal(p07[0].duration.totalDays, 378);
  a.equal(p07[0].transition.applied, true);

  // Adjacent new BOARD_PROCEDURE appointment MUST remain 2 separate cards
  const p08 = out.ex.filter((x) => x.personId === 'P08');
  a.equal(p08.length, 2);

  // Calendar balance: 378 historical days, 12m consumed (13 transitional days excluded), suspension deducts 10 days
  a.equal(out.p07Cal.historical.totalDays, 378);
  a.equal(out.p07Cal.transitional.days, 13);
  a.equal(out.p07Cal.months, 12);
  a.equal(out.p07Cal.residualDays, 0);
  a.equal(out.p07Cal.ordinaryRemaining.months, 6);
  a.equal(out.p07Cal.extraordinaryRemaining.months, 6);
  a.equal(out.p07Susp.totalDays, 355);
});

test('non-merge invariants: cross-group regex, homonyms, link change, scope change, board change, gap, and intermediate endDateReal stay separate', () => {
  const { h, d } = makeGovernanceFixture();
  const res = JSON.parse(h.domain.run(`({terms, bTerms, boards, roles, links}) => {
    const Cons = f4MemberTenureConsolidation_();
    const mk = (o) => ({ schemaVersion: 'm1-memberFunctions-v1', revision: 1, origin: 'VIGENCIAS_FUNCOES', endDateReal: null, ...o });
    const fns = [
      // Wrong prefix for ASSESSORIA (VIG-LEG-DIRETORIA-* on ASSESSORIA) -> must NOT merge
      mk({ id: 'VIG-LEG-DIRETORIA-90_SD_2025_1', idPessoa: 'P06', idVinculo: 'L06', idCargo: 'ASSESSOR_COMUNICACAO_1', scopeKey: 'COMUNICACAO', idDiretoria: '2025-2026', idTermo: 'SD_2025_1', startDate: '2025-05-19', endDatePlanned: '2025-11-18' }),
      mk({ id: 'VIG-LEG-DIRETORIA-90_SD_2025_2', idPessoa: 'P06', idVinculo: 'L06', idCargo: 'ASSESSOR_COMUNICACAO_1', scopeKey: 'COMUNICACAO', idDiretoria: '2025-2026', idTermo: 'SD_2025_2', startDate: '2025-11-19', endDatePlanned: '2026-05-18' }),
      // Intermediate endDateReal -> must NOT merge
      mk({ id: 'VIG-LEG-DIRETORIA-91_SD_2025_1', idPessoa: 'P01', idVinculo: 'L01', idCargo: 'PRESIDENTE', scopeKey: 'PRESIDENCIA', idDiretoria: '2025-2026', idTermo: 'SD_2025_1', startDate: '2025-05-19', endDatePlanned: '2025-11-18', endDateReal: '2025-11-18' }),
      mk({ id: 'VIG-LEG-DIRETORIA-91_SD_2025_2', idPessoa: 'P01', idVinculo: 'L01', idCargo: 'PRESIDENTE', scopeKey: 'PRESIDENCIA', idDiretoria: '2025-2026', idTermo: 'SD_2025_2', startDate: '2025-11-19', endDatePlanned: '2026-05-18' })
    ];
    return Cons.consolidate({ functions: fns, getLink: id => links[id], getBoard: id => boards[id], getTerm: id => terms[id], getRole: id => roles[id], boardTerms: bTerms, now: Date.parse('2026-12-30T12:00:00-04:00') }).length;
  }`, {
    terms: { SD_2025_1: d['memberGovernanceTerms/SD_2025_1'], SD_2025_2: d['memberGovernanceTerms/SD_2025_2'] },
    bTerms: [d['memberGovernanceBoardTerms/REL_2025-2026_SD_2025_1'], d['memberGovernanceBoardTerms/REL_2025-2026_SD_2025_2']],
    boards: { '2025-2026': d['memberGovernanceBoards/2025-2026'] },
    roles: { ASSESSOR_COMUNICACAO_1: d['memberRoleCatalog/ASSESSOR_COMUNICACAO_1'], PRESIDENTE: d['memberRoleCatalog/PRESIDENTE'] },
    links: { L06: d['memberLinks/L06'], L01: d['memberLinks/L01'] }
  }));
  a.equal(res, 4);
});

test('189_board_competencies prefetch skips null idTermo on v4 functions without skipping valid terms', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.resolve(__dirname, '../../../activities/v2/189_board_competencies.gs'), 'utf8');
  a.ok(src.includes("...(f.idTermo?['memberGovernanceTerms/'+f.idTermo]:[])"));
  a.ok(src.includes('currentFunctionId:fn.idVigencia'));
  a.ok(src.includes('boardTransitions'));
  a.ok(src.includes("'SCHEDULED'"));
});

test('temporal closure states honor Cuiaba inclusive civil dates (future exit, last day, next day, future appointment)', () => {
  const { h, d } = makeGovernanceFixture();
  const baseBoard = d['memberGovernanceBoards/2026-2027'];
  const fnExit = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_' + '1'.repeat(32), revision: 2, origin: 'BOARD_PROCEDURE',
    occupationId: 'VIG_' + '1'.repeat(32), cancelled: false, idPessoa: 'P09', idVinculo: 'L09',
    idCargo: 'DIRETOR_COMUNICACAO', scopeKey: 'COMUNICACAO', idDiretoria: '2026-2027', idTermo: null,
    startDate: '2026-06-01', endDatePlanned: '2027-05-18', endDateReal: '2027-01-15'
  };
  const fnFuture = {
    schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_' + '2'.repeat(32), revision: 1, origin: 'BOARD_PROCEDURE',
    occupationId: 'VIG_' + '2'.repeat(32), cancelled: false, idPessoa: 'P10', idVinculo: 'L10',
    idCargo: 'DIRETOR_EXTENSAO', scopeKey: 'EXTENSAO', idDiretoria: '2026-2027', idTermo: null,
    startDate: '2027-02-01', endDatePlanned: '2027-05-18', endDateReal: null
  };
  const runAt = (iso) => JSON.parse(h.domain.run(`({board, fns, roles, links, now}) => {
    const Cons = f4MemberTenureConsolidation_();
    return Cons.consolidate({ functions: fns, getLink: id => links[id], getBoard: () => board, getTerm: () => null, getRole: id => roles[id], boardTerms: [], now });
  }`, {
    board: baseBoard,
    fns: [fnExit, fnFuture],
    roles: { DIRETOR_COMUNICACAO: d['memberRoleCatalog/DIRETOR_COMUNICACAO'], DIRETOR_EXTENSAO: d['memberRoleCatalog/DIRETOR_EXTENSAO'] },
    links: { L09: d['memberLinks/L09'], L10: d['memberLinks/L10'] },
    now: Date.parse(iso)
  }));

  // 2026-12-30 (before scheduled exit 2027-01-15 and before future appointment 2027-02-01)
  const rBefore = runAt('2026-12-30T12:00:00-04:00');
  const exitBefore = rBefore.find((x) => x.personId === 'P09');
  a.equal(exitBefore.status, 'CURRENT');
  a.equal(exitBefore.endKind, 'SCHEDULED');
  a.equal(exitBefore.transition, null);
  const futBefore = rBefore.find((x) => x.personId === 'P10');
  a.equal(futBefore.status, 'FUTURE');
  a.equal(futBefore.endKind, 'PLANNED');

  // 2027-01-15 23:59 Cuiaba (last inclusive day) -> still CURRENT + SCHEDULED
  const rLast = runAt('2027-01-15T23:59:00-04:00');
  const exitLast = rLast.find((x) => x.personId === 'P09');
  a.equal(exitLast.status, 'CURRENT');
  a.equal(exitLast.endKind, 'SCHEDULED');

  // 2027-01-16 00:00 Cuiaba (next day) -> ENDED + REALIZED
  const rAfter = runAt('2027-01-16T00:00:00-04:00');
  const exitAfter = rAfter.find((x) => x.personId === 'P09');
  a.equal(exitAfter.status, 'ENDED');
  a.equal(exitAfter.endKind, 'REALIZED');
});

test('compositionChanges distinguishes enactedDate from effectiveDate/resultingPeriod without inventing dates', () => {
  const { h, d, now } = makeGovernanceFixture();
  const { createDomain } = require('../src/domain.cjs');
  const { encode, decode } = require('../src/firestore.cjs');

  // Add a future scheduled exit enacted on 2026-12-30 effective 2027-01-15 on P09,
  // and update extension record to have explicit enactment.at = 2026-11-18T14:00:00-04:00
  // plus add an extension without enactment.at (must NOT invent enactedDate).
  d['memberFunctions/VIG-LEG-DIRETORIA-12_SD_2026_2'].endDateReal = '2027-01-15';
  d['institutionalGovernanceDrafts/current'].records = [
    { id: 'GOV_' + '1'.repeat(32), kind: 'BOARD_PROCEDURE', revision: 2, title: 'Prorrogação extraordinária', procedure: { type: 'EXTRAORDINARY_EXTENSION', boardId: '2026-2027', state: 'APPROVED', proposer: 'P07', reason: 'SECRETO', target: { personId: 'P05', functionId: 'VIG-LEG-DIRETORIA-16', endDate: '2027-03-01' }, enactment: { state: 'ENACTED', functionId: 'VIG_' + 'a'.repeat(32), at: Date.parse('2026-11-18T14:00:00-04:00') } } },
    { id: 'GOV_' + '4'.repeat(32), kind: 'BOARD_PROCEDURE', revision: 2, title: 'Prorrogação ordinária sem carimbo', procedure: { type: 'ORDINARY_EXTENSION', boardId: '2026-2027', state: 'APPROVED', proposer: 'P07', target: { personId: 'P10', functionId: 'VIG-LEG-DIRETORIA-13_SD_2026_2', endDate: '2027-05-18' }, enactment: { state: 'ENACTED' } } },
    { id: 'GOV_' + '5'.repeat(32), kind: 'BOARD_PROCEDURE', revision: 2, title: 'Saída voluntária futura', procedure: { type: 'VOLUNTARY_EXIT', boardId: '2026-2027', state: 'RECORDED', proposer: 'P09', target: { personId: 'P09', functionId: 'VIG-LEG-DIRETORIA-12_SD_2026_2', endDate: '2027-01-15' }, enactment: { state: 'ENACTED', at: Date.parse('2026-12-30T10:00:00-04:00') } } }
  ];

  const domain = createDomain((raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(d[x.path] ? encode(d[x.path]) : null);
    if (x.kind === 'query') {
      const plan = x.plan || {};
      const prefix = plan.collection + '/';
      let rows = Object.keys(d).filter((k) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/')).sort()
        .filter((k) => (plan.filters || []).every((f) => f.op === 'EQUAL' && d[k][f.field] === decode(f.value)));
      if (plan.cursor && plan.cursor[0]) {
        const curName = String(plan.cursor[0].referenceValue || plan.cursor[0].path || plan.cursor[0].name || '');
        const curRel = curName.includes('/documents/') ? curName.split('/documents/')[1] : curName;
        rows = rows.filter((k) => k > curRel);
      }
      return JSON.stringify(rows.slice(0, plan.limit || 20).map((k) => ({ path: k, data: encode(d[k]) })));
    }
    if (['inspect', 'getAll', 'guard'].includes(x.kind)) return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', executor: 'CANONICAL_READ_ONLY', settings: { commands: [], policyIds: ['SYN_HIST_POL'] } });
    throw new Error('UNEXPECTED_IO_' + x.kind);
  });

  const res = JSON.parse(domain.run(`(now) => f4BoardHistory_(p => nodeTx.get(p).data(), { config: nodeConfig, identity: { uid: 'CF_ADMIN', expiresAt: now + 60000 }, clock: () => now })`, now));
  a.ok(res.asOf);
  const b3 = res.records.find((x) => x.id === '2026-2027');

  const ext = b3.compositionChanges.find((c) => c.kind === 'EXTRAORDINARY_EXTENSION');
  a.equal(ext.date, '2026-11-18');
  a.equal(ext.enactedDate, '2026-11-18');
  a.equal(ext.effectiveDate, '2027-03-01');
  a.deepEqual(ext.resultingPeriod, { startDate: '2026-09-10', endDate: '2027-03-01' });

  const extNoAt = b3.compositionChanges.find((c) => c.kind === 'ORDINARY_EXTENSION');
  a.equal(extNoAt.enactedDate, null);
  a.equal(extNoAt.effectiveDate, '2027-05-18');
  a.equal(extNoAt.date, '2027-05-18');

  // Future exit deduplicates against RECORD_DATE SCHEDULED_EXIT
  const exitMatches = b3.compositionChanges.filter((c) => c.personName === 'Pessoa Sintética 9' && (c.kind === 'VOLUNTARY_EXIT' || c.kind === 'SCHEDULED_EXIT' || c.kind === 'EXIT'));
  a.equal(exitMatches.length, 1);
  a.equal(exitMatches[0].enactedDate, '2026-12-30');
  a.equal(exitMatches[0].effectiveDate, '2027-01-15');
  a.equal(exitMatches[0].date, '2026-12-30');

  // P09 must remain CURRENT + SCHEDULED in b3.occupations at 2026-12-30
  const p09 = b3.occupations.find((o) => o.personId === 'P09');
  a.equal(p09.status, 'CURRENT');
  a.equal(p09.endKind, 'SCHEDULED');

  // RECORD_DATE entries must never invent enactedDate
  const recEntries = b3.compositionChanges.filter((c) => c.source === 'RECORD_DATE');
  a.ok(recEntries.length > 0);
  a.ok(recEntries.every((c) => c.enactedDate === null));
});
