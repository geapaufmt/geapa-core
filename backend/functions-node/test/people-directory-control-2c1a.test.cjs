'use strict';
// CAMP-08 · Onda 2C.1-A — Unit test suite for:
//  - members/120_member_role_competency_catalog.gs (Layer 1 invariants + Layer 2 versioned catalog)
//  - members/121_people_directory_control.gs (COMPARE/SECTORAL, O(1) lookup, DEV 13/16 policy audit)
//  - members/122_member_grant_delegation_interface.gs (v14 grant/delegation interface for 2C.1-B)
//  - 9 directive profiles x 7 expected policies diff matrix + Vice independence + Finance/Tesoureiro
const { test } = require('node:test');
const a = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');
const { seed } = require('./fixtures.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');

function makeUnitHarness({ docsMutator } = {}) {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];
  const now = Date.parse('2026-12-27T18:00:00Z');
  const issuedAt = Timestamp.fromMillis(now - 86400000 * 30);
  const expiresAt = Timestamp.fromMillis(now + 86400000 * 180);

  if (docsMutator) docsMutator(docs, now, issuedAt, expiresAt);

  const reads = [];
  const io = (raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'guard') return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: [], jobs: [] } });
    if (x.kind === 'auditClock') return JSON.stringify(now);
    if (x.kind === 'get') {
      reads.push(x.path);
      const v = docs[x.path];
      return v === undefined ? 'null' : JSON.stringify(encode(v));
    }
    if (x.kind === 'getAll') {
      for (const p of x.paths) reads.push(p);
      return 'null';
    }
    if (x.kind === 'query') {
      const p = x.plan;
      const prefix = p.collection + '/';
      const rows = Object.entries(docs)
        .filter(([k, v]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/') && v)
        .filter(([, v]) => (p.filters || []).every((flt) => v[flt.field] === decode(flt.value)))
        .sort(([k1], [k2]) => k1.localeCompare(k2))
        .slice(0, p.limit || 20)
        .map(([k, v]) => ({ path: k, data: encode(v) }));
      return JSON.stringify(rows);
    }
    if (x.kind === 'write') {
      if (x.mode === 'delete') delete docs[x.path];
      else docs[x.path] = decode(x.data);
      return 'null';
    }
    if (x.kind === 'inspect') return JSON.stringify({ reads: reads.length });
    return 'null';
  };
  const domain = createDomain(io);
  const run = (code, input) => JSON.parse(domain.run(code, input) ?? 'null');
  return { docs, reads, domain, run, now, issuedAt, expiresAt };
}

const ROLE_SCOPE = {
  PRESIDENTE: 'PRESIDENCIA',
  VICE_PRESIDENTE: 'PRESIDENCIA',
  DIRETOR_ADMINISTRATIVO: 'ADMINISTRACAO',
  DIRETOR_RECURSOS_HUMANOS: 'RECURSOS_HUMANOS',
  DIRETOR_FINANCEIRO: 'FINANCAS',
  TESOUREIRO: 'FINANCAS',
  DIRETOR_COMUNICACAO: 'COMUNICACAO',
  DIRETOR_EXTENSAO: 'EXTENSAO',
  DIRETOR_TEMPORARIO: 'EVENTOS'
};

function setupActor(docs, now, issuedAt, expiresAt, roleKey, { group = 'DIRETORIA', scopeKey, includeTempRoleMeta = false } = {}) {
  const sc = scopeKey || ROLE_SCOPE[roleKey] || 'ADMINISTRACAO';
  const roleDoc = {
    schemaVersion: includeTempRoleMeta ? 'm1-memberRoleCatalog-v2' : 'm1-memberRoleCatalog-v1',
    id: 'CARGO-001',
    revision: 1,
    origin: includeTempRoleMeta ? 'BOARD_PROCEDURE' : 'FIX',
    roleKey,
    group,
    active: true,
    ...(includeTempRoleMeta ? {
      boardId: docs['memberFunctions/VIG-001'].idDiretoria,
      scopeKey: sc,
      procedureId: 'GOV_' + 'a'.repeat(32),
      name: 'Diretor Temporário Eventos',
      startDate: '2026-06-01',
      endDate: '2027-05-31',
      advisoryAllowed: false
    } : {})
  };
  docs['memberRoleCatalog/CARGO-001'] = roleDoc;
  docs['memberFunctions/VIG-001'].scopeKey = sc;
  docs['memberFunctions/VIG-001'].startDate = '2026-06-01';
  docs['memberFunctions/VIG-001'].endDatePlanned = '2027-05-31';
  docs['memberFunctions/VIG-001'].endDateReal = null;
  if (docs['memberGovernanceBoards/' + docs['memberFunctions/VIG-001'].idDiretoria]) {
    docs['memberGovernanceBoards/' + docs['memberFunctions/VIG-001'].idDiretoria].startDate = '2026-06-01';
    docs['memberGovernanceBoards/' + docs['memberFunctions/VIG-001'].idDiretoria].endDate = '2027-05-31';
  }
  const termId = docs['memberFunctions/VIG-001'].idTermo;
  if (termId && docs['memberGovernanceTerms/' + termId]) {
    docs['memberGovernanceTerms/' + termId].startDate = '2026-06-01';
    docs['memberGovernanceTerms/' + termId].endDate = '2027-05-31';
  }
  const btPath = Object.keys(docs).find((k) => k.startsWith('memberGovernanceBoardTerms/'));
  if (btPath) {
    docs[btPath].startDate = '2026-06-01';
    docs[btPath].endDate = '2027-05-31';
  }
  docs['memberLinks/VINC-001'].startDate = '2025-01-01';
  docs['memberLinks/VINC-001'].endDate = null;
  docs['memberCurrentStates/PES-000001'].state = 'MEMBRO_EFETIVO';
  docs['memberCurrentStates/PES-000001'].blocked = false;
  docs['memberCurrentStates/PES-000001'].startsAt = Timestamp.fromMillis(now - 86400000 * 30);
  docs['memberCurrentStates/PES-000001'].validUntil = Timestamp.fromMillis(now + 86400000 * 180);
}

function makeControl(h, overrides = {}) {
  return {
    schemaVersion: 'people-directory-control-v1',
    projectId: h.run('()=>nodeConfig.projectId'),
    revision: 1,
    enabled: true,
    browserEnabled: true,
    mode: 'COMPARE',
    approvalRef: 'CAMP08_2C1A',
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    issuedAt: Timestamp.fromMillis(h.now - 86400000),
    expiresAt: Timestamp.fromMillis(h.now + 86400000 * 150),
    catalogVersionId: 'ROLE_CATALOG_2C1A_V1',
    policyIdsByRole: null,
    p7aEnabled: false,
    historicalMinimumEnabled: true,
    updatedAt: Timestamp.fromMillis(h.now),
    ...overrides
  };
}

test('2C.1-A Layer 1 catalog invariants block forbidden fields, Decision 15 expansion, tamper, and un-scoped roles', () => {
  const h = makeUnitHarness();
  const cat = h.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
    includeP7a: true,
    issuedAt: h.now - 86400000,
    expiresAt: h.now + 86400000 * 90
  });
  // Valid reference catalog passes
  a.doesNotThrow(() => h.run('(x)=>f4RoleCompetencyCatalog_().validateCatalog(x.c,x.now)', { c: cat, now: h.now }));

  const rehash = (c) => {
    const copy = structuredClone(c);
    copy.contentHash = h.run('(x)=>f4RoleCompetencyCatalog_().computeContentHash(x.c)', { c: copy });
    return copy;
  };

  // Tampered contentHash rejected
  const tampered = structuredClone(cat);
  tampered.roles.DIRETOR_FINANCEIRO.directoryActiveMask = ['idPessoa', 'displayLabel'];
  a.throws(() => h.run('(x)=>f4RoleCompetencyCatalog_().validateCatalog(x.c,x.now)', { c: tampered, now: h.now }), /ACCESS_REVOKED/);

  // Forbidden field (cpf, contactEmail, exitReason) rejected even with valid hash
  for (const badField of ['cpf', 'cpfMasked', 'contactEmail', 'phone', 'exitReason', 'dismissalReason', 'contestationHistory']) {
    const bad = structuredClone(cat);
    bad.roles.DIRETOR_ADMINISTRATIVO.directoryActiveMask.push(badField);
    a.throws(() => h.run('(x)=>f4RoleCompetencyCatalog_().validateCatalog(x.c,x.now)', { c: rehash(bad), now: h.now }), /ACCESS_REVOKED/, 'Forbidden field must fail: ' + badField);
  }

  // Decision 15 expansion to RH, Finance, Tesoureiro, Comunicação, Extensão, Temporário, or bare Vice rejected
  for (const badRole of ['DIRETOR_RECURSOS_HUMANOS', 'DIRETOR_FINANCEIRO', 'TESOUREIRO', 'DIRETOR_COMUNICACAO', 'DIRETOR_EXTENSAO', 'DIRETOR_TEMPORARIO', 'VICE_PRESIDENTE']) {
    const bad = structuredClone(cat);
    bad.roles[badRole].historicalMinimumEnabled = true;
    bad.roles[badRole].historicalMinimumMask = ['idPessoa', 'displayLabel', 'state'];
    a.throws(() => h.run('(x)=>f4RoleCompetencyCatalog_().validateCatalog(x.c,x.now)', { c: rehash(bad), now: h.now }), /ACCESS_REVOKED/, 'Decision 15 must reject: ' + badRole);
  }

  // rga or academicSummary in historicalMinimumMask rejected
  for (const badHistField of ['rga', 'academicSummary', 'contactEmail', 'cpf']) {
    const bad = structuredClone(cat);
    bad.roles.PRESIDENTE.historicalMinimumMask.push(badHistField);
    a.throws(() => h.run('(x)=>f4RoleCompetencyCatalog_().validateCatalog(x.c,x.now)', { c: rehash(bad), now: h.now }), /ACCESS_REVOKED/);
  }

  // DIRETOR_TEMPORARIO with empty scopes rejected
  const badTemp = structuredClone(cat);
  badTemp.roles.DIRETOR_TEMPORARIO.scopes = [];
  a.throws(() => h.run('(x)=>f4RoleCompetencyCatalog_().validateCatalog(x.c,x.now)', { c: rehash(badTemp), now: h.now }), /ACCESS_REVOKED/);

  // Non-board group (ASSESSORIA) cannot receive directory access via catalog
  const badAdv = structuredClone(cat);
  badAdv.roles.ASSESSOR_ADMINISTRATIVO.directoryActiveEnabled = true;
  badAdv.roles.ASSESSOR_ADMINISTRATIVO.directoryActiveMask = ['idPessoa', 'displayLabel'];
  a.throws(() => h.run('(x)=>f4RoleCompetencyCatalog_().validateCatalog(x.c,x.now)', { c: rehash(badAdv), now: h.now }), /ACCESS_REVOKED/);

  // Exclusive presidential acts restricted to PRESIDENTE
  const badPresAct = structuredClone(cat);
  badPresAct.roles.VICE_PRESIDENTE.exclusivePresidentialActsAllowed = true;
  a.throws(() => h.run('(x)=>f4RoleCompetencyCatalog_().validateCatalog(x.c,x.now)', { c: rehash(badPresAct), now: h.now }), /ACCESS_REVOKED/);

  // Catalog cannot remap TESOUREIRO outside FINANCAS
  const badTes = structuredClone(cat);
  badTes.roles.TESOUREIRO.scopes = ['ADMINISTRACAO'];
  a.throws(() => h.run('(x)=>f4RoleCompetencyCatalog_().validateCatalog(x.c,x.now)', { c: rehash(badTes), now: h.now }), /ACCESS_REVOKED/);

  // Expired catalog rejected
  const expCat = h.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
    issuedAt: h.now - 86400000 * 60,
    expiresAt: h.now - 1000
  });
  a.throws(() => h.run('(x)=>f4RoleCompetencyCatalog_().validateCatalog(x.c,x.now)', { c: expCat, now: h.now }), /ACCESS_REVOKED/);
});

test('2C.1-A: COMPARE mode keeps legacy as sole decision maker and isolates proposed EVALUATION_ERROR', () => {
  const h = makeUnitHarness({
    docsMutator(docs, now, issuedAt, expiresAt) {
      setupActor(docs, now, issuedAt, expiresAt, 'DIRETOR_ADMINISTRATIVO');
      docs['memberAuthzPolicies/DIR_ADMIN_LEG'] = {
        schemaVersion: 'member-authz-policy-v13', id: 'DIR_ADMIN_LEG', revision: 1, active: true,
        origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN', issuedAt, expiresAt,
        proofKind: 'ROLE', capabilities: ['PEOPLE_DIRECTORY_READ'],
        actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
        targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES_EG_STAT'], allowedResources: ['memberIdentities/PES_EG_STAT'], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
        fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'] }
      };
      docs['memberOperationalConfig/portal'].policyIds = ['DIR_ADMIN_LEG'];
    }
  });
  // Intentionally point COMPARE mode to a MISSING catalog -> must NOT break legacy access!
  // Note: access() no longer runs the old hardcoded (/admin/pessoas, MEMBRO_EFETIVO) probe;
  // COMPARE now runs strictly on the real operation path via compareSink (never returned to caller DTO).
  h.docs['peopleDirectoryControl/current'] = makeControl(h, { mode: 'COMPARE', catalogVersionId: 'MISSING_CATALOG' });
  const acc = h.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).access(p=>nodeTx.get(p).data(),x.now)', { now: h.now });
  a.equal(acc.sourceMode, 'LEGACY');
  a.equal(acc.canReadDynamic, true);
  a.equal(Object.hasOwn(acc, 'shadowComparison'), false);
  const cmpErr = h.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).compare(x.inp)', {
    now: h.now, inp: { route: '/admin/pessoas', targetState: 'MEMBRO_EFETIVO', targetInStaticList: false }
  });
  // Missing catalog triggers CONFIG_OR_EXECUTION_ERROR with CONTROL_OR_CATALOG_INVALID, never breaks LEGACY
  a.equal(cmpErr.outcomeKind, 'CONFIG_OR_EXECUTION_ERROR');
  a.equal(cmpErr.divergenceClass, 'EVALUATION_ERROR');
  a.equal(cmpErr.errorCode, 'CONTROL_OR_CATALOG_INVALID');
  a.equal(cmpErr.realAccessUnaffected, true);

  // Also test COMPARE with valid catalog on static EGRESSO target (Decision 15 diff) and active target (MATCH)
  const cat = h.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
    includeP7a: false,
    issuedAt: h.now - 86400000,
    expiresAt: h.now + 86400000 * 90
  });
  h.docs['institutionalRoleCompetencyCatalogs/ROLE_CATALOG_2C1A_V1'] = cat;
  h.docs['peopleDirectoryControl/current'] = makeControl(h, { mode: 'COMPARE' });

  const cmpActive = h.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).compare(x.inp)', {
    now: h.now, inp: { route: '/admin/pessoas', targetState: 'MEMBRO_EFETIVO', targetInStaticList: false }
  });
  a.equal(cmpActive.divergenceClass, 'MATCH');
  a.equal(cmpActive.legacyAllowed, true);
  a.equal(cmpActive.proposedAllowed, true);
  a.deepEqual(cmpActive.addedFields, []);
  a.deepEqual(cmpActive.removedFields, []);

  const cmpStaticEgress = h.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).compare(x.inp)', {
    now: h.now, inp: { route: '/admin/pessoas', targetState: 'EGRESSO', targetInStaticList: true, targetId: 'PES_EG_STAT' }
  });
  a.equal(cmpStaticEgress.divergenceClass, 'INTENDED_DECISION_15');
  a.equal(cmpStaticEgress.legacyAllowed, true);
  a.equal(cmpStaticEgress.proposedAllowed, false);

  const cmpHist = h.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).compare(x.inp)', {
    now: h.now, inp: { route: '/admin/pessoas/historico-minimo', targetState: 'EGRESSO', targetInStaticList: false }
  });
  a.equal(cmpHist.divergenceClass, 'INTENDED_DECISION_15');
  a.equal(cmpHist.legacyAllowed, false);
  a.equal(cmpHist.proposedAllowed, true);
  a.ok(!cmpHist.addedFields.includes('contactEmail'));
  a.ok(!cmpHist.addedFields.includes('cpf'));
  a.ok(!cmpHist.addedFields.includes('rga'));
});

test('2C.1-A: 9 directive profiles vs 7 policies matrix, Vice independence, Finance/Tesoureiro, and non-board denial', () => {
  const profiles9 = [
    ['PRESIDENTE', true, true],
    ['VICE_PRESIDENTE', true, false], // active dir works WITHOUT presidential substitution; hist denied without substitution!
    ['DIRETOR_ADMINISTRATIVO', true, true],
    ['DIRETOR_RECURSOS_HUMANOS', true, false],
    ['DIRETOR_FINANCEIRO', true, false],
    ['TESOUREIRO', true, false],
    ['DIRETOR_COMUNICACAO', true, false],
    ['DIRETOR_EXTENSAO', true, false],
    ['DIRETOR_TEMPORARIO', true, false]
  ];
  for (const [roleKey, expectActive, expectHist] of profiles9) {
    const h = makeUnitHarness({
      docsMutator(docs, now, issuedAt, expiresAt) {
        setupActor(docs, now, issuedAt, expiresAt, roleKey, { includeTempRoleMeta: roleKey === 'DIRETOR_TEMPORARIO' });
        // Seed an active PRESIDENTE on the board when testing VICE_PRESIDENTE so vacancy is FALSE
        // and we test bare Vice (no substitution) accurately.
        if (roleKey === 'VICE_PRESIDENTE') {
          const boardId = docs['memberFunctions/VIG-001'].idDiretoria;
          docs['memberRoleCatalog/CARGO_PRES_OTHER'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_PRES_OTHER', revision: 1, origin: 'FIX', roleKey: 'PRESIDENTE', group: 'DIRETORIA', active: true };
          docs['memberFunctions/FN_PRES_OTHER'] = { schemaVersion: 'm1-memberFunctions-v4', id: 'FN_PRES_OTHER', revision: 1, origin: 'FIX', idPessoa: 'PES_PRES_OTHER', idVinculo: 'L_PO', idCargo: 'CARGO_PRES_OTHER', scopeKey: 'PRESIDENCIA', idDiretoria: boardId, idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31', endDateReal: null, occupationId: 'FN_PRES_OTHER', cancelled: false };
        }
        // Intentionally leave portal.policyIds EMPTY to prove SECTORAL evaluates catalog cleanly without portal slots
        docs['memberOperationalConfig/portal'].policyIds = [];
      }
    });
    const cat = h.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
      includeP7a: false,
      allowedTemporaryScopes: ['EVENTOS'],
      issuedAt: h.now - 86400000,
      expiresAt: h.now + 86400000 * 90
    });
    h.docs['institutionalRoleCompetencyCatalogs/ROLE_CATALOG_2C1A_V1'] = cat;
    h.docs['peopleDirectoryControl/current'] = makeControl(h, { mode: 'SECTORAL' });

    const acc = h.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).access(p=>nodeTx.get(p).data(),x.now)', { now: h.now });
    a.equal(acc.sourceMode, 'SECTORAL', roleKey);
    a.equal(acc.canReadDynamic, expectActive, roleKey);
    a.equal(acc.canReadHistoricalMinimum, expectHist, 'Historical minimum mismatch for ' + roleKey);
    a.deepEqual(acc.ids, [], 'SECTORAL must never trust static allowedPersons for ' + roleKey);
  }

  // Non-board ASSESSOR denied in SECTORAL
  const ha = makeUnitHarness({
    docsMutator(docs, now, issuedAt, expiresAt) {
      setupActor(docs, now, issuedAt, expiresAt, 'ASSESSOR_ADMINISTRATIVO', { group: 'ASSESSORIA', scopeKey: 'ADMINISTRACAO' });
      docs['memberOperationalConfig/portal'].policyIds = [];
    }
  });
  ha.docs['institutionalRoleCompetencyCatalogs/ROLE_CATALOG_2C1A_V1'] = ha.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
    issuedAt: ha.now - 86400000, expiresAt: ha.now + 86400000 * 90
  });
  ha.docs['peopleDirectoryControl/current'] = makeControl(ha, { mode: 'SECTORAL' });
  a.throws(() => ha.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).access(p=>nodeTx.get(p).data(),x.now)', { now: ha.now }), /ACCESS_REVOKED/);
});

test('2C.1-A: DEV 13/16 policy inventory audit classifies exact buckets without mutating anything, and compares read counts', () => {
  const h = makeUnitHarness({
    docsMutator(docs, now, issuedAt, expiresAt) {
      setupActor(docs, now, issuedAt, expiresAt, 'DIRETOR_ADMINISTRATIVO');
      const expTs = Timestamp.fromMillis(now - 86400000 * 5);
      const mkPol = (id, roleKey, scope, cap, fields, exp, proofKind = 'ROLE') => ({
        schemaVersion: 'member-authz-policy-v13', id, revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL',
        approvalRef: 'SYN', issuedAt: Timestamp.fromMillis(now - 86400000 * 60), expiresAt: exp, proofKind,
        capabilities: [cap],
        actorSelector: proofKind === 'SELF' ? { kind: 'SELF' } : { kind: 'ROLE', roleKey, group: 'DIRETORIA', actorScope: scope },
        targets: { ownPerson: proofKind === 'SELF', allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: cap === 'PEOPLE_DIRECTORY_READ' ? ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] : cap === 'PEOPLE_CADASTRAL_READ' ? ['PEOPLE_CADASTRAL_CURRENT_MEMBERS'] : [] },
        fieldMasks: { [cap]: fields }
      });
      const dev13 = [
        // 6 expired
        mkPol('SYN_PORTAOB2_PREREG_ADMIN', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'MEMBERS_INGRESS_EXECUTE', [], expTs),
        mkPol('MEMBERS_VOLUNTARY_SELF_DEV', null, null, 'MEMBERS_VOLUNTARY_REQUEST', [], expTs, 'SELF'),
        mkPol('MEMBERS_REGISTRATION_ADMIN_DEV', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'MEMBERS_INGRESS_EXECUTE', [], expTs),
        mkPol('MEMBERS_VOLUNTARY_RH_DEV', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', 'MEMBERS_VOLUNTARY_EXIT_EXECUTE', [], expTs),
        mkPol('MEMBERS_PROFILE_SELF_DEV', null, null, 'MEMBERS_SELF_UPDATE', ['phone'], expTs, 'SELF'),
        mkPol('SYN_ADMISSION_RH_20261121', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', 'MEMBERS_INGRESS_EXECUTE', [], expTs),
        // 1 legacy overlap (6 fields < 7 fields)
        mkPol('BIND_DEV_DIRECTORY_20261112', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'PEOPLE_DIRECTORY_READ', ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations'], expiresAt),
        // 2 cadastral pre-P7B
        mkPol('PEOPLE_CADASTRAL_ADMIN_DEV_20261211', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'PEOPLE_CADASTRAL_READ', ['displayName', 'contactEmail'], expiresAt),
        mkPol('PEOPLE_CADASTRAL_RH_DEV_20261211', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', 'PEOPLE_CADASTRAL_READ', ['displayName', 'contactEmail'], expiresAt),
        // 3 directive directory (7 fields)
        mkPol('PEOPLE_DIRECTORY_RH_DEV_20261211', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS', 'PEOPLE_DIRECTORY_READ', ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'], expiresAt),
        mkPol('PEOPLE_DIRECTORY_PRES_DEV_20261211', 'PRESIDENTE', 'PRESIDENCIA', 'PEOPLE_DIRECTORY_READ', ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'], expiresAt),
        mkPol('PEOPLE_DIRECTORY_ADMIN_DEV_20261211', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO', 'PEOPLE_DIRECTORY_READ', ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'], expiresAt),
        // 1 permanent SELF
        mkPol('ACT_REAL_MEMBERS_SELF', null, null, 'MEMBERS_SELF_READ', ['idPessoa', 'state', 'displayLabel'], Timestamp.fromMillis(Date.UTC(9999, 11, 31)), 'SELF')
      ];
      for (const p of dev13) docs['memberAuthzPolicies/' + p.id] = p;
      docs['memberOperationalConfig/portal'].policyIds = dev13.map((p) => p.id);
    }
  });
  const audit = h.run('(x)=>f4PeopleDirectoryControl_().auditPortalPoliciesInventory(p=>nodeTx.get(p).data(),x.now)', { now: h.now });
  a.equal(audit.slotCount, 13);
  a.equal(audit.slotCap, 16);
  a.equal(audit.remainingSlots, 3);
  a.equal(audit.mutated, false);
  a.deepEqual(audit.counts, {
    EXPIRED: 6,
    LEGACY_OVERLAP: 1,
    CADASTRAL_PRE_P7B: 2,
    DIRECTORY_DIRECTIVE: 3,
    SELF_PERMANENT: 1,
    OTHER: 0
  });

  // Compare policy/catalog read counts across LEGACY, COMPARE (real-path batch), and SECTORAL (normal predicted)
  const countReads = (mode) => {
    h.reads.length = 0;
    if (mode === 'LEGACY') delete h.docs['peopleDirectoryControl/current'];
    else h.docs['peopleDirectoryControl/current'] = makeControl(h, { mode });
    if (mode === 'COMPARE') {
      h.run('(x)=>{const sink=[];f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,compareSink:e=>sink.push(e)}).read({route:"/admin/pessoas",params:{query:"",category:"",state:"",role:"",order:"name-asc",page:1,pageSize:25}});return sink;}', { now: h.now });
    } else {
      h.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).access(p=>nodeTx.get(p).data(),x.now)', { now: h.now });
    }
    return {
      policyReads: h.reads.filter((p) => p.startsWith('memberAuthzPolicies/')).length,
      catalogReads: h.reads.filter((p) => p.startsWith('institutionalRoleCompetencyCatalogs/')).length,
      controlReads: h.reads.filter((p) => p === 'peopleDirectoryControl/current').length
    };
  };
  h.docs['institutionalRoleCompetencyCatalogs/ROLE_CATALOG_2C1A_V1'] = h.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
    issuedAt: h.now - 86400000, expiresAt: h.now + 86400000 * 90
  });
  const leg = countReads('LEGACY');
  const cmp = countReads('COMPARE');
  const sec = countReads('SECTORAL');
  a.equal(leg.policyReads, 13);
  a.equal(leg.catalogReads, 0);
  a.equal(cmp.policyReads, 13);
  a.equal(cmp.catalogReads, 1);
  a.equal(sec.policyReads, 0, 'SECTORAL must perform ZERO full-policy scans');
  a.equal(sec.catalogReads, 1, 'SECTORAL reads exactly 1 versioned catalog document');
});

test('2C.1-A: memberExplicitGrants v14 interface enforces assessor rules, no subdelegation, grantor loss, and no restore on confirmation', () => {
  const h = makeUnitHarness({
    docsMutator(docs, now) {
      docs['memberFunctions/FN_DIR'] = {
        schemaVersion: 'm1-memberFunctions-v4', id: 'FN_DIR', revision: 1, origin: 'FIX',
        idPessoa: 'PES_DIR', idVinculo: 'L_DIR', idCargo: 'CARGO_DIR', scopeKey: 'ADMINISTRACAO',
        idDiretoria: 'DIR_1', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31',
        endDateReal: null, occupationId: 'FN_DIR', cancelled: false
      };
      docs['memberCurrentStates/PES_DIR'] = { schemaVersion: 'member-state-v1', idPessoa: 'PES_DIR', state: 'MEMBRO_EFETIVO', blocked: false };
      docs['memberFunctions/FN_ADV'] = {
        schemaVersion: 'm1-memberFunctions-v4', id: 'FN_ADV', revision: 1, origin: 'FIX',
        idPessoa: 'PES_ADV', idVinculo: 'L_ADV', idCargo: 'CARGO_ADV', scopeKey: 'ADMINISTRACAO',
        idDiretoria: 'DIR_1', idTermo: null, startDate: '2026-06-01', endDatePlanned: '2027-05-31',
        endDateReal: null, occupationId: 'FN_ADV', cancelled: false, responsibleFunctionId: 'FN_DIR'
      };
      docs['memberCurrentStates/PES_ADV'] = { schemaVersion: 'member-state-v1', idPessoa: 'PES_ADV', state: 'MEMBRO_INGRESSANTE', blocked: false };
    }
  });
  const baseGrant = {
    schemaVersion: 'member-explicit-grant-v14',
    id: 'GR_ADV_1',
    revision: 1,
    active: true,
    grantKind: 'ADVISOR_DELEGATION',
    origin: 'PORTAL_PERMISSOES',
    approvalRef: 'APV_1',
    grantorPersonId: 'PES_DIR',
    grantorFunctionId: 'FN_DIR',
    grantorRoleKey: 'DIRETOR_ADMINISTRATIVO',
    boardId: 'DIR_1',
    granteeUid: 'UID_ADV',
    granteePersonId: 'PES_ADV',
    granteeFunctionId: 'FN_ADV',
    granteeBindingVersion: 1,
    granteeSubjectEpoch: 1,
    eligibleMemberStates: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE'],
    scopeKeys: ['ADMINISTRACAO'],
    capabilities: [],
    subdelegable: false,
    sourceGrantId: null,
    issuedAt: h.now - 3600000,
    expiresAt: h.now + 86400000 * 30,
    revokedAt: null,
    revokedReason: null,
    advisorConfirmationState: null
  };

  // Valid empty-capability interface record passes for MEMBRO_INGRESSANTE assessor
  const ok = h.run('(x)=>f4MemberGrantDelegationInterface_().evaluateEffectiveDelegation(p=>nodeTx.get(p).data(),x.g,x.now)', { g: baseGrant, now: h.now });
  a.equal(ok.authorized, true);
  a.equal(ok.origin, 'ADVISOR_DELEGATION');

  // Subdelegation forbidden
  a.throws(() => h.run('(x)=>f4MemberGrantDelegationInterface_().validateV14Contract(x.g)', { g: { ...baseGrant, subdelegable: true } }), /ADVISOR_SUBDELEGATION_FORBIDDEN/);

  // Broad director publish capability (PUBLIC_CONTENT_MANAGE) is explicitly forbidden for advisors (PERM-01)
  a.throws(() => h.run('(x)=>f4MemberGrantDelegationInterface_().validateV14Contract(x.g)', { g: { ...baseGrant, capabilities: ['PUBLIC_CONTENT_MANAGE'] } }), /M13_AUTHZ_DENIED/);
  // Unknown non-listed capability rejected by closed allowlist
  a.throws(() => h.run('(x)=>f4MemberGrantDelegationInterface_().validateV14Contract(x.g)', { g: { ...baseGrant, capabilities: ['UNLISTED_FUTURE_CAP'] } }), /CAPABILITY_NOT_DELEGABLE_YET/);

  // Reserved / delegation-admin capability rejected
  a.throws(() => h.run('(x)=>f4MemberGrantDelegationInterface_().validateV14Contract(x.g)', { g: { ...baseGrant, capabilities: ['PEOPLE_CADASTRAL_READ'] } }), /M13_AUTHZ_DENIED/);
  a.throws(() => h.run('(x)=>f4MemberGrantDelegationInterface_().validateV14Contract(x.g)', { g: { ...baseGrant, capabilities: ['ADVISOR_DELEGATION_MANAGE'] } }), /M13_AUTHZ_DENIED/);

  // Simple confirmation after board transition does NOT restore old delegation
  const confirmed = h.run('(x)=>f4MemberGrantDelegationInterface_().evaluateEffectiveDelegation(p=>nodeTx.get(p).data(),x.g,x.now)', { g: { ...baseGrant, advisorConfirmationState: 'CONFIRMED' }, now: h.now });
  a.equal(confirmed.authorized, false);
  a.equal(confirmed.reason, 'ADVISORY_DELEGATION_NOT_RESTORED');

  // Grantor losing authority immediately revokes delegation (even while grant doc is still active!)
  h.docs['memberFunctions/FN_DIR'].endDateReal = '2026-12-26';
  const lost = h.run('(x)=>f4MemberGrantDelegationInterface_().evaluateEffectiveDelegation(p=>nodeTx.get(p).data(),x.g,x.now)', { g: baseGrant, now: h.now });
  a.equal(lost.authorized, false);
  a.equal(lost.reason, 'GRANTOR_AUTHORITY_LOST');
  a.equal(lost.effectiveImmediately, true);

  // Future scheduled endDateReal preserves validity until end of civil day in America/Cuiaba (-04:00),
  // distinct from immediate revocation (revokedAt !== null).
  h.docs['memberFunctions/FN_DIR'].endDateReal = '2026-12-28';
  const beforeEnd = Date.parse('2026-12-29T03:59:59Z'); // 2026-12-28 23:59:59 -04:00
  const atEndExcl = Date.parse('2026-12-29T04:00:00Z'); // 2026-12-29 00:00:00 -04:00
  const schedActive = h.run('(x)=>f4MemberGrantDelegationInterface_().evaluateEffectiveDelegation(p=>nodeTx.get(p).data(),x.g,x.now)', { g: baseGrant, now: beforeEnd });
  a.equal(schedActive.authorized, true);
  a.equal(schedActive.expiresAt, atEndExcl);
  const schedExpired = h.run('(x)=>f4MemberGrantDelegationInterface_().evaluateEffectiveDelegation(p=>nodeTx.get(p).data(),x.g,x.now)', { g: baseGrant, now: atEndExcl });
  a.equal(schedExpired.authorized, false);
  a.equal(schedExpired.reason, 'GRANTOR_AUTHORITY_LOST');
  // Immediate revocation takes effect BEFORE scheduled endDateReal
  const immRevoked = h.run('(x)=>f4MemberGrantDelegationInterface_().evaluateEffectiveDelegation(p=>nodeTx.get(p).data(),x.g,x.now)', { g: { ...baseGrant, revokedAt: beforeEnd - 1000, revokedReason: 'REVOGACAO_IMEDIATA' }, now: beforeEnd });
  a.equal(immRevoked.authorized, false);
  a.equal(immRevoked.reason, 'GRANT_REVOKED');

  // Advisor's independent SELF state remains intact
  a.equal(h.docs['memberCurrentStates/PES_ADV'].state, 'MEMBRO_INGRESSANTE');
  a.equal(h.docs['memberCurrentStates/PES_ADV'].blocked, false);
});

test('2C.1-A: real-path COMPARE, independent expected matrix (UNEXPECTED_GAIN / FIELD_GAIN / LOSS), and sanitized counts', () => {
  const h = makeUnitHarness({
    docsMutator(docs, now, issuedAt, expiresAt) {
      setupActor(docs, now, issuedAt, expiresAt, 'DIRETOR_ADMINISTRATIVO');
      docs['memberAuthzPolicies/DIR_ADMIN_LEG'] = {
        schemaVersion: 'member-authz-policy-v13', id: 'DIR_ADMIN_LEG', revision: 1, active: true,
        origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN', issuedAt, expiresAt, proofKind: 'ROLE',
        capabilities: ['PEOPLE_DIRECTORY_READ'],
        actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
        targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
        fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'] }
      };
      docs['memberOperationalConfig/portal'].policyIds = ['DIR_ADMIN_LEG'];
    }
  });
  h.docs['institutionalRoleCompetencyCatalogs/ROLE_CATALOG_2C1A_V1'] = h.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
    includeP7a: false, issuedAt: h.now - 86400000, expiresAt: h.now + 86400000 * 90
  });
  h.docs['peopleDirectoryControl/current'] = makeControl(h, { mode: 'COMPARE' });

  // 1. Artificial improper gain on historical route for active target -> NOT_EVALUATED_SAFE_LIMIT
  const histActive = h.run('(x)=>f4PeopleDirectoryControl_().compareAccess(p=>nodeTx.get(p).data(),nodeConfig,{uid:"CF_ADMIN",expiresAt:x.now+60000},x.now,null,nodeTx.get("peopleDirectoryControl/current").data(),{route:"/admin/pessoas/historico-minimo",targetState:"MEMBRO_EFETIVO"})', {
    now: h.now
  });
  a.equal(histActive.outcomeKind, 'NOT_EVALUATED_SAFE_LIMIT');
  a.equal(histActive.coverageLimit, 'HISTORICAL_ROUTE_EGRESSO_DESLIGADO_ONLY');

  // 2. Artificial improper gain (non-active EGRESSO exposed on /admin/pessoas without static list) -> UNEXPECTED_GAIN
  const impGain = h.run('(x)=>f4PeopleDirectoryControl_().compareAccess(p=>nodeTx.get(p).data(),nodeConfig,{uid:"CF_ADMIN",expiresAt:x.now+60000},x.now,null,nodeTx.get("peopleDirectoryControl/current").data(),{route:"/admin/pessoas",targetState:"EGRESSO",targetInStaticList:false,proposedOverride:{allowed:true,fields:["idPessoa","displayLabel"]}})', {
    now: h.now
  });
  a.equal(impGain.outcomeKind, 'COMPARED');
  a.equal(impGain.divergenceClass, 'UNEXPECTED_GAIN');

  // 3. Artificial extra field (cpf leaked in directory mask) -> UNEXPECTED_FIELD_GAIN
  const impField = h.run('(x)=>f4PeopleDirectoryControl_().compareAccess(p=>nodeTx.get(p).data(),nodeConfig,{uid:"CF_ADMIN",expiresAt:x.now+60000},x.now,null,nodeTx.get("peopleDirectoryControl/current").data(),{route:"/admin/pessoas",targetState:"MEMBRO_EFETIVO",proposedOverride:{allowed:true,fields:["idPessoa","displayLabel","state","categories","functions","relations","history","cpf"]}})', {
    now: h.now
  });
  a.equal(impField.outcomeKind, 'COMPARED');
  a.equal(impField.divergenceClass, 'UNEXPECTED_FIELD_GAIN');
  a.ok(impField.unexpectedAddedFields.includes('cpf'));

  // 4. Artificial improper loss (active member denied) -> UNEXPECTED_LOSS
  const impLoss = h.run('(x)=>f4PeopleDirectoryControl_().compareAccess(p=>nodeTx.get(p).data(),nodeConfig,{uid:"CF_ADMIN",expiresAt:x.now+60000},x.now,null,nodeTx.get("peopleDirectoryControl/current").data(),{route:"/admin/pessoas",targetState:"MEMBRO_EFETIVO",proposedOverride:{allowed:false,fields:[]}})', {
    now: h.now
  });
  a.equal(impLoss.outcomeKind, 'COMPARED');
  a.equal(impLoss.divergenceClass, 'UNEXPECTED_LOSS');

  // 5. Legacy denial on historico-minimo in COMPARE emits actorOnly via compareSink, zero target reads, zero audits, and still throws ACCESS_REVOKED
  h.reads.length = 0;
  const histOut = h.run('(x)=>{const sink=[];let err=null;try{f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,compareSink:e=>sink.push(e)}).read({route:"/admin/pessoas/historico-minimo",params:{purpose:"HISTORICAL_VERIFICATION",justification:"Conferência sintética COMPARE.",query:"",state:"",page:1,pageSize:25}});}catch(e){err=e.code||e.message;}return {err,sink};}', { now: h.now });
  a.equal(histOut.err, 'ACCESS_REVOKED');
  a.equal(histOut.sink.length, 1);
  a.equal(histOut.sink[0].outcomeKind, 'NOT_EVALUATED_SAFE_LIMIT');
  a.equal(histOut.sink[0].targetCategory, 'ACTOR_ONLY');
  a.equal(Object.hasOwn(histOut.sink[0], 'targetId'), false);
  a.equal(Object.hasOwn(histOut.sink[0], 'justification'), false);
  // Actor's own aggregate head loads memberPrivateProfiles/PES-000001 during identify();
  // verify ZERO non-actor (target) private profile reads occurred!
  a.equal(h.reads.filter((p) => p.startsWith('memberPrivateProfiles/') && p !== 'memberPrivateProfiles/PES-000001').length, 0);

  // 6. Sanitized counts summary groups by route/role/category/outcome/divergence with zero PII
  const summary = h.run('(x)=>f4PeopleDirectoryControl_().summarizeComparisons(x.list)', { list: [impGain, impField, impLoss, histOut.sink[0]] });
  a.ok(summary.length >= 3);
  const summaryJson = JSON.stringify(summary);
  a.equal(summaryJson.includes('PES-000001'), false);
  a.equal(summaryJson.includes('justification'), false);
});

test('2C.1-A: multi-role accumulation records exact authorizing competency for active, P7-A RGA, and Decision 15', () => {
  const h = makeUnitHarness({
    docsMutator(docs, now, issuedAt, expiresAt) {
      setupActor(docs, now, issuedAt, expiresAt, 'DIRETOR_RECURSOS_HUMANOS');
      const boardId = docs['memberFunctions/VIG-001'].idDiretoria;
      docs['memberRoleCatalog/CARGO_DA_ACC'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_DA_ACC', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
      docs['memberFunctions/VIG_DA_ACC'] = {
        ...docs['memberFunctions/VIG-001'], schemaVersion: 'm1-memberFunctions-v3', id: 'VIG_DA_ACC', idCargo: 'CARGO_DA_ACC', scopeKey: 'ADMINISTRACAO',
        occupationId: 'VIG_DA_ACC', cancelled: false, endDateReal: null
      };
      docs['memberAggregateHeads/PES-000001'].paths = [...new Set([...docs['memberAggregateHeads/PES-000001'].paths, 'memberFunctions/VIG_DA_ACC'])];
      docs['memberOperationalConfig/portal'].policyIds = [];
    }
  });
  h.docs['institutionalRoleCompetencyCatalogs/ROLE_CATALOG_2C1A_V1'] = h.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
    includeP7a: true, issuedAt: h.now - 86400000, expiresAt: h.now + 86400000 * 90
  });
  h.docs['peopleDirectoryControl/current'] = makeControl(h, { mode: 'SECTORAL', p7aEnabled: true, historicalMinimumEnabled: true });
  const acc = h.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).access(p=>nodeTx.get(p).data(),x.now)', { now: h.now });
  a.equal(acc.canReadDynamic, true);
  a.equal(acc.canReadP7aDynamic, true);
  a.equal(acc.canReadHistoricalMinimum, true);
  a.equal(acc.activeAuthorizingRoleKey, 'DIRETOR_ADMINISTRATIVO');
  a.equal(acc.p7aAuthorizingRoleKey, 'DIRETOR_ADMINISTRATIVO');
  a.equal(acc.historicalRoleKey, 'DIRETOR_ADMINISTRATIVO');
  // Flip roles so RH is on VIG_DA_ACC (sorts first in localeCompare) and DA is on VIG-001 (sorts second):
  // proves historicalRoleKey records DIRETOR_ADMINISTRATIVO, NOT matchedRoles[0]!
  h.docs['memberRoleCatalog/CARGO_DA_ACC'].roleKey = 'DIRETOR_RECURSOS_HUMANOS';
  h.docs['memberFunctions/VIG_DA_ACC'].scopeKey = 'RECURSOS_HUMANOS';
  h.docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  h.docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  const accFlipped = h.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).access(p=>nodeTx.get(p).data(),x.now)', { now: h.now });
  a.equal(accFlipped.activeAuthorizingRoleKey, 'DIRETOR_RECURSOS_HUMANOS');
  a.equal(accFlipped.p7aAuthorizingRoleKey, 'DIRETOR_RECURSOS_HUMANOS');
  a.equal(accFlipped.historicalRoleKey, 'DIRETOR_ADMINISTRATIVO');
});

test('2C.1-A: history & 2B.2 transition reversion exclude cancelled v4 functions from exercised mandates without deleting rows', () => {
  const h = makeUnitHarness({
    docsMutator(docs, now, issuedAt, expiresAt) {
      setupActor(docs, now, issuedAt, expiresAt, 'DIRETOR_ADMINISTRATIVO');
      const boardId = docs['memberFunctions/VIG-001'].idDiretoria;
      const termId = docs['memberFunctions/VIG-001'].idTermo;
      const egId = 'PES_HIST_REV';
      docs['memberIdentities/' + egId] = { ...docs['memberIdentities/PES-000001'], id: egId, idPessoa: egId, displayName: 'Ex Diretor Reversão', active: true, technicalAccount: false };
      docs['memberLinks/L_HR_1'] = { ...docs['memberLinks/VINC-001'], id: 'L_HR_1', revision: 1, idPessoa: egId, type: 'MEMBRO_EFETIVO', startDate: '2026-01-01', endDate: '2027-05-31', exitDate: null };
      docs['memberLinks/L_HR_EG'] = { ...docs['memberLinks/VINC-001'], id: 'L_HR_EG', revision: 1, idPessoa: egId, type: 'EGRESSO', startDate: '2027-06-01', endDate: null, exitDate: '2027-05-31' };
      docs['memberEvents/E_HR_EG'] = { schemaVersion: 'm1-memberEvents-v1', id: 'E_HR_EG', revision: 1, origin: 'SYNTHETIC_M1', idPessoa: egId, idVinculo: 'L_HR_EG', type: 'EGRESSO', effect: 'EGRESSO', effectiveDate: '2027-06-01', endDate: null, supersedes: null, correctionPath: null, prior: null };
      docs['memberRoleCatalog/CARGO_DIR_COM'] = { schemaVersion: 'm1-memberRoleCatalog-v1', id: 'CARGO_DIR_COM', revision: 1, origin: 'FIX', roleKey: 'DIRETOR_COMUNICACAO', group: 'DIRETORIA', active: true };
      // Exercised v3 anchor + cancelled v4 transition segment (simulating 2B.2 transition + reversion!)
      docs['memberFunctions/VIG_HR_A'] = {
        schemaVersion: 'm1-memberFunctions-v3', id: 'VIG_HR_A', revision: 2, origin: 'FIX',
        idPessoa: egId, idVinculo: 'L_HR_1', idCargo: 'CARGO_DIR_COM', scopeKey: 'COMUNICACAO',
        idDiretoria: boardId, idTermo: termId, startDate: '2026-06-01', endDatePlanned: '2027-05-18', endDateReal: '2027-05-18',
        occupationId: 'VIG_HR_A', cancelled: false
      };
      docs['memberFunctions/VIG_HR_CANC'] = {
        schemaVersion: 'm1-memberFunctions-v4', id: 'VIG_HR_CANC', revision: 2, origin: 'REGIMENTO_TRANSICAO_2026_2027',
        idPessoa: egId, idVinculo: 'L_HR_1', idCargo: 'CARGO_DIR_COM', scopeKey: 'COMUNICACAO',
        idDiretoria: boardId, idTermo: null, startDate: '2027-05-19', endDatePlanned: '2027-05-31', endDateReal: null,
        occupationId: 'VIG_HR_A', cancelled: true
      };
      docs['memberAggregateHeads/' + egId] = {
        schemaVersion: 'm11-head-v1', id: egId, kind: 'PERSON', revision: 1,
        paths: ['memberIdentities/' + egId, 'memberLinks/L_HR_1', 'memberLinks/L_HR_EG', 'memberEvents/E_HR_EG', 'memberFunctions/VIG_HR_A', 'memberFunctions/VIG_HR_CANC']
      };
      docs['memberCurrentStates/' + egId] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: egId, state: 'EGRESSO', blocked: false };
      docs['memberOperationalConfig/portal'].policyIds = [];
    }
  });
  const later = Date.parse('2027-06-02T16:00:00Z');
  h.docs['memberFunctions/VIG-001'].endDatePlanned = '2027-06-30';
  h.docs['memberGovernanceBoards/' + h.docs['memberFunctions/VIG-001'].idDiretoria].endDate = '2027-06-30';
  h.docs['memberGovernanceTerms/' + h.docs['memberFunctions/VIG-001'].idTermo].endDate = '2027-06-30';
  for (const k of Object.keys(h.docs)) if (k.startsWith('memberGovernanceBoardTerms/')) h.docs[k].endDate = '2027-06-30';
  h.docs['memberCurrentStates/PES-000001'].validUntil = Timestamp.fromMillis(later + 86400000 * 30);
  h.docs['institutionalRoleCompetencyCatalogs/ROLE_CATALOG_2C1A_V1'] = h.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
    includeP7a: false, issuedAt: h.now - 86400000, expiresAt: later + 86400000 * 90
  });
  h.docs['peopleDirectoryControl/current'] = makeControl(h, { mode: 'SECTORAL', issuedAt: h.now - 86400000, expiresAt: later + 86400000 * 90, historicalMinimumEnabled: true });

  const res = h.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).read({route:"/admin/pessoas/historico-minimo",params:{personId:"PES_HIST_REV",purpose:"HISTORICAL_VERIFICATION",justification:"Conferência pós-reversão sintética."}})', { now: later });
  a.equal(res.ok, true);
  // Cancelled v4 segment MUST NOT appear as exercised mandate; exercised anchor ends at 2027-05-18!
  a.equal(res.data.item.functions.length, 1);
  a.equal(res.data.item.functions[0].roleKey, 'DIRETOR_COMUNICACAO');
  a.equal(res.data.item.functions[0].startDate, '2026-06-01');
  a.equal(res.data.item.functions[0].endDate, '2027-05-18');
  // Technical cancelled record stays preserved in Firestore!
  a.equal(h.docs['memberFunctions/VIG_HR_CANC'].cancelled, true);
});

test('2C.1-A Fix 2 (P1 #5068503876): catalog + policyIdsByRole clamp intersects masks and fails closed when revoked/expired/deleted', () => {
  const makeClampHarness = (policyMutator) => {
    const h = makeUnitHarness({
      docsMutator(docs, now, issuedAt, expiresAt) {
        setupActor(docs, now, issuedAt, expiresAt, 'DIRETOR_ADMINISTRATIVO');
        docs['memberAuthzPolicies/POL_DA_CLAMP'] = {
          schemaVersion: 'member-authz-policy-v13', id: 'POL_DA_CLAMP', revision: 1, active: true,
          origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN_CLAMP', issuedAt, expiresAt,
          proofKind: 'ROLE', capabilities: ['PEOPLE_DIRECTORY_READ'],
          actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
          targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
          fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state'] }
        };
        docs['memberOperationalConfig/portal'].policyIds = [];
        if (policyMutator) policyMutator(docs, now);
      }
    });
    h.docs['institutionalRoleCompetencyCatalogs/ROLE_CATALOG_2C1A_V1'] = h.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
      includeP7a: false, issuedAt: h.now - 86400000, expiresAt: h.now + 86400000 * 90
    });
    h.docs['peopleDirectoryControl/current'] = makeControl(h, {
      mode: 'SECTORAL',
      policyIdsByRole: { DIRETOR_ADMINISTRATIVO: 'POL_DA_CLAMP' }
    });
    return h;
  };

  // Active clamp policy restricts catalog mask to intersection (no union/escalation)
  const hActive = makeClampHarness();
  const accActive = hActive.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).access(p=>nodeTx.get(p).data(),x.now)', { now: hActive.now });
  a.equal(accActive.sourceMode, 'SECTORAL');
  a.deepEqual([...accActive.dynamicMask].sort(), ['displayLabel', 'idPessoa', 'state']);
  a.ok(accActive.sources.some(s => s.id === 'POL_DA_CLAMP' && s.kind === 'SECTORAL_POLICY'));

  // Revoked policy -> fails closed (ACCESS_REVOKED), NEVER restores full catalog mask
  const hRevoked = makeClampHarness((docs) => { docs['memberAuthzPolicies/POL_DA_CLAMP'].active = false; });
  a.throws(() => hRevoked.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).access(p=>nodeTx.get(p).data(),x.now)', { now: hRevoked.now }), /ACCESS_REVOKED/);

  // Expired policy -> fails closed (ACCESS_REVOKED)
  const hExpired = makeClampHarness((docs, now) => {
    docs['memberAuthzPolicies/POL_DA_CLAMP'].expiresAt = Timestamp.fromMillis(now - 1000);
  });
  a.throws(() => hExpired.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).access(p=>nodeTx.get(p).data(),x.now)', { now: hExpired.now }), /ACCESS_REVOKED/);

  // Deleted policy -> fails closed (ACCESS_REVOKED)
  const hDeleted = makeClampHarness((docs) => { delete docs['memberAuthzPolicies/POL_DA_CLAMP']; });
  a.throws(() => hDeleted.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).access(p=>nodeTx.get(p).data(),x.now)', { now: hDeleted.now }), /ACCESS_REVOKED/);
});

test('2C.1-A Fix 1 (P1 #5068503868): readAct fails closed when peopleDirectoryControl/current flips from absent or LEGACY to SECTORAL between probe and transaction', async () => {
  const prevEnv = {
    GEAPA_RUNTIME: process.env.GEAPA_RUNTIME,
    GEAPA_PILOT_MODE: process.env.GEAPA_PILOT_MODE,
    GCLOUD_PROJECT: process.env.GCLOUD_PROJECT,
    FUNCTIONS_EMULATOR: process.env.FUNCTIONS_EMULATOR,
    FIRESTORE_EMULATOR_HOST: process.env.FIRESTORE_EMULATOR_HOST,
    FIREBASE_AUTH_EMULATOR_HOST: process.env.FIREBASE_AUTH_EMULATOR_HOST
  };
  Object.assign(process.env, {
    GEAPA_RUNTIME: 'EMULATOR',
    GEAPA_PILOT_MODE: 'SHARED_DEV',
    GCLOUD_PROJECT: 'demo-geapa-functions-local',
    FUNCTIONS_EMULATOR: 'true',
    FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
    FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
  });
  try {
    const { readAct } = require('../src/act-readers.cjs');
    const { CONTROL: PRC_CONTROL } = require('../src/projection-recovery.cjs');
    const { PROJECT, ROOT, fence } = require('../src/environment.cjs');

    for (const initialMode of ['ABSENT', 'LEGACY']) {
      const f = seed();
      const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
      for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];
      const nowMs = Date.now();
      const nowSec = Math.floor(nowMs / 1000);
      const issuedAt = Timestamp.fromMillis(nowMs - 86400000);
      const expiresAt = Timestamp.fromMillis(nowMs + 86400000 * 90);
      setupActor(docs, nowMs, issuedAt, expiresAt, 'DIRETOR_ADMINISTRATIVO');
      docs['memberAuthzPolicies/DIR_ADMIN_LEG'] = {
        schemaVersion: 'member-authz-policy-v13', id: 'DIR_ADMIN_LEG', revision: 1, active: true,
        origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN', issuedAt, expiresAt,
        proofKind: 'ROLE', capabilities: ['PEOPLE_DIRECTORY_READ'],
        actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
        targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
        fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'] }
      };
      docs['memberOperationalConfig/portal'].policyIds = ['DIR_ADMIN_LEG'];
      docs[PRC_CONTROL] = {
        schemaVersion: 'activity-projection-recovery-v1',
        projectId: PROJECT,
        namespace: ROOT,
        mode: 'DEV_READERS_OPERATIONAL',
        revision: 1,
        enabled: true,
        browserEnabled: true,
        startsAt: nowMs - 60000,
        expiresAt: nowMs + 3600000,
        actorUids: ['CF_ADMIN'],
        appCheck: { mode: 'REQUIRED', appIds: ['GENERAL_APP'] },
        readModelCommands: [],
        policyIds: ['DIR_ADMIN_LEG'],
        specializedReaders: { enabled: true, actorUids: ['CF_ADMIN'], routes: ['/admin/pessoas'] }
      };
      if (initialMode === 'LEGACY') {
        docs['peopleDirectoryControl/current'] = {
          schemaVersion: 'people-directory-control-v1',
          projectId: PROJECT,
          revision: 1,
          enabled: true,
          browserEnabled: true,
          mode: 'LEGACY',
          approvalRef: 'SYN_LEGACY',
          appCheck: { mode: 'REQUIRED', appIds: ['GENERAL_APP'] },
          issuedAt,
          expiresAt,
          catalogVersionId: null,
          policyIdsByRole: null,
          p7aEnabled: false,
          historicalMinimumEnabled: false,
          updatedAt: Timestamp.fromMillis(nowMs)
        };
      }

      const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
      const stamp = new Map();
      let seq = 1;
      const getStamp = p => {
        if (!stamp.has(p)) stamp.set(p, Timestamp.fromMillis(1700000000000 + seq++));
        return stamp.get(p);
      };
      const stripRoot = p => (ROOT && p.startsWith(ROOT + '/') ? p.slice(ROOT.length + 1) : p);
      const snap = p => {
        const k = stripRoot(p);
        const v = docs[k];
        return { id: k.split('/').pop(), exists: v !== undefined, ref: { path: p }, updateTime: getStamp(k), data: () => (v === undefined ? undefined : cloneDoc(v)) };
      };
      const makeQuery = (collection, wheres = [], limitVal = 500) => ({
        where(field, op, value) { return makeQuery(collection, [...wheres, { field, op, value }], limitVal); },
        orderBy() { return makeQuery(collection, wheres, limitVal); },
        startAfter() { return makeQuery(collection, wheres, limitVal); },
        limit(n) { return makeQuery(collection, wheres, n); },
        async get() {
          const prefix = stripRoot(collection) + '/';
          const rows = Object.entries(docs)
            .filter(([k, v]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/') && v && wheres.every(w => (w.op === '==' || w.op === 'EQUAL') ? v[w.field] === w.value : true))
            .slice(0, limitVal)
            .map(([k]) => snap((ROOT ? ROOT + '/' : '') + k));
          return { docs: rows, empty: rows.length === 0, size: rows.length };
        }
      });
      const catHarness = makeUnitHarness();
      docs['institutionalRoleCompetencyCatalogs/ROLE_CATALOG_2C1A_V1'] = catHarness.run(
        '(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)',
        { includeP7a: false, issuedAt: nowMs - 86400000, expiresAt: nowMs + 86400000 * 90 }
      );

      let flipped = false;
      const db = {
        projectId: fence().projectId,
        collection: name => makeQuery(name),
        doc: p => ({ path: p, async get() { return snap(p); } }),
        async getAll(...refs) { return refs.map(r => snap(r.path)); },
        async runTransaction(fn) {
          if (!flipped) {
            flipped = true;
            docs['peopleDirectoryControl/current'] = {
              schemaVersion: 'people-directory-control-v1',
              projectId: PROJECT,
              revision: 2,
              enabled: true,
              browserEnabled: true,
              mode: 'SECTORAL',
              approvalRef: 'SYN_TOCTOU',
              appCheck: { mode: 'REQUIRED', appIds: ['OTHER_APP'] },
              issuedAt,
              expiresAt,
              catalogVersionId: 'ROLE_CATALOG_2C1A_V1',
              policyIdsByRole: null,
              p7aEnabled: false,
              historicalMinimumEnabled: true,
              updatedAt: Timestamp.fromMillis(nowMs + 1000)
            };
            stamp.set('peopleDirectoryControl/current', Timestamp.fromMillis(1700000000000 + (++seq)));
          }
          const tx = {
            async get(target) { return target && typeof target.get === 'function' && !target.path ? target.get() : snap(target.path); },
            async getAll(...refs) { return refs.map(r => snap(r.path)); },
            set() { throw new Error('READ_ONLY'); },
            delete() { throw new Error('READ_ONLY'); }
          };
          return fn(tx);
        }
      };
      const auth = {
        async verifyIdToken() {
          return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: fence().projectId, iss: 'https://securetoken.google.com/' + fence().projectId, exp: nowSec + 3600, iat: nowSec - 10, auth_time: nowSec - 10 };
        }
      };
      const appCheck = {
        async verifyToken(tok) {
          if (tok === 'tok-general') return { appId: 'GENERAL_APP' };
          throw new Error('INVALID_APP_CHECK_TOKEN');
        }
      };
      await a.rejects(
        () => readAct({
          db, auth, appCheck, token: 'id-tok', appCheckToken: 'tok-general', origin: 'https://example.invalid',
          body: { action: 'actRead', request: { route: '/admin/pessoas', params: { query: '', category: '', state: 'MEMBRO_EFETIVO', role: '', order: 'name-asc', page: 1, pageSize: 25 } } }
        }),
        err => (err.code || err.message) === 'ACCESS_REVOKED',
        `Expected ACCESS_REVOKED when flipping ${initialMode} -> SECTORAL`
      );
      a.equal(flipped, true);
    }
  } finally {
    for (const [k, v] of Object.entries(prevEnv)) {
      if (v === undefined) delete process.env[k];
      else process.env[k] = v;
    }
  }
});

test('2C.1-A Telemetry: closed lists, anti-reidentification, requests/groups/targets split, retry dedup, UNEXPECTED_GAIN/FIELD_GAIN, log-failure isolation, and PROD suppression', async () => {
  const { buildDirectoryCompareTelemetry, safeDirectoryCompare } = require('../src/directory-compare-telemetry.cjs');

  // 1. Sanitizer drops PII, role keys, target categories, free text, and unknown enum values
  const built = buildDirectoryCompareTelemetry('/admin/pessoas', {
    finalDirectoryControl: { mode: 'COMPARE', revision: 7, catalogVersionId: 'CAT_SYN' },
    finalDirectoryCompare: [
      { route: '/admin/pessoas', actorRoleKey: 'DIRETOR_ADMINISTRATIVO', targetCategory: 'MEMBRO_EFETIVO', targetOrigin: 'DYNAMIC', targetCount: 4, outcomeKind: 'COMPARED', divergenceClass: 'MATCH', idPessoa: 'PES_SECRET_1', uid: 'UID_SECRET', rga: '2025000001' },
      { route: '/admin/pessoas', actorRoleKey: 'DIRETOR_ADMINISTRATIVO', targetCategory: 'EGRESSO', targetOrigin: 'STATIC_ONLY', targetCount: 2, outcomeKind: 'COMPARED', divergenceClass: 'INTENDED_DECISION_15', justification: 'texto livre' },
      { route: '/admin/pessoas', actorRoleKey: 'PRESIDENTE', targetCategory: 'EGRESSO', targetOrigin: 'DYNAMIC', targetCount: 1, outcomeKind: 'COMPARED', divergenceClass: 'UNEXPECTED_GAIN' },
      { route: '/admin/pessoas', actorRoleKey: 'PRESIDENTE', targetCategory: 'MEMBRO_EFETIVO', targetOrigin: 'DYNAMIC', targetCount: 1, outcomeKind: 'COMPARED', divergenceClass: 'UNEXPECTED_FIELD_GAIN' }
    ],
    finalDirectoryCompareCapped: false,
    finalDirectoryCompareFailed: false
  });
  a.equal(built.schemaVersion, 'directory-compare-telemetry-v1');
  a.equal(built.operation, 'LIST');
  a.equal(built.controlRevision, 7);
  a.equal(built.catalogVersionPresent, true);
  a.equal(built.requests, 1);
  a.equal(built.evaluatedGroups, 4);
  a.equal(built.processedTargets, 8);
  a.equal(built.scope, 'PRE_FILTER_COHORT');
  a.equal(built.collectionStatus, 'COLLECTED');
  a.deepEqual(built.outcomeCounts, { COMPARED: 4 });
  a.deepEqual(built.divergenceCounts, { MATCH: 1, INTENDED_DECISION_15: 1, UNEXPECTED_GAIN: 1, UNEXPECTED_FIELD_GAIN: 1 });
  a.deepEqual(built.targetDivergenceCounts, { MATCH: 4, INTENDED_DECISION_15: 2, UNEXPECTED_GAIN: 1, UNEXPECTED_FIELD_GAIN: 1 });
  const rawJson = JSON.stringify(built);
  for (const forbidden of ['PES_SECRET_1', 'UID_SECRET', '2025000001', 'DIRETOR_ADMINISTRATIVO', 'PRESIDENTE', 'MEMBRO_EFETIVO', 'EGRESSO', 'STATIC_ONLY', 'texto livre', 'actorRoleKey', 'targetCategory']) {
    a.equal(rawJson.includes(forbidden), false, 'Forbidden token leaked into telemetry: ' + forbidden);
  }
  a.equal(safeDirectoryCompare({ ...built, requests: 2 }), null);
  a.equal(safeDirectoryCompare({ ...built, operation: 'FREE_TEXT' }), null);

  // Empty compare collection MUST fail loudly as COLLECTION_FAILED (never treated as equivalence)
  const emptyFail = buildDirectoryCompareTelemetry('/admin/pessoas/detalhe', {
    finalDirectoryControl: { mode: 'COMPARE', revision: 7, catalogVersionId: 'CAT_SYN' },
    finalDirectoryCompare: [],
    finalDirectoryCompareCapped: false,
    finalDirectoryCompareFailed: false
  });
  a.equal(emptyFail.collectionStatus, 'COLLECTION_FAILED');
  a.deepEqual(emptyFail.outcomeCounts, { COLLECTION_ERROR: 1 });
  a.deepEqual(emptyFail.technicalErrorCodes, ['COMPARE_COLLECTION_ERROR']);

  // 2. Real handler -> readAct -> domain-port -> compareSink -> onResolvedRound with 2 transaction retries (deduped to 1 request)
  const prevEnv = {
    GEAPA_RUNTIME: process.env.GEAPA_RUNTIME,
    GEAPA_PILOT_MODE: process.env.GEAPA_PILOT_MODE,
    GCLOUD_PROJECT: process.env.GCLOUD_PROJECT,
    FUNCTIONS_EMULATOR: process.env.FUNCTIONS_EMULATOR,
    FIRESTORE_EMULATOR_HOST: process.env.FIRESTORE_EMULATOR_HOST,
    FIREBASE_AUTH_EMULATOR_HOST: process.env.FIREBASE_AUTH_EMULATOR_HOST
  };
  Object.assign(process.env, {
    GEAPA_RUNTIME: 'EMULATOR',
    GEAPA_PILOT_MODE: 'SHARED_DEV',
    GCLOUD_PROJECT: 'demo-geapa-functions-local',
    FUNCTIONS_EMULATOR: 'true',
    FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
    FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
  });
  try {
    const { handler, ORIGIN } = require('../src/http.cjs');
    const { readAct } = require('../src/act-readers.cjs');
    const { CONTROL: PRC_CONTROL } = require('../src/projection-recovery.cjs');
    const { PROJECT, ROOT, fence } = require('../src/environment.cjs');

    const f = seed();
    const docs = Object.fromEntries(Object.entries(f.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
    for (const k of Object.keys(docs)) if (k.startsWith('coreDevAdmins/')) delete docs[k];
    const nowMs = Date.now();
    const nowSec = Math.floor(nowMs / 1000);
    const issuedAt = Timestamp.fromMillis(nowMs - 86400000);
    const expiresAt = Timestamp.fromMillis(nowMs + 86400000 * 90);
    setupActor(docs, nowMs, issuedAt, expiresAt, 'DIRETOR_ADMINISTRATIVO');
    docs['memberAuthzPolicies/DIR_ADMIN_LEG'] = {
      schemaVersion: 'member-authz-policy-v13', id: 'DIR_ADMIN_LEG', revision: 1, active: true,
      origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'SYN', issuedAt, expiresAt,
      proofKind: 'ROLE', capabilities: ['PEOPLE_DIRECTORY_READ'],
      actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
      targets: { ownPerson: false, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['PEOPLE_DIRECTORY_CURRENT_MEMBERS'] },
      fieldMasks: { PEOPLE_DIRECTORY_READ: ['idPessoa', 'displayLabel', 'state', 'categories', 'functions', 'relations', 'history'] }
    };
    docs['memberOperationalConfig/portal'].policyIds = ['DIR_ADMIN_LEG'];
    docs[PRC_CONTROL] = {
      schemaVersion: 'activity-projection-recovery-v1', projectId: PROJECT, namespace: ROOT,
      mode: 'DEV_READERS_OPERATIONAL', revision: 1, enabled: true, browserEnabled: true,
      startsAt: nowMs - 60000, expiresAt: nowMs + 3600000, actorUids: ['CF_ADMIN'],
      appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }, readModelCommands: [],
      policyIds: ['DIR_ADMIN_LEG'], specializedReaders: { enabled: true, actorUids: ['CF_ADMIN'], routes: ['/admin/pessoas', '/admin/pessoas/detalhe'] }
    };
    const catHarness = makeUnitHarness();
    docs['institutionalRoleCompetencyCatalogs/ROLE_CATALOG_2C1A_V1'] = catHarness.run(
      '(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)',
      { includeP7a: false, issuedAt: nowMs - 86400000, expiresAt: nowMs + 86400000 * 90 }
    );
    docs['peopleDirectoryControl/current'] = {
      schemaVersion: 'people-directory-control-v1', projectId: PROJECT, revision: 3, enabled: true, browserEnabled: true,
      mode: 'COMPARE', approvalRef: 'SYN_CMP', appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
      issuedAt, expiresAt, catalogVersionId: 'ROLE_CATALOG_2C1A_V1', policyIdsByRole: null,
      p7aEnabled: false, historicalMinimumEnabled: false, updatedAt: Timestamp.fromMillis(nowMs)
    };

    const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
    const stamp = new Map();
    let seq = 1, txAttempts = 0;
    const getStamp = p => { if (!stamp.has(p)) stamp.set(p, Timestamp.fromMillis(1700000000000 + seq++)); return stamp.get(p); };
    const stripRoot = p => (ROOT && p.startsWith(ROOT + '/') ? p.slice(ROOT.length + 1) : p);
    const snap = p => {
      const k = stripRoot(p);
      const v = docs[k];
      return { id: k.split('/').pop(), exists: v !== undefined, ref: { path: p }, updateTime: getStamp(k), data: () => (v === undefined ? undefined : cloneDoc(v)) };
    };
    const makeQuery = (collection, wheres = [], limitVal = 500) => ({
      where(field, op, value) { return makeQuery(collection, [...wheres, { field, op, value }], limitVal); },
      orderBy() { return makeQuery(collection, wheres, limitVal); },
      startAfter() { return makeQuery(collection, wheres, limitVal); },
      limit(n) { return makeQuery(collection, wheres, n); },
      async get() {
        const prefix = stripRoot(collection) + '/';
        const rows = Object.entries(docs)
          .filter(([k, v]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/') && v && wheres.every(w => (w.op === '==' || w.op === 'EQUAL') ? v[w.field] === w.value : true))
          .slice(0, limitVal)
          .map(([k]) => snap((ROOT ? ROOT + '/' : '') + k));
        return { docs: rows, empty: rows.length === 0, size: rows.length };
      }
    });
    const db = {
      projectId: fence().projectId,
      collection: name => makeQuery(name),
      doc: p => ({ path: p, async get() { return snap(p); } }),
      async getAll(...refs) { return refs.map(r => snap(r.path)); },
      async runTransaction(fn) {
        const tx = {
          async get(target) { return target && typeof target.get === 'function' && !target.path ? target.get() : snap(target.path); },
          async getAll(...refs) { return refs.map(r => snap(r.path)); },
          set() { throw new Error('READ_ONLY'); },
          delete() { throw new Error('READ_ONLY'); }
        };
        // Simulate Firestore transaction contention: execute fn twice and return second attempt
        txAttempts++;
        await fn(tx);
        txAttempts++;
        return fn(tx);
      }
    };
    const auth = { async verifyIdToken() { return { uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: fence().projectId, iss: 'https://securetoken.google.com/' + fence().projectId, exp: nowSec + 3600, iat: nowSec - 10, auth_time: nowSec - 10 }; } };
    const appCheck = { async verifyToken() { return { appId: 'SYN_APP' }; } };
    const invoke = async ({ body, logFn, hooks = {} }) => {
      const logs = [];
      let statusCode = 200, jsonBody = null;
      const res = {
        set() { return this; },
        status(s) { statusCode = s; return this; },
        json(b) { jsonBody = b; return this; },
        send(b) { jsonBody = b; return this; }
      };
      const req = {
        method: 'POST',
        headers: { origin: ORIGIN, 'content-type': 'application/json', authorization: 'Bearer tok', 'x-firebase-appcheck': 'ac' },
        body
      };
      const hFn = handler({
        runtime: async () => ({ db, auth, appCheck }),
        execute: opts => readAct({ ...opts, hooks }),
        actions: ['actRead'],
        log: logFn || (line => logs.push(JSON.parse(line)))
      });
      await hFn(req, res);
      return { statusCode, jsonBody, logs };
    };

    // Retry dedup: even with 2 internal transaction attempts, emitted telemetry has requests:1 and evaluatedGroups:1
    const rRetry = await invoke({ body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'PES-000001' } } } });
    a.equal(rRetry.statusCode, 200);
    a.equal(txAttempts, 2);
    a.equal(Object.hasOwn(rRetry.jsonBody.result, 'directoryCompare'), false);
    a.equal(rRetry.logs.length, 1);
    a.equal(rRetry.logs[0].directoryCompare.requests, 1);
    a.equal(rRetry.logs[0].directoryCompare.evaluatedGroups, 1);
    a.equal(rRetry.logs[0].directoryCompare.processedTargets, 1);
    a.equal(rRetry.logs[0].directoryCompare.collectionStatus, 'COLLECTED');

    // Throwing log sink must NEVER alter HTTP 200 response
    const rSinkFail = await invoke({
      body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'PES-000001' } } },
      logFn: () => { throw new Error('SINK_BOOM'); }
    });
    a.equal(rSinkFail.statusCode, 200);
    a.equal(rSinkFail.jsonBody.result.ok, true);

    // Emulator-only domain hook proves UNEXPECTED_GAIN and UNEXPECTED_FIELD_GAIN propagate through real handler pipeline
    const rGain = await invoke({
      body: { action: 'actRead', request: { route: '/admin/pessoas/detalhe', params: { personId: 'PES-000001' } } },
      hooks: {
        configureDomain(domain) {
          domain.run('()=>{const orig=f4PeopleDirectoryControl_;f4PeopleDirectoryControl_=()=>{const base=orig();return {...base,compareAccess:(get,cfg,id,now,leg,ctrl,opts)=>base.compareAccess(get,cfg,id,now,leg,ctrl,{...opts,proposedOverride:{allowed:true,fields:["idPessoa","displayLabel","state","categories","functions","relations","history","cpf"]}})};};}');
        }
      }
    });
    a.equal(rGain.statusCode, 200);
    a.equal(rGain.logs[0].directoryCompare.divergenceCounts.UNEXPECTED_FIELD_GAIN, 1);
    a.equal(Object.hasOwn(rGain.jsonBody.result, 'directoryCompare'), false);

    // Also prove PROD suppression in http.cjs (real PROD fence, HTTP 200, ZERO directoryCompare emitted)
    const httpPath = require.resolve('../src/http.cjs');
    const envPath = require.resolve('../src/environment.cjs');
    const profilePath = require.resolve('../src/runtime-profile.cjs');
    const savedHttp = require.cache[httpPath];
    const savedEnv = require.cache[envPath];
    const savedProfile = require.cache[profilePath];
    const savedVars = {
      GEAPA_TARGET_ENVIRONMENT: process.env.GEAPA_TARGET_ENVIRONMENT,
      GEAPA_RUNTIME: process.env.GEAPA_RUNTIME,
      GEAPA_PILOT_MODE: process.env.GEAPA_PILOT_MODE,
      GCLOUD_PROJECT: process.env.GCLOUD_PROJECT,
      FUNCTIONS_EMULATOR: process.env.FUNCTIONS_EMULATOR,
      FIRESTORE_EMULATOR_HOST: process.env.FIRESTORE_EMULATOR_HOST,
      FIREBASE_AUTH_EMULATOR_HOST: process.env.FIREBASE_AUTH_EMULATOR_HOST,
      K_SERVICE: process.env.K_SERVICE,
      K_REVISION: process.env.K_REVISION
    };
    try {
      process.env.GEAPA_TARGET_ENVIRONMENT = 'PROD';
      process.env.GEAPA_RUNTIME = 'PROD';
      delete process.env.GEAPA_PILOT_MODE;
      process.env.GCLOUD_PROJECT = 'portal-geapa';
      delete process.env.FUNCTIONS_EMULATOR;
      delete process.env.FIRESTORE_EMULATOR_HOST;
      delete process.env.FIREBASE_AUTH_EMULATOR_HOST;
      process.env.K_SERVICE = 'geapacommand';
      process.env.K_REVISION = 'geapacommand-00001-syn';
      delete require.cache[profilePath];
      delete require.cache[envPath];
      delete require.cache[httpPath];
      const { handler: prodHandler, ORIGIN: prodOrigin } = require('../src/http.cjs');
      const prodLogs = [];
      let prodStatus = 200;
      const prodRes = { set() { return this; }, status(s) { prodStatus = s; return this; }, json() { return this; }, send() { return this; } };
      await prodHandler({
        runtime: async () => ({}),
        execute: async opts => { opts.telemetry.route = '/admin/pessoas'; opts.telemetry.directoryCompare = built; return { route: '/admin/pessoas', result: { ok: true }, metrics: {} }; },
        actions: ['actRead'],
        log: line => prodLogs.push(JSON.parse(line))
      })({ method: 'POST', headers: { origin: prodOrigin, 'content-type': 'application/json', authorization: 'Bearer tok' }, body: { action: 'actRead', request: { route: '/admin/pessoas', params: {} } } }, prodRes);
      a.equal(prodStatus, 200);
      a.equal(Object.hasOwn(prodLogs[0], 'directoryCompare'), false);
    } finally {
      for (const [k, v] of Object.entries(savedVars)) {
        if (v === undefined) delete process.env[k];
        else process.env[k] = v;
      }
      require.cache[profilePath] = savedProfile;
      require.cache[envPath] = savedEnv;
      require.cache[httpPath] = savedHttp;
    }
  } finally {
    for (const [k, v] of Object.entries(prevEnv)) {
      if (v === undefined) delete process.env[k];
      else process.env[k] = v;
    }
  }
});

test('2C.1-A: validateControl accepts real Firebase Web App IDs with colons and rejects invalid appIds', () => {
  const h = makeUnitHarness({
    docsMutator(docs, now, issuedAt, expiresAt) {
      setupActor(docs, now, issuedAt, expiresAt, 'DIRETOR_ADMINISTRATIVO');
      docs['memberOperationalConfig/portal'].policyIds = [];
    }
  });
  h.docs['institutionalRoleCompetencyCatalogs/ROLE_CATALOG_2C1A_V1'] = h.run('(x)=>f4RoleCompetencyCatalog_().proposedReferenceCatalog(x)', {
    includeP7a: false, issuedAt: h.now - 86400000, expiresAt: h.now + 86400000 * 90
  });
  const realAppId = '1:520248492623:web:0123456789abcdef';
  for (const mode of ['COMPARE', 'SECTORAL']) {
    const ctrl = makeControl(h, { mode, appCheck: { mode: 'REQUIRED', appIds: [realAppId] } });
    h.docs['peopleDirectoryControl/current'] = ctrl;
    const v = h.run('(x)=>f4PeopleDirectoryControl_().validateControl(nodeTx.get("peopleDirectoryControl/current").data(),nodeConfig,x.now)', { now: h.now });
    a.deepEqual(v.appCheck.appIds, [realAppId]);
    if (mode === 'SECTORAL') {
      const acc = h.run('(x)=>f4PeopleDirectory_({config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now}).access(p=>nodeTx.get(p).data(),x.now)', { now: h.now });
      a.equal(acc.sourceMode, 'SECTORAL');
      a.equal(acc.canReadDynamic, true);
    }
  }
  const invalidLists = [
    [],
    [''],
    ['bad app id'],
    ['bad/slash'],
    ['a'.repeat(201)],
    ['a1', 'a2', 'a3', 'a4', 'a5']
  ];
  for (const badIds of invalidLists) {
    h.docs['peopleDirectoryControl/current'] = makeControl(h, { mode: 'COMPARE', appCheck: { mode: 'REQUIRED', appIds: badIds } });
    a.throws(() => h.run('(x)=>f4PeopleDirectoryControl_().validateControl(nodeTx.get("peopleDirectoryControl/current").data(),nodeConfig,x.now)', { now: h.now }), /ACCESS_REVOKED/);
  }
});
