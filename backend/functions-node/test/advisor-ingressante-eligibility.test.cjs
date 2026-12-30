'use strict';

Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { Timestamp } = require('firebase-admin/firestore');

const { setup } = require('./people-fixture.cjs');
const { encode, decode, Store } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { memberQuery } = require('../src/member-query.cjs');
const { ReaderStore } = require('../src/act-readers.cjs');

const root = path.resolve(__dirname, '../../..');

function createHarness(fixedNow = Date.parse('2026-11-18T12:00:00-04:00')) {
  const h = setup('PRESIDENTE', 2);
  h.now = fixedNow;
  const docs = h.docs;

  // Replace domain IO with full query + getAll support over in-memory docs.
  const queryCalls = [];
  const requests = [];
  const db = {
    projectId: 'demo-geapa-functions-local',
    doc: p => ({ path: p }),
    getAll: async (...refs) => {
      requests.push(refs.map(x => x.path));
      return refs.map(ref => ({
        ref,
        exists: !!docs[ref.path],
        data: () => docs[ref.path],
        updateTime: Timestamp.fromMillis(h.now)
      }));
    },
    collection: col => ({
      where: (field, op, val) => ({
        orderBy: () => ({
          limit: lim => ({
            _startAfter: null,
            startAfter(d) { this._startAfter = d.path; return this; },
            async get() {
              queryCalls.push({ col, field, val, lim });
              let rows = Object.entries(docs)
                .filter(([p, d]) => p.startsWith(col + '/') && d[field] === val)
                .sort((a, b) => a[0].localeCompare(b[0]));
              if (this._startAfter) rows = rows.filter(([p]) => p > this._startAfter);
              rows = rows.slice(0, lim);
              return { docs: rows.map(([p, d]) => ({ ref: { path: p }, data: () => d })) };
            }
          })
        })
      })
    })
  };

  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    if (x.kind === 'getAll') {
      requests.push(x.paths);
      return JSON.stringify(x.paths.map(p => (docs[p] ? encode(docs[p]) : null)));
    }
    if (x.kind === 'query') {
      const col = x.plan.collection;
      const f = x.plan.filters[0];
      const val = f ? decode(f.value) : null;
      queryCalls.push({ col, field: f?.field, val, limit: x.plan.limit });
      let rows = Object.entries(docs)
        .filter(([p, d]) => p.startsWith(col + '/') && (!f || d[f.field] === val))
        .sort((a, b) => a[0].localeCompare(b[0]));
      if (x.plan.cursor?.[0]?.referenceValue) {
        const prefix = 'projects/demo-geapa-functions-local/databases/(default)/documents/';
        const after = x.plan.cursor[0].referenceValue.slice(prefix.length);
        rows = rows.filter(([p]) => p > after);
      }
      rows = rows.slice(0, x.plan.limit);
      return JSON.stringify(rows.map(([p, d]) => ({ path: p, data: encode(d) })));
    }
    if (['inspect', 'guard'].includes(x.kind)) return 'null';
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({
        root: '',
        executor: 'CANONICAL_READ_ONLY',
        settings: { commands: [], policyIds: ['PEOPLE_POLICY', 'BP_PRES', 'BP_ADMIN'] }
      });
    }
    throw Error('UNEXPECTED_IO_' + x.kind);
  });

  for (const file of [
    'shared/core/10_shared_core.gs',
    'members/61_member_model.gs',
    'members/62_member_repository.gs',
    'members/66_member_contracts.gs',
    'members/108_member_board_effects.gs',
    'institutional/206_institutional_governance.gs',
    'institutional/211_board_procedures.gs'
  ]) {
    vm.runInContext(fs.readFileSync(path.join(root, file), 'utf8'), domain.context);
  }

  // Board + roles setup
  docs['memberRoleCatalog/CARGO-002'] = {
    ...docs['memberRoleCatalog/CARGO-001'],
    id: 'CARGO-002',
    roleKey: 'DIRETOR_ADMINISTRATIVO',
    group: 'DIRETORIA',
    active: true
  };
  docs['memberFunctions/VIG-002'] = {
    ...docs['memberFunctions/VIG-001'],
    id: 'VIG-002',
    idPessoa: 'PES-000002',
    idVinculo: 'VINC-002',
    idCargo: 'CARGO-002',
    scopeKey: 'ADMINISTRACAO',
    endDatePlanned: '2026-12-31',
    endDateReal: null
  };
  docs['memberAggregateHeads/PES-000002'].paths.push('memberFunctions/VIG-002');
  docs['memberRoleCatalog/ADV_SYN'] = {
    ...docs['memberRoleCatalog/CARGO-002'],
    id: 'ADV_SYN',
    roleKey: 'ASSESSOR_ADMINISTRATIVO_1',
    group: 'ASSESSORIA'
  };
  docs['memberRoleCatalog/EXT_SYN'] = {
    ...docs['memberRoleCatalog/CARGO-002'],
    id: 'EXT_SYN',
    roleKey: 'DIRETOR_EXTENSAO',
    group: 'DIRETORIA'
  };

  // Add synthetic MEMBRO_INGRESSANTE (PES-000003) and dynamic P_<32hex> (outside static targetPersonIds)
  const addPerson = (id, { type = 'MEMBRO_INGRESSANTE', name = 'Pessoa Sintetica', active = true, technicalAccount = false, startDate = '2026-10-01', endDate = null, eventEffect = 'INGRESSO', suspend = false, dismiss = false, currentState = null } = {}) => {
    const linkId = 'LNK_' + id;
    docs['memberIdentities/' + id] = {
      schemaVersion: 'm1-memberIdentities-v1',
      id,
      revision: 1,
      origin: 'SYNTHETIC',
      idPessoa: id,
      displayName: name,
      technicalAccount,
      active
    };
    const paths = ['memberIdentities/' + id];
    if (type) {
      docs['memberLinks/' + linkId] = {
        schemaVersion: 'm1-memberLinks-v1',
        id: linkId,
        revision: 1,
        origin: 'SYNTHETIC',
        idPessoa: id,
        type,
        startDate,
        endDate,
        exitDate: type === 'EGRESSO' ? '2026-09-30' : null
      };
      paths.push('memberLinks/' + linkId);
      if (eventEffect) {
        const eid = 'EVT_' + id;
        docs['memberEvents/' + eid] = {
          schemaVersion: 'm1-memberEvents-v1',
          id: eid,
          revision: 1,
          origin: 'SYNTHETIC',
          idPessoa: id,
          idVinculo: linkId,
          type: eventEffect,
          effect: eventEffect,
          effectiveDate: startDate,
          endDate: null,
          supersedes: null,
          correctionPath: null,
          prior: null
        };
        paths.push('memberEvents/' + eid);
      }
      if (suspend) {
        const sid = 'SUS_' + id;
        docs['memberEvents/' + sid] = {
          schemaVersion: 'm1-memberEvents-v1',
          id: sid,
          revision: 1,
          origin: 'SYNTHETIC',
          idPessoa: id,
          idVinculo: linkId,
          type: 'SUSPENSAO',
          effect: 'SUSPENSAO',
          effectiveDate: '2026-11-10',
          endDate: '2026-11-25',
          supersedes: null,
          correctionPath: null,
          prior: null
        };
        paths.push('memberEvents/' + sid);
      }
      if (dismiss) {
        const did = 'DIS_' + id;
        docs['memberEvents/' + did] = {
          schemaVersion: 'm1-memberEvents-v1',
          id: did,
          revision: 1,
          origin: 'SYNTHETIC',
          idPessoa: id,
          idVinculo: linkId,
          type: 'DESLIGAMENTO',
          effect: 'DESLIGAMENTO',
          effectiveDate: '2026-11-10',
          endDate: null,
          supersedes: null,
          correctionPath: null,
          prior: null
        };
        paths.push('memberEvents/' + did);
      }
    }
    docs['memberAggregateHeads/' + id] = {
      schemaVersion: 'm11-head-v1',
      id,
      kind: 'PERSON',
      revision: 1,
      paths
    };
    if (currentState) {
      docs['memberCurrentStates/' + id] = {
        schemaVersion: 'member-state-v1',
        idPessoa: id,
        state: currentState,
        blocked: false,
        sourceRevision: 1
      };
    }
    return linkId;
  };

  const ingStaticId = 'PES-000003';
  const ingStaticLink = addPerson(ingStaticId, { type: 'MEMBRO_INGRESSANTE', name: 'Ingressante Estatico' });
  const ingDynId = 'P_' + 'a'.repeat(32);
  const ingDynLink = addPerson(ingDynId, { type: 'MEMBRO_INGRESSANTE', name: 'Ingressante Dinamico', currentState: 'MEMBRO_INGRESSANTE' });
  const effDynId = 'P_' + 'b'.repeat(32);
  const effDynLink = addPerson(effDynId, { type: 'MEMBRO_EFETIVO', name: 'Efetivo Dinamico', eventEffect: 'EFETIVACAO', currentState: 'MEMBRO_EFETIVO' });
  const suspId = 'PES-000004';
  const suspLink = addPerson(suspId, { type: 'MEMBRO_INGRESSANTE', name: 'Ingressante Suspenso', suspend: true });
  const dismId = 'PES-000005';
  const dismLink = addPerson(dismId, { type: 'MEMBRO_INGRESSANTE', name: 'Ingressante Desligado', dismiss: true });
  const waitId = 'PES-000006';
  const waitLink = addPerson(waitId, { type: 'MEMBRO_EM_ESPERA', name: 'Candidato Em Espera', eventEffect: 'ESPERA' });
  const nolinkId = 'PES-000007';
  addPerson(nolinkId, { type: null, name: 'Sem Vinculo' });
  const techId = 'PES-990099';
  addPerson(techId, { type: null, name: 'Conta Tecnica', technicalAccount: true });

  // Governance normative basis for enactment
  const norm = { schemaVersion: 'institutional-norm-version-v1', id: 'SYN_NORM', status: 'CURRENT', effectiveFrom: '2026-01-01', approvalRef: 'SYN_APPROVAL', immutableVersionRef: 'SYN_IMMUTABLE' };
  const approval = { active: true, normId: 'SYN_NORM', immutableVersionRef: 'SYN_IMMUTABLE' };
  const hash = x => JSON.parse(domain.run('(x)=>f4Core_().hash(f4Firestore_().encode(x))', x));
  const basis = {
    schemaVersion: 'member-board-effect-basis-v1',
    boardId: 'DIR-001',
    types: ['DIRECTOR_APPOINTMENT', 'ADVISOR_APPOINTMENT', 'ADVISOR_END', 'TEMPORARY_OFFICE'],
    normativeReferences: [{ path: 'institutionalNormVersions/SYN_NORM', sha256: hash(norm), approvalHash: hash(approval) }],
    termUnits: [{ termId: 'TERM-001', semesterUnits: 2 }],
    allowedRoleIds: ['CARGO-002', 'EXT_SYN', 'ADV_SYN'],
    advisorRoleByScope: { ADMINISTRACAO: 'ADV_SYN', PRESIDENCIA: 'ADV_SYN' },
    electronicProcedureEnabled: false,
    exceptionProcedureHashes: [],
    communicationProcedureHashes: [],
    sourceHash: 'a'.repeat(64)
  };
  const basisHash = JSON.parse(domain.run('(x)=>f4Core_().hash(x)', basis));
  docs['institutionalNormVersions/SYN_NORM'] = norm;
  docs['institutionalNormApprovals/SYN_APPROVAL'] = approval;
  docs['memberEvidenceContents/' + basisHash] = basis;
  docs['memberEvidenceAttestations/SYN_EFFECT_BASIS'] = {
    schemaVersion: 'member-evidence-attestation-v13',
    id: 'SYN_EFFECT_BASIS',
    revision: 1,
    active: true,
    kind: 'BOARD_DECISION',
    holderId: 'DIR-001',
    linkId: null,
    targetResourceIds: ['memberGovernanceBoards/DIR-001'],
    effect: 'BOARD_PROCEDURE_BASIS',
    effectiveDate: '2026-01-01',
    issuerRef: 'SYN_ISSUER',
    approvalRef: 'SYN_APPROVAL',
    contentHash: basisHash,
    verifiedAt: Timestamp.fromMillis(fixedNow - 60000),
    expiresAt: Timestamp.fromMillis(fixedNow + 30 * 86400000)
  };

  const c = {
    boardProcedures: {
      enabled: true,
      actions: ['BP_CREATE', 'BP_ENACT', 'BP_OPEN', 'BP_VOTE', 'BP_CLOSE', 'BP_CANCEL'],
      boardIds: ['DIR-001'],
      targetPersonIds: ['PES-000001', 'PES-000002', ingStaticId, suspId, dismId, waitId, nolinkId, techId],
      dynamicTargetTypes: ['ADVISOR_APPOINTMENT', 'ADVISOR_END', 'DIRECTOR_APPOINTMENT'],
      types: ['TEMPORARY_OFFICE', 'DIRECTOR_APPOINTMENT', 'ADVISOR_APPOINTMENT', 'ADVISOR_END', 'ORDINARY_EXTENSION', 'EXTRAORDINARY_EXTENSION', 'VOLUNTARY_EXIT', 'DIRECTOR_DISMISSAL'],
      effectEvidenceByType: {
        DIRECTOR_APPOINTMENT: 'SYN_EFFECT_BASIS',
        ADVISOR_APPOINTMENT: 'SYN_EFFECT_BASIS',
        ADVISOR_END: 'SYN_EFFECT_BASIS'
      }
    }
  };

  const presidentAuth = { actor: { actor: { h: { id: 'PES-000001' } }, derived: { currentDirectors: [{ idDiretoria: 'DIR-001', roleKey: 'PRESIDENTE', idVigencia: 'VIG-001', scopeKey: 'PRESIDENCIA' }] } } };
  const adminDirectorAuth = { actor: { actor: { h: { id: 'PES-000002' } }, derived: { currentDirectors: [{ idDiretoria: 'DIR-001', roleKey: 'DIRETOR_ADMINISTRATIVO', idVigencia: 'VIG-002', scopeKey: 'ADMINISTRACAO' }] } } };
  const otherDirectorAuth = { actor: { actor: { h: { id: 'PES-000099' } }, derived: { currentDirectors: [{ idDiretoria: 'DIR-001', roleKey: 'TESOUREIRO', idVigencia: 'VIG-099', scopeKey: 'FINANCAS' }] } } };

  const transition = (input, v = { revision: 0, records: [] }, auth = presidentAuth, ctl = c) => JSON.parse(
    domain.run('(x)=>f4BoardProcedures_().transition(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:"' + 'd'.repeat(32) + '"},x.input,x.v,x.auth,x.c)',
      { input, v, auth, c: ctl, now: h.now })
  );

  const create = (type, target, auth = presidentAuth, ctl = c) =>
    transition({
      action: 'BP_CREATE',
      id: '',
      expectedRevision: 0,
      expectedRecordRevision: 0,
      reason: 'Procedimento sintético de homologação',
      proposal: {
        type,
        title: 'Procedimento sintético ' + type,
        object: 'Objeto estritamente sintético para validação',
        basis: 'Regimento Interno art. 22; fixture local',
        boardId: 'DIR-001',
        target,
        documents: [],
        days: 7
      }
    }, undefined, auth, ctl).next;

  const enact = (record, auth = presidentAuth, ctl = c) =>
    JSON.parse(
      domain.run('(x)=>f4MemberBoardEffects_().resolve(p=>nodeTx.get(p).data(),{config:nodeConfig,identity:{uid:"CF_ADMIN",expiresAt:x.now+60000},clock:()=>x.now,operationId:"' + 'e'.repeat(32) + '"},x.r,x.auth,x.c)',
        { r: { ...record, id: 'GOV_' + '1'.repeat(32), revision: 1 }, auth, c: ctl, now: h.now })
    );

  const candidates = (auth = adminDirectorAuth, ctl = c) =>
    JSON.parse(domain.run('(x)=>f4BoardProcedures_().candidates(p=>nodeTx.get(p).data(),{config:nodeConfig,clock:()=>x.now},x.auth,x.c)', { auth, c: ctl, now: h.now }));

  return {
    docs, domain, h, c, presidentAuth, adminDirectorAuth, otherDirectorAuth,
    ingStaticId, ingStaticLink, ingDynId, ingDynLink, effDynId, effDynLink,
    suspId, suspLink, dismId, dismLink, waitId, waitLink, nolinkId, techId,
    transition, create, enact, candidates, queryCalls, requests, db
  };
}

test('MEMBRO_INGRESSANTE can be appointed and enacted as advisor, and blocked from director/temporary office', () => {
  const ctx = createHarness();
  const advisorTarget = {
    personId: ctx.ingStaticId,
    linkId: ctx.ingStaticLink,
    responsibleFunctionId: 'VIG-002',
    purpose: 'Apoiar atividades administrativas sintéticas',
    duties: 'Organizar registros e apoio operacional sintético',
    startDate: '2026-11-18',
    endDate: '2026-12-15'
  };

  // Both responsible director and president can create & resolve ADVISOR_APPOINTMENT
  const rec = ctx.create('ADVISOR_APPOINTMENT', advisorTarget, ctx.adminDirectorAuth);
  assert.equal(rec.procedure.state, 'RECORDED');
  const effect = ctx.enact(rec, ctx.adminDirectorAuth);
  assert.equal(effect.id, ctx.ingStaticId);
  assert.equal(effect.summary, null); // No director tenure accrued
  const fnChange = effect.changes.find(ch => ch.path.startsWith('memberFunctions/'));
  assert.equal(fnChange.data.idVinculo, ctx.ingStaticLink);
  assert.equal(fnChange.data.idCargo, 'ADV_SYN');

  // Unauthorized director cannot appoint advisor for another director's area
  assert.throws(
    () => ctx.create('ADVISOR_APPOINTMENT', advisorTarget, ctx.otherDirectorAuth),
    /AUTHORIZATION_DENIED/
  );

  // End date past responsible director planned end fails early at BP_CREATE
  assert.throws(
    () => ctx.create('ADVISOR_APPOINTMENT', { ...advisorTarget, endDate: '2027-01-10' }, ctx.presidentAuth),
    /RESPONSIBLE_DIRECTOR_INVALID|TERM_OUTSIDE_BOARD/
  );

  // MEMBRO_INGRESSANTE is strictly forbidden from DIRECTOR_APPOINTMENT and TEMPORARY_OFFICE
  assert.throws(
    () => ctx.create('DIRECTOR_APPOINTMENT', {
      personId: ctx.ingStaticId,
      linkId: ctx.ingStaticLink,
      roleId: 'EXT_SYN',
      startDate: '2026-11-18',
      endDate: '2026-12-15'
    }, ctx.presidentAuth),
    /MEMBER_NOT_ELIGIBLE/
  );
  assert.throws(
    () => ctx.create('TEMPORARY_OFFICE', {
      personId: ctx.ingStaticId,
      linkId: ctx.ingStaticLink,
      roleName: 'Cargo temporário bloqueado',
      purpose: 'Finalidade sintética bloqueada',
      duties: 'Atribuições sintéticas bloqueadas',
      startDate: '2026-11-18',
      endDate: '2026-12-15',
      advisoryAllowed: false
    }, ctx.presidentAuth),
    /MEMBER_NOT_ELIGIBLE/
  );
});

test('MEMBRO_EFETIVO passes both advisor and director appointment; suspended/dismissed/waiting/unlinked/technical fail both', () => {
  const ctx = createHarness();
  const effAdvisor = ctx.create('ADVISOR_APPOINTMENT', {
    personId: ctx.effDynId,
    linkId: ctx.effDynLink,
    responsibleFunctionId: 'VIG-002',
    purpose: 'Apoiar atividades administrativas como efetivo',
    duties: 'Executar apoio operacional sintético',
    startDate: '2026-11-18',
    endDate: '2026-12-15'
  }, ctx.presidentAuth);
  assert.equal(ctx.enact(effAdvisor, ctx.presidentAuth).id, ctx.effDynId);

  const effDirector = ctx.create('DIRECTOR_APPOINTMENT', {
    personId: ctx.effDynId,
    linkId: ctx.effDynLink,
    roleId: 'EXT_SYN',
    startDate: '2026-11-18',
    endDate: '2026-12-15'
  }, ctx.presidentAuth);
  assert.equal(ctx.enact(effDirector, ctx.presidentAuth).id, ctx.effDynId);

  for (const [personId, linkId] of [
    [ctx.suspId, ctx.suspLink],
    [ctx.dismId, ctx.dismLink],
    [ctx.waitId, ctx.waitLink]
  ]) {
    assert.throws(() => ctx.create('ADVISOR_APPOINTMENT', {
      personId,
      linkId,
      responsibleFunctionId: 'VIG-002',
      purpose: 'Tentativa sintética bloqueada',
      duties: 'Atribuição sintética bloqueada',
      startDate: '2026-11-18',
      endDate: '2026-12-15'
    }, ctx.presidentAuth), /MEMBER_NOT_ELIGIBLE/);
  }
  assert.throws(() => ctx.create('ADVISOR_APPOINTMENT', {
    personId: ctx.nolinkId,
    linkId: 'MISSING',
    responsibleFunctionId: 'VIG-002',
    purpose: 'Tentativa sem vínculo',
    duties: 'Atribuição sem vínculo',
    startDate: '2026-11-18',
    endDate: '2026-12-15'
  }, ctx.presidentAuth), /MEMBER_NOT_ELIGIBLE/);
  assert.throws(() => ctx.create('ADVISOR_APPOINTMENT', {
    personId: ctx.techId,
    linkId: 'MISSING',
    responsibleFunctionId: 'VIG-002',
    purpose: 'Tentativa conta técnica',
    duties: 'Atribuição conta técnica',
    startDate: '2026-11-18',
    endDate: '2026-12-15'
  }, ctx.presidentAuth), /MEMBER_NOT_ELIGIBLE/);
});

test('dynamic candidate discovery includes P_ ingressante/efetivo outside static targetPersonIds, excludes DEV_TECHNICAL, and never reads PrivateProfiles', () => {
  const ctx = createHarness();
  const list = ctx.candidates(ctx.adminDirectorAuth);
  const ingDyn = list.find(x => x.personId === ctx.ingDynId);
  const effDyn = list.find(x => x.personId === ctx.effDynId);
  const susp = list.find(x => x.personId === ctx.suspId);

  assert.ok(ingDyn, 'dynamic MEMBRO_INGRESSANTE must be discovered');
  assert.equal(ingDyn.state, 'MEMBRO_INGRESSANTE');
  assert.equal(ingDyn.eligible, false);
  assert.deepEqual(ingDyn.links, [{ id: ctx.ingDynLink, type: 'MEMBRO_INGRESSANTE', endDate: null }]);
  assert.ok(ingDyn.eligibleTypes.includes('ADVISOR_APPOINTMENT'));
  assert.ok(!ingDyn.eligibleTypes.includes('DIRECTOR_APPOINTMENT'));
  assert.ok(!ingDyn.eligibleTypes.includes('TEMPORARY_OFFICE'));

  assert.ok(effDyn, 'dynamic MEMBRO_EFETIVO must be discovered');
  assert.equal(effDyn.eligible, true);
  assert.ok(effDyn.eligibleTypes.includes('ADVISOR_APPOINTMENT'));
  assert.ok(effDyn.eligibleTypes.includes('DIRECTOR_APPOINTMENT'));
  assert.ok(!effDyn.eligibleTypes.includes('EXTRAORDINARY_EXTENSION'), 'EXTRAORDINARY_EXTENSION stays static-only');

  assert.equal(susp.eligibleTypes.length, 0);
  assert.ok(!ctx.requests.flat().some(p => p.startsWith('memberPrivateProfiles/') || p.startsWith('memberIdentifiers/')));

  // Dynamic appointment and enactment work for P_ ingressante outside static targetPersonIds
  const dynRec = ctx.create('ADVISOR_APPOINTMENT', {
    personId: ctx.ingDynId,
    linkId: ctx.ingDynLink,
    responsibleFunctionId: 'VIG-002',
    purpose: 'Nomeação dinâmica de ingressante',
    duties: 'Apoio operacional dinâmico',
    startDate: '2026-11-18',
    endDate: '2026-12-15'
  }, ctx.adminDirectorAuth);
  assert.equal(ctx.enact(dynRec, ctx.adminDirectorAuth).id, ctx.ingDynId);

  // Removing ADVISOR_APPOINTMENT from dynamicTargetTypes rejects dynamic target with SCOPE_INVALID
  const restrictedCtl = { ...ctx.c, boardProcedures: { ...ctx.c.boardProcedures, dynamicTargetTypes: ['DIRECTOR_APPOINTMENT'] } };
  assert.throws(() => ctx.create('ADVISOR_APPOINTMENT', {
    personId: ctx.ingDynId,
    linkId: ctx.ingDynLink,
    responsibleFunctionId: 'VIG-002',
    purpose: 'Tentativa fora do recorte dinâmico',
    duties: 'Atribuição bloqueada',
    startDate: '2026-11-18',
    endDate: '2026-12-15'
  }, ctx.adminDirectorAuth, restrictedCtl), /SCOPE_INVALID/);

  // EXTRAORDINARY_EXTENSION is rejected in dynamicTargetTypes schema validation
  const badCtl = { ...ctx.c, boardProcedures: { ...ctx.c.boardProcedures, dynamicTargetTypes: ['EXTRAORDINARY_EXTENSION'] } };
  assert.throws(() => ctx.candidates(ctx.adminDirectorAuth, badCtl), /SCHEMA_INVALID/);

  // DEV_TECHNICAL never gets dynamic discovery
  const techList = ctx.candidates({ ...ctx.adminDirectorAuth, technical: true });
  assert.ok(!techList.some(x => x.personId === ctx.ingDynId));
});

test('RECORD_EFFECTIVATION preserves active ASSESSORIA without extending endDatePlanned, allows ADVISOR_END, and excludes ASSESSORIA from directors/quorum/tenure', () => {
  const ctx = createHarness();
  const rec = ctx.create('ADVISOR_APPOINTMENT', {
    personId: ctx.ingStaticId,
    linkId: ctx.ingStaticLink,
    responsibleFunctionId: 'VIG-002',
    purpose: 'Assessoria antes da efetivação',
    duties: 'Apoiar diretoria administrativa',
    startDate: '2026-11-18',
    endDate: '2026-12-20'
  }, ctx.adminDirectorAuth);
  const effect = ctx.enact(rec, ctx.adminDirectorAuth);
  const fn = effect.changes.find(ch => ch.path.startsWith('memberFunctions/')).data;

  // Apply the enacted advisor function into docs
  ctx.docs['memberFunctions/' + fn.id] = fn;
  ctx.docs['memberAggregateHeads/' + ctx.ingStaticId].paths.push('memberFunctions/' + fn.id);

  // Verify ASSESSORIA is NOT in currentDirectors or tenure calculation
  const derivedBefore = JSON.parse(ctx.domain.run(
    '(x)=>f4MemberModel_(true,nodeTx.get("memberAuthorityControl/MEMBERS").data()).derive(x.d,x.id,1,x.now)',
    {
      d: Object.fromEntries(Object.entries(ctx.docs).filter(([p]) =>
        ctx.docs['memberAggregateHeads/' + ctx.ingStaticId].paths.includes(p) ||
        p.startsWith('memberGovernance') || p.startsWith('memberRoleCatalog/')
      )),
      id: ctx.ingStaticId,
      now: ctx.h.now
    }
  ));
  assert.equal(derivedBefore.currentFunctions.length, 1);
  assert.equal(derivedBefore.currentFunctions[0].group, 'ASSESSORIA');
  assert.equal(derivedBefore.currentDirectors.length, 0);

  // Simulate RECORD_EFFECTIVATION on 2026-11-25 (closing MEMBRO_INGRESSANTE on 2026-11-24, opening MEMBRO_EFETIVO on 2026-11-25)
  ctx.docs['memberLinks/' + ctx.ingStaticLink] = {
    ...ctx.docs['memberLinks/' + ctx.ingStaticLink],
    revision: 2,
    endDate: '2026-11-24'
  };
  const effLinkId = 'LNK_EFF_' + ctx.ingStaticId;
  ctx.docs['memberLinks/' + effLinkId] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: effLinkId,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: ctx.ingStaticId,
    type: 'MEMBRO_EFETIVO',
    startDate: '2026-11-25',
    endDate: null,
    exitDate: null
  };
  ctx.docs['memberEvents/EVT_EFF_' + ctx.ingStaticId] = {
    schemaVersion: 'm1-memberEvents-v1',
    id: 'EVT_EFF_' + ctx.ingStaticId,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: ctx.ingStaticId,
    idVinculo: effLinkId,
    type: 'EFETIVACAO',
    effect: 'EFETIVACAO',
    effectiveDate: '2026-11-25',
    endDate: null,
    supersedes: null,
    correctionPath: null,
    prior: null
  };
  ctx.docs['memberAggregateHeads/' + ctx.ingStaticId].paths.push('memberLinks/' + effLinkId, 'memberEvents/EVT_EFF_' + ctx.ingStaticId);

  // Advance clock to 2026-11-26 (after efetivação) — M.graph and M.derive must succeed and preserve ASSESSORIA with original endDatePlanned
  ctx.h.now = Date.parse('2026-11-26T12:00:00-04:00');
  const derivedAfter = JSON.parse(ctx.domain.run(
    '(x)=>f4MemberModel_(true,nodeTx.get("memberAuthorityControl/MEMBERS").data()).derive(x.d,x.id,1,x.now)',
    {
      d: Object.fromEntries(Object.entries(ctx.docs).filter(([p]) =>
        ctx.docs['memberAggregateHeads/' + ctx.ingStaticId].paths.includes(p) ||
        p.startsWith('memberGovernance') || p.startsWith('memberRoleCatalog/')
      )),
      id: ctx.ingStaticId,
      now: ctx.h.now
    }
  ));
  assert.equal(derivedAfter.state.state, 'MEMBRO_EFETIVO');
  assert.equal(derivedAfter.currentFunctions.length, 1);
  assert.equal(derivedAfter.currentFunctions[0].idVigencia, fn.id);
  assert.equal(derivedAfter.currentFunctions[0].endDatePlanned, '2026-12-20');
  assert.equal(derivedAfter.currentDirectors.length, 0);

  // ADVISOR_END succeeds while still ingressante OR after efetivação
  const endRec = ctx.create('ADVISOR_END', {
    personId: ctx.ingStaticId,
    functionId: fn.id,
    endDate: '2026-11-26',
    reason: 'ASSIGNMENT_COMPLETED'
  }, ctx.presidentAuth);
  const endEffect = ctx.enact(endRec, ctx.presidentAuth);
  assert.equal(endEffect.changes.find(ch => ch.path === 'memberFunctions/' + fn.id).data.endDateReal, '2026-11-26');
});

test('ADVISOR_END succeeds even after advisor loses eligibility via SUSPENSO or DESLIGADO while blocking new appointments', () => {
  for (const lossMode of ['SUSPENSO', 'DESLIGADO']) {
    const ctx = createHarness();
    const rec = ctx.create('ADVISOR_APPOINTMENT', {
      personId: ctx.ingDynId,
      linkId: ctx.ingDynLink,
      responsibleFunctionId: 'VIG-002',
      purpose: 'Assessoria antes de perder elegibilidade (' + lossMode + ')',
      duties: 'Executar apoio operacional antes da transição disciplinar ou desligamento',
      startDate: '2026-11-18',
      endDate: '2026-12-20'
    }, ctx.adminDirectorAuth);
    const effect = ctx.enact(rec, ctx.adminDirectorAuth);
    const fn = effect.changes.find(ch => ch.path.startsWith('memberFunctions/')).data;

    ctx.docs['memberFunctions/' + fn.id] = fn;
    ctx.docs['memberAggregateHeads/' + ctx.ingDynId].paths.push('memberFunctions/' + fn.id);

    // Apply loss of eligibility (suspension or dismissal) and remove from active-state view as projections would
    const evtId = 'EVT_LOSS_' + lossMode;
    ctx.docs['memberEvents/' + evtId] = {
      schemaVersion: 'm1-memberEvents-v1',
      id: evtId,
      revision: 1,
      origin: 'SYNTHETIC',
      idPessoa: ctx.ingDynId,
      idVinculo: ctx.ingDynLink,
      type: lossMode === 'SUSPENSO' ? 'SUSPENSAO' : 'DESLIGAMENTO',
      effect: lossMode === 'SUSPENSO' ? 'SUSPENSAO' : 'DESLIGAMENTO',
      effectiveDate: '2026-11-20',
      endDate: lossMode === 'SUSPENSO' ? '2026-12-05' : null,
      supersedes: null,
      correctionPath: null,
      prior: null
    };
    ctx.docs['memberAggregateHeads/' + ctx.ingDynId].paths.push('memberEvents/' + evtId);
    ctx.docs['memberCurrentStates/' + ctx.ingDynId] = {
      schemaVersion: 'member-state-v1',
      idPessoa: ctx.ingDynId,
      state: lossMode,
      blocked: true,
      sourceRevision: 2
    };
    ctx.h.now = Date.parse('2026-11-21T12:00:00-04:00');

    // New advisor appointment must still be strictly blocked
    assert.throws(() => ctx.create('ADVISOR_APPOINTMENT', {
      personId: ctx.ingDynId,
      linkId: ctx.ingDynLink,
      responsibleFunctionId: 'VIG-002',
      purpose: 'Nova nomeação deve falhar',
      duties: 'Bloqueio esperado após perda de elegibilidade',
      startDate: '2026-11-21',
      endDate: '2026-12-10'
    }, ctx.adminDirectorAuth), /SCOPE_INVALID|MEMBER_NOT_ELIGIBLE/);

    // Dynamic candidate discovery still exposes ADVISOR_END (and NOT ADVISOR_APPOINTMENT / DIRECTOR_APPOINTMENT)
    const list = ctx.candidates(ctx.adminDirectorAuth);
    const lost = list.find(x => x.personId === ctx.ingDynId);
    assert.ok(lost, lossMode + ' holder of open advisory function must remain discoverable for ADVISOR_END');
    assert.equal(lost.state, lossMode);
    assert.ok(lost.eligibleTypes.includes('ADVISOR_END'));
    assert.ok(!lost.eligibleTypes.includes('ADVISOR_APPOINTMENT'));
    assert.ok(!lost.eligibleTypes.includes('DIRECTOR_APPOINTMENT'));
    assert.ok(lost.functions.some(f => f.id === fn.id && f.group === 'ASSESSORIA'));

    // Administrative closure (ADVISOR_END) succeeds via BP_CREATE + BP_ENACT without altering loss state
    const endRec = ctx.create('ADVISOR_END', {
      personId: ctx.ingDynId,
      functionId: fn.id,
      endDate: '2026-11-21',
      reason: 'RESPONSIBILITY_ENDED'
    }, ctx.presidentAuth);
    const endEffect = ctx.enact(endRec, ctx.presidentAuth);
    const closedFn = endEffect.changes.find(ch => ch.path === 'memberFunctions/' + fn.id).data;
    assert.equal(closedFn.endDateReal, '2026-11-21');
    assert.equal(closedFn.endDatePlanned, '2026-12-20');
  }
});

test('ReaderStore bumps maxCacheDocs to 3300 only for governance discovery route', () => {
  const db = { projectId: 'demo-geapa-functions-local' };
  const govStore = new ReaderStore(db, { uid: 'U1' }, { route: '/admin/gestao-institucional', params: { section: 'governance' } });
  const otherStore = new ReaderStore(db, { uid: 'U1' }, { route: '/admin/gestao-institucional', params: { section: 'norms' } });
  assert.equal(govStore.maxCacheDocs, 3300);
  assert.equal(otherStore.maxCacheDocs, 720);
});
