'use strict';

const { test, after } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');

const savedEnv = {};
const emuEnv = {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197',
  GEAPA_MEMBERS_ENABLED: 'true',
  GEAPA_ACT_READERS_ENABLED: 'true'
};
for (const [k, v] of Object.entries(emuEnv)) {
  savedEnv[k] = process.env[k];
  if (!process.env[k]) process.env[k] = v;
}
after(() => {
  for (const [k, v] of Object.entries(savedEnv)) {
    if (v === undefined) delete process.env[k];
    else process.env[k] = v;
  }
});

const { Timestamp } = require('firebase-admin/firestore');
const { encode, decode } = require('../src/firestore.cjs');
const { PROJECT, DEMO, EXECUTOR } = require('../src/environment.cjs');
const { handlePrivacyGovernance } = require('../src/privacy-governance.cjs');
const { seed } = require('./fixtures.cjs');

const op = label => crypto.createHash('sha256').update(label).digest('hex').slice(0, 32);

function makeMemoryDb(docs) {
  const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
  let writeSeq = 0;
  return {
    projectId: require('../src/environment.cjs').fence().projectId,
    doc: path => ({
      path,
      async get() {
        const v = docs[path];
        return { id: path.split('/').pop(), exists: v !== undefined, ref: { path }, updateTime: Timestamp.fromMillis(1700000000000 + writeSeq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
      }
    }),
    async getAll(...refs) {
      return refs.map(r => {
        const v = docs[r.path];
        return { id: r.path.split('/').pop(), exists: v !== undefined, ref: r, updateTime: Timestamp.fromMillis(1700000000000 + writeSeq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
      });
    },
    async runTransaction(fn) {
      const writes = [];
      const tx = {
        async get(target) {
          const p = target.path;
          const v = docs[p];
          return { id: p.split('/').pop(), exists: v !== undefined, ref: { path: p }, updateTime: Timestamp.fromMillis(1700000000000 + writeSeq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
        },
        async getAll(...refs) {
          return refs.map(r => {
            const v = docs[r.path];
            return { id: r.path.split('/').pop(), exists: v !== undefined, ref: r, updateTime: Timestamp.fromMillis(1700000000000 + writeSeq), data: () => (v === undefined ? undefined : cloneDoc(v)) };
          });
        },
        set(ref, data) { writes.push({ op: 'set', path: ref.path, data: cloneDoc(data) }); },
        delete(ref) { writes.push({ op: 'delete', path: ref.path }); }
      };
      const out = await fn(tx);
      writeSeq++;
      for (const w of writes) {
        if (w.op === 'delete') delete docs[w.path];
        else docs[w.path] = w.data;
      }
      return out;
    }
  };
}

function setupGovFixture() {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const now = Date.now();
  const startDate = '2026-01-01';
  const endDatePlanned = '2027-12-31';

  docs['memberGovernanceTerms/TERM-001'].endDate = '2028-12-31';
  const bindTpl = docs['memberAuthBindings/CF_ADMIN'];
  const subjTpl = docs['memberAuthzSubjects/PES-000001'];
  const linkTpl = docs['memberLinks/VINC-001'];
  const roleTpl = docs['memberRoleCatalog/CARGO-001'];
  const fnTpl = docs['memberFunctions/VIG-001'];
  const makePerson = (pid, uid, roleKey, scopeKey) => {
    const fnId = 'FN_' + pid;
    const roleId = 'ROLE_' + roleKey;
    const lnkId = 'LNK_' + pid;
    docs['memberIdentities/' + pid] = {
      ...docs['memberIdentities/PES-000001'], id: pid, idPessoa: pid, displayName: pid, active: true, technicalAccount: false
    };
    docs['memberLinks/' + lnkId] = {
      ...linkTpl, id: lnkId, revision: 1, idPessoa: pid, type: 'MEMBRO_EFETIVO', startDate, endDate: null, exitDate: null
    };
    docs['memberRoleCatalog/' + roleId] = {
      ...roleTpl, id: roleId, revision: 1, roleKey, group: 'DIRETORIA', active: true
    };
    docs['memberFunctions/' + fnId] = {
      ...fnTpl, id: fnId, revision: 1, idPessoa: pid, idVinculo: lnkId, idCargo: roleId, scopeKey, idDiretoria: 'DIR-001', idTermo: 'TERM-001', startDate, endDatePlanned, endDateReal: null
    };
    docs['memberAggregateHeads/' + pid] = {
      schemaVersion: 'm11-head-v1', id: pid, kind: 'PERSON', revision: 1,
      paths: ['memberIdentities/' + pid, 'memberLinks/' + lnkId, 'memberFunctions/' + fnId]
    };
    docs['memberCurrentStates/' + pid] = { ...docs['memberCurrentStates/PES-000001'], idPessoa: pid, state: 'MEMBRO_EFETIVO', blocked: false };
    docs['memberAuthzSubjects/' + pid] = { ...subjTpl, idPessoa: pid, revision: 1, authzEpoch: 1, active: true };
    docs['memberAuthBindings/' + uid] = { ...bindTpl, id: uid, uid, idPessoa: pid, active: true, bindingVersion: 1 };
    const puTpl = docs['portalUsers/CF_ADMIN'];
    docs['portalUsers/' + uid] = { ...puTpl, uid, idPessoa: pid, active: true, bindingVersion: 1, sourceRevision: 1 };
  };

  makePerson('PES_DA', 'UID_DA', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO');
  makePerson('PES_RH', 'UID_RH', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS');
  makePerson('PES_PRES', 'UID_PRES', 'PRESIDENTE', 'PRESIDENCIA');
  makePerson('PES_TIT', 'UID_TIT', 'DIRETOR_EVENTOS', 'EVENTOS');
  docs['memberPrivateProfiles/PES_TIT'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2', id: 'PES_TIT', idPessoa: 'PES_TIT', revision: 1, origin: 'SEED', contactEmail: 'tit@example.invalid', academicReference: ''
  };
  docs['memberAggregateHeads/PES_TIT'].paths.push('memberPrivateProfiles/PES_TIT');

  docs['privacyGovernanceControl/current'] = {
    schemaVersion: 'privacy-governance-control-v1',
    projectId: PROJECT || DEMO,
    executor: EXECUTOR,
    revision: 1,
    enabled: true,
    browserEnabled: true,
    smallAgentFormalized: false,
    smallAgentDeclarationRef: null,
    appCheck: { mode: 'REQUIRED', appIds: ['app-1'] }
  };

  const db = makeMemoryDb(docs);
  const auth = { async verifyIdToken(t) { const sec = Math.floor(now / 1000); const proj = require('../src/environment.cjs').fence().projectId; return { uid: t, sub: t, aud: proj, iss: 'https://securetoken.google.com/' + proj, iat: sec - 10, auth_time: sec - 10, exp: sec + 3600, email_verified: true }; } };
  const appCheck = { async verifyToken() { return { appId: 'app-1' }; } };
  const call = (uid, action, request, clockMs = now) => handlePrivacyGovernance({
    db, auth, appCheck, token: uid, appCheckToken: 'ac', origin: '',
    body: { action, request }, hooks: { clock: () => clockMs }
  });
  return { docs, call, now };
}

test('G6 Art. 14.3 & Art. 15.1: strict segregation of requests, summaries, histories and incidents across DA, RH and Presidência', async () => {
  const { call, now } = setupGovFixture();

  // DA creates 1 request routed to RH, 1 routed to PRESIDENCIA, 1 routed to DA
  const rRh = (await call('UID_DA', 'privacyGovRequestCreate', {
    operationId: op('seg-req-rh'), requesterType: 'EXTERNAL_NO_ACCOUNT', intakeChannel: 'EMAIL_SECRETARIA',
    requesterName: 'Solicitante RH', contactChannel: 'rh@example.invalid', personId: null, institutionalCode: null,
    verificationMethod: 'Conferencia e-mail', requestType: 'CORRECTION', reusedExistingFlow: 'NONE', linkedFlowRef: '',
    subjectSummary: 'Correcao cadastral de competencia do RH.', routedAuthority: 'DIRETOR_RECURSOS_HUMANOS', deadlineMode: 'OTHER_RIGHT_15_DAYS'
  })).result.request;
  await call('UID_DA', 'privacyGovRequestCreate', {
    operationId: op('seg-req-pres'), requesterType: 'EXTERNAL_NO_ACCOUNT', intakeChannel: 'EMAIL_SECRETARIA',
    requesterName: 'Solicitante Pres', contactChannel: 'pres@example.invalid', personId: null, institutionalCode: null,
    verificationMethod: 'Conferencia e-mail', requestType: 'TREATMENT_INFO', reusedExistingFlow: 'NONE', linkedFlowRef: '',
    subjectSummary: 'Pedido simplificado de informacao institucional.', routedAuthority: 'PRESIDENCIA', deadlineMode: 'SIMPLIFIED_IMMEDIATE'
  });
  const rDa = (await call('UID_DA', 'privacyGovRequestCreate', {
    operationId: op('seg-req-da'), requesterType: 'DESLIGADO', intakeChannel: 'EMAIL_SECRETARIA',
    requesterName: 'Solicitante DA', contactChannel: 'da@example.invalid', personId: null, institutionalCode: null,
    verificationMethod: 'Conferencia e-mail', requestType: 'ACCESS', reusedExistingFlow: 'NONE', linkedFlowRef: '',
    subjectSummary: 'Declaracao completa de acesso Art. 19 II.', routedAuthority: 'DIRETOR_ADMINISTRATIVO', deadlineMode: 'COMPLETE_15_DAYS'
  })).result.request;

  // DA creates an incident (only DA / Presidência)
  const inc = (await call('UID_DA', 'privacyGovIncidentCreate', {
    operationId: op('seg-inc-1'), title: 'Incidente restrito DA/Pres', summary: 'Simulacao para verificar segregacao Art. 15.1.',
    detectedAt: now - 3600000, awarenessAt: now - 1800000, severity: 'MEDIO', affectedSystems: ['Portal'],
    affectedCategories: ['Contato'], estimatedAffectedCount: 1, involvesSensitiveData: false,
    involvesMinorsOrElderlyUnknown: true, containmentMeasures: ['Isolamento'], responsibleRole: 'DIRETOR_ADMINISTRATIVO'
  })).result.incident;

  // RH summary: ONLY RH-routed request, ZERO incidents, ZERO incident counts
  const rhSum = (await call('UID_RH', 'privacyGovAdminSummary', {})).result;
  a.equal(rhSum.permissions.canManageIncidents, false);
  a.equal(rhSum.permissions.canCreateRequests, false);
  a.equal(rhSum.requests.length, 1);
  a.equal(rhSum.requests[0].id, rRh.id);
  a.equal(rhSum.stats.totalRequests, 1);
  a.equal(rhSum.incidents.length, 0);
  a.equal(rhSum.stats.totalIncidents, 0);
  a.equal(rhSum.stats.openIncidents, 0);

  // RH blocked from creating requests, creating/updating incidents, and updating DA request
  await a.rejects(() => call('UID_RH', 'privacyGovRequestCreate', {
    operationId: op('rh-bad-create'), requesterType: 'EXTERNAL_NO_ACCOUNT', intakeChannel: 'EMAIL_SECRETARIA',
    requesterName: 'X', contactChannel: 'x@example.invalid', personId: null, institutionalCode: null,
    verificationMethod: 'Conferencia', requestType: 'ACCESS', reusedExistingFlow: 'NONE', linkedFlowRef: '',
    subjectSummary: 'Tentativa RH.', routedAuthority: 'DIRETOR_RECURSOS_HUMANOS', deadlineMode: 'COMPLETE_15_DAYS'
  }), e => e.code === 'AUTHORIZATION_DENIED');

  await a.rejects(() => call('UID_RH', 'privacyGovIncidentCreate', {
    operationId: op('rh-bad-inc'), title: 'Tentativa RH', summary: 'RH nao deve criar incidente.',
    detectedAt: now - 1000, awarenessAt: now, severity: 'BAIXO', affectedSystems: ['Portal'],
    affectedCategories: ['Contato'], estimatedAffectedCount: 0, involvesSensitiveData: false,
    involvesMinorsOrElderlyUnknown: false, containmentMeasures: [], responsibleRole: 'DIRETOR_ADMINISTRATIVO'
  }), e => e.code === 'AUTHORIZATION_DENIED');

  await a.rejects(() => call('UID_RH', 'privacyGovIncidentUpdate', {
    operationId: op('rh-bad-inc-upd'), incidentId: inc.id, expectedRevision: 1, status: 'EM_AVALIACAO',
    severity: 'MEDIO', relevantRiskOrDamage: 'EM_AVALIACAO', containmentMeasures: ['Isolamento'],
    actionTaken: '', communicationDecision: 'PENDENTE', decisionRationale: '', communicationEntry: null,
    preventiveMeasures: '', note: 'Tentativa RH'
  }), e => e.code === 'AUTHORIZATION_DENIED');

  await a.rejects(() => call('UID_RH', 'privacyGovRequestUpdate', {
    operationId: op('rh-bad-req-upd'), requestId: rDa.id, expectedRevision: 1, status: 'EM_ANALISE',
    routedAuthority: 'DIRETOR_ADMINISTRATIVO', reusedExistingFlow: 'NONE', linkedFlowRef: '',
    decisionOutcome: 'PENDENTE', legalBasisSummary: '', responseSummary: '', actionTakenSummary: '', note: 'Tentativa RH em DA'
  }), e => e.code === 'AUTHORIZATION_DENIED');

  // DA cannot assign incident responsibility to RH (Art. 15.1)
  await a.rejects(() => call('UID_DA', 'privacyGovIncidentCreate', {
    operationId: op('da-inc-bad-role'), title: 'Responsavel invalido', summary: 'RH nao conduz incidentes.',
    detectedAt: now - 1000, awarenessAt: now, severity: 'BAIXO', affectedSystems: ['Portal'],
    affectedCategories: ['Contato'], estimatedAffectedCount: 0, involvesSensitiveData: false,
    involvesMinorsOrElderlyUnknown: false, containmentMeasures: [], responsibleRole: 'DIRETOR_RECURSOS_HUMANOS'
  }), e => e.code === 'COMMAND_PAYLOAD_INVALID');

  // Presidência sees Presidência-routed request + incident, NOT DA/RH requests
  const presSum = (await call('UID_PRES', 'privacyGovAdminSummary', {})).result;
  a.equal(presSum.permissions.canManageIncidents, true);
  a.equal(presSum.requests.length, 1);
  a.equal(presSum.requests[0].routedAuthority, 'PRESIDENCIA');
  a.equal(presSum.incidents.length, 1);

  // DA sees all 3 requests + incident
  const daSum = (await call('UID_DA', 'privacyGovAdminSummary', {})).result;
  a.equal(daSum.requests.length, 3);
  a.equal(daSum.incidents.length, 1);
});

test('G6 Art. 19: selfRequestSubmit distinguishes SIMPLIFIED_IMMEDIATE vs COMPLETE_15_DAYS vs OTHER_RIGHT_15_DAYS', async () => {
  const { call, now } = setupGovFixture();
  const simple = (await call('UID_TIT', 'privacyGovSelfRequestSubmit', {
    operationId: op('art19-simple'), requestType: 'ACCESS', subjectSummary: 'Confirmacao simplificada Art. 19 I.',
    preferredChannel: 'tit@example.invalid', reusedExistingFlow: 'NONE', linkedFlowRef: '', deadlineMode: 'SIMPLIFIED_IMMEDIATE'
  })).result.request;
  a.equal(simple.deadlineMode, 'SIMPLIFIED_IMMEDIATE');
  a.ok(simple.deadlineAt < now + 5 * 86400000);

  const complete = (await call('UID_TIT', 'privacyGovSelfRequestSubmit', {
    operationId: op('art19-complete'), requestType: 'ACCESS', subjectSummary: 'Declaracao completa Art. 19 II.',
    preferredChannel: 'tit@example.invalid', reusedExistingFlow: 'NONE', linkedFlowRef: '', deadlineMode: 'COMPLETE_15_DAYS'
  })).result.request;
  a.equal(complete.deadlineMode, 'COMPLETE_15_DAYS');
  a.equal(complete.deadlineAt, now + 15 * 86400000);

  const other = (await call('UID_TIT', 'privacyGovSelfRequestSubmit', {
    operationId: op('art19-other'), requestType: 'OPPOSITION', subjectSummary: 'Oposicao Art. 18.',
    preferredChannel: 'tit@example.invalid', reusedExistingFlow: 'NONE', linkedFlowRef: ''
  })).result.request;
  a.equal(other.deadlineMode, 'OTHER_RIGHT_15_DAYS');

  // SIMPLIFIED_IMMEDIATE rejected for non-access/info request
  await a.rejects(() => call('UID_TIT', 'privacyGovSelfRequestSubmit', {
    operationId: op('art19-invalid-mode'), requestType: 'ELIMINATION', subjectSummary: 'Invalido.',
    preferredChannel: 'tit@example.invalid', reusedExistingFlow: 'NONE', linkedFlowRef: '', deadlineMode: 'SIMPLIFIED_IMMEDIATE'
  }), e => e.code === 'COMMAND_PAYLOAD_INVALID');

  // Reusing same operationId with different deadlineMode must throw OPERATION_CONFLICT (Codex P2)
  await a.rejects(() => call('UID_TIT', 'privacyGovSelfRequestSubmit', {
    operationId: op('art19-simple'), requestType: 'ACCESS', subjectSummary: 'Confirmacao simplificada Art. 19 I.',
    preferredChannel: 'tit@example.invalid', reusedExistingFlow: 'NONE', linkedFlowRef: '', deadlineMode: 'COMPLETE_15_DAYS'
  }), e => e.code === 'OPERATION_CONFLICT');
});

test('G6 Codex P1: replaying an update after forwarding outside actor visibility throws AUTHORIZATION_DENIED', async () => {
  const { call } = setupGovFixture();
  const rPres = (await call('UID_DA', 'privacyGovRequestCreate', {
    operationId: op('replay-req-pres'), requesterType: 'EXTERNAL_NO_ACCOUNT', intakeChannel: 'EMAIL_SECRETARIA',
    requesterName: 'Solicitante Replay', contactChannel: 'rep@example.invalid', personId: null, institutionalCode: null,
    verificationMethod: 'Conferencia e-mail', requestType: 'TREATMENT_INFO', reusedExistingFlow: 'NONE', linkedFlowRef: '',
    subjectSummary: 'Pedido encaminhado a Presidencia.', routedAuthority: 'PRESIDENCIA', deadlineMode: 'SIMPLIFIED_IMMEDIATE'
  })).result.request;
  const forwardPayload = {
    operationId: op('replay-fwd-da'), requestId: rPres.id, expectedRevision: 1, status: 'EM_ANALISE',
    routedAuthority: 'DIRETOR_ADMINISTRATIVO', reusedExistingFlow: 'NONE', linkedFlowRef: '',
    decisionOutcome: 'PENDENTE', legalBasisSummary: '', responseSummary: '', actionTakenSummary: '',
    note: 'Devolvido ao DA.'
  };
  await call('UID_PRES', 'privacyGovRequestUpdate', forwardPayload);
  // DA adds private response after forwarding
  await call('UID_DA', 'privacyGovRequestUpdate', {
    operationId: op('replay-da-resp'), requestId: rPres.id, expectedRevision: 2, status: 'RESPONDIDA',
    routedAuthority: 'DIRETOR_ADMINISTRATIVO', reusedExistingFlow: 'NONE', linkedFlowRef: '',
    decisionOutcome: 'DEFERIDA', legalBasisSummary: 'Art. 18 LGPD', responseSummary: 'Resposta restrita DA.',
    actionTakenSummary: 'Respondido pelo DA.', note: 'Conclusao DA.'
  });
  // Replaying Presidencia's original forward MUST be denied now that request is in DA scope
  await a.rejects(() => call('UID_PRES', 'privacyGovRequestUpdate', forwardPayload), e => e.code === 'AUTHORIZATION_DENIED');
});
