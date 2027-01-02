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
const { createDomain } = require('../src/domain.cjs');
const { PROJECT, DEMO, EXECUTOR } = require('../src/environment.cjs');
const { handlePrivacyGovernance } = require('../src/privacy-governance.cjs');
const { handleManifestations } = require('../src/document-manifestations.cjs');
const { seed } = require('./fixtures.cjs');

function op(label) {
  return crypto.createHash('sha256').update(label).digest('hex').slice(0, 32);
}

function makeMemoryDb(docs) {
  const cloneDoc = v => (v === undefined ? undefined : decode(encode(v)));
  const deepEq = (x, y) => JSON.stringify(x) === JSON.stringify(y);
  function filterMatch(data, wheres) {
    return wheres.every(w => {
      if (w.op === '==' || w.op === 'EQUAL') {
        const val = data?.[w.field];
        return val === w.value || (val && w.value && typeof val === 'object' && deepEq(val, w.value));
      }
      return true;
    });
  }
  function makeQuery(collection, wheres = [], limitVal = 500, startAfterPath = null) {
    return {
      where(field, opName, value) { return makeQuery(collection, [...wheres, { field, op: opName, value }], limitVal, startAfterPath); },
      orderBy() { return makeQuery(collection, wheres, limitVal, startAfterPath); },
      startAfter(cursor) { return makeQuery(collection, wheres, limitVal, cursor?.ref?.path || cursor?.path || null); },
      limit(n) { return makeQuery(collection, wheres, n, startAfterPath); },
      async get() {
        const prefix = collection + '/';
        const matched = Object.entries(docs)
          .filter(([k]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/'))
          .sort(([aKey], [bKey]) => (aKey < bKey ? -1 : aKey > bKey ? 1 : 0))
          .filter(([k, v]) => v && filterMatch(v, wheres) && (!startAfterPath || k > startAfterPath))
          .slice(0, limitVal)
          .map(([k, v]) => ({ id: k.slice(prefix.length), ref: { path: k }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) }));
        return { docs: matched, size: matched.length, empty: matched.length === 0 };
      }
    };
  }
  return {
    projectId: DEMO || PROJECT,
    collection: col => makeQuery(col),
    doc: path => ({
      path,
      async get() {
        const v = docs[path];
        return { exists: v !== undefined, ref: { path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
      }
    }),
    async getAll(...refs) {
      return refs.map(r => {
        const v = docs[r.path];
        return { exists: v !== undefined, ref: { path: r.path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
      });
    },
    async runTransaction(fn) {
      const staged = [];
      const tx = {
        get: async target => {
          if (target?.path) {
            const v = docs[target.path];
            return { exists: v !== undefined, ref: { path: target.path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
          }
          return target.get();
        },
        getAll: async (...refs) => refs.map(r => {
          const v = docs[r.path];
          return { exists: v !== undefined, ref: { path: r.path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
        }),
        set: (ref, data) => staged.push({ mode: 'set', path: ref.path, data: cloneDoc(data) }),
        update: (ref, data) => staged.push({ mode: 'update', path: ref.path, data: cloneDoc(data) }),
        delete: ref => staged.push({ mode: 'delete', path: ref.path })
      };
      const out = await fn(tx);
      for (const w of staged) {
        if (w.mode === 'delete') delete docs[w.path];
        else if (w.mode === 'update') docs[w.path] = { ...(docs[w.path] || {}), ...w.data };
        else docs[w.path] = w.data;
      }
      return out;
    }
  };
}

function setupGovFixture() {
  const s = seed();
  const docs = {};
  for (const [k, v] of Object.entries(s.docs)) {
    docs[k] = decode({ mapValue: v });
  }
  const now = s.now;
  const ts = ms => Timestamp.fromMillis(ms);

  docs['memberAuthorityControl/MEMBERS'].selfReadPolicy.eligibleStates = ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'];

  const bindTpl = docs['memberAuthBindings/CF_ADMIN'];
  let seq = 0;
  function addPerson(pid, uid, state, roleKey = null, scopeKey = null) {
  seq += 1;
  const paths=['memberIdentities/'+pid,'memberLinks/L_'+pid];
  docs['memberIdentities/'+pid]={
   schemaVersion:'m1-memberIdentities-v1',
   id:pid,
   revision:1,
   origin:'SYNTHETIC_3D4',
   idPessoa:pid,
   institutionalCode:'GEAPA-'+String(990000+seq),
   displayName:'Titular '+pid,
   technicalAccount:false,
   active:true
  };
  if(state==='MEMBRO_EFETIVO'){
   docs['memberLinks/L_'+pid]={schemaVersion:'m1-memberLinks-v1',id:'L_'+pid,revision:1,origin:'SYNTHETIC_3D4',idPessoa:pid,type:'MEMBRO_EFETIVO',startDate:'2026-01-01',endDate:null,exitDate:null};
  }else if(state==='EGRESSO'){
   docs['memberLinks/L_'+pid]={schemaVersion:'m1-memberLinks-v1',id:'L_'+pid,revision:1,origin:'SYNTHETIC_3D4',idPessoa:pid,type:'EGRESSO',startDate:'2026-06-01',endDate:null,exitDate:'2026-05-31'};
  }else if(state==='DESLIGADO'){
   docs['memberLinks/L_'+pid]={schemaVersion:'m1-memberLinks-v1',id:'L_'+pid,revision:1,origin:'SYNTHETIC_3D4',idPessoa:pid,type:'MEMBRO_EFETIVO',startDate:'2025-01-01',endDate:'2026-03-01',exitDate:null};
   docs['memberEvents/E_'+pid]={schemaVersion:'m1-memberEvents-v1',id:'E_'+pid,revision:1,origin:'SYNTHETIC_3D4',idPessoa:pid,idVinculo:'L_'+pid,type:'DESLIGAMENTO',effect:'DESLIGAMENTO',effectiveDate:'2026-02-15',endDate:null,supersedes:null,correctionPath:null,prior:null};
   paths.push('memberEvents/E_'+pid);
  }
    if (roleKey) {
      const fid = 'FN_' + pid;
      docs['memberFunctions/' + fid] = {
        schemaVersion: 'm1-memberFunctions-v2',
        id: fid,
        revision: 1,
        origin: 'SYNTHETIC_3D4',
        idPessoa: pid,
        idVinculo: 'L_' + pid,
        idCargo: roleKey,
        scopeKey,
        idDiretoria: 'DIR-001',
        idTermo: 'TERM-001',
        startDate: '2026-01-01',
        endDatePlanned: `${Math.max(2026, new Date(now - 4 * 3600000).getUTCFullYear())}-12-31`,
        endDateReal: null
      };
      paths.push('memberFunctions/' + fid);
    }
    docs['memberAggregateHeads/' + pid] = { schemaVersion: 'm11-head-v1', id: pid, kind: 'PERSON', revision: 1, paths };
    docs['memberAuthBindings/' + uid] = { ...bindTpl, id: uid, uid, idPessoa: pid, active: true, revision: 1, sourceRevision: 1, bindingVersion: 1, policyVersion: 1, createdAt: now, updatedAt: now };
    docs['portalUsers/' + uid] = { schemaVersion: 'portal-binding-v11', uid, idPessoa: pid, active: true, bindingVersion: 1, sourceRevision: 1, policyVersion: 1, technicalAccount: false };
    docs['memberAuthzSubjects/' + pid] = { schemaVersion: 'member-authz-subject-v13', idPessoa: pid, revision: 1, authzEpoch: 1, active: true, approvalRef: 'APR_3D4', updatedAt: ts(now) };
    const tmpDom = createDomain(raw => {
      const q = JSON.parse(raw);
      return JSON.stringify(q.kind === 'get' && docs[q.path] !== undefined ? encode(docs[q.path]) : null);
    });
    const derivedState = JSON.parse(tmpDom.run('(x)=>{const get=p=>{const v=JSON.parse(__io(JSON.stringify({kind:"get",path:p})));return v===null?undefined:f4Firestore_().decode(v);};const A=f4MemberAuthz_();const l=A.load(get,x.pid,f4MemberAuthority_().validate(get("memberAuthorityControl/MEMBERS")));return f4Firestore_().encode(l.M.derive(l.d,x.pid,1,x.now).state);}', { pid, now }));
    docs['memberCurrentStates/' + pid] = { ...decode(derivedState), technicalAccount: false };
  }

  // Ensure standard roles exist in catalog before deriving states
  const baseRole = docs['memberRoleCatalog/CARGO-001'];
  docs['memberRoleCatalog/DIRETOR_ADMINISTRATIVO'] = { ...baseRole, id: 'DIRETOR_ADMINISTRATIVO', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
  docs['memberRoleCatalog/DIRETOR_RECURSOS_HUMANOS'] = { ...baseRole, id: 'DIRETOR_RECURSOS_HUMANOS', roleKey: 'DIRETOR_RECURSOS_HUMANOS', group: 'DIRETORIA', active: true };
  docs['memberRoleCatalog/PRESIDENTE'] = { ...baseRole, id: 'PRESIDENTE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', active: true };
  docs['memberRoleCatalog/VICE_PRESIDENTE'] = { ...baseRole, id: 'VICE_PRESIDENTE', roleKey: 'VICE_PRESIDENTE', group: 'DIRETORIA', active: true };
  docs['memberRoleCatalog/ASSESSOR_ADMINISTRATIVO_1'] = { ...baseRole, id: 'ASSESSOR_ADMINISTRATIVO_1', roleKey: 'ASSESSOR_ADMINISTRATIVO_1', group: 'ASSESSORIA', active: true };
  docs['memberRoleCatalog/TESOUREIRO'] = { ...baseRole, id: 'TESOUREIRO', roleKey: 'TESOUREIRO', group: 'DIRETORIA', active: true };

  addPerson('PES_DA', 'UID_DA', 'MEMBRO_EFETIVO', 'DIRETOR_ADMINISTRATIVO', 'ADMINISTRACAO');
  addPerson('PES_RH', 'UID_RH', 'MEMBRO_EFETIVO', 'DIRETOR_RECURSOS_HUMANOS', 'RECURSOS_HUMANOS');
  addPerson('PES_PRES', 'UID_PRES', 'MEMBRO_EFETIVO', 'PRESIDENTE', 'PRESIDENCIA');
  addPerson('PES_VP', 'UID_VP', 'MEMBRO_EFETIVO', 'VICE_PRESIDENTE', 'PRESIDENCIA');
  addPerson('PES_ASS', 'UID_ASS', 'MEMBRO_EFETIVO', 'ASSESSOR_ADMINISTRATIVO_1', 'ADMINISTRACAO');
  addPerson('PES_FIN', 'UID_FIN', 'MEMBRO_EFETIVO', 'TESOUREIRO', 'FINANCAS');
  addPerson('PES_EG', 'UID_EG', 'EGRESSO');
  addPerson('PES_DESL', 'UID_DESL', 'DESLIGADO');

  docs['privacyGovernanceControl/current'] = {
    schemaVersion: 'privacy-governance-control-v1',
    projectId: PROJECT,
    executor: EXECUTOR,
    enabled: true,
    browserEnabled: true,
    revision: 1,
    epoch: 1,
    smallAgentFormalized: false,
    smallAgentDeclarationRef: null,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  return { docs, now };
}

function makeHandlers(docs, now) {
  const db = makeMemoryDb(docs);
  const auth = {
    verifyIdToken: async tok => {
      const iat = Math.floor(Date.now() / 1000) - 60;
      return {
        uid: tok,
        sub: tok,
        aud: DEMO,
        iss: 'https://securetoken.google.com/' + DEMO,
        iat,
        auth_time: iat,
        exp: iat + 3600,
        email: `${tok.toLowerCase()}@example.invalid`,
        email_verified: true,
        firebase: { sign_in_provider: 'google.com' }
      };
    }
  };
  const appCheck = { verifyToken: async tok => ({ appId: tok || 'SYN_APP' }) };
  async function callGov(uid, action, request = {}, clockNow = now) {
    return handlePrivacyGovernance({
      db,
      auth,
      appCheck,
      token: uid,
      appCheckToken: 'SYN_APP',
      origin: 'https://geapa-convergencia-dev.web.app',
      body: { action, request },
      hooks: { clock: () => clockNow }
    });
  }
  return { db, callGov, auth, appCheck };
}

test('3D.4 Fase A: EGRESSO self-request protocol works with blocking Terms active, enforces zero ID-doc storage & non-automatic elimination, and routes cleanly', async () => {
  const { docs, now } = setupGovFixture();
  const { callGov } = makeHandlers(docs, now);

  // Check ESSENTIAL_SELF compatibility in manifestation gate even with pending blocking TERMOS_DE_USO
  const domain = createDomain(() => { throw new Error('NO_IO'); });
  const gateFast = JSON.parse(domain.run('() => ({ list: f4DocumentManifestationGate_().isFastAllowed("privacyGovSelfRequestList", null), submit: f4DocumentManifestationGate_().isFastAllowed("privacyGovSelfRequestSubmit", null) })'));
  a.equal(gateFast.list, true);
  a.equal(gateFast.submit, true);

  // 1. EGRESSO submits Art. 18 elimination request (cannot include identity document attachment!)
  await a.rejects(
    () => callGov('UID_EG', 'privacyGovSelfRequestSubmit', {
      operationId: op('eg-forbidden-id-doc'),
      requestType: 'ELIMINATION',
      subjectSummary: 'Solicito eliminacao de dados',
      preferredChannel: 'secretaria.geapaufmt@gmail.com',
      reusedExistingFlow: 'NONE',
      linkedFlowRef: '',
      documentUrl: 'https://example.invalid/rg.pdf'
    }),
    e => e.code === 'PRIVACY_IDENTITY_DOC_PROHIBITED'
  );

  const subRes = await callGov('UID_EG', 'privacyGovSelfRequestSubmit', {
    operationId: op('eg-elim-req'),
    requestType: 'ELIMINATION',
    subjectSummary: 'Solicito exclusao integral do meu historico e certificado no GEAPA.',
    preferredChannel: 'egresso@example.invalid',
    reusedExistingFlow: 'NONE',
    linkedFlowRef: ''
  });
  a.equal(subRes.result.replayed, false);
  a.equal(subRes.result.request.requesterType, 'EGRESSO');
  a.equal(subRes.result.request.identityDocumentStored, false);
  a.equal(subRes.result.request.status, 'RECEBIDA');
  const reqId = subRes.result.request.id;

  // Idempotent replay
  const replay = await callGov('UID_EG', 'privacyGovSelfRequestSubmit', {
    operationId: op('eg-elim-req'),
    requestType: 'ELIMINATION',
    subjectSummary: 'Solicito exclusao integral do meu historico e certificado no GEAPA.',
    preferredChannel: 'egresso@example.invalid',
    reusedExistingFlow: 'NONE',
    linkedFlowRef: ''
  });
  a.equal(replay.result.replayed, true);
  a.equal(replay.result.request.id, reqId);

  // DESLIGADO cannot use SELF privacyGovSelfRequestList (blocked by link state DESLIGADO); must go via admin intake
  await a.rejects(() => callGov('UID_DESL', 'privacyGovSelfRequestList', {}), e => ['M13_AUTHZ_DENIED', 'AUTHORIZATION_DENIED', 'ACCESS_REVOKED'].includes(e.code));

  // 2. DA registers external/DESLIGADO intake received at secretaria.geapaufmt@gmail.com
  const extRes = await callGov('UID_DA', 'privacyGovRequestCreate', {
    operationId: op('da-ext-intake'),
    requesterType: 'DESLIGADO',
    intakeChannel: 'EMAIL_SECRETARIA',
    requesterName: 'Ex-membro Externo Sintetico',
    contactChannel: 'externo@example.invalid',
    personId: 'PES_DESL',
    institutionalCode: 'GEAPA-990008',
    verificationMethod: 'Conferencia documental institucional sem guarda de RG/CNH',
    requestType: 'ELIMINATION',
    reusedExistingFlow: 'NONE',
    linkedFlowRef: '',
    subjectSummary: 'Pedido externo de eliminacao total de dados via e-mail oficial.',
    routedAuthority: 'DIRETOR_ADMINISTRATIVO',
    deadlineMode: 'COMPLETE_15_DAYS'
  });
  const extId = extRes.result.request.id;
  a.equal(extRes.result.request.identityDocumentStored, false);

  // Closing an ELIMINATION request without explicit decisionOutcome + legalBasisSummary + actionTakenSummary MUST FAIL
  await a.rejects(
    () => callGov('UID_DA', 'privacyGovRequestUpdate', {
      operationId: op('da-close-missing-action'),
      requestId: extId,
      expectedRevision: 1,
      status: 'ENCERRADA',
      routedAuthority: 'DIRETOR_ADMINISTRATIVO',
      reusedExistingFlow: 'NONE',
      linkedFlowRef: '',
      decisionOutcome: 'INDEFERIDA_FUNDAMENTADA',
      legalBasisSummary: 'Art. 16, I LGPD e RET-01',
      responseSummary: 'Indeferida.',
      actionTakenSummary: '',
      note: 'Tentativa sem acao resumida'
    }),
    e => e.code === 'COMMAND_PAYLOAD_INVALID'
  );

  // Closing ELIMINATION with grounded refusal citing RET-01 & Art. 16 LGPD succeeds
  const closedExt = await callGov('UID_DA', 'privacyGovRequestUpdate', {
    operationId: op('da-close-grounded-refusal'),
    requestId: extId,
    expectedRevision: 1,
    status: 'ENCERRADA',
    routedAuthority: 'DIRETOR_ADMINISTRATIVO',
    reusedExistingFlow: 'NONE',
    linkedFlowRef: '',
    decisionOutcome: 'INDEFERIDA_FUNDAMENTADA',
    legalBasisSummary: 'Preservacao do acervo historico e certificados emitidos (RET-01; LGPD Art. 16, I).',
    responseSummary: 'Informado ao titular que atas, vinculos historicos e certificados emitidos sao preservados sob RET-01, permanecendo elegivel futuro descarte controlado de CPF/RGA conforme RET-03.',
    actionTakenSummary: 'Nenhuma exclusao fisica realizada; orientacao registrada e encaminhada ao e-mail informado.',
    note: 'Encerramento fundamentado sem descarte automatico.'
  });
  a.equal(closedExt.result.request.status, 'ENCERRADA');
  a.equal(closedExt.result.request.decisionOutcome, 'INDEFERIDA_FUNDAMENTADA');

  // EGRESSO sees own request status cleanly
  const selfList = await callGov('UID_EG', 'privacyGovSelfRequestList', {});
  a.equal(selfList.result.requests.length, 1);
  a.equal(selfList.result.requests[0].id, reqId);
});

test('3D.4 Competences & Minimization: DA/PRES/substituting-VP/RH (routed-only) vs Assessor/TESOUREIRO denied, zero generic cadastral access, portal.policyIds untouched', async () => {
  const { docs, now } = setupGovFixture();
  const { callGov } = makeHandlers(docs, now);

  // Create request routed to DIRETOR_ADMINISTRATIVO
  const rDa = await callGov('UID_DA', 'privacyGovRequestCreate', {
    operationId: op('req-routed-da'),
    requesterType: 'EXTERNAL_NO_ACCOUNT',
    intakeChannel: 'EMAIL_SECRETARIA',
    requesterName: 'Solicitante Externo',
    contactChannel: 'solicitante@example.invalid',
    personId: null,
    institutionalCode: null,
    verificationMethod: 'E-mail de origem',
    requestType: 'TREATMENT_INFO',
    reusedExistingFlow: 'NONE',
    linkedFlowRef: '',
    subjectSummary: 'Pedido de informacoes sobre compartilhamento.',
    routedAuthority: 'DIRETOR_ADMINISTRATIVO',
    deadlineMode: 'COMPLETE_15_DAYS'
  });

  // ASSESSOR & TESOUREIRO strictly denied admin privacy console
  await a.rejects(() => callGov('UID_ASS', 'privacyGovAdminSummary', {}), e => e.code === 'AUTHORIZATION_DENIED');
  await a.rejects(() => callGov('UID_FIN', 'privacyGovAdminSummary', {}), e => e.code === 'AUTHORIZATION_DENIED');

  // VICE_PRESIDENTE without active presidential substitution is denied; with canonical substitution succeeds
  await a.rejects(() => callGov('UID_VP', 'privacyGovAdminSummary', {}), e => e.code === 'AUTHORIZATION_DENIED');
  docs['institutionalPresidentialSubstitutions/current'] = {
    schemaVersion: 'institutional-presidential-substitution-v1',
    active: true,
    boardId: 'DIR-001',
    personId: 'PES_VP',
    functionId: 'FN_PES_VP',
    startsAt: now - 10000,
    endsAt: now + 3600000,
    reason: 'Substituicao formal registrada em ata'
  };
  const vpSum = await callGov('UID_VP', 'privacyGovAdminSummary', {});
  a.equal(vpSum.result.actorRole, 'VICE_PRESIDENTE');

  // RH can read admin summary, CANNOT update request routed exclusively to DIRETOR_ADMINISTRATIVO
  const rhSum = await callGov('UID_RH', 'privacyGovAdminSummary', {});
  a.equal(rhSum.result.actorRole, 'DIRETOR_RECURSOS_HUMANOS');
  await a.rejects(
    () => callGov('UID_RH', 'privacyGovRequestUpdate', {
      operationId: op('rh-blocked-da-req'),
      requestId: rDa.result.request.id,
      expectedRevision: 1,
      status: 'EM_ANALISE',
      routedAuthority: 'DIRETOR_ADMINISTRATIVO',
      reusedExistingFlow: 'NONE',
      linkedFlowRef: '',
      decisionOutcome: 'PENDENTE',
      legalBasisSummary: '',
      responseSummary: '',
      actionTakenSummary: '',
      note: 'Tentativa fora da autoridade competente'
    }),
    e => e.code === 'AUTHORIZATION_DENIED'
  );

  // DIRETOR_ADMINISTRATIVO (triage coordinator, Política Interna v2.2 Art. 14) routes request to RH -> now RH CAN update & respond
  await callGov('UID_DA', 'privacyGovRequestUpdate', {
    operationId: op('pres-route-rh'),
    requestId: rDa.result.request.id,
    expectedRevision: 1,
    status: 'EM_ANALISE',
    routedAuthority: 'DIRETOR_RECURSOS_HUMANOS',
    reusedExistingFlow: 'NONE',
    linkedFlowRef: '',
    decisionOutcome: 'PENDENTE',
    legalBasisSummary: '',
    responseSummary: '',
    actionTakenSummary: '',
    note: 'Encaminhado ao RH para analise de registros de frequencia.'
  });
  const rhUpd = await callGov('UID_RH', 'privacyGovRequestUpdate', {
    operationId: op('rh-respond'),
    requestId: rDa.result.request.id,
    expectedRevision: 2,
    status: 'RESPONDIDA',
    routedAuthority: 'DIRETOR_RECURSOS_HUMANOS',
    reusedExistingFlow: 'NONE',
    linkedFlowRef: '',
    decisionOutcome: 'DEFERIDA',
    legalBasisSummary: 'Art. 18, VII e Art. 9o da LGPD',
    responseSummary: 'Informacoes sobre compartilhamento com a UFMT encaminhadas.',
    actionTakenSummary: 'Resposta registrada sem acesso cadastral privado.',
    note: 'Respondida pela Diretoria de RH.'
  });
  a.equal(rhUpd.result.request.status, 'RESPONDIDA');

  // Verify admin summary contains ZERO private CPF/RGA/cadastral dumps and portal policyIds were NOT expanded
  const sumJson = JSON.stringify(vpSum.result);
  a.equal(sumJson.includes('memberPrivateProfiles'), false);
  a.equal(docs['memberOperationalConfig/portal'].policyIds.length, 1);
});

test('3D.4 Fase B: Security incidents enforce Res. CD/ANPD 15/2024 3/20 business days without assuming small-agent status, blocks raw CPF, logs manual communications & fails closed when disabled', async () => {
  const { docs, now } = setupGovFixture();
  const { callGov } = makeHandlers(docs, now);

  // Thursday 2026-12-17 14:00 Cuiaba (-04:00) -> 2026-12-17T18:00:00Z
  const awarenessAt = Date.parse('2026-12-17T18:00:00Z');
  const detectedAt = awarenessAt - 3600000;

  // Reject raw CPF inside incident description
  await a.rejects(
    () => callGov('UID_DA', 'privacyGovIncidentCreate', {
      operationId: op('inc-raw-cpf'),
      title: 'Incidente com CPF exposto',
      summary: 'Exposicao envolvendo CPF 123.456.789-01 em log.',
      detectedAt,
      awarenessAt,
      severity: 'MEDIO',
      affectedSystems: ['Portal GEAPA'],
      affectedCategories: ['Identificacao'],
      estimatedAffectedCount: 1,
      involvesSensitiveData: false,
      involvesMinorsOrElderlyUnknown: false,
      containmentMeasures: ['Bloqueio imediato de rota'],
      responsibleRole: 'DIRETOR_ADMINISTRATIVO'
    }, now),
    e => e.code === 'PRIVACY_PII_PROHIBITED'
  );

  // Create simulated incident -> smallAgentApplied MUST be false -> 3 business days (+Fri, +Mon, +Tue = 2026-12-22T18:00Z)
  const incRes = await callGov('UID_DA', 'privacyGovIncidentCreate', {
    operationId: op('inc-sim-1'),
    title: 'Simulacao de exposicao controlada de projecao DEV',
    summary: 'Simulacao de auditoria para validar registro administrativo e contagem de prazos ANPD sem disparo real.',
    detectedAt,
    awarenessAt,
    severity: 'ALTO',
    affectedSystems: ['Portal GEAPA', 'Projeções públicas'],
    affectedCategories: ['Contato institucional', 'Metadados'],
    estimatedAffectedCount: 5,
    involvesSensitiveData: false,
    involvesMinorsOrElderlyUnknown: true,
    containmentMeasures: ['Revogacao temporaria de binding afetado', 'Restauracao de snapshot limpo'],
    responsibleRole: 'DIRETOR_ADMINISTRATIVO'
  }, now);

  const inc = incRes.result.incident;
  a.equal(inc.smallAgentApplied, false);
  a.equal(inc.initialBusinessDays, 3);
  a.equal(inc.complementBusinessDays, 20);
  // 2026-12-17 Thu (awarenessAt) -> +3 business days (Fri 18, Mon 21, Tue 22) ending 23:59:59.999 Cuiaba (-04:00) = 2026-12-23T03:59:59.999Z
  a.equal(new Date(inc.initialDeadlineAt).toISOString(), '2026-12-23T03:59:59.999Z');
  a.equal(inc.complementDeadlineAnchored, false);
  a.equal(inc.complementDeadlineAt, null);
  a.ok(inc.complementDeadlineEstimatedMaxAt > inc.initialDeadlineAt);
  a.equal(inc.retentionUntil, awarenessAt + 5 * 365 * 86400000);

  // CAS conflict rejects stale expectedRevision
  await a.rejects(
    () => callGov('UID_PRES', 'privacyGovIncidentUpdate', {
      operationId: op('inc-stale-cas'),
      incidentId: inc.id,
      expectedRevision: 99,
      status: 'COMUNICACAO_DECIDIDA',
      severity: 'ALTO',
      relevantRiskOrDamage: 'NAO_RELEVANTE',
      containmentMeasures: inc.containmentMeasures,
      actionTaken: 'Revisao',
      communicationDecision: 'DISPENSADA_FUNDAMENTADA',
      decisionRationale: 'Risco nao relevante apos contencao.',
      communicationEntry: null,
      preventiveMeasures: '',
      note: 'Conflito CAS esperado'
    }, now),
    e => e.code === 'REVISION_CONFLICT'
  );

  // Decision + simulated communication log + preventive closure
  const upd1 = await callGov('UID_PRES', 'privacyGovIncidentUpdate', {
    operationId: op('inc-upd-decide'),
    incidentId: inc.id,
    expectedRevision: 1,
    status: 'COMUNICACAO_DECIDIDA',
    severity: 'MEDIO',
    relevantRiskOrDamage: 'RELEVANTE',
    containmentMeasures: [...inc.containmentMeasures, 'Revisao de regras Firestore'],
    actionTaken: 'Contencao validada pelo Presidente e DA em simulacao.',
    communicationDecision: 'COMUNICACAO_ANPD_E_TITULARES',
    decisionRationale: 'Aplicacao de criterio conservador devido a incerteza de faixa etaria em registros sem data de nascimento.',
    communicationEntry: {
      recipient: 'ANPD',
      kind: 'INICIAL',
      recordedAt: awarenessAt + 5000,
      protocolRef: 'SIM-ANPD-2026-001',
      summary: 'Registro simulado de minuta de comunicacao inicial dentro de 3 dias uteis (sem envio real).'
    },
    preventiveMeasures: '',
    note: 'Decisao fundamentada registrada.'
  }, now);
  a.equal(upd1.result.incident.communicationsLog.length, 1);
  a.equal(upd1.result.incident.communicationsLog[0].dispatchedAutomatically, false);
  a.equal(upd1.result.incident.complementDeadlineAnchored, true);
  a.equal(upd1.result.incident.initialCommunicationAt, awarenessAt + 5000);
  a.ok(upd1.result.incident.complementDeadlineAt > inc.initialDeadlineAt);

  // Closing a RELEVANTE incident without TITULARES INICIAL communication MUST be rejected
  await a.rejects(
    () => callGov('UID_DA', 'privacyGovIncidentUpdate', {
      operationId: op('inc-upd-close-missing-tit'),
      incidentId: inc.id,
      expectedRevision: 2,
      status: 'ENCERRADO',
      severity: 'MEDIO',
      relevantRiskOrDamage: 'RELEVANTE',
      containmentMeasures: upd1.result.incident.containmentMeasures,
      actionTaken: 'Tentativa de encerramento sem aviso aos titulares.',
      communicationDecision: 'COMUNICACAO_ANPD_E_TITULARES',
      decisionRationale: upd1.result.incident.decisionRationale,
      communicationEntry: null,
      preventiveMeasures: 'Reforco dos testes automatizados.',
      note: 'Bloqueio esperado por ausencia de comunicacao aos titulares.'
    }, now),
    e => e.code === 'INCIDENT_COMMUNICATION_REQUIRED'
  );

  // Also reject DISPENSADA_FUNDAMENTADA when risk is RELEVANTE
  await a.rejects(
    () => callGov('UID_DA', 'privacyGovIncidentUpdate', {
      operationId: op('inc-upd-disp-rel'),
      incidentId: inc.id,
      expectedRevision: 2,
      status: 'COMUNICACAO_DECIDIDA',
      severity: 'MEDIO',
      relevantRiskOrDamage: 'RELEVANTE',
      containmentMeasures: upd1.result.incident.containmentMeasures,
      actionTaken: 'Tentativa invalida.',
      communicationDecision: 'DISPENSADA_FUNDAMENTADA',
      decisionRationale: 'Justificativa invalida para risco relevante confirmado.',
      communicationEntry: null,
      preventiveMeasures: '',
      note: 'Bloqueio esperado.'
    }, now),
    e => e.code === 'INCIDENT_COMMUNICATION_REQUIRED'
  );

  const upd2 = await callGov('UID_DA', 'privacyGovIncidentUpdate', {
    operationId: op('inc-upd-close'),
    incidentId: inc.id,
    expectedRevision: 2,
    status: 'ENCERRADO',
    severity: 'MEDIO',
    relevantRiskOrDamage: 'RELEVANTE',
    containmentMeasures: upd1.result.incident.containmentMeasures,
    actionTaken: 'Encerramento administrativo concluido apos comunicacao manual a ANPD e titulares.',
    communicationDecision: 'COMUNICACAO_ANPD_E_TITULARES',
    decisionRationale: upd1.result.incident.decisionRationale,
    communicationEntry: {
      recipient: 'TITULARES',
      kind: 'INICIAL',
      recordedAt: awarenessAt + 10000,
      protocolRef: 'SIM-TIT-2026-001',
      summary: 'Registro simulado de comunicacao inicial aos titulares (sem envio real).'
    },
    preventiveMeasures: 'Reforco dos testes automatizados de regras Firestore e higienizacao em CI.',
    note: 'Incidente encerrado mantendo retencao minima de 5 anos (Art. 10 Res. 15/2024).'
  }, now);
  a.equal(upd2.result.incident.status, 'ENCERRADO');

  // Navigation hints mark institutional-privacy true ONLY when enabled & director authorized
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] === undefined ? null : encode(docs[x.path]));
    return 'null';
  });
  const daHint = JSON.parse(domain.run('(now)=>f4InstitutionalBootstrapContext_({get:p=>{const v=JSON.parse(__io(JSON.stringify({kind:"get",path:p})));return v===null?undefined:f4Firestore_().decode(v);},identity:{uid:"UID_DA",expiresAt:now+60000},now}).navigation.routes["institutional-privacy"]', now));
  a.equal(daHint, true);

  // Prefix-sharing 32-hex operation IDs across users must produce distinct IDs and never overwrite
  const prefix24 = 'deadbeefcafe1234567890ab';
  const opA = prefix24 + '00000001';
  const opB = prefix24 + '00000002';
  const reqA = await callGov('UID_EG', 'privacyGovSelfRequestSubmit', {
    operationId: opA,
    requestType: 'ACCESS',
    subjectSummary: 'Pedido A com prefixo de 24 caracteres compartilhado.',
    preferredChannel: 'titularA@example.invalid',
    reusedExistingFlow: 'NONE',
    linkedFlowRef: ''
  }, now);
  const reqB = await callGov('UID_DA', 'privacyGovRequestCreate', {
    operationId: opB,
    requesterType: 'DESLIGADO',
    intakeChannel: 'EMAIL_SECRETARIA',
    requesterName: 'Desligado Prefixo B',
    contactChannel: 'titularB@example.invalid',
    personId: null,
    institutionalCode: null,
    verificationMethod: 'Conferencia e-mail institucional',
    requestType: 'ACCESS',
    reusedExistingFlow: 'NONE',
    linkedFlowRef: '',
    subjectSummary: 'Pedido B com mesmo prefixo de 24 caracteres.',
    routedAuthority: 'DIRETOR_ADMINISTRATIVO',
    deadlineMode: 'COMPLETE_15_DAYS'
  }, now);
  a.notEqual(reqA.result.request.id, reqB.result.request.id);
  a.equal(reqA.result.request.id, 'PRVREQ_' + opA);
  a.equal(reqB.result.request.id, 'PRVREQ_' + opB);

  // Fail-closed when privacyGovernanceControl/current is disabled or missing
  docs['privacyGovernanceControl/current'].enabled = false;
  await a.rejects(() => callGov('UID_DA', 'privacyGovAdminSummary', {}), e => e.code === 'PILOT_DISABLED');
  delete docs['privacyGovernanceControl/current'];
  await a.rejects(() => callGov('UID_EG', 'privacyGovSelfRequestList', {}), e => e.code === 'PILOT_DISABLED');
});
