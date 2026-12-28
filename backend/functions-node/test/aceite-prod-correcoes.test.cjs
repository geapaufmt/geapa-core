'use strict';
const { test, after } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const savedEnv = {};
const emuEnv = { GEAPA_RUNTIME: 'EMULATOR', GEAPA_PILOT_MODE: 'SHARED_DEV', GCLOUD_PROJECT: 'demo-geapa-functions-local', FUNCTIONS_EMULATOR: 'true', FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187', FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197' };
for (const [k, v] of Object.entries(emuEnv)) { savedEnv[k] = process.env[k]; if (!process.env[k]) process.env[k] = v; }
after(() => { for (const [k, v] of Object.entries(savedEnv)) { if (v === undefined) delete process.env[k]; else process.env[k] = v; } });
const { Timestamp } = require('firebase-admin/firestore');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { FlowStore } = require('../src/act-flows.cjs');
const { manageNorms } = require('../src/institutional-norms.cjs');
const { runUpdate } = require('../src/norm-automation.cjs');
const { PROJECT, DEMO, EXECUTOR } = require('../src/environment.cjs');
const { fixture: extraordinaryFixture } = require('./theme-extraordinary-pipeline.test.cjs');

const ORIGIN = 'https://geapa-convergencia-dev.web.app';
const ref = (kind, id) => ({ kind, id });
const clone = v => (v === undefined ? undefined : decode(encode(v)));
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

function makePdf(tag) {
  const buf = Buffer.from('%PDF-1.4\n% synthetic fixture ' + tag + '\n1 0 obj<<>>endobj\ntrailer<<>>\n%%EOF\n', 'utf8');
  return { name: tag + '.pdf', mime: 'application/pdf', base64: buf.toString('base64'), sha256: sha(buf), origin: 'LOCAL_UPLOAD', caption: tag, bytes: buf };
}

function memoryProvider() {
  const objects = new Map();
  return {
    objects,
    async inspect(p) {
      const item = objects.get(p.objectName);
      return item ? { outcome: 'CONFIRMED', sha256: item.sha256, versionId: item.versionId } : { outcome: 'MISSING' };
    },
    async initiate(p) { return { sessionUri: 'mem://' + p.objectName }; },
    async chunk(p, _uri, _offset, bytes) {
      objects.set(p.objectName, { bytes: Buffer.from(bytes), sha256: sha(bytes), versionId: '1' });
      return { outcome: 'CONFIRMED' };
    },
    async downloadRange(p, _v, start, end) {
      const item = objects.get(p.objectName);
      if (!item) throw Object.assign(Error('NOT_FOUND'), { code: 'NOT_FOUND' });
      return item.bytes.subarray(start, end);
    }
  };
}

function makeMemoryDb(docs) {
  let stamp = 1;
  const snap = p => {
    const exists = Object.prototype.hasOwnProperty.call(docs, p);
    return { exists, id: p.split('/').pop(), ref: { path: p }, data: () => (exists ? clone(docs[p]) : undefined), updateTime: Timestamp.fromMillis(1700000000000 + stamp * 1000) };
  };
  const makeQuery = (col, filters = [], lim = 100) => ({
    where(field, op, val) { return makeQuery(col, [...filters, { field, op, val }], lim); },
    orderBy() { return makeQuery(col, filters, lim); },
    startAfter() { return makeQuery(col, filters, lim); },
    limit(n) { return makeQuery(col, filters, n); },
    async get() {
      const matched = Object.keys(docs)
        .filter(k => k.startsWith(col + '/') && !k.slice(col.length + 1).includes('/'))
        .sort()
        .filter(k => filters.every(f => (f.op === '==' ? docs[k]?.[f.field] === f.val : true)))
        .slice(0, lim);
      const list = matched.map(snap);
      return { empty: !list.length, size: list.length, docs: list };
    }
  });
  return {
    projectId: DEMO,
    doc: p => ({ path: p, async get() { return snap(p); } }),
    collection: col => makeQuery(col),
    async getAll(...refs) { return refs.map(r => snap(r.path)); },
    async runTransaction(fn) {
      const pending = [];
      const tx = {
        async get(x) { return typeof x.get === 'function' && !x.path ? x.get() : snap(x.path); },
        async getAll(...refs) { return refs.map(r => snap(r.path)); },
        set(r, data) { pending.push({ mode: 'set', path: r.path, data: clone(data) }); },
        update(r, data) { pending.push({ mode: 'set', path: r.path, data: clone(data) }); },
        delete(r) { pending.push({ mode: 'delete', path: r.path }); }
      };
      const res = await fn(tx);
      stamp++;
      for (const w of pending) { if (w.mode === 'delete') delete docs[w.path]; else docs[w.path] = w.data; }
      return res;
    }
  };
}

function setupHistoricalFixture(opts = {}) {
  const s = extraordinaryFixture(false);
  const cycId = 'SYN_THEME_CYCLE';
  const cfgPath = 'presentationCycles/' + cycId + '/configRevisions/CFG';
  const cfg = s.docs[cfgPath];
  cfg.parameters.principalAxisRequired = true;
  cfg.parameters.secondaryAxisEnabled = true;
  cfg.parameters.ordinaryMaterialRequirementRef = ref('policy', 'SYN_MAT_TEMPLATE');
  s.docs['presentationPolicyReferences/SYN_MAT_TEMPLATE'] = {
    id: 'SYN_MAT_TEMPLATE', revision: 1, approved: true, active: true, usage: 'MATERIAL_REQUIREMENT',
    finalEndExclusive: Timestamp.fromMillis(s.now - 86400000),
    uploadPolicyRef: ref('policy', 'SYN_MAT_UPLOAD'),
    items: [{ itemId: 'SLIDES', label: 'Slides', required: true }]
  };
  s.docs['presentationPolicyReferences/SYN_MAT_UPLOAD'] = {
    id: 'SYN_MAT_UPLOAD', revision: 1, approved: true, active: true, usage: 'MATERIAL_UPLOAD',
    cycleRef: ref('cycle', cycId),
    ...(opts.withPhotoPolicy ? { photoPolicyRef: ref('policy', 'SYN_PHOTO_POL') } : { photoPolicyRef: null }),
    workspace: { enabled: true, provider: 'GOOGLE_DRIVE_V3', maximumBytes: 50 * 1024 * 1024, mimeTypes: ['application/pdf', 'application/vnd.openxmlformats-officedocument.presentationml.presentation'] }
  };
  if (opts.withPhotoPolicy) {
    s.docs['presentationPolicyReferences/SYN_PHOTO_POL'] = {
      id: 'SYN_PHOTO_POL', revision: 1, approved: true, active: true, usage: 'PRESENTATION_PHOTO',
      cycleRef: ref('cycle', cycId), allowBoardUpload: true, allowMemberUpload: true, allowBoardReview: true,
      required: true, workspace: { enabled: true, maximumBytes: 10 * 1024 * 1024, mimeTypes: ['image/png', 'image/jpeg'] }
    };
  }
  s.docs['canonicalActivities/ATV-2026-2-0017'] = {
    id: 'ATV-2026-2-0017', revision: 4, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2',
    status: 'OCCURRED', civilDate: '2026-09-10', title: 'Apresentação Técnica Histórica Promovida',
    cycleId: cycId, cycleRef: ref('cycle', cycId),
    realizationRef: ref('activityRealization', 'SYN_RZ_0017'),
    historicalPresentationRefs: [ref('presentation', 'APR-2026-2-0017')],
    provenanceHead: ref('evidence', 'SRC_ATV_0017'),
    promotion: { schemaVersion: 'activity-operational-promotion-v1', fromMode: 'HISTORICAL_PARTIAL', sourceRef: ref('evidence', 'SRC_ATV_0017') }
  };
  s.docs['activityRealizations/SYN_RZ_0017'] = {
    id: 'SYN_RZ_0017', revision: 1, recognized: true, occurred: true, activityRef: ref('activity', 'ATV-2026-2-0017')
  };
  s.docs['canonicalPresentations/APR-2026-2-0017'] = {
    id: 'APR-2026-2-0017', revision: 1, recordMode: 'HISTORICAL_PARTIAL',
    unitRef: null, assignmentRef: null,
    cycleRef: { resolution: 'NOT_RECONSTRUCTED', id: null },
    activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-2026-2-0017') },
    personRef: { resolution: 'RESOLVED', ref: ref('person', 'PES-000002') },
    legacyStatus: 'REALIZADA',
    title: 'Fomesafen em feijão-caupi: eficiência no controle de plantas daninhas',
    provenanceHead: ref('evidence', 'SRC_APR_0017'),
    evidenceScope: ['MIGRATION']
  };
  s.docs['migrationEvidence/SRC_APR_0017'] = {
    id: 'SRC_APR_0017', schemaVersion: 'act-migration-assertion-v1',
    literal: {
      ID_APRESENTACAO: 'APR-2026-2-0017', TITULO_APRESENTACAO: '',
      EIXO_TEMATICO_PRINCIPAL: '', EIXO_TEMATICO_SECUNDARIO: '',
      STATUS_TITULO_EIXO: 'PENDENTE', STATUS_ENVIO_MATERIAL: 'PENDENTE',
      LINK_MATERIAL_APRESENTACAO: ''
    }
  };
  s.policy(true);
  const rolePolicy = s.docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'];
  rolePolicy.capabilities = ['PRESENTATION_BOARD_READ', 'PRESENTATION_THEME_REVIEW'];
  rolePolicy.fieldMasks = { PRESENTATION_BOARD_READ: [], PRESENTATION_THEME_REVIEW: [] };
  rolePolicy.targets.allowedTargetScopes = ['PRESC_' + cycId, 'PRESENTATIONS_PLAN'];
  s.docs['memberAuthzPolicies/CF_DEV_ACT_BOARD_POLICY'] = {
    ...clone(rolePolicy),
    id: 'CF_DEV_ACT_BOARD_POLICY',
    capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE'],
    fieldMasks: { ACTIVITY_BOARD_READ: [], ACTIVITY_MANAGE: [] },
    targets: {
      ownPerson: false,
      allowedTargetScopes: ['ACTIVITIES'],
      allowedBoards: [],
      allowedRoles: [],
      allowedPersons: ['PES-000001'],
      allowedResources: [],
      resourceScope: { kind: 'ACTIVITIES' }
    }
  };

  const settings = { commands: ['THEME_REGULARIZE_ADMIN', 'ACTIVITY_SAVE', 'PHOTO_UPLOAD_REQUEST', 'PHOTO_SUBMIT', 'PHOTO_REVIEW'], policyIds: ['CF_DEV_ACT_POLICY', 'CF_DEV_ACT_BOARD_POLICY'] };
  const identity = { uid: 'CF_ADMIN', expiresAt: s.now + 120000 };

  function runWithDocs(fnStr, arg) {
    return JSON.parse(s.domain.run(fnStr, { ...arg, docs: Object.entries(s.docs).map(([p, d]) => [p, encode(d)]), settings, identity, now: s.now }));
  }

  function makeDbCode() {
    return 'const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));const db={get:p=>docs[p],getMany:ps=>ps.map(p=>docs[p]),query:q=>Object.keys(docs).filter(k=>k.startsWith(q.collection+"/")&&!k.slice(q.collection.length+1).includes("/")).sort().filter(k=>(q.filters||[]).every(f=>f.op==="EQUAL"?JSON.stringify(codec.encode(docs[k]?.[f.field]))===JSON.stringify(codec.encode(f.value)):true)).slice(0,q.limit||50).map(k=>({data:docs[k]}))};';
  }

  function readPendencias() {
    return runWithDocs(`(x)=>{${makeDbCode()}const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db:{get:db.get,getMany:db.getMany,query:db.query,transaction:fn=>fn({get:p=>({data:()=>db.get(p)}),getAll:(...ps)=>ps.map(p=>({data:()=>db.get(p)}))})}});return f4ActivitiesPresentationCompat_(o).read('/v2/apresentacoes/pendencias',{incluirSemPendencias:true});}`, {});
  }
  function readAxes() {
    return runWithDocs(`(x)=>{${makeDbCode()}const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db:{get:db.get,getMany:db.getMany,query:db.query}});return f4ActivitiesPresentationCompat_(o).read('/v2/apresentacoes/eixos',{idApresentacao:'APR-2026-2-0017'});}`, {});
  }
  function readRelations() {
    return runWithDocs(`(x)=>{${makeDbCode()}const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db:{get:db.get,getMany:db.getMany,query:db.query}});return f4ActivitiesPresentationCompat_(o).activityRelations(docs['canonicalActivities/ATV-2026-2-0017']);}`, {});
  }
  function readContextActions() {
    return runWithDocs(`(x)=>{${makeDbCode()}const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db:{get:db.get,getMany:db.getMany,query:db.query}});return f4ActivityContextActions_(o,'ATV-2026-2-0017');}`, {});
  }
  let serial = 50;
  function prepareApr(payload, basisRev) {
    const pr = s.docs['canonicalPresentations/APR-2026-2-0017'];
    const input = { operationId: (++serial).toString(16).padStart(32, '0'), route: '/v2/apresentacoes/titulo-eixo/registrar', basis: { unitRevision: basisRev ?? pr.revision, thematicRevision: 0 }, payload: { idApresentacao: 'APR-2026-2-0017', ...payload } };
    return runWithDocs(`(x)=>{${makeDbCode()}const o={config:nodeConfig,identity:x.identity,settings:x.settings,clock:()=>x.now};o.ports=f4ActivitiesFunctionalPorts_({...o,db:{get:db.get,getMany:db.getMany,query:db.query}});return f4ActivitiesPresentationCompat_(o).prepare(x.input);}`, { input });
  }
  function applyApr(payload) {
    const r = prepareApr(payload);
    const out = s.plan(r, true);
    a.equal(out.response.businessState, 'COMMIT_APPLIED', JSON.stringify(out.response));
    return { r, out };
  }
  return { s, cycId, readPendencias, readAxes, readRelations, readContextActions, prepareApr, applyApr };
}

test('Problema 1: realized HISTORICAL_PARTIAL APR-2026-2-0017 appears in pendencias/relacoes/context and accepts extraordinary theme, material, and photo regularization', () => {
  // Case A: PROD config has photoPolicyRef = null -> foto false, tema & material true
  const h = setupHistoricalFixture({ withPhotoPolicy: false });
  const pend = h.readPendencias();
  const item = pend.data.pendencias.find(p => p.idApresentacao === 'APR-2026-2-0017');
  a(item, 'APR-2026-2-0017 must appear in pendencias');
  a.equal(item.recordMode, 'HISTORICAL_PARTIAL');
  a.equal(item.acoesGestao.podeRegistrarRegularizacaoTema, true);
  a.deepEqual(item.regularizacaoDocumental, { tema: true, material: true, foto: false });

  // /v2/atividades/relacoes returns regularizacaoDocumental & podeRegistrarRegularizacaoTema
  const rel = h.readRelations();
  a.equal(rel.apresentacoes[0].idApresentacao, 'APR-2026-2-0017');
  a.equal(rel.apresentacoes[0].acoesGestao.podeRegistrarRegularizacaoTema, true);
  a.deepEqual(rel.apresentacoes[0].regularizacaoDocumental, { tema: true, material: true, foto: false });

  // /v2/apresentacoes/eixos supports idApresentacao=APR-2026-2-0017
  const axes = h.readAxes();
  a(axes.data.eixos.some(e => e.valor === 'SYN_AXIS'));

  // /act/context includes presentation-regularize enabled for DIRETOR_ADMINISTRATIVO and omits for non-admin
  const ctxAdmin = h.readContextActions();
  const actEntry = ctxAdmin.data.actions.find(x => x.id === 'presentation-regularize');
  a(actEntry && actEntry.enabled === true);
  h.s.docs['memberRoleCatalog/CARGO-001'].roleKey = 'PRESIDENTE';
  h.s.docs['memberFunctions/VIG-001'].scopeKey = 'PRESIDENCIA';
  h.s.docs['memberAuthzPolicies/CF_DEV_ACT_BOARD_POLICY'].actorSelector = { kind: 'ROLE', roleKey: 'PRESIDENTE', group: 'DIRETORIA', actorScope: 'PRESIDENCIA' };
  const ctxPres = h.readContextActions();
  a(!ctxPres.data.actions.some(x => x.id === 'presentation-regularize'));
  h.s.docs['memberRoleCatalog/CARGO-001'].roleKey = 'DIRETOR_ADMINISTRATIVO';
  h.s.docs['memberFunctions/VIG-001'].scopeKey = 'ADMINISTRACAO';
  h.s.docs['memberAuthzPolicies/CF_DEV_ACT_BOARD_POLICY'].actorSelector = { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' };

  // Regularize theme/summary/axes while preserving existing title & HISTORICAL_PARTIAL
  const beforeTitle = h.s.docs['canonicalPresentations/APR-2026-2-0017'].title;
  const beforeProv = clone(h.s.docs['migrationEvidence/SRC_APR_0017']);
  const themeRes = h.applyApr({
    observacoes: 'Resumo complementar registrado administrativamente.',
    eixoTematicoPrincipal: 'SYN_AXIS',
    eixoTematicoSecundario: 'SYN_AXIS_2',
    motivo: 'Registro extraordinário de apresentação histórica',
    confirmed: true
  });
  a.equal(themeRes.out.response.result.state, 'RECORDED_NOT_APPROVED');
  const prAfterTheme = h.s.docs['canonicalPresentations/APR-2026-2-0017'];
  a.equal(prAfterTheme.recordMode, 'HISTORICAL_PARTIAL');
  a.equal(prAfterTheme.title, beforeTitle);
  a(!prAfterTheme.realizationRef);
  a.equal(prAfterTheme.documentaryTheme.summary, 'Resumo complementar registrado administrativamente.');
  a.equal(prAfterTheme.documentaryTheme.principalAxisRef.id, 'SYN_AXIS');
  a.deepEqual(h.s.docs['migrationEvidence/SRC_APR_0017'], beforeProv);

  // Regularize material (2-step upload + authorizeUpload + confirm)
  const descMat = { name: 'slides-caupi.pdf', mime: 'application/pdf', size: 1024, sha256: 'b'.repeat(64) };
  const matReq = h.applyApr({
    section: 'MATERIAL', fileRevision: 0, fileDescriptor: descMat,
    motivo: 'Slide recebido via secretaria', confirmed: true,
    institutionalEvidence: { reference: 'E-mail institucional', receivedAt: h.s.now - 3600000 }
  });
  const effRef = matReq.out.response.result.effectRef;
  const outDoc = h.s.docs['jobOutbox/' + effRef.id];
  const uid = outDoc.actor.uid;
  const authReq = JSON.parse(h.s.domain.run(x => f4ActivitiesPipeline_().authorization(nodeRead, x.r, { uid: x.uid, expiresAt: x.now + 60000 }, x.now, x.now + 60000)[0], { r: matReq.r, uid, now: h.s.now }));
  h.s.docs['commandProvenance/' + matReq.r.operationId] = { operationId: matReq.r.operationId, ownerUid: uid, digest: 'd'.repeat(64), ticketId: 'T_MAT', authRequests: [authReq] };
  h.s.docs['memberAdmissionTickets/T_MAT'] = { requestEnvelope: matReq.r };
  h.s.docs['commandRequests/' + matReq.r.operationId] = { ...matReq.r, ownerUid: uid, digest: 'd'.repeat(64) };
  const uplAuth = JSON.parse(h.s.domain.run(x => {
    const ports = f4ActivitiesFunctionalPorts_({ config: nodeConfig, identity: { uid: x.uid, expiresAt: x.now + 60000 }, settings: { commands: ['THEME_REGULARIZE_ADMIN'], policyIds: ['CF_DEV_ACT_POLICY'] }, clock: () => x.now });
    ports.authorizeUpload(nodeRead, nodeRead('jobOutbox/' + x.id));
    return true;
  }, { uid, now: h.s.now, id: effRef.id }));
  a.equal(uplAuth, true);

  Object.assign(outDoc, { status: 'CONFIRMED', revision: 2, artifactRef: ref('artifact', 'ART_0017_MAT'), workspaceReservation: { fileId: 'gcs/apr0017.pdf' } });
  h.s.docs['presentationArtifacts/ART_0017_MAT'] = { id: 'ART_0017_MAT', revision: 1, provider: 'GOOGLE_DRIVE_V3', accessClass: 'PRIVATE', presentationRef: outDoc.targetRef, objectId: 'gcs/apr0017.pdf', targetKind: 'FILE', versionId: '1', sha256: descMat.sha256 };
  const matConfirm = h.applyApr({
    section: 'MATERIAL', fileRevision: 0, effectRef: effRef,
    motivo: 'Slide recebido via secretaria', confirmed: true,
    institutionalEvidence: { reference: 'E-mail institucional', receivedAt: h.s.now - 3600000 }
  });
  a.equal(matConfirm.out.response.result.state, 'RECORDED_NOT_APPROVED');
  a.equal(h.s.docs['canonicalPresentations/APR-2026-2-0017'].documentaryMaterial.artifactRef.id, 'ART_0017_MAT');
  a(!h.s.docs['canonicalPresentations/APR-2026-2-0017'].materialRequirementRef);

  // Boundary check for operational scope + FlowStore write validation
  const boundaryOk = JSON.parse(h.s.domain.run(x => {
    const d = Object.fromEntries(x.docs.map(([p, v]) => [p, codec.decode(v)]));
    return f4ActCycleBoundary_().containsHistoricalPresentation(p => d[p], 'canonicalPresentations/APR-2026-2-0017', { schemaVersion: 'act-cycle-boundary-v1', cycleIds: ['SYN_THEME_CYCLE'], readOnlyPaths: [], commands: ['ACT.THEME_REGULARIZE_ADMIN'] });
  }, { docs: Object.entries(h.s.docs).map(([p, d]) => [p, encode(d)]) }));
  a.equal(boundaryOk, true);

  // Case B: with approved PRESENTATION_PHOTO policy -> foto becomes eligible and submissible
  const hPhoto = setupHistoricalFixture({ withPhotoPolicy: true });
  const itemB = hPhoto.readPendencias().data.pendencias.find(p => p.idApresentacao === 'APR-2026-2-0017');
  a.deepEqual(itemB.regularizacaoDocumental, { tema: true, material: true, foto: true });
  const descPhoto = { name: 'foto.png', mime: 'image/png', size: 512, sha256: 'c'.repeat(64) };
  const phReq = hPhoto.applyApr({
    section: 'PHOTO', fileRevision: 0, fileDescriptor: descPhoto,
    motivo: 'Foto oficial da apresentação', confirmed: true,
    institutionalEvidence: { reference: 'Registro fotográfico institucional', receivedAt: hPhoto.s.now - 3600000 }
  });
  const phEff = phReq.out.response.result.effectRef;
  const phOut = hPhoto.s.docs['jobOutbox/' + phEff.id];
  Object.assign(phOut, { status: 'CONFIRMED', revision: 2, artifactRef: ref('artifact', 'ART_0017_PH'), workspaceReservation: { fileId: 'gcs/apr0017-ph.png' } });
  hPhoto.s.docs['presentationArtifacts/ART_0017_PH'] = { id: 'ART_0017_PH', revision: 1, provider: 'GOOGLE_DRIVE_V3', accessClass: 'PRIVATE', presentationRef: phOut.targetRef, objectId: 'gcs/apr0017-ph.png', targetKind: 'FILE', versionId: '2', sha256: descPhoto.sha256 };
  const phConfirm = hPhoto.applyApr({
    section: 'PHOTO', fileRevision: 0, effectRef: phEff,
    motivo: 'Foto oficial da apresentação', confirmed: true,
    institutionalEvidence: { reference: 'Registro fotográfico institucional', receivedAt: hPhoto.s.now - 3600000 }
  });
  a.equal(phConfirm.out.response.result.status, 'SUBMITTED');
  a.equal(hPhoto.s.docs['canonicalPresentations/APR-2026-2-0017'].photo.state, 'SUBMITTED');
  a.equal(hPhoto.s.docs['canonicalPresentations/APR-2026-2-0017'].recordMode, 'HISTORICAL_PARTIAL');
});

test('Problema 2 & Complemento: v1->v2 compatibility with sealed historical versions, NORM_METADATA_UPDATE without conference/notifications, and future succession', async () => {
  const { seed } = require('./fixtures.cjs');
  const seeded = seed();
  const docs = Object.fromEntries(Object.entries(seeded.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  const now = Date.parse('2026-12-01T14:00:00-04:00');
  const ts = ms => Timestamp.fromMillis(ms);
  const boardId = 'DIR-001';
  const termId = docs['memberFunctions/VIG-001'].idTermo;
  docs['memberGovernanceBoards/' + boardId] = { ...docs['memberGovernanceBoards/' + boardId], startDate: '2026-01-01', endDate: '2027-12-31' };
  docs['memberGovernanceTerms/' + termId] = { ...docs['memberGovernanceTerms/' + termId], startDate: '2026-01-01', endDate: '2027-12-31' };
  for (const k of Object.keys(docs)) if (k.startsWith('memberGovernanceBoardTerms/')) docs[k] = { ...docs[k], startDate: '2026-01-01', endDate: '2027-12-31' };
  docs['memberAuthorityControl/MEMBERS'] = { ...docs['memberAuthorityControl/MEMBERS'], selfReadPolicy: { ...docs['memberAuthorityControl/MEMBERS'].selfReadPolicy, issuedAt: ts(now - 86400000), expiresAt: ts(now + 30 * 86400000) }, updatedAt: ts(now - 10000) };

  const idTpl = docs['memberIdentities/PES-000001'];
  const linkTpl = docs['memberLinks/VINC-001'];
  const fnTpl = docs['memberFunctions/VIG-001'];
  const bindTpl = docs['memberAuthBindings/CF_ADMIN'];
  const subjTpl = docs['memberAuthzSubjects/PES-000001'];
  const stateTpl = docs['memberCurrentStates/PES-000001'];
  const headTpl = docs['memberAggregateHeads/PES-000001'];
  const roleTemplate = docs['memberRoleCatalog/CARGO-001'];
  docs['memberRoleCatalog/ROLE_ADMIN'] = { ...roleTemplate, id: 'ROLE_ADMIN', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', active: true };
  docs['memberRoleCatalog/ROLE_PRES'] = { ...roleTemplate, id: 'ROLE_PRES', roleKey: 'PRESIDENTE', group: 'DIRETORIA', active: true };

  const people = [
    { uid: 'UID_ADMIN', pid: 'PES_ADMIN', name: 'Diretor Admin', roleId: 'ROLE_ADMIN', scope: 'ADMINISTRACAO' },
    { uid: 'UID_PRES', pid: 'PES_PRES', name: 'Presidente', roleId: 'ROLE_PRES', scope: 'PRESIDENCIA' }
  ];
  const policyIds = [], dirPolicyIds = [];
  for (const p of people) {
    docs['memberIdentities/' + p.pid] = { ...idTpl, id: p.pid, idPessoa: p.pid, displayName: p.name };
    docs['memberLinks/LNK_' + p.pid] = { ...linkTpl, id: 'LNK_' + p.pid, idPessoa: p.pid, type: 'MEMBRO_EFETIVO', startDate: '2025-01-01', endDate: null };
    docs['memberFunctions/FN_' + p.pid] = { ...fnTpl, id: 'FN_' + p.pid, idPessoa: p.pid, idVinculo: 'LNK_' + p.pid, idCargo: p.roleId, scopeKey: p.scope, idDiretoria: boardId, idTermo: termId, startDate: '2026-01-01', endDatePlanned: '2027-12-31', endDateReal: null };
    docs['memberAggregateHeads/' + p.pid] = { ...headTpl, id: p.pid, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + p.pid, 'memberLinks/LNK_' + p.pid, 'memberFunctions/FN_' + p.pid] };
    docs['memberAuthBindings/' + p.uid] = { ...bindTpl, id: p.uid, uid: p.uid, idPessoa: p.pid, active: true };
    docs['portalUsers/' + p.uid] = { schemaVersion: 'portal-binding-v11', uid: p.uid, idPessoa: p.pid, active: true, bindingVersion: 1, sourceRevision: 1, policyVersion: 1, technicalAccount: false };
    docs['memberAuthzSubjects/' + p.pid] = { ...subjTpl, idPessoa: p.pid, active: true };
    docs['memberCurrentStates/' + p.pid] = { ...stateTpl, idPessoa: p.pid, state: 'MEMBRO_EFETIVO', blocked: false, asOf: ts(now - 1000), startsAt: ts(now - 86400000), validUntil: ts(now + 30 * 86400000) };
    const polId = 'POL_NORM_' + p.pid;
    policyIds.push(polId);
    docs['memberAuthzPolicies/' + polId] = { schemaVersion: 'member-authz-policy-v13', id: polId, revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'APR', issuedAt: ts(now - 86400000), expiresAt: ts(now + 30 * 86400000), proofKind: 'ROLE', capabilities: ['INSTITUTIONAL_NORM_MANAGE', 'INSTITUTIONAL_NORM_CONTEST'], actorSelector: { kind: 'ROLE', roleKey: p.roleId === 'ROLE_PRES' ? 'PRESIDENTE' : 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: p.scope }, targets: { ownPerson: false, allowedTargetScopes: [p.scope], allowedBoards: [boardId], allowedRoles: [p.roleId], allowedPersons: [p.pid], allowedResources: ['institutionalNormUpdates/current'] }, fieldMasks: { INSTITUTIONAL_NORM_MANAGE: ['norms'], INSTITUTIONAL_NORM_CONTEST: ['norms'] } };
    const dPol = 'POL_DIR_' + p.pid;
    dirPolicyIds.push(dPol);
    docs['memberAuthzPolicies/' + dPol] = { schemaVersion: 'member-authz-policy-v13', id: dPol, revision: 1, active: true, origin: 'F4_M621_INSTITUTIONAL', approvalRef: 'APR', issuedAt: ts(now - 86400000), expiresAt: ts(now + 30 * 86400000), proofKind: 'ROLE', capabilities: ['INSTITUTIONAL_DIRECTORY_READ'], actorSelector: { kind: 'ROLE', roleKey: p.roleId === 'ROLE_PRES' ? 'PRESIDENTE' : 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: p.scope }, targets: { ownPerson: false, allowedTargetScopes: [p.scope], allowedBoards: [boardId], allowedRoles: [p.roleId], allowedPersons: [p.pid], allowedResources: ['institutionalDirectory/norms'] }, fieldMasks: { INSTITUTIONAL_DIRECTORY_READ: ['summary', 'fields', 'canonical'] } };
  }

  // Exact v1 sealed PROD structure: id !== versionId and NO instrumentId!
  const sealedRegV1 = {
    id: 'REGIMENTO_2026', versionId: 'REGIMENTO_2026_OFICIAL_20260514', version: '2026',
    status: 'CURRENT', approvedOn: '2026-05-14', effectiveFrom: '2026-05-14',
    approvalRef: 'REGIMENTO_2026_APPROVAL_20260514', immutableVersionRef: 'drive:SYN_REG:revision:1',
    pdfUrl: 'https://drive.google.com/file/d/SYN_REG/view', contentHash: 'ade8f1753257f09ad7dc79308e3ffeafb1b64cf4b64fbb6b7a0496a328f7c5d3',
    appliesToEnrollment: true
  };
  const sealedNc01V1 = {
    id: 'NC01_2025', versionId: 'NC01_2025_OFICIAL_20251002', version: '01/2025',
    status: 'CURRENT', approvedOn: '2025-10-02', effectiveFrom: '2025-10-02',
    approvalRef: 'NC01_2025_APPROVAL_20251002', immutableVersionRef: 'drive:SYN_NC01:revision:1',
    pdfUrl: 'https://drive.google.com/file/d/SYN_NC01/view', contentHash: null,
    appliesToEnrollment: false
  };
  docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514'] = clone(sealedRegV1);
  docs['institutionalNormVersions/NC01_2025_OFICIAL_20251002'] = clone(sealedNc01V1);
  docs['institutionalNormApprovals/REGIMENTO_2026_APPROVAL_20260514'] = { id: 'REGIMENTO_2026_APPROVAL_20260514', normId: 'REGIMENTO_2026', version: '2026', active: true, immutableVersionRef: 'drive:SYN_REG:revision:1' };
  docs['institutionalNormApprovals/NC01_2025_APPROVAL_20251002'] = { id: 'NC01_2025_APPROVAL_20251002', normId: 'NC01_2025', version: '01/2025', active: true, immutableVersionRef: 'drive:SYN_NC01:revision:1' };

  docs['institutionalNormInstruments/REGIMENTO_GEAPA'] = {
    schemaVersion: 'institutional-norm-instrument-v1', id: 'REGIMENTO_GEAPA', revision: 1,
    kind: 'REGIMENTO', code: 'REGIMENTO', officialDenomination: 'Regimento Interno',
    title: 'Regimento Interno do GEAPA', shortName: 'Regimento Interno',
    description: 'Estatuto organizacional e normas gerais de funcionamento do GEAPA.',
    publicAccess: 'PUBLIC', publicOrder: 1, lifecycleState: 'ACTIVE',
    currentVersionId: 'REGIMENTO_2026_OFICIAL_20260514', latestPublishedVersionId: 'REGIMENTO_2026_OFICIAL_20260514',
    versionIds: ['REGIMENTO_2026_OFICIAL_20260514'], activeUpdateId: null,
    editorialOverlays: {}, supersededVersions: {}, replacedInstrumentIds: [], metadataHistory: [],
    replacedByInstrumentId: null, replacement: null, revocation: null, createdAt: now, updatedAt: now
  };
  docs['institutionalNormInstruments/NC01_2025'] = {
    schemaVersion: 'institutional-norm-instrument-v1', id: 'NC01_2025', revision: 1,
    kind: 'NORMA_COMPLEMENTAR', code: 'NC-01/2025', number: '01', year: 2025,
    officialDenomination: 'Norma Complementar nº 01/2025',
    title: 'Norma Complementar nº 01/2025 — Frequência e vínculo',
    shortName: 'Norma Complementar nº 01/2025 — Frequência e vínculo',
    description: 'Disciplina frequência mínima, faltas, justificativas e critérios de manutenção de vínculo.',
    publicAccess: 'PUBLIC', publicOrder: 2, lifecycleState: 'ACTIVE',
    currentVersionId: 'NC01_2025_OFICIAL_20251002', latestPublishedVersionId: 'NC01_2025_OFICIAL_20251002',
    versionIds: ['NC01_2025_OFICIAL_20251002'], activeUpdateId: null,
    editorialOverlays: {}, supersededVersions: {}, replacedInstrumentIds: [], metadataHistory: [],
    replacedByInstrumentId: null, replacement: null, revocation: null, createdAt: now, updatedAt: now
  };
  docs['institutionalNormInstruments/index'] = { schemaVersion: 'institutional-norm-instrument-index-v1', revision: 1, instrumentIds: ['REGIMENTO_GEAPA', 'NC01_2025'], updateIds: [] };
  docs['institutionalNormUpdateControl/current'] = {
    schemaVersion: 'institutional-norm-update-control-v1', projectId: PROJECT, executor: EXECUTOR, commandType: 'institutional.norm.manage',
    enabled: true, browserEnabled: true, revision: 1, epoch: 1, startsAt: now - 86400000, expiresAt: now + 30 * 86400000,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }, actorUids: people.map(p => p.uid), policyIds, boardIds: [boardId],
    rateLimit: { windowMs: 3600000, maxAdmissions: 40 }, conferenceBusinessDays: 3, holidays: [],
    autoPublicationEnabled: true, publicProjectionEnabled: true, memberNotificationsEnabled: true, documentFilesEnabled: true, memberNoticePersonIds: ['PES_ADMIN']
  };
  docs['institutionalDirectoryControl/current'] = { schemaVersion: 'institutional-directory-control-v1', enabled: true, policyIds: dirPolicyIds };

  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'pilotConfig') return JSON.stringify({ projectId: PROJECT, root: '', shared: true, executor: EXECUTOR, settings: { commands: [], policyIds: [], jobs: [] } });
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    if (x.kind === 'query') {
      const rows = Object.entries(docs)
        .filter(([p, v]) => p.split('/').length === 2 && p.startsWith(x.plan.collection + '/') && (x.plan.filters || []).every(f => require('node:util').isDeepStrictEqual(v[f.field], decode(f.value))));
      return JSON.stringify(rows.slice(0, x.plan.limit || 100).map(([path, data]) => ({ path, data: encode(data) })));
    }
    return 'null';
  });
  const view = JSON.parse(domain.run('(x)=>{const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));const m=f4InstitutionalNormManagement_();m.authorize(p=>docs[p],{config:nodeConfig,identity:{uid:"UID_ADMIN",expiresAt:x.now+60000},clock:()=>x.now},"NORM_UPDATE_SUBMIT",null,true,true);return m.readView(p=>docs[p],{config:nodeConfig,identity:{uid:"UID_ADMIN",expiresAt:x.now+60000}},x.now);}', { now, docs: Object.entries(docs).map(([p, d]) => [p, encode(d)]) }));
  a.equal(view.instruments.length, 2);
  a.equal(view.instruments[0].displayLabel, 'Regimento Interno');
  a.equal(view.instruments[1].displayLabel, 'Norma Complementar nº 01/2025 — Frequência e vínculo');
  a.equal(view.instruments[1].number, '01');
  a.equal(view.instruments[1].year, 2025);
  a.equal(view.canInitiateUpdate, true);
  a.equal(view.instruments[0].canEditMetadata, true);
  a.equal(view.instruments[0].versions[0].id, 'REGIMENTO_2026_OFICIAL_20260514');
  a.equal(view.instruments[0].versions[0].validityState, 'VIGENTE');

  // Verify publicDocumentProjection output keys and status
  for (const id of ['REGIMENTO_GEAPA', 'NC01_2025']) {
    const pub = JSON.parse(domain.run('(x)=>{const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));return f4InstitutionalNormManagement_().publicDocumentProjection(p=>docs[p],docs["institutionalNormInstruments/"+x.id],x.now);}', { now, id, docs: Object.entries(docs).map(([p, d]) => [p, encode(d)]) }));
    a.equal(pub.schemaVersion, 'geapa-public-document-v1');
    a.equal(pub.published, true);
    a.equal(pub.sanitized, true);
    a.equal(pub.status, 'VIGENTE');
    docs['publicDocuments/' + id] = pub;
  }

  // Test NORM_METADATA_UPDATE via manageNorms (audited, zero conference, zero notifications, sealed versions untouched)
  const db = makeMemoryDb(docs);
  const auth = { verifyIdToken: async (_t, revoked) => { a.equal(revoked, true); return { uid: 'UID_ADMIN', sub: 'UID_ADMIN', aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, iat: Math.floor(Date.now() / 1000), exp: Math.floor(Date.now() / 1000) + 3600, auth_time: Math.floor(Date.now() / 1000) }; } };
  const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };
  const provider = memoryProvider();
  // Synchronize domain clock with fixture base timestamp (2026-12-01T14:00:00-04:00),
  // while auth.verifyIdToken remains aligned to wall clock as required by authenticate().
  const opMeta = crypto.randomUUID().replaceAll('-', '');
  const metaInput = {
    action: 'NORM_METADATA_UPDATE', boardId, instrumentId: 'NC01_2025', expectedInstrumentRevision: 1,
    shortName: 'NC nº 01/2025 — Frequência e vínculo',
    description: 'Norma complementar sobre frequência e manutenção de vínculo institucional.',
    reason: 'Padronização administrativa de nome abreviado e resumo cadastral.'
  };
  const prevMeta = await manageNorms({ db, auth, appCheck, token: 't', appCheckToken: 't', origin: ORIGIN, body: { action: 'institutionalNormPreview', request: { operationId: opMeta, input: metaInput } }, hooks: { clock: () => now, pdfProvider: provider } });
  const execMeta = await manageNorms({ db, auth, appCheck, token: 't', appCheckToken: 't', origin: ORIGIN, body: { action: 'institutionalNormExecute', request: prevMeta.result.request }, hooks: { clock: () => now, pdfProvider: provider } });
  a.equal(execMeta.result.state, 'COMPLETED');
  a.equal(docs['institutionalNormInstruments/NC01_2025'].shortName, 'NC nº 01/2025 — Frequência e vínculo');
  a.equal(docs['institutionalNormInstruments/NC01_2025'].number, '01');
  a.equal(docs['institutionalNormInstruments/NC01_2025'].metadataHistory.length, 1);
  a(!Object.keys(docs).some(k => k.startsWith('institutionalNormUpdates/')));
  a(!Object.keys(docs).some(k => k.startsWith('memberNotifications/')));
  a.deepEqual(docs['institutionalNormVersions/NC01_2025_OFICIAL_20251002'], sealedNc01V1);

  // Subsequent normative update + auto publication transitions sealed v1 REGIMENTO_2026_OFICIAL_20260514 to HISTORICA without mutating it
  const pdfNew = makePdf('REGIMENTO_V3');
  const pdfAta = makePdf('ATA_REGIMENTO_V3');
  const opUpd = crypto.randomUUID().replaceAll('-', '');
  const updInput = {
    action: 'NORM_UPDATE_SUBMIT', boardId, instrumentId: 'REGIMENTO_GEAPA', expectedInstrumentRevision: 1,
    nature: 'NORMATIVE', operationKind: 'NORMATIVE_UPDATE', baseVersionId: 'REGIMENTO_2026_OFICIAL_20260514',
    targetVersionLabel: '2026.2', officialDenomination: '2ª Versão — Atualização Sintética',
    summary: 'Atualização normativa subsequente para validar sucessão de versão v1.',
    approvedOn: '2026-11-26', effectiveFrom: '2026-11-26',
    officialPdf: { name: pdfNew.name, mime: pdfNew.mime, base64: pdfNew.base64, sha256: pdfNew.sha256, origin: 'LOCAL_UPLOAD', caption: 'Norma' },
    minutesEvidence: { mode: 'UPLOADED_ATTACHMENT', file: { name: pdfAta.name, mime: pdfAta.mime, base64: pdfAta.base64, sha256: pdfAta.sha256, origin: 'LOCAL_UPLOAD', caption: 'Ata' }, accessLevel: 'BOARD_RESTRICTED' },
    publicUrl: 'https://drive.google.com/file/d/SYN_REG_V3/view', requiresMemberAcknowledgment: true
  };
  const prevUpd = await manageNorms({ db, auth, appCheck, token: 't', appCheckToken: 't', origin: ORIGIN, body: { action: 'institutionalNormPreview', request: { operationId: opUpd, input: updInput } }, hooks: { clock: () => now, pdfProvider: provider } });
  const execUpd = await manageNorms({ db, auth, appCheck, token: 't', appCheckToken: 't', origin: ORIGIN, body: { action: 'institutionalNormExecute', request: prevUpd.result.request }, hooks: { clock: () => now, pdfProvider: provider } });
  a.equal(execUpd.result.state, 'COMPLETED');
  const endMs = execUpd.result.conferenceEndsAt + 1000;
  // Negative check: expired control window must still fail closed with ACCESS_REVOKED.
  await a.rejects(
    () => runUpdate({ db, updateId: execUpd.result.updateId, hooks: { clock: () => docs['institutionalNormUpdateControl/current'].expiresAt + 1000 } }),
    /ACCESS_REVOKED/
  );
  const pubRes = await runUpdate({ db, updateId: execUpd.result.updateId, hooks: { clock: () => endMs } });
  a.equal(pubRes.published.result.state, 'COMPLETED');
  // Sealed v1 document stays 100% byte-identical, while resolveVersionStatus classifies it as HISTORICA!
  a.deepEqual(docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514'], sealedRegV1);
  const resolvedOld = JSON.parse(domain.run('(x)=>{const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));return f4InstitutionalNormManagement_().resolveVersionStatus(p=>docs[p],"REGIMENTO_2026_OFICIAL_20260514",x.now);}', { now: endMs, docs: Object.entries(docs).map(([p, d]) => [p, encode(d)]) }));
  a.equal(resolvedOld.managedByInstrument, true);
  a.equal(resolvedOld.validityState, 'HISTORICA');
  a.equal(resolvedOld.isCurrent, false);
  a.equal(resolvedOld.superseded, true);
});

test('Core: saneamento editorial dos 8 eixos remove secoes de planilha, preserva historico e permite edicao/remocao editorial de complementaryInfo', async () => {
  const vm = require('node:vm');
  const fs = require('node:fs');
  const path = require('node:path');
  const { createDomain } = require('../src/domain.cjs');
  const domain = createDomain(() => { throw Error('UNEXPECTED_EXTERNAL_IO'); });
  vm.runInContext(fs.readFileSync(path.resolve(__dirname, '../../../activities/v2/199_act_axis_content.gs'), 'utf8'), domain.context);
  const run = (fn, x) => JSON.parse(domain.run(fn, x));

  // Build 8-axis v1-compatible catalog without complementaryInfo (as in PROD EIXOS_20261102)
  const items = Array.from({ length: 8 }, (_, i) => ({
    code: 'EIXO_0' + (i + 1),
    order: i + 1,
    roman: ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII'][i],
    name: 'Eixo ' + (i + 1),
    shortName: 'Eixo ' + (i + 1),
    formLabel: (i + 1) + ' - Eixo',
    summary: 'Resumo do eixo ' + (i + 1),
    active: true,
    documentedUpdatedAt: '2026-04-12T13:08:04-04:00',
    examples: ['Exemplo planilha ' + (i + 1)],
    keywords: ['palavra_planilha_' + (i + 1)],
    disciplines: ['Disciplina planilha ' + (i + 1)],
    guide: {
      scope: 'Abrangência do eixo ' + (i + 1),
      examples: ['Exemplo canônico ' + (i + 1)],
      keywords: ['palavra_' + (i + 1)],
      disciplines: ['Disciplina ' + (i + 1)]
    },
    administrativeNotes: 'NOTA_PRIVADA_' + (i + 1),
    reference: { path: 'presentationPolicyReferences/EIXO_0' + (i + 1), revision: 1 }
  }));

  const docs = {
    'canonicalEditorial/EIXOS_1': {
      schemaVersion: 'axis-content-v1', id: 'EIXOS_1', revision: 1, nature: 'ORIENTATIVE',
      documentedUpdatedAt: '2026-04-12T13:08:04-04:00',
      sources: [{ id: 'SRC_1', title: 'Planilha Histórica' }],
      items
    },
    'canonicalEditorial/EIXOS_DRAFT': { schemaVersion: 'axis-content-draft-v2', revision: 0, state: 'CLOSED' }
  };
  docs['canonicalEditorial/EIXOS_1'].contentHash = run('v=>f4Core_().hash(v)', docs['canonicalEditorial/EIXOS_1']);
  docs['canonicalEditorial/EIXOS_CURRENT'] = {
    schemaVersion: 'axis-publication-v1', contentId: 'EIXOS_1', revision: 1, contentHash: docs['canonicalEditorial/EIXOS_1'].contentHash
  };
  for (const item of items) {
    docs[item.reference.path] = { id: item.code, usage: 'THEMATIC_AXIS', approved: true, active: true, revision: 1, name: item.name, description: item.summary };
  }

  const execCmd = (cmd, payload) => {
    const res = run(`x => {
      const store = x.docs;
      const cmds = f4AxisContentCommands_({
        p: x.payload, now: x.now, operationId: x.opId,
        actor: { personId: 'PES_ADMIN' }, principal: { uid: 'UID_ADMIN' },
        options: { config: { executor: 'CANONICAL_READ_ONLY' } },
        get: p => store[p] || null,
        set: (p, v) => { store[p] = v; }
      });
      const out = cmds[x.cmd]();
      return { out, store };
    }`, { cmd, payload, now: 1796160000000, opId: 'op_' + Math.random().toString(16).slice(2, 10), docs });
    for (const k of Object.keys(docs)) delete docs[k];
    Object.assign(docs, res.store);
    return res.out;
  };

  // 1) Add complementaryInfo on EIXO_01 -> must classify as EDITORIAL (no voting required)
  const { documentedUpdatedAt: _d, reference: _r, ...editableFirst } = items[0];
  const draft1 = execCmd('AXIS_CONTENT_SAVE', {
    action: 'DRAFT_SAVE', expectedRevision: 1, expectedDraftRevision: 0,
    items: [{ ...editableFirst, complementaryInfo: 'Informação complementar atualizada do Eixo I.' }]
  });
  a.equal(draft1.state, 'DRAFT_SAVED');
  a.equal(draft1.changeType, 'EDITORIAL');
  a.deepEqual(draft1.details, []);

  const pub1 = execCmd('AXIS_CONTENT_PUBLISH', {
    action: 'PUBLISH', expectedRevision: 1, expectedDraftRevision: draft1.revision,
    contentHash: draft1.contentHash, materiality: 'EDITORIAL', basis: 'Inclusão de informação complementar', minutesRef: ''
  });
  a.equal(pub1.revision, 2);
  const page0Rev2 = docs['publicPages/EIXOS_1_EIXO_01'];
  a.equal(page0Rev2.sections.length, 6);
  a.equal(page0Rev2.sections[5].id, 'complementary-info');
  a.equal(page0Rev2.sections[5].text, 'Informação complementar atualizada do Eixo I.');
  a(!JSON.stringify(page0Rev2).includes('Exemplos da planilha'));
  a(!JSON.stringify(page0Rev2).includes('Classifica'));
  a(!JSON.stringify(page0Rev2).includes('EIXOS_TEMATICOS_OFICIAIS'));
  // Original spreadsheet provenance fields remain preserved in canonical doc
  a.deepEqual(docs['canonicalEditorial/EIXOS_2'].items[0].examples, ['Exemplo planilha 1']);
  a.deepEqual(docs['canonicalEditorial/EIXOS_2'].sources, [{ id: 'SRC_1', title: 'Planilha Histórica' }]);
  // Version history preserved
  a(docs['canonicalEditorial/EIXOS_REV_1']);
  a.equal(docs['canonicalEditorial/EIXOS_REV_2'].reason, 'Inclusão de informação complementar');

  // 2) Remove complementaryInfo completely -> stays EDITORIAL, section disappears permanently
  const draft2 = execCmd('AXIS_CONTENT_SAVE', {
    action: 'DRAFT_SAVE', expectedRevision: 2, expectedDraftRevision: draft1.revision + 1,
    items: [{ ...editableFirst, complementaryInfo: '   ' }]
  });
  a.equal(draft2.changeType, 'EDITORIAL');
  const pub2 = execCmd('AXIS_CONTENT_PUBLISH', {
    action: 'PUBLISH', expectedRevision: 2, expectedDraftRevision: draft2.revision,
    contentHash: draft2.contentHash, materiality: 'EDITORIAL', basis: 'Remoção de informação complementar desatualizada', minutesRef: ''
  });
  a.equal(pub2.revision, 3);
  a.equal(docs['canonicalEditorial/EIXOS_3'].items[0].complementaryInfo, '');
  const page0Rev3 = docs['publicPages/EIXOS_1_EIXO_01'];
  a.equal(page0Rev3.sections.length, 5);
  a(!page0Rev3.sections.some(s => s.id === 'complementary-info'));
  a(!JSON.stringify(page0Rev3).includes('Informação complementar atualizada'));

  // 3) Structural edit still classifies as STRUCTURAL, rejects EDITORIAL publish, and requires approved deliberation for STRUCTURAL publish
  const draft3 = execCmd('AXIS_CONTENT_SAVE', {
    action: 'DRAFT_SAVE', expectedRevision: 3, expectedDraftRevision: draft2.revision + 1,
    items: [{ ...editableFirst, shortName: 'Outro Nome Curto', complementaryInfo: '' }]
  });
  a.equal(draft3.changeType, 'STRUCTURAL');
  a.throws(() => execCmd('AXIS_CONTENT_PUBLISH', {
    action: 'PUBLISH', expectedRevision: 3, expectedDraftRevision: draft3.revision,
    contentHash: draft3.contentHash, materiality: 'EDITORIAL', basis: 'Tentativa indevida', minutesRef: ''
  }), /VALIDATION_ERROR/);
  a.throws(() => execCmd('AXIS_CONTENT_PUBLISH', {
    action: 'PUBLISH', expectedRevision: 3, expectedDraftRevision: draft3.revision,
    contentHash: draft3.contentHash, materiality: 'STRUCTURAL', basis: 'Tentativa sem votação', minutesRef: ''
  }), /HUMAN_DECISION_REQUIRED/);
});

test('Contratos unitRef/presentationRef e PRESENTATION_PHOTO nao obrigatoria (OPCIONAL para membros, liberada para Diretor Administrativo, recusa desvios)', () => {
  const h = setupHistoricalFixture({ withPhotoPolicy: false });
  const { s } = h;
  // Configure non-mandatory admin-only PRESENTATION_PHOTO policy (as required for GEAPA_2026)
  s.docs['presentationPolicyReferences/SYN_PHOTO_OPT'] = {
    id: 'SYN_PHOTO_OPT', revision: 1, approved: true, active: true, usage: 'PRESENTATION_PHOTO',
    cycleRef: ref('cycle', 'SYN_THEME_CYCLE'),
    required: false, allowMemberUpload: false, allowBoardUpload: true, allowBoardReview: true, allowDriveLink: false,
    workspace: { enabled: true, provider: 'GOOGLE_DRIVE_V3', maximumBytes: 10 * 1024 * 1024, mimeTypes: ['image/png', 'image/jpeg'] }
  };
  s.docs['presentationPolicyReferences/SYN_MAT_UPLOAD'].photoPolicyRef = ref('policy', 'SYN_PHOTO_OPT');
  // Foreign activity/presentation in another cycle to test mismatch rejection
  s.docs['presentationCycles/OTHER_CYCLE'] = { ...clone(s.docs['presentationCycles/SYN_THEME_CYCLE']), id: 'OTHER_CYCLE' };
  s.docs['canonicalActivities/ATV-OTHER'] = { ...clone(s.docs['canonicalActivities/ATV-2026-2-0017']), id: 'ATV-OTHER', cycleId: 'OTHER_CYCLE', cycleRef: ref('cycle', 'OTHER_CYCLE'), historicalPresentationRefs: [ref('presentation', 'APR-OTHER')] };
  s.docs['canonicalPresentations/APR-OTHER'] = { ...clone(s.docs['canonicalPresentations/APR-2026-2-0017']), id: 'APR-OTHER', activityRef: { resolution: 'RESOLVED', ref: ref('activity', 'ATV-OTHER') } };

  // 1) Board & relations reads confirm OPCIONAL (no retroactive member obligation) + board foto regularization enabled
  const boardRead = h.readPendencias();
  const row = boardRead.data.pendencias.find(r => r.idApresentacao === 'APR-2026-2-0017');
  a.ok(row);
  a.equal(row.statusFotoReuniao, 'OPCIONAL');
  a.equal(row.fotoReuniaoObrigatoria, false);
  a.equal(row.acoesMembro.podeEnviarFotoReuniao, false);
  a.equal(row.regularizacaoDocumental.foto, true);

  const relRead = h.readRelations();
  const relApr = relRead.apresentacoes.find(r => r.idApresentacao === 'APR-2026-2-0017');
  a.ok(relApr);
  a.equal(relApr.statusFotoReuniao, 'OPCIONAL');
  a.equal(relApr.fotoReuniaoObrigatoria, false);
  a.equal(relApr.acoesMembro.podeEnviarFotoReuniao, false);
  a.equal(relApr.regularizacaoDocumental.foto, true);

  // 2) Reject unitRef + presentationRef simultaneously, neither ref, wrong cycle presentationRef, and non-DA actor
  const ev = { reference: 'ATA_SYN_01', receivedAt: s.now - 3600000 };
  a.throws(() => s.plan(JSON.parse(s.domain.run(x => {
    const o = { config: nodeConfig, identity: x.identity, settings: x.settings, clock: () => x.now };
    o.ports = f4ActivitiesFunctionalPorts_({ ...o, db: { get: nodeRead, getMany: ps => ps.map(nodeRead), query: () => [] } });
    return o.ports.prepare({
      operationId: '0'.repeat(30) + 'a1',
      commandType: 'ACT.THEME_REGULARIZE_ADMIN',
      payload: {
        unitRef: x.unitRef, presentationRef: x.prRef,
        titleOrObject: 'Teste', summary: 'Resumo suficiente', principalAxisRef: { kind: 'policy', id: 'SYN_AXIS' },
        institutionalEvidence: x.ev, confirmed: true, reason: 'Ambas as referências juntas'
      }
    });
  }, { unitRef: s.unitRef, prRef: ref('presentation', 'APR-2026-2-0017'), ev, identity: { uid: 'CF_ADMIN', expiresAt: s.now + 120000 }, settings: { commands: ['THEME_REGULARIZE_ADMIN'], policyIds: ['CF_DEV_ACT_POLICY'] }, now: s.now })), true), /VALIDATION_ERROR|UNRESOLVED_DEPENDENCY/);

  a.throws(() => s.plan(JSON.parse(s.domain.run(x => {
    const o = { config: nodeConfig, identity: x.identity, settings: x.settings, clock: () => x.now };
    o.ports = f4ActivitiesFunctionalPorts_({ ...o, db: { get: nodeRead, getMany: ps => ps.map(nodeRead), query: () => [] } });
    return o.ports.prepare({
      operationId: '0'.repeat(30) + 'a2',
      commandType: 'ACT.THEME_REGULARIZE_ADMIN',
      payload: {
        titleOrObject: 'Teste', summary: 'Resumo suficiente', principalAxisRef: { kind: 'policy', id: 'SYN_AXIS' },
        institutionalEvidence: x.ev, confirmed: true, reason: 'Sem unitRef nem presentationRef'
      }
    });
  }, { ev, identity: { uid: 'CF_ADMIN', expiresAt: s.now + 120000 }, settings: { commands: ['THEME_REGULARIZE_ADMIN'], policyIds: ['CF_DEV_ACT_POLICY'] }, now: s.now })), true), /AUTHORIZATION_DENIED|INCOMPLETE_REQUEST|VALIDATION_ERROR/);

  a.throws(() => JSON.parse(s.domain.run(x => {
    const o = { config: nodeConfig, identity: x.identity, settings: x.settings, clock: () => x.now };
    o.ports = f4ActivitiesFunctionalPorts_({ ...o, db: { get: nodeRead, getMany: ps => ps.map(nodeRead), query: () => [] } });
    return f4ActivitiesPresentationCompat_(o).prepare({
      operationId: '0'.repeat(30) + 'a3', route: '/v2/apresentacoes/titulo-eixo/registrar',
      basis: { unitRevision: 1, thematicRevision: 0 },
      payload: { idApresentacao: 'APR-OTHER', observacoes: 'Resumo', eixoTematicoPrincipal: 'SYN_AXIS', motivo: 'Ciclo diferente', confirmed: true }
    });
  }, { identity: { uid: 'CF_ADMIN', expiresAt: s.now + 120000 }, settings: { commands: ['THEME_REGULARIZE_ADMIN'], policyIds: ['CF_DEV_ACT_POLICY'] }, now: s.now })), /AUTHORIZATION_DENIED/);

  // Non-Diretor-Administrativo board role (PRESIDENTE) rejected
  const savedRole = s.docs['memberRoleCatalog/CARGO-001'].roleKey;
  const savedScope = s.docs['memberFunctions/VIG-001'].scopeKey;
  s.docs['memberRoleCatalog/CARGO-001'].roleKey = 'PRESIDENTE';
  s.docs['memberFunctions/VIG-001'].scopeKey = 'PRESIDENCIA';
  a.throws(() => h.applyApr({
    observacoes: 'Tentativa sem cargo administrativo', eixoTematicoPrincipal: 'SYN_AXIS', motivo: 'Outro cargo', confirmed: true
  }), /AUTHORIZATION_DENIED|THEME_EXTRAORDINARY_AUTHORITY/);
  s.docs['memberRoleCatalog/CARGO-001'].roleKey = savedRole;
  s.docs['memberFunctions/VIG-001'].scopeKey = savedScope;

  // 3) Authorized PHOTO upload preserves realization, creates zero units/assignments, and leaves frequency/obligation intact
  const fileDesc = { name: 'foto_evidencia.jpg', mime: 'image/jpeg', size: 2048, sha256: 'c'.repeat(64) };
  const photoReq = h.applyApr({
    section: 'PHOTO', fileRevision: 0, fileDescriptor: fileDesc,
    motivo: 'Regularização extraordinária de foto opcional', confirmed: true, institutionalEvidence: ev
  });
  const outRef = photoReq.out.response.result.effectRef;
  const outDoc = s.docs['jobOutbox/' + outRef.id];
  Object.assign(outDoc, { status: 'CONFIRMED', revision: 2, artifactRef: ref('artifact', 'ART_PH_OPT'), workspaceReservation: { fileId: 'gcs/apr0017-ph-opt.jpg' } });
  s.docs['presentationArtifacts/ART_PH_OPT'] = { id: 'ART_PH_OPT', revision: 1, accessClass: 'PRIVATE', provider: 'GOOGLE_DRIVE_V3', targetKind: 'FILE', versionId: '1', presentationRef: outDoc.targetRef, objectId: 'gcs/apr0017-ph-opt.jpg', sha256: fileDesc.sha256 };
  const photoSub = h.applyApr({
    section: 'PHOTO', fileRevision: 0, effectRef: outRef,
    motivo: 'Regularização extraordinária de foto opcional', confirmed: true, institutionalEvidence: ev
  });
  a.equal(photoSub.out.response.result.status, 'SUBMITTED');
  const prAfter = s.docs['canonicalPresentations/APR-2026-2-0017'];
  a.equal(prAfter.unitRef, null);
  a.equal(prAfter.assignmentRef, null);
  a.equal(prAfter.photo.state, 'SUBMITTED');
  a.equal(s.docs['activityRealizations/SYN_RZ_0017'].recognized, true);
});

test('Normas pendingDocumentUpdate e nao-custodia v1 + Scripts operacionais (idempotencia, atomicidade e preservacao)', async () => {
  const { pathToFileURL } = require('node:url');
  const domain = createDomain(() => 'null');
  const ts = ms => Timestamp.fromMillis(ms);
  const now = Date.UTC(2026, 11, 1, 18, 0, 0);

  // Test pendingDocumentUpdate & unverified v1 custody directly on domain projection & readView
  const docs = {
    'institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514': {
      id: 'REGIMENTO_2026', versionId: 'REGIMENTO_2026_OFICIAL_20260514', version: 'OFICIAL_20260514',
      status: 'CURRENT', approvedOn: '2026-05-14', effectiveFrom: '2026-05-14',
      approvalRef: 'REGIMENTO_2026_APPROVAL_20260514', immutableVersionRef: 'drive:SYN:revision:1',
      pdfUrl: 'https://drive.google.com/file/d/SYN_REG/view', contentHash: 'ade8f1753257f09ad7dc79308e3ffeafb1b64cf4b64fbb6b7a0496a328f7c5d3',
      appliesToEnrollment: true
    },
    'institutionalNormApprovals/REGIMENTO_2026_APPROVAL_20260514': { id: 'REGIMENTO_2026_APPROVAL_20260514', normId: 'REGIMENTO_2026', version: 'OFICIAL_20260514', active: true, immutableVersionRef: 'drive:SYN:revision:1' },
    'institutionalNormInstruments/REGIMENTO_GEAPA': {
      schemaVersion: 'institutional-norm-instrument-v1', id: 'REGIMENTO_GEAPA', revision: 1,
      kind: 'REGIMENTO', code: 'REGIMENTO', officialDenomination: 'Regimento Interno',
      title: 'Regimento Interno do GEAPA', shortName: 'Regimento Interno', description: 'Estatuto organizacional.',
      publicAccess: 'PUBLIC', publicOrder: 1, lifecycleState: 'ACTIVE',
      currentVersionId: 'REGIMENTO_2026_OFICIAL_20260514', latestPublishedVersionId: 'REGIMENTO_2026_OFICIAL_20260514',
      versionIds: ['REGIMENTO_2026_OFICIAL_20260514'], activeUpdateId: null,
      pendingDocumentUpdate: {
        operationKind: 'NORMATIVE_UPDATE', effectiveFrom: '2026-11-26', approvedOn: '2026-11-26',
        appliesToVersionId: 'REGIMENTO_2026_OFICIAL_20260514',
        officialDenomination: 'Atualização regimental de 26/11/2026',
        notice: 'Atualização de 26/11/2026 já vigente institucionalmente aguardando registro.'
      },
      editorialOverlays: {}, supersededVersions: {}, replacedInstrumentIds: [], metadataHistory: [],
      replacedByInstrumentId: null, replacement: null, revocation: null, createdAt: now, updatedAt: now
    },
    'institutionalNormInstruments/index': { schemaVersion: 'institutional-norm-instrument-index-v1', revision: 1, instrumentIds: ['REGIMENTO_GEAPA'], updateIds: [] }
  };
  const pub = JSON.parse(domain.run('(x)=>{const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));return f4InstitutionalNormManagement_().publicDocumentProjection(p=>docs[p],docs["institutionalNormInstruments/REGIMENTO_GEAPA"],x.now);}', { now, docs: Object.entries(docs).map(([p, d]) => [p, encode(d)]) }));
  a.equal(pub.officialSha256, null);
  a.equal(pub.officialFileIntegrity.custodyVerifiedByCore, false);
  a.equal(pub.officialFileIntegrity.externalUrlBytesVerified, false);
  a.ok(pub.pendingEffectiveUpdate);
  a.equal(pub.pendingEffectiveUpdate.effectiveFrom, '2026-11-26');
  const rv = JSON.parse(domain.run('(x)=>{const docs=Object.fromEntries(x.docs.map(([p,d])=>[p,codec.decode(d)]));return f4InstitutionalNormManagement_().readView(p=>docs[p],{config:nodeConfig,identity:{uid:"UID_NONE",expiresAt:x.now+60000}},x.now);}', { now, docs: Object.entries(docs).map(([p, d]) => [p, encode(d)]) }));
  a.equal(rv.instruments[0].pendingAlreadyEffective, true);
  a.equal(rv.instruments[0].versions[0].supersededPendingPublication, true);
  a(rv.instruments[0].pendingDocumentUpdate);

  // Import and test the 3 operational scripts when running in local campaign workspace
  const fs = require('node:fs');
  const scriptBase = 'C:/GEAPA-NOVO/verificacoes-locais/correcoes-aceite-prod-20261201/';
  if (fs.existsSync(scriptBase + 'init-norm-instruments-prod.mjs')) {
    const { buildNormInitPlan } = await import(pathToFileURL(scriptBase + 'init-norm-instruments-prod.mjs').href);
    const { buildAxisPublicPagesSyncPlan } = await import(pathToFileURL(scriptBase + 'sync-axis-public-pages.mjs').href);
    const { buildPhotoPolicyPlan } = await import(pathToFileURL(scriptBase + 'configure-photo-policy-geapa2026.mjs').href);

    const normLive = {
      'institutionalNormUpdateControl/current': { enabled: true },
      'institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514': docs['institutionalNormVersions/REGIMENTO_2026_OFICIAL_20260514'],
      'institutionalNormVersions/NC01_2025_OFICIAL_20251002': { id: 'NC01_2025', versionId: 'NC01_2025_OFICIAL_20251002', status: 'CURRENT', effectiveFrom: '2025-10-02', pdfUrl: 'https://drive.google.com/file/d/SYN_NC/view', contentHash: null },
      'institutionalNormApprovals/REGIMENTO_2026_APPROVAL_20260514': docs['institutionalNormApprovals/REGIMENTO_2026_APPROVAL_20260514'],
      'institutionalNormApprovals/NC01_2025_APPROVAL_20251002': { active: true }
    };
    const plan1 = buildNormInitPlan(normLive, {}, { projectId: 'demo-geapa-functions-local', now, createDomain });
    a.equal(plan1.summary.plannedWritesCount, 6);
    a.equal(plan1.summary.conferencesCreated, 0);
    a.equal(plan1.summary.notificationsCreated, 0);
    a.equal(plan1.summary.regimento20261126Registered, false);
    const partialLive = { ...normLive, [plan1.plannedWrites[0].path]: { ...plan1.plannedWrites[0].data, description: 'SUPERVENIENTE' } };
    const recovery = buildNormInitPlan(partialLive, {}, { projectId: 'demo-geapa-functions-local', now: now + 10, createDomain });
    a(!recovery.plannedWrites.some(w => w.path === 'institutionalNormInstruments/REGIMENTO_GEAPA'));
    const completeLive = { ...normLive };
    for (const w of plan1.plannedWrites) completeLive[w.path] = w.data;
    const planIdemp = buildNormInitPlan(completeLive, {}, { projectId: 'demo-geapa-functions-local', now: now + 20, createDomain });
    a.equal(planIdemp.plannedWrites.length, 0);

    const axCat = {
      schemaVersion: 'axis-content-v1', id: 'EIXOS_1', revision: 1, nature: 'ORIENTATIVE', documentedUpdatedAt: '2026-04-12T13:08:04-04:00',
      sources: [{ title: 'Orig', modifiedTime: '2026-01-01T00:00:00Z', textSha256: 'a'.repeat(64) }],
      items: Array.from({ length: 8 }, (_, i) => ({
        code: 'EIXO_0' + (i + 1), order: i + 1, roman: ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII'][i],
        name: 'Axis ' + i, shortName: 'Axis', formLabel: 'Axis ' + i, summary: 'Sum', active: true, documentedUpdatedAt: '2026-04-12',
        examples: ['Ex'], keywords: ['Kw'], disciplines: ['Disc'],
        guide: { scope: 'Scope', examples: ['Ex'], keywords: ['Kw'], disciplines: ['Disc'] },
        administrativeNotes: '', reference: { path: 'presentationPolicyReferences/EIXO_0' + (i + 1), revision: 1 }
      }))
    };
    axCat.contentHash = JSON.parse(domain.run('v=>f4Core_().hash(v)', axCat));
    const syncLive = {
      'canonicalEditorial/EIXOS_CURRENT': { schemaVersion: 'axis-publication-v1', contentId: 'EIXOS_1', revision: 1, contentHash: axCat.contentHash },
      'canonicalEditorial/EIXOS_1': axCat
    };
    const syncPlan = buildAxisPublicPagesSyncPlan(syncLive, {}, { projectId: 'demo-geapa-functions-local', now, createDomain });
    a.equal(syncPlan.summary.canonicalMutated, false);
    a.equal(syncPlan.summary.axisCount, 8);
    a.equal(syncPlan.summary.plannedWritesCount, 10);
    const syncedLive = { ...syncLive };
    for (const w of syncPlan.plannedWrites) syncedLive[w.path] = w.data;
    const syncIdemp = buildAxisPublicPagesSyncPlan(syncedLive, {}, { projectId: 'demo-geapa-functions-local', now: now + 50, createDomain });
    a.equal(syncIdemp.plannedWrites.length, 0);

    const photoLive = {
      'presentationCycles/GEAPA_2026': { id: 'GEAPA_2026', currentConfigRef: { kind: 'config', id: 'CFG1' } },
      'presentationCycles/GEAPA_2026/configRevisions/CFG1': { parameters: { ordinaryMaterialRequirementRef: { kind: 'policy', id: 'REQ1' } } },
      'presentationPolicyReferences/REQ1': { uploadPolicyRef: { kind: 'policy', id: 'UP1' } },
      'presentationPolicyReferences/UP1': { id: 'UP1', photoPolicyRef: null, workspace: { enabled: true, provider: 'GOOGLE_CLOUD_STORAGE', projectId: 'demo', bucket: 'demo.firebasestorage.app', prefix: 'act-dev/', maximumBytes: 15000000 } }
    };
    const photoPlan = buildPhotoPolicyPlan(photoLive, {}, { projectId: 'demo-geapa-functions-local', cycleId: 'GEAPA_2026', now });
    a.equal(photoPlan.summary.plannedWritesCount, 3);
    a.equal(photoPlan.summary.requiredForMembers, false);
    a.equal(photoPlan.summary.allowMemberUpload, false);
    a.equal(photoPlan.summary.allowBoardUpload, true);
    const photoApplied = { ...photoLive };
    for (const w of photoPlan.plannedWrites) photoApplied[w.path] = w.data;
    const photoIdemp = buildPhotoPolicyPlan(photoApplied, {}, { projectId: 'demo-geapa-functions-local', cycleId: 'GEAPA_2026', now: now + 10 });
    a.equal(photoIdemp.plannedWrites.length, 0);
  }
});
