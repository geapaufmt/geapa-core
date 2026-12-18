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
const { handlePrivacySelf, ACTIONS } = require('../src/privacy-self.cjs');
const { enforceAccessGate, isFastAllowed } = require('../src/document-manifestations.cjs');
const { createDomain } = require('../src/domain.cjs');
const { PROJECT, DEMO, EXECUTOR } = require('../src/environment.cjs');
const { encode, decode } = require('../src/firestore.cjs');

const ORIGIN = 'https://geapa-convergencia-dev.web.app';
const op = tag => crypto.createHash('sha256').update(tag).digest('hex').slice(0, 32);
const sha = v => crypto.createHash('sha256').update(v).digest('hex');

function setupPrivacyFixture(opts = {}) {
  const { seed } = require('./fixtures.cjs');
  const seeded = seed();
  const baseDocs = Object.fromEntries(Object.entries(seeded.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  for (const k of Object.keys(baseDocs)) if (k.startsWith('coreDevAdmins/')) delete baseDocs[k];

  const now = opts.now ?? Date.now();
  const ts = ms => Timestamp.fromMillis(ms);
  const docs = {};
  for (const k of Object.keys(baseDocs)) {
    if (/^(memberAuthorityControl\/|memberGovernance|memberBoardHeads\/)/.test(k)) docs[k] = { ...baseDocs[k] };
  }
  const boardId = 'DIR-001';
  const termId = baseDocs['memberFunctions/VIG-001'].idTermo;
  docs['memberAuthorityControl/MEMBERS'] = { ...docs['memberAuthorityControl/MEMBERS'], selfReadPolicy: { ...docs['memberAuthorityControl/MEMBERS'].selfReadPolicy } };
  docs['memberGovernanceBoards/' + boardId] = { ...docs['memberGovernanceBoards/' + boardId], startDate: '2026-01-01', endDate: '2027-12-31' };
  docs['memberGovernanceTerms/' + termId] = { ...docs['memberGovernanceTerms/' + termId], startDate: '2026-01-01', endDate: '2027-12-31' };
  for (const k of Object.keys(docs)) if (k.startsWith('memberGovernanceBoardTerms/')) docs[k] = { ...docs[k], startDate: '2026-01-01', endDate: '2027-12-31' };

  const selfPolicy = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy;
  selfPolicy.issuedAt = ts(now - 86400000);
  selfPolicy.expiresAt = ts(now + 30 * 86400000);
  selfPolicy.eligibleStates = ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'];
  if (!selfPolicy.fieldMasks?.MEMBERS_SELF_READ?.includes('profileDetails')) {
    selfPolicy.fieldMasks = {
      ...(selfPolicy.fieldMasks || {}),
      MEMBERS_SELF_READ: [...(selfPolicy.fieldMasks?.MEMBERS_SELF_READ || ['idPessoa', 'displayLabel']), 'profileDetails']
    };
  }
  docs['memberAuthorityControl/MEMBERS'].updatedAt = ts(now - 10000);
  docs['memberAuthzPolicies/' + selfPolicy.policyId] = {
    schemaVersion: 'member-authz-policy-v13',
    id: selfPolicy.policyId,
    revision: selfPolicy.policyRevision,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_SELF',
    issuedAt: selfPolicy.issuedAt,
    expiresAt: selfPolicy.expiresAt,
    proofKind: 'SELF',
    capabilities: ['MEMBERS_SELF_READ'],
    actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: ['memberCurrentStates/PES_MEM'], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: selfPolicy.fieldMasks
  };
  docs['memberAuthzPolicies/POL_SELF_UPDATE'] = {
    schemaVersion: 'member-authz-policy-v13',
    id: 'POL_SELF_UPDATE',
    revision: 1,
    active: true,
    origin: 'F4_M621_INSTITUTIONAL',
    approvalRef: 'SYN_SELF_UPD',
    issuedAt: selfPolicy.issuedAt,
    expiresAt: selfPolicy.expiresAt,
    proofKind: 'SELF',
    capabilities: ['MEMBERS_SELF_UPDATE'],
    actorSelector: { kind: 'SELF' },
    targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] },
    fieldMasks: { MEMBERS_SELF_UPDATE: ['contactEmail', 'phone', 'phoneConfirmationStatus', 'optionalCommunications', 'declinedComplementary', 'nickname', 'socialName'] }
  };
  docs['memberOperationalConfig/portal'] = {
    schemaVersion: 'member-operational-config-v1',
    enabled: true,
    commands: ['members.self.update'],
    policyIds: [selfPolicy.policyId, 'POL_SELF_UPDATE'],
    jobs: []
  };

  docs['memberCourseCatalog/CRS_AGRO'] = {
    schemaVersion: 'member-course-catalog-v1',
    id: 'CRS_AGRO',
    name: 'Agronomia',
    shortName: 'AGRO',
    institution: 'UFMT',
    campus: 'Sinop',
    academicUnit: 'ICAA',
    level: 'GRADUACAO',
    active: true,
    rgaRequired: true
  };

  const idTpl = baseDocs['memberIdentities/PES-000001'];
  const linkTpl = baseDocs['memberLinks/VINC-001'];
  const subTpl = baseDocs['memberAuthzSubjects/PES-000001'];
  const bindTpl = baseDocs['memberAuthBindings/CF_ADMIN'];
  const stateTpl = baseDocs['memberCurrentStates/PES-000001'];
  const headTpl = baseDocs['memberAggregateHeads/PES-000001'];
  const privTpl = baseDocs['memberPrivateProfiles/PES-000001'];
  let personSeq = 0;

  function addPerson(pid, uid, state, optsPerson = {}) {
    personSeq += 1;
    const isActivePerson = optsPerson.personActive !== false;
    const isBindingActive = optsPerson.bindingActive !== false;
    docs['memberIdentities/' + pid] = { ...idTpl, id: pid, idPessoa: pid, displayName: 'Titular ' + pid, givenNames: 'Titular', familyNames: pid, institutionalCode: 'GEAPA-' + String(personSeq).padStart(6, '0'), active: isActivePerson, technicalAccount: false };
    const lPath = 'memberLinks/V_' + pid;
    const privPath = 'memberPrivateProfiles/' + pid;
    const cpfPath = 'memberIdentifiers/CPF_' + pid;
    if (state === 'EGRESSO') {
      docs[lPath] = { ...linkTpl, id: 'V_' + pid, idPessoa: pid, type: 'EGRESSO', startDate: '2026-01-01', endDate: null, exitDate: '2025-12-31', revision: 1 };
    } else if (state === 'DESLIGADO') {
      docs[lPath] = { ...linkTpl, id: 'V_' + pid, idPessoa: pid, type: 'MEMBRO_EFETIVO', startDate: '2024-01-01', endDate: '2026-01-01', exitDate: null, revision: 1 };
      docs['memberEvents/EV_' + pid] = { schemaVersion: 'm1-memberEvents-v1', id: 'EV_' + pid, revision: 1, origin: 'SYN_ORIGIN', idPessoa: pid, idVinculo: 'V_' + pid, type: 'DESLIGAMENTO', effect: 'DESLIGAMENTO', effectiveDate: '2025-12-15', endDate: null, supersedes: null, correctionPath: null, prior: null };
    } else {
      docs[lPath] = { ...linkTpl, id: 'V_' + pid, idPessoa: pid, type: state, startDate: '2024-01-01', endDate: null, exitDate: null, revision: 1 };
    }
    docs[privPath] = {
      schemaVersion: 'm1-memberPrivateProfiles-v2',
      id: pid,
      idPessoa: pid,
      revision: 1,
      origin: 'SYN_ORIGIN',
      contactEmail: pid.toLowerCase() + '@example.invalid',
      academicReference: '202411000' + personSeq,
      courseId: 'CRS_AGRO',
      entrySemester: '2024/1',
      entrySemesterSource: 'DECLARED',
      phone: '+556699999000' + personSeq,
      phoneConfirmationStatus: optsPerson.phoneStatus ?? 'HISTORICAL_UNCONFIRMED',
      optionalCommunications: optsPerson.optionalCommunications ?? false,
      photoUrl: 'https://example.invalid/photos/' + pid + '.jpg'
    };
    docs[cpfPath] = { schemaVersion: 'm1-memberIdentifiers-v1', id: 'CPF_' + pid, revision: 1, origin: 'SYN_ORIGIN', idPessoa: pid, kind: 'CPF', value: String(10000000000 + personSeq), active: true };
    docs['memberAuthzSubjects/' + pid] = { ...subTpl, idPessoa: pid, active: isActivePerson, authzEpoch: 1, updatedAt: ts(now - 10000) };
    docs['memberAuthBindings/' + uid] = { ...bindTpl, id: uid, uid, idPessoa: pid, active: isBindingActive, bindingVersion: 1, createdAt: now - 20000, updatedAt: now - 10000 };
    docs['portalUsers/' + uid] = { schemaVersion: 'portal-binding-v11', uid, idPessoa: pid, active: isBindingActive, bindingVersion: 1, sourceRevision: 1, policyVersion: 1, technicalAccount: false };
    docs['memberAggregateHeads/' + pid] = { ...headTpl, id: pid, kind: 'PERSON', revision: 1, paths: ['memberIdentities/' + pid, lPath, privPath, cpfPath, ...(state === 'DESLIGADO' ? ['memberEvents/EV_' + pid] : [])] };
    const tmpDom = createDomain(raw => {
      const q = JSON.parse(raw);
      return JSON.stringify(q.kind === 'get' && docs[q.path] !== undefined ? encode(docs[q.path]) : null);
    });
    const derivedState = JSON.parse(tmpDom.run('(x)=>{const get=p=>{const v=JSON.parse(__io(JSON.stringify({kind:"get",path:p})));return v===null?undefined:f4Firestore_().decode(v);};const M=f4MemberModel_(true,get("memberAuthorityControl/MEMBERS"));const h=get("memberAggregateHeads/"+x.pid),d={};for(const p of h.paths)d[p]=get(p);return f4Firestore_().encode(M.derive(d,x.pid,1,x.now).state);}', { pid, now }));
    docs['memberCurrentStates/' + pid] = { ...decode(derivedState), technicalAccount: false };
  }

  addPerson('PES_EF', 'UID_EF', 'MEMBRO_EFETIVO', { phoneStatus: 'HISTORICAL_UNCONFIRMED', optionalCommunications: false });
  addPerson('PES_ING', 'UID_ING', 'MEMBRO_INGRESSANTE', { phoneStatus: 'CONFIRMED', optionalCommunications: true });
  addPerson('PES_EG', 'UID_EG', 'EGRESSO', { phoneStatus: 'HISTORICAL_UNCONFIRMED', optionalCommunications: true });
  addPerson('PES_DESL', 'UID_DESL', 'DESLIGADO', { phoneStatus: 'CONFIRMED' });
  addPerson('PES_REV', 'UID_REV', 'MEMBRO_EFETIVO', { bindingActive: false });

  // Historical onboarding enrollment for PES_EF with imageManifestation GRANTED
  const enrId = 'e'.repeat(32);
  docs['memberEnrollments/' + enrId] = {
    schemaVersion: 'member-enrollment-v1',
    id: enrId,
    personId: 'PES_EF',
    status: 'COMPLETED',
    createdBy: 'UID_ADMIN_THIRD_PARTY',
    createdAt: now - 5000000,
    respondedAt: now - 4000000,
    completedAt: now - 3000000,
    approval: { approvedBy: 'UID_PRES_THIRD_PARTY', recognizedEffects: { approvedBy: 'UID_PRES_THIRD_PARTY' } },
    review: { actorUid: 'UID_RH_THIRD_PARTY', note: 'Nota interna confidencial de revisao' },
    imageManifestation: {
      schemaVersion: 'member-image-manifestation-v1',
      personId: 'PES_EF',
      enrollmentId: enrId,
      uid: 'UID_EF',
      at: now - 4000000,
      state: 'GRANTED',
      termVersion: '2026.1',
      text: 'Autorizacao facultativa de imagem institucional.',
      purpose: 'Uso facultativo de imagem em materiais do GEAPA.',
      previousHash: '0'.repeat(64)
    }
  };

  // Directory preferences for PES_EF (v1) and PES_ING (v2)
  const dirKeyEf = sha(JSON.stringify({ kind: 'member-directory-public-key-v1', idPessoa: 'PES_EF' })).slice(0, 32);
  docs['memberDirectoryPreferences/PES_EF'] = {
    schemaVersion: 'member-directory-preferences-v1',
    revision: 1,
    publicKey: dirKeyEf,
    hidden: false,
    photoUrl: 'https://example.invalid/photos/PES_EF.jpg',
    photoRevoked: false
  };
  docs['publicMemberDirectory/' + dirKeyEf] = {
    schemaVersion: 'public-member-directory-v1',
    displayName: 'Titular PES_EF',
    photoUrl: 'https://example.invalid/photos/PES_EF.jpg',
    category: 'MEMBRO',
    functions: []
  };
  docs['memberDirectoryProofs/' + dirKeyEf] = {
    schemaVersion: 'member-directory-proof-v1',
    idPessoa: 'PES_EF'
  };
  docs['publicMemberDirectoryIndex/current'] = {
    schemaVersion: 'public-member-directory-index-v1',
    keys: [dirKeyEf]
  };

  const dirKeyIng = sha(JSON.stringify({ kind: 'member-directory-public-key-v1', idPessoa: 'PES_ING' })).slice(0, 32);
  docs['memberDirectoryPreferences/PES_ING'] = {
    schemaVersion: 'member-team-preferences-v2',
    revision: 2,
    publicKey: dirKeyIng,
    hidden: false,
    photoUrl: 'https://example.invalid/photos/PES_ING.jpg',
    photoRevoked: false,
    approvalRef: 'APPR_V2_INTERNAL',
    approvedCategories: ['MEMBER'],
    biography: 'Pesquisa em agricultura digital',
    links: [{ label: 'Lattes', url: 'https://lattes.cnpq.br/00000000' }]
  };

  // Two independent presentations for PES_EF + one presentation for PES_EG
  const cycleRef = { kind: 'cycle', id: 'CYC_2026_1' };
  docs['presentationCycles/CYC_2026_1'] = { id: 'CYC_2026_1', cycleLabel: '2026/1', status: 'OPEN', revision: 1 };
  for (const [idx, pid, presId, subId, pubActive] of [
    [1, 'PES_EF', 'APR_EF_1', 'SUB_EF_1', true],
    [2, 'PES_EF', 'APR_EF_2', 'SUB_EF_2', true],
    [3, 'PES_EG', 'APR_EG_1', 'SUB_EG_1', true]
  ]) {
    const unitId = 'UNIT_' + idx;
    const reqId = 'REQ_' + idx;
    const presRef = { kind: 'presentation', id: presId };
    docs['presentationUnitHeads/' + unitId] = {
      id: unitId,
      personRef: { kind: 'person', id: pid },
      cycleRef,
      presentationRef: presRef,
      revision: 1
    };
    docs['canonicalPresentations/' + presId] = {
      id: presId,
      personRef: { kind: 'person', id: pid },
      cycleRef,
      unitRef: { kind: 'unit', id: unitId },
      title: 'Seminario ' + presId,
      materialRequirementRef: { kind: 'requirement', id: reqId },
      revision: 1
    };
    docs['presentationMaterialRequirements/' + reqId] = {
      id: reqId,
      presentationRef: presRef,
      personRef: { kind: 'person', id: pid },
      cycleRef,
      currentSubmissionRef: { kind: 'submission', id: subId },
      revision: 1
    };
    docs['presentationMaterialSubmissions/' + subId] = {
      id: subId,
      presentationRef: presRef,
      personRef: { kind: 'person', id: pid },
      cycleRef,
      submittedAt: now - 200000,
      notes: 'Material enviado',
      publicAvailabilityAuthorization: {
        authorized: true,
        meaning: 'PUBLIC_MATERIAL_AVAILABILITY_GRANTED',
        instrumentId: 'DOC_PA',
        versionId: 'VER_PA_1',
        versionBindingKey: 'BIND_PA_1',
        versionNumber: '1.0',
        purposeId: 'PRESENTATION_MATERIAL_PUBLIC_AVAILABILITY',
        recordedAt: now - 200000
      }
    };
    if (pubActive) {
      docs['publicPresentationMaterials/' + presId] = { id: presId, url: 'https://example.invalid/public/' + presId + '.pdf', authorized: true };
      docs['publicPresentations/' + presId] = {
        publicId: presId,
        schemaVersion: 1,
        published: true,
        sanitized: true,
        cycleId: 'CYC_2026_1',
        title: 'Seminario ' + presId,
        civilDate: '2026-08-10',
        approvedFormat: 'ORDINARY',
        authorizedAxis: 'AXIS_1',
        authorizedAxisLabel: 'Agricultura de Precisao',
        permittedDisplay: 'PUBLIC',
        materialPubliclyAvailable: true,
        materialUrl: 'https://example.invalid/public/' + presId + '.pdf',
        revision: 1
      };
    }
  }
  docs['presentationMemberViews/PES_EF'] = { state: 'READY', viewEpoch: 4, personId: 'PES_EF' };
  docs['portalReaderResourceFences/activities'] = { schemaVersion: 'portal-resource-fence-v1', id: 'activities', revision: 7, updatedAt: ts(now - 5000) };
  docs['portalReaderViews/UID_EF/items/self'] = { schemaVersion: 'portal-reader-view-v1', viewId: 'self', data: { stale: true } };

  // Activity attendance + justification with internalReason + decidedBy (must NEVER leak in export!)
  docs['canonicalActivities/ACT_1'] = { id: 'ACT_1', title: 'Reuniao Ordinaria 01', civilDate: '2026-05-10' };
  docs['activityAttendance/ATT_EF_1'] = {
    id: 'ATT_EF_1',
    ownerPersonRef: 'PES_EF',
    personRef: { kind: 'person', id: 'PES_EF' },
    activityRef: { kind: 'activity', id: 'ACT_1' },
    status: 'JUSTIFIED_ABSENCE',
    modality: 'REGULAR',
    recordedBy: 'UID_DIRECTOR_SECRET',
    lastJustificationRef: { kind: 'justification', id: 'JUST_EF_1' }
  };
  docs['activityJustifications/JUST_EF_1'] = {
    id: 'JUST_EF_1',
    ownerPersonRef: 'PES_EF',
    personRef: { kind: 'person', id: 'PES_EF' },
    attendanceRef: { kind: 'attendance', id: 'ATT_EF_1' },
    activityRef: { kind: 'activity', id: 'ACT_1' },
    state: 'APPROVED',
    reason: 'Compromisso academico comprovado',
    reasonCode: 'ACADEMICO',
    internalReason: 'SEGREDO_DA_DIRETORIA_NAO_EXPORTAR',
    decidedBy: 'PES_ADMIN_TERCEIRO',
    proofArtifactRef: { kind: 'artifact', id: 'ART_SECRET_999' },
    decisionReason: 'Abono deferido conforme norma vigente',
    submittedAt: now - 100000,
    decidedAt: now - 50000,
    late: false
  };

  docs['portalReaderControl/current'] = { schemaVersion: 'portal-reader-control-v1', enabled: true, operationalWrites: true, generation: 1, startsAt: now - 86400000, expiresAt: now + 30 * 86400000 };
  docs['projectionRecoveryControl/current'] = {
    schemaVersion: 'activity-projection-recovery-v1',
    projectId: PROJECT,
    namespace: '',
    executor: EXECUTOR,
    enabled: true,
    mode: 'DEV_READERS_OPERATIONAL',
    selfMembersEnabled: true,
    revision: 1,
    epoch: 1,
    readModelCommands: ['ACTIVITY_SAVE'],
    actorUids: ['UID_EF', 'UID_ING', 'UID_EG'],
    policyIds: [],
    browserEnabled: true,
    startsAt: now - 86400000,
    expiresAt: now + 30 * 86400000,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] },
    specializedReaders: { enabled: true, actorUids: ['UID_EF', 'UID_ING', 'UID_EG'], routes: ['/members/own'] }
  };
  docs['memberPrivacyControl/current'] = {
    schemaVersion: 'member-privacy-control-v1',
    projectId: PROJECT,
    executor: EXECUTOR,
    enabled: opts.privacyEnabled !== false,
    browserEnabled: true,
    appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
  };

  return { docs, now, ts, dirKeyEf, dirKeyIng, enrId };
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
      where(field, op, value) { return makeQuery(collection, [...wheres, { field, op, value }], limitVal, startAfterPath); },
      orderBy() { return makeQuery(collection, wheres, limitVal, startAfterPath); },
      startAfter(cursor) { return makeQuery(collection, wheres, limitVal, cursor?.ref?.path || cursor?.path || (typeof cursor === 'string' ? `${collection}/${cursor}` : null)); },
      limit(n) { return makeQuery(collection, wheres, n, startAfterPath); },
      async get() {
        const prefix = collection + '/';
        const matched = Object.entries(docs)
          .filter(([k]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/'))
          .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
          .filter(([k, v]) => v && filterMatch(v, wheres) && (!startAfterPath || k > startAfterPath))
          .slice(0, limitVal)
          .map(([k, v]) => ({
            id: k.slice(prefix.length),
            ref: { path: k },
            data: () => cloneDoc(v),
            updateTime: Timestamp.fromMillis(1000)
          }));
        return { docs: matched, size: matched.length, empty: matched.length === 0 };
      }
    };
  }
  return {
    projectId: DEMO,
    collection: col => makeQuery(col),
    doc: path => ({
      path,
      async get() {
        const v = docs[path];
        return { exists: !!v, ref: { path }, data: () => cloneDoc(v), updateTime: Timestamp.fromMillis(1000) };
      }
    }),
    async getAll(...refs) {
      return Promise.all(refs.map(r => r.get()));
    },
    async runTransaction(fn) {
      const staged = new Map();
      const deleted = new Set();
      const tx = {
        get: async target => {
          if (target?.path) {
            if (deleted.has(target.path)) return { exists: false, ref: target, data: () => undefined, updateTime: Timestamp.fromMillis(1000) };
            const val = staged.has(target.path) ? staged.get(target.path) : docs[target.path];
            return { exists: !!val, ref: target, data: () => cloneDoc(val), updateTime: Timestamp.fromMillis(1000) };
          }
          return target.get();
        },
        getAll: async (...refs) => Promise.all(refs.map(r => tx.get(r))),
        set: (ref, data) => { deleted.delete(ref.path); staged.set(ref.path, cloneDoc(data)); },
        update: (ref, data) => { deleted.delete(ref.path); staged.set(ref.path, cloneDoc({ ...(docs[ref.path] || {}), ...data })); },
        delete: ref => { staged.delete(ref.path); deleted.add(ref.path); }
      };
      const out = await fn(tx);
      for (const p of deleted) delete docs[p];
      for (const [p, v] of staged) docs[p] = v;
      return out;
    }
  };
}

const makeAuth = uid => ({
  verifyIdToken: async () => {
    const t = Math.floor(Date.now() / 1000);
    return { uid, sub: uid, aud: DEMO, iss: 'https://securetoken.google.com/' + DEMO, exp: t + 3600, iat: t - 10, auth_time: t - 10 };
  }
});
const appCheck = { verifyToken: async () => ({ appId: 'SYN_APP' }) };

async function callPrivacy(db, uid, action, request, now) {
  return handlePrivacySelf({
    db,
    auth: makeAuth(uid),
    appCheck,
    token: 'syn-token',
    appCheckToken: 'syn-appcheck',
    origin: ORIGIN,
    body: { action, request },
    hooks: { clock: () => now }
  });
}

test('3D.3-00: SELF authorization, DESLIGADO / revoked binding rejection, and ESSENTIAL_SELF gate preservation', async () => {
  const { docs, now } = setupPrivacyFixture();
  const db = makeMemoryDb(docs);

  // Active members and EGRESSO succeed on privacySelfSummary
  const efSummary = await callPrivacy(db, 'UID_EF', 'privacySelfSummary', {}, now);
  a.equal(efSummary.result.schemaVersion, 'member-privacy-self-summary-v1');
  a.equal(efSummary.result.subject.idPessoa, 'PES_EF');

  const ingSummary = await callPrivacy(db, 'UID_ING', 'privacySelfSummary', {}, now);
  a.equal(ingSummary.result.subject.state, 'MEMBRO_INGRESSANTE');

  const egSummary = await callPrivacy(db, 'UID_EG', 'privacySelfSummary', {}, now);
  a.equal(egSummary.result.subject.state, 'EGRESSO');

  // DESLIGADO and revoked binding MUST fail fail-closed (ACCESS_REVOKED or M13_AUTHZ_DENIED)
  await a.rejects(() => callPrivacy(db, 'UID_DESL', 'privacySelfSummary', {}, now), e => ['ACCESS_REVOKED', 'M13_AUTHZ_DENIED'].includes(e.code));
  await a.rejects(() => callPrivacy(db, 'UID_REV', 'privacySelfSummary', {}, now), e => ['ACCESS_REVOKED', 'M13_AUTHZ_DENIED'].includes(e.code));

  // Third-party revocation attempt is strictly rejected (ACCESS_REVOKED)
  await a.rejects(() => callPrivacy(db, 'UID_ING', 'privacySelfPresentationAvailabilityRevoke', {
    operationId: op('third-party-revoke'),
    presentationId: 'APR_EF_1',
    submissionId: 'SUB_EF_1'
  }, now), e => e.code === 'ACCESS_REVOKED');

  // All 5 privacySelf* actions are fast-allowed by ESSENTIAL_SELF gate even with blocking Terms pending
  for (const act of ACTIONS) {
    a.equal(isFastAllowed(act, {}), true, `${act} must stay in ESSENTIAL_SELF ALWAYS_ALLOWED_ACTIONS`);
  }
  const gateRes = await enforceAccessGate({ db, auth: makeAuth('UID_EF'), appCheck, token: 'syn', appCheckToken: 'syn', origin: ORIGIN, body: { action: 'privacySelfExport', request: {} } });
  a.equal(gateRes.allowed, true);

  // Disabling the canonical SELF read policy fails closed for summary & export (enforced via A.authorize / A.recheck)
  const selfPolicyId = docs['memberAuthorityControl/MEMBERS'].selfReadPolicy.policyId;
  docs['memberAuthzPolicies/' + selfPolicyId].active = false;
  await a.rejects(() => callPrivacy(db, 'UID_EF', 'privacySelfSummary', {}, now), e => ['M13_AUTHZ_DENIED', 'ACCESS_REVOKED', 'AUTHORIZATION_DENIED', 'DOMAIN_STATE_INVALID'].includes(e.code));
  await a.rejects(() => callPrivacy(db, 'UID_EF', 'privacySelfExport', {}, now), e => ['M13_AUTHZ_DENIED', 'ACCESS_REVOKED', 'AUTHORIZATION_DENIED', 'DOMAIN_STATE_INVALID'].includes(e.code));

  // Missing memberPrivacyControl/current fails closed with PILOT_DISABLED across all actions (no fallback App Check controls)
  const noAppCheckDocs = { ...setupPrivacyFixture().docs };
  delete noAppCheckDocs['memberPrivacyControl/current'];
  delete noAppCheckDocs['projectionRecoveryControl/current'];
  delete noAppCheckDocs['institutionalNormUpdateControl/current'];
  const noCtrlDb = makeMemoryDb(noAppCheckDocs);
  for (const act of [
    'privacySelfSummary',
    'privacySelfExport',
    'privacySelfPreferenceUpdate',
    'privacySelfImageManifestationRecord',
    'privacySelfPresentationAvailabilityRevoke'
  ]) {
    await a.rejects(() => callPrivacy(noCtrlDb, 'UID_EF', act, {}, now), e => e.code === 'PILOT_DISABLED');
  }
});

test('3D.3-01: self-service directory visibility and photoRevoked update publicMemberDirectory and preserve v2 metadata', async () => {
  const { docs, now, dirKeyEf, dirKeyIng } = setupPrivacyFixture();
  const db = makeMemoryDb(docs);

  // PES_EF revokes photo first while remaining visible
  const r1 = await callPrivacy(db, 'UID_EF', 'privacySelfPreferenceUpdate', {
    operationId: op('dir-photo-revoke'),
    directoryPreferences: { expectedRevision: 1, hidden: false, photoRevoked: true }
  }, now);
  a.equal(r1.result.directoryPreferences.photoRevoked, true);
  a.equal(docs['publicMemberDirectory/' + dirKeyEf].photoUrl, null);
  a.equal(docs['memberDirectoryPreferences/PES_EF'].revision, 2);
  a.equal(docs['portalReaderViews/UID_EF/items/self'], undefined, 'stale self view cache must be invalidated');

  // Stale revision fails cleanly with REVISION_CONFLICT
  await a.rejects(() => callPrivacy(db, 'UID_EF', 'privacySelfPreferenceUpdate', {
    operationId: op('dir-stale'),
    directoryPreferences: { expectedRevision: 1, hidden: true, photoRevoked: true }
  }, now + 100), e => e.code === 'REVISION_CONFLICT');

  // PES_EF hides profile completely -> atomic removal of publicMemberDirectory, proof, and index entry
  const r2 = await callPrivacy(db, 'UID_EF', 'privacySelfPreferenceUpdate', {
    operationId: op('dir-hide'),
    directoryPreferences: { expectedRevision: 2, hidden: true, photoRevoked: true }
  }, now + 200);
  a.equal(r2.result.directoryPreferences.hidden, true);
  a.equal(docs['publicMemberDirectory/' + dirKeyEf], undefined);
  a.equal(docs['memberDirectoryProofs/' + dirKeyEf], undefined);
  a.equal(docs['publicMemberDirectoryIndex/current'].keys.includes(dirKeyEf), false);

  // PES_ING (v2 schema) toggles hidden=true while preserving approvalRef, approvedCategories, biography, links untouched
  const r3 = await callPrivacy(db, 'UID_ING', 'privacySelfPreferenceUpdate', {
    operationId: op('dir-v2-hide'),
    directoryPreferences: { expectedRevision: 2, hidden: true, photoRevoked: true }
  }, now + 300);
  a.equal(r3.result.directoryPreferences.hidden, true);
  a.equal(docs['memberDirectoryPreferences/PES_ING'].schemaVersion, 'member-team-preferences-v2');
  a.equal(docs['memberDirectoryPreferences/PES_ING'].approvalRef, 'APPR_V2_INTERNAL');
  a.deepEqual(docs['memberDirectoryPreferences/PES_ING'].approvedCategories, ['MEMBER']);
  a.equal(docs['memberDirectoryPreferences/PES_ING'].publicKey, dirKeyIng);
});

test('3D.3-02: post-onboarding image authorization reads enrollment record without mutating it, supports revoke and re-grant with idempotency', async () => {
  const { docs, now, enrId } = setupPrivacyFixture();
  const db = makeMemoryDb(docs);

  const s1 = await callPrivacy(db, 'UID_EF', 'privacySelfSummary', {}, now);
  a.equal(s1.result.imageAuthorization.effectiveState, 'GRANTED');
  a.equal(s1.result.imageAuthorization.currentSource, 'ONBOARDING');
  a.equal(s1.result.imageAuthorization.onboardingHistory.length, 1);

  const revOp = op('img-revoke-1');
  const r1 = await callPrivacy(db, 'UID_EF', 'privacySelfImageManifestationRecord', {
    operationId: revOp,
    decision: 'REVOKED',
    expectedRevision: 0
  }, now + 100);
  a.equal(r1.result.decision, 'REVOKED');
  a.equal(r1.result.effectiveState, 'REVOKED');
  // Original enrollment doc stayed untouched!
  a.equal(docs['memberEnrollments/' + enrId].imageManifestation.state, 'GRANTED');

  // Idempotent replay succeeds without throwing conflict
  const replay = await callPrivacy(db, 'UID_EF', 'privacySelfImageManifestationRecord', {
    operationId: revOp,
    decision: 'REVOKED',
    expectedRevision: 0
  }, now + 150);
  a.equal(replay.result.idempotentReplay, true);
  a.equal(replay.result.manifestationId, r1.result.manifestationId);

  // Different decision with same operationId conflicts
  await a.rejects(() => callPrivacy(db, 'UID_EF', 'privacySelfImageManifestationRecord', {
    operationId: revOp,
    decision: 'DECLINED',
    expectedRevision: 0
  }, now + 200), e => e.code === 'OPERATION_CONFLICT');

  // Re-grant works at revision 1
  const r2 = await callPrivacy(db, 'UID_EF', 'privacySelfImageManifestationRecord', {
    operationId: op('img-grant-2'),
    decision: 'GRANTED',
    expectedRevision: 1
  }, now + 300);
  a.equal(r2.result.decision, 'GRANTED');
  a.equal(r2.result.revision, 2);
});

test('3D.3-03: granular publicAvailabilityAuthorization revocation removes public projections/fences WITHOUT affecting independent presentations and reflects in Core domain readers/publication', async () => {
  const { docs, now } = setupPrivacyFixture();
  const db = makeMemoryDb(docs);

  // Revoke only SUB_EF_1 / APR_EF_1
  const rev = await callPrivacy(db, 'UID_EF', 'privacySelfPresentationAvailabilityRevoke', {
    operationId: op('pres-revoke-1'),
    presentationId: 'APR_EF_1',
    submissionId: 'SUB_EF_1',
    reason: 'Revisao de material pelo titular'
  }, now + 100);
  a.equal(rev.result.effectiveStatus, 'REVOKED');
  a.equal(rev.result.effectiveAuthorized, false);
  a.equal(rev.result.projectionsInvalidated.publicMaterialRemoved, true);
  a.equal(rev.result.projectionsInvalidated.publicPresentationUpdated, true);
  a.equal(rev.result.projectionsInvalidated.activitiesFenceBumped, true);
  a.equal(rev.result.projectionsInvalidated.memberViewInvalidated, true);

  // APR_EF_1 public material removed + publicPresentations stripped while APR_EF_2 remains 100% untouched!
  a.equal(docs['publicPresentationMaterials/APR_EF_1'], undefined);
  a.equal(docs['publicPresentations/APR_EF_1'].materialPubliclyAvailable, false);
  a.equal(docs['publicPresentations/APR_EF_1'].materialUrl, undefined);
  a.equal(docs['publicPresentations/APR_EF_1'].title, 'Seminario APR_EF_1');
  a.equal(docs['publicPresentationMaterials/APR_EF_2'].authorized, true);
  a.equal(docs['publicPresentations/APR_EF_2'].materialPubliclyAvailable, true);
  a.equal(docs['portalReaderResourceFences/activities'].revision, 8);
  a.equal(docs['presentationMemberViews/PES_EF'].state, 'INVALIDATED');

  // Verify summary reports APR_EF_1 = REVOKED (canRevoke=false) while APR_EF_2 = AUTHORIZED (canRevoke=true)
  const sAfter = await callPrivacy(db, 'UID_EF', 'privacySelfSummary', {}, now + 200);
  const sub1 = sAfter.result.presentationAuthorizations.find(x => x.submissionId === 'SUB_EF_1');
  const sub2 = sAfter.result.presentationAuthorizations.find(x => x.submissionId === 'SUB_EF_2');
  a.equal(sub1.effectiveStatus, 'REVOKED');
  a.equal(sub1.effectiveAuthorized, false);
  a.equal(sub1.canRevoke, false);
  a.equal(sub2.effectiveStatus, 'AUTHORIZED');
  a.equal(sub2.effectiveAuthorized, true);
  a.equal(sub2.canRevoke, true);

  // Duplicate revocation with NEW operationId must fail INVALID_STATE_TRANSITION
  await a.rejects(() => callPrivacy(db, 'UID_EF', 'privacySelfPresentationAvailabilityRevoke', {
    operationId: op('pres-revoke-dup'),
    presentationId: 'APR_EF_1',
    submissionId: 'SUB_EF_1'
  }, now + 300), e => e.code === 'INVALID_STATE_TRANSITION');

  // Verify downstream Core PUBLICATION_APPROVE (115_act_publication.gs) fails closed for revoked APR_EF_1 and succeeds for unrevoked APR_EF_2
  const pubDom = createDomain(raw => {
    const q = JSON.parse(raw);
    return JSON.stringify(q.kind === 'get' && docs[q.path] !== undefined ? encode(docs[q.path]) : null);
  });
  const pubRun = (presId, reqId, unitId) => JSON.parse(pubDom.run(`(arg)=>{
    const M=f4ActivitiesModel_(),N=M.need;
    const get=p=>{const v=JSON.parse(__io(JSON.stringify({kind:'get',path:p})));return v===null?undefined:f4Firestore_().decode(v);};
    const prBase=get('canonicalPresentations/'+arg.presId);
    const pr={...prBase,finalConfirmationRef:{kind:'flow',id:'FC_'+arg.presId}};
    const store={
      ['presentation:'+arg.presId]:pr,
      ['unit:'+arg.unitId]:{...get('presentationUnitHeads/'+arg.unitId),assignmentRef:{kind:'assignment',id:'AS_1'},thematicRequestRef:{kind:'thematic',id:'TH_1'}},
      ['assignment:AS_1']:{id:'AS_1',status:'CONFIRMED',sessionRef:{kind:'session',id:'SE_1'}},
      ['session:SE_1']:{id:'SE_1',civilDate:'2026-08-10'},
      ['thematic:TH_1']:{id:'TH_1',workflowState:'APPROVED',submittedRevisionRef:{id:'TR_1',number:1}},
      ['flow:FC_'+arg.presId]:{kind:'FINAL_CONFIRMATION',state:'CONFIRMED',presentationRef:{kind:'presentation',id:arg.presId},title:pr.title,thematicRevisionRef:{id:'TR_1',number:1}},
      ['flow:CHK_1']:{kind:'OPERATIONAL_CHECK',state:'APPROVED',basisRevisionVector:[],presentationRef:{kind:'presentation',id:arg.presId}},
      ['policy:PP_1']:{approved:true,active:true,publicScope:'PUBLIC',publicFieldSelection:['title']},
      ['cycle:CYC_2026_1']:get('presentationCycles/CYC_2026_1'),
      ['requirement:'+arg.reqId]:get('presentationMaterialRequirements/'+arg.reqId),
      ['submission:SUB_EF_1']:get('presentationMaterialSubmissions/SUB_EF_1'),
      ['submission:SUB_EF_2']:get('presentationMaterialSubmissions/SUB_EF_2')
    };
    const load=(ref,req,opt)=>{
      const byRef=ref&&ref.kind&&ref.id?store[ref.kind+':'+ref.id]:undefined;
      const d=byRef!==undefined?byRef:get(M.path(ref));
      if(!d&&!opt)N(false,'NOT_FOUND');
      return d;
    };
    const pub=f4ActivitiesPublication_({
      M,N,get,load,now:arg.now,cycleRef:{kind:'cycle',id:'CYC_2026_1'},
      config:()=>({revision:1,parameters:{publicationPolicyRef:{kind:'policy',id:'PP_1'}}}),
      event:(kind,d)=>({id:kind+'_'+arg.presId,kind,...d}),
      set:()=>{},save:()=>{},revision:()=>{},manifest:()=>{},actor:{uid:'UID_BOARD',personId:'PES_BOARD',bindingVersion:1},operationId:'a'.repeat(32),
      p:{
        presentationRefs:[{kind:'presentation',id:arg.presId}],
        publicFieldSelection:['title'],
        operationalCheckRef:{kind:'flow',id:'CHK_1'},
        approvedPublicScope:'PUBLIC',
        materialAuthorizationRef:{kind:'material',id:'MAT_1'}
      }
    });
    return pub.PUBLICATION_APPROVE();
  }`, { presId, reqId, unitId, now: now + 400 }));
  a.throws(() => pubRun('APR_EF_1', 'REQ_1', 'UNIT_1'), e => e.code === 'INVALID_STATE_TRANSITION' && e.reasonCode === 'MATERIAL_PUBLIC_AVAILABILITY_REVOKED');
  const pubOk = pubRun('APR_EF_2', 'REQ_2', 'UNIT_2');
  a.equal(pubOk.snapshotRef.approvedPayload[0].publicId, 'APR_EF_2');

  // Verify 139_act_presentation_compat & 147_act_material_history semantics: REVOKED presentationMaterialAvailabilityStates overrides authorized=true -> false
  const avCheck = JSON.parse(pubDom.run(`()=>{
    const get=p=>{const v=JSON.parse(__io(JSON.stringify({kind:'get',path:p})));return v===null?undefined:f4Firestore_().decode(v);};
    const s1=get('presentationMaterialAvailabilityStates/SUB_EF_1');
    const s2=get('presentationMaterialAvailabilityStates/SUB_EF_2');
    return {revoked1:s1?.status==='REVOKED',effective1:s1?.effectiveAuthorized,revoked2:s2?.status==='REVOKED'};
  }`, null));
  a.equal(avCheck.revoked1, true);
  a.equal(avCheck.effective1, false);
  a.equal(avCheck.revoked2, false);
});

test('3D.3-04: granular optional communications block HISTORICAL_UNCONFIRMED whatsapp and unlock after confirmation', async () => {
  const { docs, now } = setupPrivacyFixture();
  const db = makeMemoryDb(docs);

  // Trying phoneWhatsapp: true while phoneConfirmationStatus === HISTORICAL_UNCONFIRMED fails PHONE_CONFIRMATION_REQUIRED
  await a.rejects(() => callPrivacy(db, 'UID_EF', 'privacySelfPreferenceUpdate', {
    operationId: op('comm-unconfirmed'),
    communicationPreferences: {
      expectedRevision: 0,
      optionalEnabled: true,
      categories: { ACADEMIC_EVENTS: true, OPPORTUNITIES_AND_PARTNERSHIPS: false, INSTITUTIONAL_NEWS: true, ALUMNI_AND_RECOGNITION: false },
      channels: { email: true, portal: true, phoneWhatsapp: true }
    }
  }, now + 100), e => e.code === 'PHONE_CONFIRMATION_REQUIRED');

  // Verify centralized Domain helper also blocks HISTORICAL_UNCONFIRMED
  const d = createDomain(() => { throw Error('NO_IO'); });
  const helperBlocked = JSON.parse(d.run('()=>({phoneOk:f4MemberPrivacySelf_().canUsePhoneForCommunication({phone:"+5566999990001",phoneConfirmationStatus:"HISTORICAL_UNCONFIRMED"}),sendOk:f4MemberPrivacySelf_().canSendOptionalCommunication({optionalCommunications:true,phone:"+5566999990001",phoneConfirmationStatus:"HISTORICAL_UNCONFIRMED"},null,"ACADEMIC_EVENTS","phoneWhatsapp")})', null));
  a.equal(helperBlocked.phoneOk, false);
  a.equal(helperBlocked.sendOk, false);

  // Explicit bound phone confirmation (phone + profile revision) + granular update succeeds and syncs optionalCommunications
  const ok = await callPrivacy(db, 'UID_EF', 'privacySelfPreferenceUpdate', {
    operationId: op('comm-confirm-and-save'),
    confirmPhone: { expectedPhone: '+5566999990001', expectedProfileRevision: 1 },
    communicationPreferences: {
      expectedRevision: 0,
      optionalEnabled: true,
      categories: { ACADEMIC_EVENTS: true, OPPORTUNITIES_AND_PARTNERSHIPS: false, INSTITUTIONAL_NEWS: true, ALUMNI_AND_RECOGNITION: false },
      channels: { email: true, portal: true, phoneWhatsapp: true }
    }
  }, now + 200);
  a.equal(ok.result.phoneConfirmed, true);
  a.equal(ok.result.communicationPreferences.channels.phoneWhatsapp, true);
  a.equal(docs['memberPrivateProfiles/PES_EF'].phoneConfirmationStatus, 'CONFIRMED');
  a.equal(docs['memberPrivateProfiles/PES_EF'].optionalCommunications, true);

  // Legacy m1-memberPrivateProfiles-v1 profile upgrades cleanly to v2 when saving optionalEnabled: false
  const v1Fx = setupPrivacyFixture();
  v1Fx.docs['memberPrivateProfiles/PES_ING'] = {
    schemaVersion: 'm1-memberPrivateProfiles-v1',
    id: 'PES_ING',
    revision: 1,
    origin: 'SEED_IMPORT',
    idPessoa: 'PES_ING',
    contactEmail: 'ing@geapa.org.br',
    academicReference: 'RGA 2026002'
  };
  const v1Res = await callPrivacy(makeMemoryDb(v1Fx.docs), 'UID_ING', 'privacySelfPreferenceUpdate', {
    operationId: op('comm-v1-upgrade'),
    communicationPreferences: {
      expectedRevision: 0,
      optionalEnabled: false,
      categories: { ACADEMIC_EVENTS: false, OPPORTUNITIES_AND_PARTNERSHIPS: false, INSTITUTIONAL_NEWS: false, ALUMNI_AND_RECOGNITION: false },
      channels: { email: false, portal: false, phoneWhatsapp: false }
    }
  }, v1Fx.now + 300);
  a.equal(v1Res.result.ok, true);
  a.equal(v1Fx.docs['memberPrivateProfiles/PES_ING'].schemaVersion, 'm1-memberPrivateProfiles-v2');
  a.equal(v1Fx.docs['memberPrivateProfiles/PES_ING'].optionalCommunications, false);
});

test('3D.3-05 & 3D.3-06: Art. 18 JSON export excludes secrets/third-party internal fields, enforces audit/rate-limit, and EGRESSO accesses SELF own-profile & privacy without active-member commands', async () => {
  const { docs, now } = setupPrivacyFixture();
  const db = makeMemoryDb(docs);

  const exp = await callPrivacy(db, 'UID_EF', 'privacySelfExport', {}, now + 100);
  a.equal(exp.result.schemaVersion, 'member-data-export-v1');
  a.equal(exp.result.officialChannel, 'secretaria.geapaufmt@gmail.com');
  a.equal(exp.result.titular.idPessoa, 'PES_EF');
  a.equal(exp.result.activitiesAndWorkflows.attendance.length, 1);
  a.equal(exp.result.activitiesAndWorkflows.justifications.length, 1);
  a.equal(exp.result.activitiesAndWorkflows.presentations.length, 2);

  // Strict zero-leak check across serialized export JSON
  const json = JSON.stringify(exp.result);
  for (const forbidden of [
    'SEGREDO_DA_DIRETORIA_NAO_EXPORTAR',
    'Nota interna confidencial de revisao',
    'UID_ADMIN_THIRD_PARTY',
    'UID_PRES_THIRD_PARTY',
    'UID_RH_THIRD_PARTY',
    'UID_DIRECTOR_SECRET',
    'PES_ADMIN_TERCEIRO',
    'ART_SECRET_999',
    'UID_EF'
  ]) {
    a.equal(json.includes(forbidden), false, `Forbidden internal/third-party string leaked in export: ${forbidden}`);
  }

  // EGRESSO domain SELF profile view is readable via f4MemberOwnReader_ with editableFields=[], while MEMBERS_SELF_UPDATE & ACT remain denied
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] === undefined ? null : encode(docs[x.path]));
    return 'null';
  });
  const ownProfileEg = JSON.parse(domain.run('(now)=>f4MemberOwnReader_().read(p=>{const v=JSON.parse(__io(JSON.stringify({kind:"get",path:p})));return v===null?undefined:f4Firestore_().decode(v);},{uid:"UID_EG",expiresAt:now+60000},{view:"profile"},now)', now));
  a.equal(ownProfileEg.data.schemaVersion, 'safe-own-profile-v2');
  a.equal(ownProfileEg.data.idPessoa, 'PES_EG');
  a.deepEqual(ownProfileEg.data.profileDetails.editableFields, [], 'EGRESSO must have zero active-member profile editableFields');

  // EGRESSO revoking their own presentation availability via Privacy Center works cleanly
  const revEg = await callPrivacy(db, 'UID_EG', 'privacySelfPresentationAvailabilityRevoke', {
    operationId: op('eg-pres-revoke'),
    presentationId: 'APR_EG_1',
    submissionId: 'SUB_EG_1'
  }, now + 300);
  a.equal(revEg.result.effectiveStatus, 'REVOKED');
  a.equal(docs['publicPresentationMaterials/APR_EG_1'], undefined);

  // EGRESSO MUST still be denied active-member MEMBERS_SELF_UPDATE and MEMBERS_VOLUNTARY_REQUEST in Core f4MemberAuthz_
  a.throws(() => domain.run('(now)=>{const get=p=>{const v=JSON.parse(__io(JSON.stringify({kind:"get",path:p})));return v===null?undefined:f4Firestore_().decode(v);};const F=f4Firestore_();return f4MemberAuthz_().authorize(get,{schemaVersion:"member-authz-request-v13",uid:"UID_EG",kind:"SELF",capability:"MEMBERS_SELF_UPDATE",sourceId:"POL_SELF_UPDATE",functionId:null,actorScope:null,expected:{authorityEpoch:1,policyEpoch:1,readAuthzEpoch:1,subjectEpoch:1,bindingVersion:1,personRevision:1,authorizationRevision:1},tokenExpiresAt:F.Timestamp.fromMillis(now+60000),admissionExpiresAt:F.Timestamp.fromMillis(now+60000),target:{personId:"PES_EG",scopeKey:null,boardId:null,roleKey:null,resources:["memberPrivateProfiles/PES_EG"],caseId:null,purpose:null,fieldMask:["nickname"],linkId:null,effect:null,effectiveDate:null},evidenceRefs:[]},now);}', now), /Error/);
  a.throws(() => domain.run('(now)=>{const get=p=>{const v=JSON.parse(__io(JSON.stringify({kind:"get",path:p})));return v===null?undefined:f4Firestore_().decode(v);};const F=f4Firestore_();return f4MemberAuthz_().authorize(get,{schemaVersion:"member-authz-request-v13",uid:"UID_EG",kind:"SELF",capability:"MEMBERS_VOLUNTARY_REQUEST",sourceId:"POL_SELF_UPDATE",functionId:null,actorScope:null,expected:{authorityEpoch:1,policyEpoch:1,readAuthzEpoch:1,subjectEpoch:1,bindingVersion:1,personRevision:1,authorizationRevision:1},tokenExpiresAt:F.Timestamp.fromMillis(now+60000),admissionExpiresAt:F.Timestamp.fromMillis(now+60000),target:{personId:"PES_EG",scopeKey:null,boardId:null,roleKey:null,resources:[],caseId:null,purpose:null,fieldMask:[],linkId:null,effect:null,effectiveDate:null},evidenceRefs:[]},now);}', now), /Error/);

  // 11th privacySelfExport within 10m window fails closed with RATE_LIMIT_EXCEEDED
  for (let i = 2; i <= 10; i++) {
    await callPrivacy(db, 'UID_EF', 'privacySelfExport', {}, now + 100 + i);
  }
  await a.rejects(() => callPrivacy(db, 'UID_EF', 'privacySelfExport', {}, now + 120), e => e.code === 'RATE_LIMIT_EXCEEDED');
});

test('3D.3-R: single communication authority, bound phone confirmation, v2 directory restore, multi-submission revocation, fail-closed control & export allowlist', async () => {
  const { docs, now, dirKeyEf } = setupPrivacyFixture();
  const db = makeMemoryDb(docs);

  // 1. Fail closed when memberPrivacyControl/current has enabled: false or browserEnabled: false or missing appIds
  const disabledDocs = { ...setupPrivacyFixture().docs };
  disabledDocs['memberPrivacyControl/current'] = { ...disabledDocs['memberPrivacyControl/current'], enabled: false };
  await a.rejects(() => callPrivacy(makeMemoryDb(disabledDocs), 'UID_EF', 'privacySelfSummary', {}, now), e => e.code === 'PILOT_DISABLED');
  const noBrowserDocs = { ...setupPrivacyFixture().docs };
  noBrowserDocs['memberPrivacyControl/current'] = { ...noBrowserDocs['memberPrivacyControl/current'], browserEnabled: false };
  await a.rejects(() => callPrivacy(makeMemoryDb(noBrowserDocs), 'UID_EF', 'privacySelfSummary', {}, now), e => e.code === 'PILOT_DISABLED');
  const badAppIdsDocs = { ...setupPrivacyFixture().docs };
  badAppIdsDocs['memberPrivacyControl/current'] = { ...badAppIdsDocs['memberPrivacyControl/current'], appCheck: { mode: 'REQUIRED', appIds: [] } };
  await a.rejects(() => callPrivacy(makeMemoryDb(badAppIdsDocs), 'UID_EF', 'privacySelfSummary', {}, now), e => e.code === 'PILOT_DISABLED');
  const mismatchAppIdDocs = { ...setupPrivacyFixture().docs };
  mismatchAppIdDocs['memberPrivacyControl/current'] = { ...mismatchAppIdDocs['memberPrivacyControl/current'], appCheck: { mode: 'REQUIRED', appIds: ['OTHER_APP_ONLY'] } };
  await a.rejects(() => callPrivacy(makeMemoryDb(mismatchAppIdDocs), 'UID_EF', 'privacySelfSummary', {}, now), e => ['APP_CHECK_INVALID', 'APP_CHECK_REQUIRED'].includes(e.code));

  // 2. Bound confirmPhone validations (reject boolean, stale revision, mismatched phone)
  await a.rejects(() => callPrivacy(db, 'UID_EF', 'privacySelfPreferenceUpdate', {
    operationId: op('bad-bool-confirm'),
    confirmPhone: true
  }, now + 10), e => e.code === 'COMMAND_PAYLOAD_INVALID');
  await a.rejects(() => callPrivacy(db, 'UID_EF', 'privacySelfPreferenceUpdate', {
    operationId: op('bad-rev-confirm'),
    confirmPhone: { expectedPhone: '+5566999990001', expectedProfileRevision: 99 }
  }, now + 11), e => e.code === 'REVISION_CONFLICT');
  await a.rejects(() => callPrivacy(db, 'UID_EF', 'privacySelfPreferenceUpdate', {
    operationId: op('bad-phone-confirm'),
    confirmPhone: { expectedPhone: '+5566999999999', expectedProfileRevision: 1 }
  }, now + 12), e => e.code === 'REVISION_CONFLICT');

  // 3. Domain syncCommunicationPreferences & resolveImageAuthorizationState + 104/116 agreement
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] === undefined ? null : encode(docs[x.path]));
    return 'null';
  });
  const syncRes = JSON.parse(domain.run('(now)=>f4MemberPrivacySelf_().syncCommunicationPreferences({schemaVersion:"member-communication-preferences-v1",id:"PES_EF",personId:"PES_EF",revision:1,optionalEnabled:true,categories:{ACADEMIC_EVENTS:true,OPPORTUNITIES_AND_PARTNERSHIPS:true,INSTITUTIONAL_NEWS:true,ALUMNI_AND_RECOGNITION:true},channels:{email:true,portal:true,phoneWhatsapp:true}},{schemaVersion:"m1-memberPrivateProfiles-v2",id:"PES_EF",idPessoa:"PES_EF",revision:2,phone:"+5566999990001",phoneConfirmationStatus:"CONFIRMED",optionalCommunications:false},now,"PES_EF",{optionalChanged:true})', now));
  a.equal(syncRes.optionalEnabled, false);
  a.equal(syncRes.channels.email, false);
  a.equal(syncRes.channels.phoneWhatsapp, false);
  a.equal(syncRes.categories.ACADEMIC_EVENTS, false);
  a.equal(syncRes.revision, 2);

  // Admin resetting phone clears confirmation and forces phoneWhatsapp false on sync
  const adminResetSync = JSON.parse(domain.run('(now)=>f4MemberPrivacySelf_().syncCommunicationPreferences({schemaVersion:"member-communication-preferences-v1",id:"PES_EF",personId:"PES_EF",revision:2,optionalEnabled:true,categories:{ACADEMIC_EVENTS:true},channels:{email:true,portal:true,phoneWhatsapp:true}},{schemaVersion:"m1-memberPrivateProfiles-v2",id:"PES_EF",idPessoa:"PES_EF",revision:3,phone:"+5566988887777",phoneConfirmationStatus:"HISTORICAL_UNCONFIRMED",optionalCommunications:true},now,"PES_EF",{phoneChanged:true})', now));
  a.equal(adminResetSync.channels.phoneWhatsapp, false);
  a.equal(adminResetSync.optionalEnabled, true);

  // Agreement check: when optionalEnabled=false is synced via syncCommunicationPreferences and stored,
  // f4MemberProfileContract_, resolveEffectiveCommunicationState, and canSendOptionalCommunication ALL report false
  docs['memberCommunicationPreferences/PES_EF'] = syncRes;
  docs['memberPrivateProfiles/PES_EF'].optionalCommunications = false;
  const effAfterSync = JSON.parse(domain.run('(now)=>{const get=p=>{const v=JSON.parse(__io(JSON.stringify({kind:"get",path:p})));return v===null?undefined:f4Firestore_().decode(v);};const priv=get("memberPrivateProfiles/PES_EF");const comm=get("memberCommunicationPreferences/PES_EF");const ident=get("memberIdentities/PES_EF");const d={"memberIdentities/PES_EF":ident,"memberPrivateProfiles/PES_EF":priv};const eff=f4MemberPrivacySelf_().resolveEffectiveCommunicationState(priv,comm);const can=f4MemberPrivacySelf_().canSendOptionalCommunication(priv,comm,"ACADEMIC_EVENTS","email");const detail=f4MemberProfileContract_().detail(d,"PES_EF",get);return {eff,can,detailOpt:detail.fields.optionalCommunications};}', now));
  a.equal(effAfterSync.eff.optionalEnabled, false);
  a.equal(effAfterSync.can, false);
  a.equal(effAfterSync.detailOpt, false);

  const enrIds = Object.keys(docs).filter(k => k.startsWith('memberEnrollments/') && docs[k].personId === 'PES_EF').map(k => docs[k].id);
  const imgAuth = JSON.parse(domain.run('(inp)=>{const get=p=>{const v=JSON.parse(__io(JSON.stringify({kind:"get",path:p})));return v===null?undefined:f4Firestore_().decode(v);};return f4MemberPrivacySelf_().resolveImageAuthorizationState(get,"PES_EF",inp.enrIds);}', { enrIds }));
  a.equal(imgAuth.effectiveState, 'GRANTED');
  a.equal(imgAuth.canRevoke, true);

  // 4. member-team-preferences-v2 hide + re-show + photo revoke/restore preserve approvalRef, approvedCategories, biography & links
  docs['memberDirectoryPreferences/PES_EF'] = {
    schemaVersion: 'member-team-preferences-v2',
    revision: 1,
    publicKey: dirKeyEf,
    hidden: false,
    photoUrl: 'https://cdn.example.org/ef.jpg',
    photoRevoked: false,
    approvalRef: 'APROV_TEAM_01',
    approvedCategories: ['MEMBER'],
    biography: 'Pesquisa em pastagens.',
    links: [{ label: 'Lattes', url: 'https://lattes.cnpq.br/123456' }]
  };
  const v2Hide = await callPrivacy(db, 'UID_EF', 'privacySelfPreferenceUpdate', {
    operationId: op('v2-hide'),
    directoryPreferences: { expectedRevision: 1, hidden: true, photoRevoked: true }
  }, now + 50);
  a.equal(v2Hide.result.directoryPreferences.hidden, true);
  a.equal(docs['publicMemberDirectory/' + dirKeyEf], undefined);
  a.equal(docs['memberDirectoryPreferences/PES_EF'].approvalRef, 'APROV_TEAM_01');
  a.deepEqual(docs['memberDirectoryPreferences/PES_EF'].approvedCategories, ['MEMBER']);
  a.equal(docs['memberDirectoryPreferences/PES_EF'].biography, 'Pesquisa em pastagens.');

  const v2Show = await callPrivacy(db, 'UID_EF', 'privacySelfPreferenceUpdate', {
    operationId: op('v2-show'),
    directoryPreferences: { expectedRevision: 2, hidden: false, photoRevoked: false }
  }, now + 60);
  a.equal(v2Show.result.directoryPreferences.hidden, false);
  a.equal(docs['publicMemberDirectory/' + dirKeyEf].photoUrl, 'https://cdn.example.org/ef.jpg');
  a.equal(docs['memberDirectoryPreferences/PES_EF'].approvalRef, 'APROV_TEAM_01');
  a.deepEqual(docs['memberDirectoryPreferences/PES_EF'].approvedCategories, ['MEMBER']);

  // 5. Presentation multi-submission & projection rebuild preservation
  docs['presentationMaterialSubmissions/SUB_EF_PUBLISHED_OLD'] = {
    id: 'SUB_EF_PUBLISHED_OLD',
    presentationRef: { kind: 'presentation', id: 'APR_EF_1' },
    personRef: { kind: 'person', id: 'PES_EF' },
    cycleRef: { kind: 'cycle', id: 'CYC_2026_1' },
    submittedAt: now - 300000,
    notes: 'Submissao publicada anteriormente',
    publicAvailabilityAuthorization: {
      authorized: true,
      meaning: 'PUBLIC_MATERIAL_AVAILABILITY_GRANTED',
      instrumentId: 'DOC_PA',
      versionId: 'VER_PA_1',
      versionBindingKey: 'BIND_PA_1',
      versionNumber: '1.0',
      purposeId: 'PRESENTATION_MATERIAL_PUBLIC_AVAILABILITY',
      recordedAt: now - 300000
    }
  };
  docs['publicPresentationMaterials/APR_EF_1'].submissionId = 'SUB_EF_PUBLISHED_OLD';
  docs['publicPresentations/APR_EF_1'].submissionId = 'SUB_EF_PUBLISHED_OLD';
  const sumBeforeRev = await callPrivacy(db, 'UID_EF', 'privacySelfSummary', {}, now + 65);
  const subOldItem = sumBeforeRev.result.presentationAuthorizations.find(x => x.submissionId === 'SUB_EF_PUBLISHED_OLD');
  a.ok(subOldItem);
  a.equal(subOldItem.isPublishedSubmission, true);
  a.equal(subOldItem.isCurrentSubmission, false);

  const revSub1 = await callPrivacy(db, 'UID_EF', 'privacySelfPresentationAvailabilityRevoke', {
    operationId: op('rev-apr1-published-old'),
    presentationId: 'APR_EF_1',
    submissionId: 'SUB_EF_PUBLISHED_OLD'
  }, now + 70);
  a.equal(revSub1.result.effectiveStatus, 'REVOKED');
  a.equal(docs['publicPresentationMaterials/APR_EF_1'], undefined);
  a.equal(docs['publicPresentations/APR_EF_1'].materialUrl ?? null, null);
  a.equal(docs['publicPresentations/APR_EF_1'].materialPubliclyAvailable, false);
  a.equal(docs['publicPresentationMaterials/APR_EF_2'].authorized, true, 'Independent presentation material must stay active');
  a.equal(docs['publicPresentations/APR_EF_2'].materialPubliclyAvailable, true, 'Independent public presentation must stay active');

  // 6. Export allowlist, canonical profileCorrections projection & indirect ownership verification
  const corrId = op('corr-canon-1');
  docs['memberProfileCorrectionIndexes/PES_EF'] = {
    schemaVersion: 'member-profile-corrections-index-v1',
    id: 'PES_EF',
    revision: 1,
    requestIds: [corrId],
    activeByField: {}
  };
  docs['memberProfileCorrections/' + corrId] = {
    schemaVersion: 'member-profile-correction-v1',
    id: corrId,
    personId: 'PES_EF',
    revision: 2,
    field: 'courseId',
    previousValue: 'AGRONOMIA_ANTIGO',
    proposedValue: 'CRS_AGRO',
    baseValueHash: sha('AGRONOMIA_ANTIGO'),
    status: 'APLICADA',
    createdAt: now - 50000,
    updatedAt: now - 40000,
    history: [
      { operationId: op('corr-sub'), actorUid: 'UID_EF', action: 'SUBMIT', at: now - 50000, reason: 'Curso atualizado' },
      { operationId: op('corr-app'), actorUid: 'UID_ADMIN_THIRD_PARTY', action: 'APPLY', at: now - 40000, reason: 'Deferido pela Secretaria' }
    ]
  };
  docs['activityJustifications/JUST_OTHER'] = {
    schemaVersion: 'activity-justification-v1',
    id: 'JUST_OTHER',
    ownerPersonRef: 'PES_OUTRO',
    reason: 'SEGREDO_TERCEIRO_JUSTIFICATIVA',
    state: 'APPROVED'
  };
  docs['activityJustifications/JUST_EF_1'].unallowedLeakProp = 'LEAK_TEST_SHOULD_NOT_EXPORT';
  docs['memberCommunicationPreferences/PES_EF'].extraSecret = 'LEAK_COMM_SECRET';
  docs['activityAttendance/ATT_EF_1'].pendingJustificationRef = { kind: 'justification', id: 'JUST_OTHER' };
  const expChecked = await callPrivacy(db, 'UID_EF', 'privacySelfExport', {}, now + 80);
  const expJson = JSON.stringify(expChecked.result);
  a.equal(expJson.includes('LEAK_TEST_SHOULD_NOT_EXPORT'), false);
  a.equal(expJson.includes('LEAK_COMM_SECRET'), false);
  a.equal(expJson.includes('SEGREDO_TERCEIRO_JUSTIFICATIVA'), false);
  a.equal(expChecked.result.activitiesAndWorkflows.profileCorrections.length, 1);
  const corrExp = expChecked.result.activitiesAndWorkflows.profileCorrections[0];
  a.equal(corrExp.previousValue, 'AGRONOMIA_ANTIGO');
  a.equal(corrExp.proposedValue, 'CRS_AGRO');
  a.equal(corrExp.history.length, 2);
  a.equal(corrExp.history[1].action, 'APPLY');
  a.equal(corrExp.history[1].reason, 'Deferido pela Secretaria');
  a.equal(Object.hasOwn(corrExp.history[1], 'actorUid'), false);
  a.equal(expChecked.result.activitiesAndWorkflows.justifications.length, 1);
  a.ok(expChecked.result.coverageAndLimitations.omittedUnownedCount >= 1);
  a.equal(typeof expChecked.result.coverageAndLimitations.truncated.attendance, 'boolean');

  // 7. v2 directory approvedCategories=['MEMBER'] preserves category='MEMBRO' and omits DIRETORIA roles even for current director
  const seedDocs = require('./fixtures.cjs').seed().docs;
  for (const [k, v] of Object.entries(seedDocs)) {
    if (k.startsWith('memberRoleCatalog/')) docs[k] = decode({ mapValue: v });
  }
  const tplFn = decode({ mapValue: seedDocs['memberFunctions/VIG-001'] });
  docs['memberFunctions/FN_EF_DIR'] = { ...tplFn, id: 'FN_EF_DIR', idPessoa: 'PES_EF', idVinculo: 'V_PES_EF', startDate: '2026-01-01', endDatePlanned: '2027-12-31', endDateReal: null };
  docs['memberAggregateHeads/PES_EF'].paths = [...docs['memberAggregateHeads/PES_EF'].paths, 'memberFunctions/FN_EF_DIR'];
  const v2DirMemberOnly = await callPrivacy(db, 'UID_EF', 'privacySelfPreferenceUpdate', {
    operationId: op('v2-dir-member-only'),
    directoryPreferences: { expectedRevision: 3, hidden: false, photoRevoked: true }
  }, now + 90);
  a.equal(v2DirMemberOnly.result.directoryPreferences.hidden, false);
  a.equal(docs['publicMemberDirectory/' + dirKeyEf].category, 'MEMBRO');
  a.deepEqual(docs['publicMemberDirectory/' + dirKeyEf].functions, []);
});

test('3D.4 Fase 0 #2: justification ownership rejects absent owner/attendance fields as inconclusive and forwards to administrative handling', async () => {
  const { docs, now } = setupPrivacyFixture();
  // Missing ownerPersonRef & personRef (even when referenced by attendance) -> MUST NOT be assumed owned!
  docs['activityAttendance/ATT_EF_INC1'] = {
    id: 'ATT_EF_INC1',
    ownerPersonRef: 'PES_EF',
    personRef: { kind: 'person', id: 'PES_EF' },
    activityRef: { kind: 'activity', id: 'ACT_1' },
    status: 'ABSENT',
    lastJustificationRef: { kind: 'justification', id: 'JUST_INC_NO_OWNER' }
  };
  docs['activityJustifications/JUST_INC_NO_OWNER'] = {
    id: 'JUST_INC_NO_OWNER',
    attendanceRef: { kind: 'attendance', id: 'ATT_EF_INC1' },
    state: 'PENDING',
    reason: 'Ausencia sem identificadores no doc de justificativa',
    submittedAt: now - 40000
  };
  // Missing attendanceRef -> MUST NOT pass canonical association check!
  docs['activityAttendance/ATT_EF_INC2'] = {
    id: 'ATT_EF_INC2',
    ownerPersonRef: 'PES_EF',
    personRef: { kind: 'person', id: 'PES_EF' },
    activityRef: { kind: 'activity', id: 'ACT_1' },
    status: 'ABSENT',
    pendingJustificationRef: { kind: 'justification', id: 'JUST_INC_NO_ATT' }
  };
  docs['activityJustifications/JUST_INC_NO_ATT'] = {
    id: 'JUST_INC_NO_ATT',
    ownerPersonRef: 'PES_EF',
    personRef: { kind: 'person', id: 'PES_EF' },
    state: 'PENDING',
    reason: 'Sem attendanceRef canonica',
    submittedAt: now - 30000
  };

  const exp = await callPrivacy(makeMemoryDb(docs), 'UID_EF', 'privacySelfExport', {}, now + 200);
  a.equal(exp.result.activitiesAndWorkflows.justifications.length, 1);
  a.equal(exp.result.activitiesAndWorkflows.justifications[0].id, 'JUST_EF_1');
  a.equal(exp.result.coverageAndLimitations.inconclusiveJustificationsCount, 2);
  a.ok(exp.result.coverageAndLimitations.omittedUnownedCount >= 2);
  a.ok(
    exp.result.coverageAndLimitations.administrativeHandlingRequired.some(
      line => /inconclusivo/i.test(line) && /secretaria\.geapaufmt@gmail\.com/i.test(line)
    )
  );
});
