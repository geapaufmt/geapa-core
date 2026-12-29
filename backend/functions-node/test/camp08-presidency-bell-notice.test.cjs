'use strict';
Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});
const { test } = require('node:test');
const a = require('node:assert/strict');
const crypto = require('node:crypto');
const { Timestamp } = require('firebase-admin/firestore');
const { createDomain } = require('../src/domain.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { validateWrites } = require('../src/member-readers.cjs');
const { MemberStore } = require('../src/member-executor.cjs');
const { PROJECT } = require('../src/environment.cjs');

const DAY = 86400000;

function createInMemoryEnv(initialDocs = {}) {
  const docs = { ...initialDocs };
  const writes = [];
  const io = (raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') {
      const v = docs[x.path];
      return JSON.stringify(v !== undefined ? encode(v) : null);
    }
    if (x.kind === 'write') {
      writes.push(x);
      if (x.mode === 'delete') delete docs[x.path];
      else docs[x.path] = decode(x.data);
      return 'null';
    }
    if (x.kind === 'getAll') return 'null';
    if (x.kind === 'inspect') return JSON.stringify({ environment: 'SYNTHETIC_LOCAL', readSet: [] });
    if (x.kind === 'guard') return 'null';
    if (x.kind === 'query') {
      const p = x.plan;
      const prefix = p.collection + '/';
      const matches = Object.entries(docs)
        .filter(([k, v]) => k.startsWith(prefix) && !k.slice(prefix.length).includes('/') && v)
        .filter(([, v]) => (p.filters || []).every((f) => v[f.field] === decode(f.value)))
        .sort(([k1], [k2]) => k1.localeCompare(k2))
        .slice(0, p.limit || 20)
        .map(([k, v]) => ({ path: k, data: encode(v) }));
      return JSON.stringify(matches);
    }
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: ['SELF_SYN'], jobs: [] } });
    }
    throw Error('UNEXPECTED_IO_' + x.kind);
  };
  const domain = createDomain(io);
  const run = (fn, arg) => {
    const res = domain.run(fn, arg);
    return res === undefined ? undefined : JSON.parse(res);
  };
  return { docs, writes, domain, run };
}

function seedPerson(docs, { uid, personId, displayName, code, roleKey, scopeKey, boardId, now, startDate = '2026-01-01', endDatePlanned = '2027-12-31' }) {
  const fnPaths = [];
  if (roleKey) {
    const roleId = 'ROLE_' + roleKey;
    const fnId = 'FN_' + personId + '_' + roleKey;
    docs['memberRoleCatalog/' + roleId] = {
      schemaVersion: 'm1-memberRoleCatalog-v1',
      id: roleId,
      revision: 1,
      origin: 'SYN',
      roleKey,
      group: roleKey.startsWith('ASSESSOR') ? 'ASSESSORIA' : 'DIRETORIA',
      active: true
    };
    docs['memberFunctions/' + fnId] = {
      schemaVersion: 'm1-memberFunctions-v2',
      id: fnId,
      revision: 1,
      origin: 'SYN',
      idPessoa: personId,
      idVinculo: 'V_' + personId,
      idCargo: roleId,
      scopeKey,
      idDiretoria: boardId,
      idTermo: 'TERM_2026',
      startDate,
      endDatePlanned,
      endDateReal: null
    };
    fnPaths.push('memberFunctions/' + fnId);
  }
  const linkId = 'V_' + personId;
  const emailId = 'EM_' + personId;
  const paths = ['memberIdentities/' + personId, 'memberLinks/' + linkId, 'memberIdentifiers/' + emailId, ...fnPaths];
  docs['memberIdentities/' + personId] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: personId,
    revision: 1,
    origin: 'SYN',
    idPessoa: personId,
    displayName,
    ...(code ? { institutionalCode: code } : {}),
    technicalAccount: false,
    active: true
  };
  docs['memberLinks/' + linkId] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: linkId,
    revision: 1,
    origin: 'SYN',
    idPessoa: personId,
    type: 'MEMBRO_EFETIVO',
    startDate,
    endDate: null,
    exitDate: null
  };
  docs['memberIdentifiers/' + emailId] = {
    schemaVersion: 'm1-memberIdentifiers-v1',
    id: emailId,
    revision: 1,
    origin: 'SYN',
    idPessoa: personId,
    kind: 'EMAIL',
    value: personId.toLowerCase() + '@example.invalid',
    active: true
  };
  docs['memberAggregateHeads/' + personId] = {
    schemaVersion: 'm11-head-v1',
    id: personId,
    kind: 'PERSON',
    revision: 1,
    paths
  };
  docs['memberAuthBindings/' + uid] = {
    schemaVersion: 'binding-v1',
    id: uid,
    revision: 1,
    origin: 'SYN',
    uid,
    idPessoa: personId,
    active: true,
    bindingVersion: 1,
    policyVersion: 1,
    sourceRevision: 1,
    createdAt: now,
    updatedAt: now,
    domainVersion: 'm11'
  };
  docs['portalUsers/' + uid] = {
    schemaVersion: 'portal-binding-v11',
    uid,
    idPessoa: personId,
    active: true,
    bindingVersion: 1,
    sourceRevision: 1,
    policyVersion: 1,
    technicalAccount: false
  };
  docs['memberCurrentStates/' + personId] = {
    schemaVersion: 'member-state-v1',
    idPessoa: personId,
    state: 'MEMBRO_EFETIVO',
    blocked: false,
    stale: false,
    sourceRevision: 1,
    accessEpoch: 1,
    policyVersion: 1,
    asOf: Timestamp.fromMillis(now),
    startsAt: Timestamp.fromMillis(Date.parse('2026-01-01T04:00:00Z')),
    validUntil: Timestamp.fromMillis(Date.parse('2028-01-01T04:00:00Z')),
    egressEndsAtExclusive: null,
    technicalAccount: false
  };
  docs['memberAuthzSubjects/' + personId] = {
    schemaVersion: 'member-authz-subject-v13',
    idPessoa: personId,
    revision: 1,
    authzEpoch: 1,
    active: true,
    approvalRef: 'APV_SYN',
    updatedAt: Timestamp.fromMillis(now)
  };
}

function makeBaseDocs(now) {
  const boardId = 'BOARD_2026';
  const docs = {
    'memberAuthorityControl/MEMBERS': {
      schemaVersion: 'member-authority-control-v13',
      id: 'MEMBERS',
      mode: 'CANONICAL',
      activeWriterVersion: 'M13',
      revision: 1,
      epoch: 1,
      policyEpoch: 1,
      readAuthzEpoch: 1,
      approvalRef: 'APV_SYN',
      updatedAt: Timestamp.fromMillis(now),
      nullableFunctionApprovals: {},
      selfReadPolicy: {
        policyId: 'SELF_SYN',
        policyRevision: 1,
        capability: 'MEMBERS_SELF_READ',
        eligibleStates: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE', 'EGRESSO'],
        fieldMasks: { MEMBERS_SELF_READ: ['idPessoa', 'displayLabel', 'state', 'egressEndsAtExclusive'] },
        issuedAt: Timestamp.fromMillis(now - DAY),
        expiresAt: Timestamp.fromMillis(now + 30 * DAY)
      }
    },
    'memberAuthzPolicies/SELF_SYN': {
      schemaVersion: 'member-authz-policy-v13',
      id: 'SELF_SYN',
      revision: 1,
      active: true,
      origin: 'F4_M621_INSTITUTIONAL',
      approvalRef: 'APV_SYN',
      issuedAt: Timestamp.fromMillis(now - DAY),
      expiresAt: Timestamp.fromMillis(now + 30 * DAY),
      proofKind: 'SELF',
      capabilities: ['MEMBERS_SELF_READ'],
      actorSelector: { kind: 'SELF' },
      targets: { ownPerson: true, allowedTargetScopes: [], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], commandScopes: ['OWN_MEMBER_RESOURCES'] },
      fieldMasks: { MEMBERS_SELF_READ: ['idPessoa', 'displayLabel', 'state', 'egressEndsAtExclusive'] }
    },
    ['memberGovernanceBoards/' + boardId]: {
      schemaVersion: 'm1-memberGovernanceBoards-v1',
      id: boardId,
      revision: 1,
      origin: 'SYN',
      name: 'Diretoria 2026',
      startDate: '2026-01-01',
      endDate: '2027-12-31'
    },
    'memberGovernanceTerms/TERM_2026': {
      schemaVersion: 'm1-memberGovernanceTerms-v1',
      id: 'TERM_2026',
      revision: 1,
      origin: 'SYN',
      name: 'Termo 2026',
      startDate: '2026-01-01',
      endDate: '2027-12-31'
    },
    'memberGovernanceBoardTerms/BT_2026': {
      schemaVersion: 'm1-memberGovernanceBoardTerms-v1',
      id: 'BT_2026',
      revision: 1,
      origin: 'SYN',
      idDiretoria: boardId,
      idTermo: 'TERM_2026',
      startDate: '2026-01-01',
      endDate: '2027-12-31'
    },
    'memberBoardHeads/BOARD_2026': {
      schemaVersion: 'm11-head-v1',
      id: boardId,
      kind: 'BOARD',
      revision: 1,
      paths: ['memberGovernanceBoards/' + boardId, 'memberGovernanceBoardTerms/BT_2026']
    }
  };
  seedPerson(docs, { uid: 'UID_PRES', personId: 'PES_PRES', displayName: 'Ana Presidente', code: 'GEAPA-000001', roleKey: 'PRESIDENTE', scopeKey: 'PRESIDENCIA', boardId, now });
  seedPerson(docs, { uid: 'UID_VICE', personId: 'PES_VICE', displayName: 'Beto Vice', code: 'GEAPA-000002', roleKey: 'VICE_PRESIDENTE', scopeKey: 'PRESIDENCIA', boardId, now });
  seedPerson(docs, { uid: 'UID_RH', personId: 'PES_RH', displayName: 'Carla RH', code: 'GEAPA-000003', roleKey: 'DIRETOR_RECURSOS_HUMANOS', scopeKey: 'RECURSOS_HUMANOS', boardId, now });
  seedPerson(docs, { uid: 'UID_MEM', personId: 'PES_MEM', displayName: 'Diego Membro', code: 'GEAPA-000004', roleKey: null, scopeKey: null, boardId, now });
  return { docs, boardId };
}

function makeEnrollmentRequest(action, enrollmentId, personId, opId) {
  return {
    schemaVersion: 'geapa-members-command-v13',
    operationId: opId,
    ownerUid: 'UID_CAND',
    commandType: 'members.onboarding.complete',
    target: { personId, enrollmentId },
    payload: { operation: 'ENROLLMENT', action },
    evidenceRefs: [],
    decisionRef: null
  };
}

test('Presidency bell notice: absent before COMPLETE, minimal non-PII text, single unread delivery after COMPLETE, read/mark-all persist, zero delivery to non-Presidency', () => {
  const now = Date.parse('2026-12-29T18:00:00Z');
  const { docs } = makeBaseDocs(now);
  const enrollmentId = 'a'.repeat(32);
  const personId = 'P_' + enrollmentId;
  const opId = 'b'.repeat(32);
  const env = createInMemoryEnv(docs);

  // Add candidate identity (with private CPF/RGA/email that must NEVER leak into the notice body)
  env.docs['memberIdentities/' + personId] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: personId,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: personId,
    displayName: 'Maria Candidata Sintética',
    institutionalCode: 'GEAPA-000099',
    technicalAccount: false,
    active: true
  };
  env.docs['memberPrivateProfiles/' + personId] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: personId,
    idPessoa: personId,
    revision: 1,
    origin: 'M13_COMMAND',
    contactEmail: 'candidata.privada@example.invalid',
    academicReference: '202611801999',
    cpf: '12345678901'
  };

  // 1. Pre-activation actions must NOT plan any Presidency notice.
  for (const preAction of ['ACCEPT', 'DECLINE', 'SAVE', 'ACKNOWLEDGE', 'IMAGE']) {
    const req = makeEnrollmentRequest(preAction, enrollmentId, personId, opId);
    const out = env.run('(x)=>f4MemberNotifications_().planInstitutionalPresidencyNotice(p=>nodeTx.get(p).data(),x.req,x.changes,x.now)', {
      req,
      changes: [],
      now
    });
    a.equal(out, null, `${preAction} must not emit Presidency notice`);
  }

  // 2. COMPLETE without new active link write must NOT plan any Presidency notice.
  a.equal(
    env.run('(x)=>f4MemberNotifications_().planInstitutionalPresidencyNotice(p=>nodeTx.get(p).data(),x.req,[],x.now)', {
      req: makeEnrollmentRequest('COMPLETE', enrollmentId, personId, opId),
      now
    }),
    null
  );

  // 3. COMPLETE WITH new active link write creates minimal non-PII notice (independent of memberOperationalConfig/notifications!).
  const linkWrite = {
    path: 'memberLinks/V_' + enrollmentId,
    expectedRevision: 0,
    data: {
      schemaVersion: 'm1-memberLinks-v1',
      id: 'V_' + enrollmentId,
      idPessoa: personId,
      revision: 1,
      origin: 'M13_COMMAND',
      type: 'MEMBRO_INGRESSANTE',
      startDate: '2026-12-29',
      endDate: null,
      exitDate: null
    }
  };
  const planned = env.run('(x)=>f4MemberNotifications_().planInstitutionalPresidencyNotice(p=>nodeTx.get(p).data(),x.req,x.changes,x.now)', {
    req: makeEnrollmentRequest('COMPLETE', enrollmentId, personId, opId),
    changes: [linkWrite],
    now
  });
  a.equal(planned.replay, false);
  a.equal(planned.writes.length, 2);
  a.equal(planned.notice.event, 'ENROLLMENT_ACTIVATED_PRESIDENCY');
  a.equal(planned.notice.targetRoute, 'admin-membros');
  a.equal(planned.notice.title, 'Novo membro integrado ao GEAPA');
  a.equal(planned.notice.body, 'Um novo membro concluiu o ingresso no grupo. Consulte o Diretório de Pessoas para mais informações.');
  // Must NOT leak name, GEAPA code, category, date, CPF, RGA, email, or phone
  for (const forbidden of ['Maria', 'GEAPA-000099', 'Membro Ingressante', '29/12/2026', '12345678901', '202611801999', '@']) {
    a.equal(planned.notice.body.includes(forbidden), false, `notice body must not contain ${forbidden}`);
  }

  // Apply planned writes to simulate commit
  for (const w of planned.writes) env.docs[w.path] = w.data;

  // Replay is idempotent with zero writes
  const replay = env.run('(x)=>f4MemberNotifications_().planInstitutionalPresidencyNotice(p=>nodeTx.get(p).data(),x.req,x.changes,x.now)', {
    req: makeEnrollmentRequest('COMPLETE', enrollmentId, personId, opId),
    changes: [linkWrite],
    now: now + 1000
  });
  a.equal(replay.replay, true);
  a.equal(replay.writes.length, 0);

  // 4. President reads /meu-vinculo/notificacoes -> sees 1 unread Presidency notice
  const presView = env.run('(x)=>f4MemberNotifications_().readAuthorized(p=>nodeTx.get(p).data(),x.identity,x.now,nodeConfig)', {
    identity: { uid: 'UID_PRES', expiresAt: now + 60000 },
    now
  });
  a.equal(presView.totalCount, 1);
  a.equal(presView.unreadCount, 1);
  a.equal(presView.items[0].id, planned.noticeId);
  a.equal(presView.items[0].event, 'ENROLLMENT_ACTIVATED_PRESIDENCY');
  a.equal(presView.items[0].targetRoute, 'admin-membros');
  a.equal(presView.items[0].read, false);

  // 5. Non-Presidency users (RH Director, regular member, Vice without formal substitution) see ZERO Presidency notices
  for (const uid of ['UID_RH', 'UID_MEM', 'UID_VICE']) {
    const v = env.run('(x)=>f4MemberNotifications_().readAuthorized(p=>nodeTx.get(p).data(),x.identity,x.now,nodeConfig)', {
      identity: { uid, expiresAt: now + 60000 },
      now
    });
    a.equal(v.totalCount, 0, `${uid} must not see Presidency notice`);
    a.equal(v.unreadCount, 0);
    // Non-Presidency cannot mark the notice as read
    a.throws(
      () => env.run('(x)=>f4MemberNotifications_().mark(nodeTx,x.identity,x.params,x.now,nodeConfig)', {
        identity: { uid, expiresAt: now + 60000 },
        params: { action: 'MARK_READ', notificationId: planned.noticeId },
        now
      }),
      /RESOURCE_NOT_FOUND/
    );
  }

  // 6. President marks notice read (even without memberNotificationIndexes/PES_PRES!) and validates via member-readers.cjs
  const markStart = env.writes.length;
  const marked = env.run('(x)=>f4MemberNotifications_().mark(nodeTx,x.identity,x.params,x.now,nodeConfig)', {
    identity: { uid: 'UID_PRES', expiresAt: now + 60000 },
    params: { action: 'MARK_READ', notificationId: planned.noticeId },
    now: now + 5000
  });
  a.equal(marked.unreadCount, 0);
  a.equal(marked.items[0].read, true);
  a.equal(marked.items[0].readAt, now + 5000);

  // Validate transport write rules in member-readers.cjs
  const markWrites = env.writes.slice(markStart).map((w) => ({ path: w.path, mode: 'set', data: w.data }));
  const cache = new Map([
    ['memberAuthBindings/UID_PRES', { encoded: encode(env.docs['memberAuthBindings/UID_PRES']) }],
    ['institutionalEnrollmentNotices/' + planned.noticeId, { encoded: encode(env.docs['institutionalEnrollmentNotices/' + planned.noticeId]) }]
  ]);
  a.doesNotThrow(() => validateWrites({ writes: markWrites, cache }, { route: '/meu-vinculo/notificacoes/leitura', params: { action: 'MARK_READ', notificationId: planned.noticeId } }, 'UID_PRES'));

  // Fresh reload still shows read = true
  const reloaded = env.run('(x)=>f4MemberNotifications_().readAuthorized(p=>nodeTx.get(p).data(),x.identity,x.now,nodeConfig)', {
    identity: { uid: 'UID_PRES', expiresAt: now + 60000 },
    now: now + 10000
  });
  a.equal(reloaded.totalCount, 1);
  a.equal(reloaded.unreadCount, 0);
  a.equal(reloaded.items[0].read, true);
});

test('Presidency bell notice: formal Vice-President substitution resolves recipient; expired substitution does not', () => {
  const now = Date.parse('2026-12-29T18:00:00Z');
  const { docs, boardId } = makeBaseDocs(now);
  const enrollmentId = 'c'.repeat(32);
  const noticeId = crypto.createHash('sha256').update(JSON.stringify({ kind: 'ENROLLMENT_ACTIVATED_PRESIDENCY', linkId: 'V_' + enrollmentId })).digest('hex').slice(0, 32);
  const env = createInMemoryEnv(docs);
  const realNoticeId = env.run('(id)=>f4MemberNotifications_().presidencyNoticeId(id)', enrollmentId);
  a.ok(/^[a-f0-9]{32}$/.test(realNoticeId));
  a.ok(noticeId.length === 32);

  env.docs['institutionalEnrollmentNotices/' + realNoticeId] = {
    schemaVersion: 'institutional-enrollment-notice-v1',
    id: realNoticeId,
    enrollmentId,
    linkId: 'V_' + enrollmentId,
    personId: 'P_' + enrollmentId,
    sourceOperationId: 'd'.repeat(32),
    event: 'ENROLLMENT_ACTIVATED_PRESIDENCY',
    title: 'Novo membro integrado ao GEAPA',
    body: 'Um novo membro concluiu o ingresso no grupo. Consulte o Diretório de Pessoas para mais informações.',
    targetRoute: 'admin-membros',
    createdAt: now - 1000,
    active: true
  };
  env.docs['institutionalEnrollmentNoticeIndex/active'] = {
    schemaVersion: 'institutional-enrollment-notice-index-v1',
    id: 'active',
    revision: 1,
    noticeIds: [realNoticeId],
    updatedAt: now - 1000
  };

  // Active formal substitution grants Vice-President Presidency bell receipt
  env.docs['institutionalPresidentialSubstitutions/current'] = {
    schemaVersion: 'presidential-substitution-v1',
    id: 'current',
    revision: 1,
    active: true,
    kind: 'ABSENCE_OR_IMPEDIMENT',
    boardId,
    substitutePersonId: 'PES_VICE',
    substituteFunctionId: 'FN_PES_VICE_VICE_PRESIDENTE',
    authorizedByPersonId: 'PES_RH',
    startsAt: now - DAY,
    endsAt: now + DAY,
    reason: 'Substituição formal para ensaio sintético'
  };

  const viceView = env.run('(x)=>f4MemberNotifications_().readAuthorized(p=>nodeTx.get(p).data(),x.identity,x.now,nodeConfig)', {
    identity: { uid: 'UID_VICE', expiresAt: now + 60000 },
    now
  });
  a.equal(viceView.totalCount, 1);
  a.equal(viceView.unreadCount, 1);
  a.equal(viceView.items[0].id, realNoticeId);

  // MARK_ALL_READ marks institutional notice read even with empty personal inbox
  const viceMarkStart = env.writes.length;
  const markAllRes = env.run('(x)=>f4MemberNotifications_().mark(nodeTx,x.identity,x.params,x.now,nodeConfig)', {
    identity: { uid: 'UID_VICE', expiresAt: now + 60000 },
    params: { action: 'MARK_ALL_READ', expectedRevision: 0 },
    now: now + 2000
  });
  a.equal(markAllRes.unreadCount, 0);
  a.equal(markAllRes.items[0].read, true);
  const viceMarkWrites = env.writes.slice(viceMarkStart).map((w) => ({ path: w.path, mode: 'set', data: w.data }));
  const viceCache = new Map([
    ['memberAuthBindings/UID_VICE', { encoded: encode(env.docs['memberAuthBindings/UID_VICE']) }],
    ['institutionalEnrollmentNotices/' + realNoticeId, { encoded: encode(env.docs['institutionalEnrollmentNotices/' + realNoticeId]) }]
  ]);
  a.doesNotThrow(() => validateWrites({ writes: viceMarkWrites, cache: viceCache }, { route: '/meu-vinculo/notificacoes/leitura', params: { action: 'MARK_ALL_READ', expectedRevision: 0 } }, 'UID_VICE'));

  // Expired substitution stops showing notice to Vice-President
  env.docs['institutionalPresidentialSubstitutions/current'].endsAt = now - 1;
  const expiredView = env.run('(x)=>f4MemberNotifications_().readAuthorized(p=>nodeTx.get(p).data(),x.identity,x.now,nodeConfig)', {
    identity: { uid: 'UID_VICE', expiresAt: now + 60000 },
    now
  });
  a.equal(expiredView.totalCount, 0);
  a.equal(expiredView.unreadCount, 0);
});

test('Presidency bell notice: reconcileInstitutionalPresidencyNotice recovers missing notice once with audit and zero duplicates', () => {
  const now = Date.parse('2026-12-29T18:00:00Z');
  const { docs } = makeBaseDocs(now);
  const enrollmentId = 'e'.repeat(32);
  const personId = 'P_' + enrollmentId;
  docs['memberEnrollments/' + enrollmentId] = {
    id: enrollmentId,
    personId,
    status: 'COMPLETED',
    revision: 5
  };
  docs['memberLinks/V_' + enrollmentId] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: 'V_' + enrollmentId,
    idPessoa: personId,
    revision: 1,
    origin: 'M13_COMMAND',
    type: 'MEMBRO_EFETIVO',
    startDate: '2026-12-29',
    endDate: null,
    exitDate: null
  };
  docs['memberIdentities/' + personId] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: personId,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: personId,
    displayName: 'Carlos Recuperado',
    institutionalCode: 'GEAPA-000105',
    technicalAccount: false,
    active: true
  };
  const env = createInMemoryEnv(docs);

  // Unauthorized regular member cannot reconcile
  a.throws(
    () => env.run('(x)=>f4MemberNotifications_().reconcileInstitutionalPresidencyNotice(nodeTx,nodeConfig,x.identity,x.enrollmentId,x.now)', {
      identity: { uid: 'UID_MEM', expiresAt: now + 60000 },
      enrollmentId,
      now
    }),
    /ACCESS_REVOKED/
  );

  // Enforce strict Firestore transaction rule: NO reads after first write during reconciliation!
  let sawWrite = false;
  const strictIo = (raw) => {
    const x = JSON.parse(raw);
    if (x.kind === 'get' && sawWrite) throw Error('FIRESTORE_READ_AFTER_WRITE:' + x.path);
    if (x.kind === 'get') return JSON.stringify(env.docs[x.path] !== undefined ? encode(env.docs[x.path]) : null);
    if (x.kind === 'write') {
      sawWrite = true;
      if (x.mode === 'delete') delete env.docs[x.path];
      else env.docs[x.path] = decode(x.data);
      return 'null';
    }
    if (x.kind === 'getAll') return 'null';
    if (x.kind === 'inspect') return JSON.stringify({ environment: 'SYNTHETIC_LOCAL', readSet: [] });
    if (x.kind === 'guard') return 'null';
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', shared: true, executor: 'EMULATOR', settings: { commands: [], policyIds: ['SELF_SYN'], jobs: [] } });
    throw Error('UNEXPECTED_IO_' + x.kind);
  };
  const strictDomain = createDomain(strictIo);
  const rec1 = JSON.parse(strictDomain.run('(x)=>f4MemberNotifications_().reconcileInstitutionalPresidencyNotice(nodeTx,nodeConfig,x.identity,x.enrollmentId,x.now)', {
    identity: { uid: 'UID_RH', expiresAt: now + 60000 },
    enrollmentId,
    now
  }));
  a.equal(rec1.state, 'RECOVERED');
  a.equal(rec1.replay, false);
  a.ok(env.docs['institutionalEnrollmentNotices/' + rec1.noticeId]);
  a.ok(env.docs['memberAudit/RECON_PRES_' + rec1.noticeId]);

  // Second replay is duplicate-free no-op
  const rec2 = env.run('(x)=>f4MemberNotifications_().reconcileInstitutionalPresidencyNotice(nodeTx,nodeConfig,x.identity,x.enrollmentId,x.now)', {
    identity: { uid: 'UID_RH', expiresAt: now + 60000 },
    enrollmentId,
    now: now + 5000
  });
  a.equal(rec2.state, 'ALREADY_PRESENT');
  a.equal(rec2.replay, true);
  a.equal(env.docs['institutionalEnrollmentNoticeIndex/active'].noticeIds.filter((x) => x === rec1.noticeId).length, 1);

  // Codex P2 regression: 100 unread personal + 1 unread institutional MARK_ALL_READ = 102 writes passes validateWrites
  const pId = 'PES_PRES';
  const personalIds = Array.from({ length: 100 }, (_, i) => i.toString(16).padStart(32, 'a'));
  const cache = new Map([
    ['memberAuthBindings/UID_PRES', { encoded: encode(env.docs['memberAuthBindings/UID_PRES']) }],
    ['institutionalEnrollmentNotices/' + rec1.noticeId, { encoded: encode(env.docs['institutionalEnrollmentNotices/' + rec1.noticeId]) }]
  ]);
  const oldIx = { schemaVersion: 'member-notification-index-v2', id: pId, personId: pId, revision: 1, unreadCount: 100, notificationIds: personalIds, updatedAt: now };
  cache.set('memberNotificationIndexes/' + pId, { encoded: encode(oldIx) });
  const batchWrites = personalIds.map((nid) => {
    const row = { schemaVersion: 'member-notification-v1', id: nid, personId: pId, operationId: nid, revision: 1, event: 'SYNTHETIC_TEST', title: 'T', body: 'B', targetRoute: 'minha-situacao', category: 'OPERACIONAL', read: false, readAt: null, createdAt: now, metadata: {} };
    cache.set('memberNotifications/' + nid, { encoded: encode(row) });
    return { path: 'memberNotifications/' + nid, mode: 'set', data: encode({ ...row, revision: 2, read: true, readAt: now + 10 }) };
  });
  batchWrites.push({ path: 'memberNotificationIndexes/' + pId, mode: 'set', data: encode({ ...oldIx, revision: 2, updatedAt: now + 10, unreadCount: 0 }) });
  const readId = 'b'.repeat(32);
  batchWrites.push({ path: 'institutionalEnrollmentNoticeReads/' + readId, mode: 'set', data: encode({ schemaVersion: 'institutional-enrollment-notice-read-v1', id: readId, noticeId: rec1.noticeId, personId: pId, actorUid: 'UID_PRES', at: now + 10 }) });
  a.equal(batchWrites.length, 102);
  a.doesNotThrow(() => validateWrites({ writes: batchWrites, cache }, { route: '/meu-vinculo/notificacoes/leitura', params: { action: 'MARK_ALL_READ', expectedRevision: 1 } }, 'UID_PRES'));
});

test('Candidate write-isolation: MemberStore allows ONLY server-derived minimal notice on COMPLETE and blocks writes to another person inbox', () => {
  const now = Date.parse('2026-12-29T18:00:00Z');
  const enrollmentId = 'f'.repeat(32);
  const personId = 'P_' + enrollmentId;
  const opId = '1'.repeat(32);
  const noticeId = '2'.repeat(32);

  const mockDocs = {
    'memberExecutorScopes/SC_1': {
      projectId: PROJECT,
      synthetic: true,
      personIds: [personId],
      approvalRefs: []
    },
    ['memberEnrollments/' + enrollmentId]: {
      personId,
      approval: null
    }
  };
  const store = new MemberStore({ projectId: 'demo-geapa-functions-local' }, { uid: 'UID_CAND', expiresAt: now + 60000 });
  store.control = { scopeIds: ['SC_1'], actorUids: ['UID_ADMIN'] };
  store.candidate = true;
  store.preparation = false;
  store.operationId = opId;
  store.personId = personId;
  store.prepared = makeEnrollmentRequest('COMPLETE', enrollmentId, personId, opId);
  store.hostRead = (p) => mockDocs[p];
  store.inEnrollmentScope = () => true;

  // 1. Cross-user write to President's personal inbox MUST be denied
  a.throws(() => {
    store.validateWrites({
      missing: new Set(),
      writes: [{
        path: 'memberNotifications/' + noticeId,
        mode: 'set',
        data: encode({ schemaVersion: 'member-notification-v1', id: noticeId, personId: 'PES_PRES', title: 'X', body: 'Y' })
      }]
    });
  }, /PILOT_RESOURCE_DENIED/);

  // 2. Cross-user write to President's notification index MUST be denied
  a.throws(() => {
    store.validateWrites({
      missing: new Set(),
      writes: [{
        path: 'memberNotificationIndexes/PES_PRES',
        mode: 'set',
        data: encode({ schemaVersion: 'member-notification-index-v2', id: 'PES_PRES', personId: 'PES_PRES', notificationIds: [] })
      }]
    });
  }, /PILOT_RESOURCE_DENIED/);

  // 3. Valid institutional notice + index alongside new active link write MUST pass
  a.doesNotThrow(() => {
    store.validateWrites({
      missing: new Set(),
      writes: [
        {
          path: 'memberLinks/V_' + enrollmentId,
          mode: 'set',
          data: encode({ schemaVersion: 'm1-memberLinks-v1', id: 'V_' + enrollmentId, idPessoa: personId, type: 'MEMBRO_INGRESSANTE', startDate: '2026-12-29', endDate: null })
        },
        {
          path: 'institutionalEnrollmentNotices/' + noticeId,
          mode: 'set',
          data: encode({
            schemaVersion: 'institutional-enrollment-notice-v1',
            id: noticeId,
            enrollmentId,
            linkId: 'V_' + enrollmentId,
            personId,
            sourceOperationId: opId,
            event: 'ENROLLMENT_ACTIVATED_PRESIDENCY',
            title: 'Novo membro integrado ao GEAPA',
            body: 'Um novo membro concluiu o ingresso no grupo. Consulte o Diretório de Pessoas para mais informações.',
            targetRoute: 'admin-membros',
            createdAt: now,
            active: true
          })
        },
        {
          path: 'institutionalEnrollmentNoticeIndex/active',
          mode: 'set',
          data: encode({
            schemaVersion: 'institutional-enrollment-notice-index-v1',
            id: 'active',
            revision: 1,
            noticeIds: [noticeId],
            updatedAt: now
          })
        }
      ]
    });
  });

  // 4. Notice leaking CPF/RGA/email or diverging from exact generic text MUST be denied by MemberStore
  for (const badBody of [
    'Vazamento CPF 12345678901',
    'Sintético (GEAPA-000105) · Membro Ingressante · vínculo ativo desde 29/12/2026. Aviso informativo.'
  ]) {
    a.throws(() => {
      store.validateWrites({
        missing: new Set(),
        writes: [
          {
            path: 'memberLinks/V_' + enrollmentId,
            mode: 'set',
            data: encode({ schemaVersion: 'm1-memberLinks-v1', id: 'V_' + enrollmentId, idPessoa: personId, type: 'MEMBRO_INGRESSANTE', startDate: '2026-12-29', endDate: null })
          },
          {
            path: 'institutionalEnrollmentNotices/' + noticeId,
            mode: 'set',
            data: encode({
              schemaVersion: 'institutional-enrollment-notice-v1',
              id: noticeId,
              enrollmentId,
              linkId: 'V_' + enrollmentId,
              personId,
              sourceOperationId: opId,
              event: 'ENROLLMENT_ACTIVATED_PRESIDENCY',
              title: 'Novo membro integrado ao GEAPA',
              body: badBody,
              targetRoute: 'admin-membros',
              createdAt: now,
              active: true
            })
          }
        ]
      });
    }, /PILOT_WRITE_DENIED/);
  }
});

test('Presidency bell notice: fails safe on missing President/presidencyEmail/disabled notifications; corrupted index throws inside isolated planner', () => {
  const now = Date.parse('2026-12-29T18:00:00Z');
  const enrollmentId = '9'.repeat(32);
  const personId = 'P_' + enrollmentId;
  const opId = '8'.repeat(32);
  const docs = {
    ['memberIdentities/' + personId]: {
      schemaVersion: 'm1-memberIdentities-v1',
      id: personId,
      revision: 1,
      origin: 'M13_COMMAND',
      idPessoa: personId,
      displayName: 'Sem Presidente Sintético',
      technicalAccount: false,
      active: true
    }
  };
  const env = createInMemoryEnv(docs);
  const req = makeEnrollmentRequest('COMPLETE', enrollmentId, personId, opId);
  const linkWrite = {
    path: 'memberLinks/V_' + enrollmentId,
    expectedRevision: 0,
    data: {
      schemaVersion: 'm1-memberLinks-v1',
      id: 'V_' + enrollmentId,
      idPessoa: personId,
      revision: 1,
      origin: 'M13_COMMAND',
      type: 'MEMBRO_INGRESSANTE',
      startDate: '2026-12-29',
      endDate: null,
      exitDate: null
    }
  };
  // Even with ZERO notifications policy, ZERO presidencyEmail, and ZERO President in DB, planning succeeds cleanly.
  const planned = env.run('(x)=>f4MemberNotifications_().planInstitutionalPresidencyNotice(p=>nodeTx.get(p).data(),x.req,x.changes,x.now)', {
    req,
    changes: [linkWrite],
    now
  });
  a.equal(planned.replay, false);
  a.equal(planned.writes.length, 2);

  // Corrupted index throws SCHEMA_INVALID (which coordinator 73_member_command_coordinator.gs catches cleanly).
  env.docs['institutionalEnrollmentNoticeIndex/active'] = { schemaVersion: 'broken', id: 'active', revision: 'bad', noticeIds: 'nope' };
  a.throws(
    () => env.run('(x)=>f4MemberNotifications_().planInstitutionalPresidencyNotice(p=>nodeTx.get(p).data(),x.req,x.changes,x.now)', {
      req,
      changes: [linkWrite],
      now
    }),
    /SCHEMA_INVALID/
  );
  // And reading with corrupted index returns [] without breaking the notification bell!
  const { docs: baseDocs } = makeBaseDocs(now);
  baseDocs['institutionalEnrollmentNoticeIndex/active'] = { schemaVersion: 'broken', id: 'active', revision: 'bad', noticeIds: 'nope' };
  const readEnv = createInMemoryEnv(baseDocs);
  const presView = readEnv.run('(x)=>f4MemberNotifications_().readAuthorized(p=>nodeTx.get(p).data(),x.identity,x.now,nodeConfig)', {
    identity: { uid: 'UID_PRES', expiresAt: now + 60000 },
    now
  });
  a.equal(presView.totalCount, 0);
  a.equal(presView.unreadCount, 0);
});
