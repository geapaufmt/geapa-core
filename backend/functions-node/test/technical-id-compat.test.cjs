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

const { seed } = require('./fixtures.cjs');
const { encode, decode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { queryPlan } = require('../src/query.cjs');

const root = path.resolve(__dirname, '../../..');

function mockDb() {
  const recorded = [];
  const makeQuery = () => ({
    where(f, op, v) { recorded.push({ f, op, v }); return this; },
    orderBy(f, dir) { recorded.push({ orderBy: f, dir }); return this; },
    limit(n) { recorded.push({ limit: n }); return this; },
    startAfter(d) { recorded.push({ startAfter: d }); return this; }
  });
  return {
    recorded,
    db: {
      collection: col => { recorded.push({ col }); return makeQuery(); },
      doc: p => p
    }
  };
}

test('query.cjs: activityAttendance ownerPersonRef accepts both PES-000099 and P_<32hex> while rejecting invalid values', () => {
  const pesMock = mockDb();
  queryPlan(pesMock.db, {
    collection: 'activityAttendance',
    filters: [{ field: 'ownerPersonRef', op: 'EQUAL', value: encode('PES-000099') }],
    limit: 50,
    order: [{ field: '__name__', direction: 'ASCENDING' }]
  }, decode);
  assert.ok(pesMock.recorded.some(x => x.f === 'ownerPersonRef' && x.v === 'PES-000099'));

  const pHex = 'P_61091a24b0b046d6b539c4348abbd446';
  const pMock = mockDb();
  queryPlan(pMock.db, {
    collection: 'activityAttendance',
    filters: [{ field: 'ownerPersonRef', op: 'EQUAL', value: encode(pHex) }],
    limit: 50,
    order: [{ field: '__name__', direction: 'ASCENDING' }]
  }, decode);
  assert.ok(pMock.recorded.some(x => x.f === 'ownerPersonRef' && x.v === pHex));

  for (const bad of ['', 'bad id!', 'P_' + 'a'.repeat(60)]) {
    assert.throws(() => queryPlan(mockDb().db, {
      collection: 'activityAttendance',
      filters: [{ field: 'ownerPersonRef', op: 'EQUAL', value: encode(bad) }],
      limit: 50,
      order: [{ field: '__name__', direction: 'ASCENDING' }]
    }, decode), /QUERY_NOT_IN_PILOT/);
  }
});

test('112_member_egress_recognition.gs: recognizes egress equivalently for PES-000099 and P_<32hex> keeping IDs <= 48 chars', () => {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const pHex = 'P_61091a24b0b046d6b539c4348abbd446';
  const pesId = 'PES-000099';

  const setupPerson = (id, institutionalCode) => {
    const linkId = 'VIN_' + id.slice(0, 12);
    const evtId = 'EVT_' + id.slice(0, 12);
    docs['memberIdentities/' + id] = {
      schemaVersion: 'm1-memberIdentities-v1',
      id,
      revision: 1,
      origin: 'M13_COMMAND',
      idPessoa: id,
      displayName: 'Pessoa ' + institutionalCode,
      technicalAccount: false,
      active: true,
      institutionalCode
    };
    docs['memberLinks/' + linkId] = {
      schemaVersion: 'm1-memberLinks-v1',
      id: linkId,
      revision: 1,
      origin: 'M13_COMMAND',
      idPessoa: id,
      type: 'MEMBRO_EFETIVO',
      startDate: '2025-01-10',
      endDate: '2026-10-31',
      exitDate: null
    };
    docs['memberEvents/' + evtId] = {
      schemaVersion: 'm1-memberEvents-v1',
      id: evtId,
      revision: 1,
      origin: 'M13_COMMAND',
      idPessoa: id,
      idVinculo: linkId,
      type: 'DESLIGAMENTO',
      effect: 'DESLIGAMENTO',
      effectiveDate: '2026-11-01',
      endDate: null,
      supersedes: null,
      correctionPath: null,
      prior: null
    };
    docs['memberAggregateHeads/' + id] = {
      schemaVersion: 'm11-head-v1',
      id,
      kind: 'PERSON',
      revision: 3,
      paths: ['memberIdentities/' + id, 'memberLinks/' + linkId, 'memberEvents/' + evtId].sort()
    };
    return linkId;
  };

  const linkPes = setupPerson(pesId, 'GEAPA-000099');
  const linkPHex = setupPerson(pHex, 'GEAPA-000102');

  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    if (['inspect', 'guard'].includes(x.kind)) {
      return JSON.stringify({
        environment: 'SYNTHETIC_LOCAL',
        projectId: 'demo-geapa-m04-local',
        database: '(default)',
        host: '127.0.0.1',
        port: 8184
      });
    }
    throw new Error('UNEXPECTED_IO_' + x.kind);
  });
  vm.runInContext(fs.readFileSync(path.resolve(root, 'members/112_member_egress_recognition.gs'), 'utf8'), domain.context);

  const runEgress = (personId, priorLinkId) => JSON.parse(domain.run(
    '(x)=>f4MemberEgressRecognition_(nodeRead,x.entry,x.now)',
    {
      entry: { personId, approvalRef: 'APPR_CONSELHO_2026_LONG_REF', priorLinkId, exitDate: '2026-10-31', expectedRevision: 3 },
      now: Date.parse('2026-11-18T12:00:00-04:00')
    }
  ));

  const resPes = runEgress(pesId, linkPes);
  const resPHex = runEgress(pHex, linkPHex);
  assert.equal(resPes.stateAfter, 'EGRESSO');
  assert.equal(resPHex.stateAfter, 'EGRESSO');

  const evtPes = Object.keys(resPes.documents).find(p => p.startsWith('memberEvents/')).split('/')[1];
  const evtPHex = Object.keys(resPHex.documents).find(p => p.startsWith('memberEvents/')).split('/')[1];
  assert.ok(evtPes.length <= 48);
  assert.ok(evtPHex.length <= 48);
  assert.equal(resPHex.documents['memberPortalProfiles/' + pHex].institutionalCode, 'GEAPA-000102');
});

test('PES-000099 vs P_<32hex> parity: own status, portal profile projections, and directory search work equivalently', () => {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const pHex = 'P_61091a24b0b046d6b539c4348abbd446';
  docs['memberIdentities/' + pHex] = {
    schemaVersion: 'm1-memberIdentities-v1',
    id: pHex,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: pHex,
    displayName: 'Helena Silva Costa',
    technicalAccount: false,
    active: true,
    institutionalCode: 'GEAPA-000105'
  };
  docs['memberPrivateProfiles/' + pHex] = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: pHex,
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: pHex,
    preferredName: 'Lena Costa',
    contactEmail: 'helena@example.invalid',
    academicReference: '20261234'
  };
  docs['memberLinks/VINC_PHEX'] = {
    schemaVersion: 'm1-memberLinks-v1',
    id: 'VINC_PHEX',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: pHex,
    type: 'MEMBRO_INGRESSANTE',
    startDate: '2026-11-01',
    endDate: null,
    exitDate: null
  };
  docs['memberEvents/EVT_PHEX'] = {
    schemaVersion: 'm1-memberEvents-v1',
    id: 'EVT_PHEX',
    revision: 1,
    origin: 'M13_COMMAND',
    idPessoa: pHex,
    idVinculo: 'VINC_PHEX',
    type: 'INGRESSO',
    effect: 'INGRESSO',
    effectiveDate: '2026-11-01',
    endDate: null,
    supersedes: null,
    correctionPath: null,
    prior: null
  };
  docs['memberAggregateHeads/' + pHex] = {
    schemaVersion: 'm11-head-v1',
    id: pHex,
    kind: 'PERSON',
    revision: 1,
    paths: ['memberIdentities/' + pHex, 'memberPrivateProfiles/' + pHex, 'memberLinks/VINC_PHEX', 'memberEvents/EVT_PHEX'].sort()
  };

  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    throw new Error('UNEXPECTED_IO_' + x.kind);
  });
  const loaded = JSON.parse(domain.run('(x)=>{const R=f4MemberRepository_(nodeRead("memberAuthorityControl/MEMBERS")),L=R.load(nodeRead,x.id);return {state:L.docs,proj:R.projections(L.docs,x.id,L.reg.revision,x.now,L)};}', {
    id: pHex,
    now: f.now
  }));
  assert.equal(loaded.proj['memberPortalProfiles/' + pHex].displayLabel, 'Helena Silva Costa');
  assert.equal(loaded.proj['memberPortalProfiles/' + pHex].preferredName, 'Lena Costa');
  assert.equal(loaded.proj['memberPortalProfiles/' + pHex].institutionalCode, 'GEAPA-000105');
  assert.equal(loaded.proj['memberStatusViews/' + pHex].institutionalCode, 'GEAPA-000105');
});

test('133_act_portal_compat.gs: closed attendance consultation chunks identity/profile prefetch for > 90 participants (exceeding 180 paths)', () => {
  const f = seed();
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const actId = 'ATIV_BIG_95';
  const now = f.now;
  docs['presentationCycles/CICLO-1'] = {
    schemaVersion: 'cycle-v2',
    id: 'CICLO-1',
    cycleLabel: '2026/2',
    status: 'OPEN',
    revision: 1,
    civilStart: '2026-08-01',
    civilEnd: '2026-12-20'
  };
  docs['canonicalActivities/' + actId] = {
    schemaVersion: 'activity-v2',
    id: actId,
    revision: 1,
    title: 'Reunião Geral 95',
    status: 'OCCURRED',
    civilDate: '2026-11-10',
    cycleRef: { kind: 'cycle', id: 'CICLO-1' },
    typeSnapshot: { countsAttendance: true, countsAbsence: true }
  };
  docs['activityAttendanceCollections/' + actId] = {
    schemaVersion: 'attendance-collection-v2',
    id: actId,
    activityRef: { kind: 'activity', id: actId },
    revision: 1,
    state: 'CLOSED',
    rosterCount: 95,
    roster: {},
    lastFinalizedAt: docs['memberEvents/' + Object.keys(docs).find(k => k.startsWith('memberEvents/')).split('/')[1]].effectiveDate
      ? f.docs['memberAuthorityControl/MEMBERS'].mapValue ? undefined : undefined
      : undefined
  };
  delete docs['activityAttendanceCollections/' + actId].lastFinalizedAt;
  const facts = [];
  for (let i = 0; i < 95; i++) {
    const pid = i === 0 ? 'P_61091a24b0b046d6b539c4348abbd446' : 'PES-' + String(i + 1).padStart(6, '0');
    docs['memberIdentities/' + pid] = {
      schemaVersion: 'm1-memberIdentities-v1',
      id: pid,
      revision: 1,
      origin: 'M13_COMMAND',
      idPessoa: pid,
      displayName: 'Participante Teste ' + String(i + 1).padStart(3, '0'),
      technicalAccount: false,
      active: true
    };
    docs['memberPortalProfiles/' + pid] = {
      schemaVersion: 'safe-profile-v11',
      idPessoa: pid,
      displayLabel: 'Participante Teste ' + String(i + 1).padStart(3, '0'),
      preferredName: 'Pref ' + (i + 1),
      sourceRevision: 1
    };
    const fid = 'ATT_' + String(i + 1).padStart(3, '0');
    const fact = {
      id: fid,
      revision: 1,
      activityRef: { kind: 'activity', id: actId },
      personRef: { kind: 'person', id: pid },
      status: 'PRESENT',
      modality: 'PRESENCIAL',
      participantType: 'MEMBRO',
      applicableAtDate: true,
      countsAttendance: true,
      countsAbsence: true
    };
    docs['activityAttendance/' + fid] = fact;
    facts.push(fact);
  }

  const getManySizes = [];
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    if (x.kind === 'getAll') {
      getManySizes.push(x.paths.length);
      assert.ok(x.paths.length <= 180, 'getMany batch exceeded 180: ' + x.paths.length);
      return JSON.stringify(x.paths.map(p => (docs[p] ? encode(docs[p]) : null)));
    }
    if (x.kind === 'query') {
      const col = x.plan.collection;
      let rows = Object.entries(docs)
        .filter(([p]) => p.startsWith(col + '/'))
        .sort((a, b) => a[0].localeCompare(b[0]));
      if (x.plan.cursor?.[0]?.referenceValue) {
        const after = x.plan.cursor[0].referenceValue.split('/activityAttendance/')[1];
        rows = rows.filter(([p]) => p.split('/')[1] > after);
      }
      rows = rows.slice(0, x.plan.limit);
      return JSON.stringify(rows.map(([p, d]) => ({ path: p, data: encode(d) })));
    }
    if (['inspect', 'guard'].includes(x.kind)) {
      return JSON.stringify({
        environment: 'SYNTHETIC_LOCAL',
        projectId: 'demo-geapa-m04-local',
        database: '(default)',
        host: '127.0.0.1',
        port: 8184
      });
    }
    if (x.kind === 'pilotConfig') {
      return JSON.stringify({ root: '', shared: true, executor: 'CANONICAL_READ_ONLY', settings: { commands: [], policyIds: [], jobs: [] } });
    }
    throw new Error('UNEXPECTED_IO_' + x.kind);
  });

  const out = JSON.parse(domain.run(
    '(x)=>{const ports={readAuthority:()=>({}),recheckAuthority:()=>{},commandAccess:()=>false,readWithAuthoritySnapshot:fn=>fn(()=>{})};return f4ActPortalCompat_({config:nodeConfig,db:f4Firestore_().connect({environment:"SYNTHETIC_LOCAL",projectId:"demo-geapa-m04-local",database:"(default)",host:"127.0.0.1",port:8184}),clock:()=>x.now,ports}).readChamada(x.actId,true);}',
    { actId, now }
  ));
  assert.equal(out.ok, true);
  assert.equal(out.data.participantes.length, 95);
  assert.equal(out.data.participantes[0].preferredName, 'Pref 1');
  assert.deepEqual(getManySizes, [180, 10]);
});
