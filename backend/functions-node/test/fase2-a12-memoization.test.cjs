'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');

function makeDocsAndRunner() {
  const f = seed();
  const now = f.now;
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  const clone = v => (v === undefined ? undefined : decode(encode(v)));

  // Create two distinct users: UID_A (PES-000001 with ROLE policy) and UID_B (PES-000002 with SELF only)
  docs['memberIdentities/PES-000002'] = { ...clone(docs['memberIdentities/PES-000001']), id: 'PES-000002', idPessoa: 'PES-000002', displayName: 'Membro B' };
  docs['memberLinks/VINC-002'] = { ...clone(docs['memberLinks/VINC-001']), id: 'VINC-002', idPessoa: 'PES-000002', startDate: '2025-01-01', endDate: null };
  docs['memberPrivateProfiles/PES-000002'] = { ...clone(docs['memberPrivateProfiles/PES-000001']), id: 'PES-000002', idPessoa: 'PES-000002' };
  docs['memberCurrentStates/PES-000002'] = { ...clone(docs['memberCurrentStates/PES-000001']), idPessoa: 'PES-000002' };
  docs['memberPortalProfiles/PES-000002'] = { ...clone(docs['memberPortalProfiles/PES-000001']), idPessoa: 'PES-000002' };
  docs['memberAuthzSubjects/PES-000002'] = { ...clone(docs['memberAuthzSubjects/PES-000001']), idPessoa: 'PES-000002' };
  docs['memberAggregateHeads/PES-000002'] = {
    schemaVersion: 'm11-head-v1', id: 'PES-000002', kind: 'PERSON', revision: 1,
    paths: ['memberIdentities/PES-000002', 'memberLinks/VINC-002', 'memberPrivateProfiles/PES-000002']
  };
  docs['memberAuthBindings/UID_B'] = { ...clone(docs['memberAuthBindings/CF_ADMIN']), id: 'UID_B', uid: 'UID_B', idPessoa: 'PES-000002', revision: 1, bindingVersion: 1, sourceRevision: 1 };

  delete docs['coreDevAdmins/CF_ADMIN'];

  const basePol = clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']);
  for (let i = 0; i < 20; i++) {
    const pid = 'POL_EXTRA_' + i;
    const caps = i === 0 ? ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE'] : ['ACTIVITY_ATTENDANCE_MANAGE'];
    docs['memberAuthzPolicies/' + pid] = {
      ...clone(basePol),
      id: pid,
      issuedAt: Timestamp.fromMillis(now - 10000),
      expiresAt: Timestamp.fromMillis(now + 60000),
      capabilities: caps,
      fieldMasks: Object.fromEntries(caps.map(c => [c, []])),
      targets: { ...clone(basePol.targets), ownPerson: false, allowedTargetScopes: ['ACTIVITIES'], allowedPersons: ['PES-000001'], allowedResources: [] }
    };
  }
  docs['memberAuthzPolicies/POL_SELF'] = {
    ...clone(basePol),
    id: 'POL_SELF',
    issuedAt: Timestamp.fromMillis(now - 10000),
    expiresAt: Timestamp.fromMillis(now + 60000),
    proofKind: 'SELF', actorSelector: { kind: 'SELF' },
    capabilities: ['ACTIVITY_AGENDA_READ_SELF'], fieldMasks: { ACTIVITY_AGENDA_READ_SELF: [] },
    targets: { ownPerson: true, allowedTargetScopes: ['SELF'], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], resourceScope: { kind: 'OWN_ATTENDANCE' } }
  };

  const policyIds = ['POL_SELF', ...Array.from({ length: 20 }, (_, i) => 'POL_EXTRA_' + i)];
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    if (x.kind === 'getAll') return JSON.stringify((x.paths || []).map(p => (docs[p] ? encode(docs[p]) : null)));
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: '', settings: { commands: ['ACTIVITY_SAVE', 'ATTENDANCE_FINALIZE'], policyIds } });
    return JSON.stringify(null);
  });
  docs['portalUsers/UID_B'] = decode(JSON.parse(domain.run(arg => {
    const M = f4MemberRepository_(), C = f4Firestore_();
    return C.encode(M.bindingView(C.decode(arg.b), C.decode(arg.p)));
  }, { b: encode(docs['memberAuthBindings/UID_B']), p: encode(docs['memberIdentities/PES-000002']) })));
  return { domain, docs, now, policyIds };
}

test('A1.2: intra-snapshot memoization reuses selectors/capabilityHints safely, prevents caller mutation, and honors time expiry', () => {
  const { domain, now, policyIds } = makeDocsAndRunner();
  const res = JSON.parse(domain.run(arg => {
    let curNow = arg.now;
    let identifyCalls = 0;
    const origAuthz = f4MemberAuthz_;
    const wrapped = (...args) => {
      const base = origAuthz(...args);
      return {
        ...base,
        identify: (...iArgs) => { identifyCalls++; return base.identify(...iArgs); }
      };
    };
    const prev = f4MemberAuthz_;
    f4MemberAuthz_ = wrapped;
    try {
      const ports = f4ActivitiesFunctionalPorts_({
        config: f4ExecutionConfig_(),
        identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 },
        settings: { commands: ['ACTIVITY_SAVE', 'ATTENDANCE_FINALIZE'], policyIds: arg.policyIds },
        clock: () => curNow
      });

      const inside = ports.readWithAuthoritySnapshot(check => {
        const auth = ports.readAuthority(['activityAttendanceRegistry/current'], false, 'ACTIVITY_BOARD_READ');
        check([auth]);
        const hints1 = ports.capabilityHints('ACTIVITIES');
        hints1.add('INJECTED_CAP');
        const hints2 = ports.capabilityHints('ACTIVITIES');
        let availCount = 0;
        for (let i = 0; i < 100; i++) {
          if (ports.commandAvailable('ACTIVITY_SAVE', 'ACTIVITIES')) availCount++;
        }
        // Advance clock past policy expiresAt (now + 60000) -> cache entry MUST expire!
        curNow = arg.now + 65000;
        const hintsExpired = [...ports.capabilityHints('ACTIVITIES')];
        curNow = arg.now; // restore valid clock before outer recheck verifies live proofs
        return {
          identifyCalls,
          hints2Tampered: hints2.has('INJECTED_CAP'),
          hints2HasManage: hints2.has('ACTIVITY_MANAGE'),
          availCount,
          hintsExpired
        };
      });
      return inside;
    } finally {
      f4MemberAuthz_ = prev;
    }
  }, { now, policyIds }));

  a.equal(res.hints2Tampered, false, 'Caller mutation of capabilityHints() Set must not affect memoized result');
  a.equal(res.hints2HasManage, true);
  a.equal(res.availCount, 100);
  a.deepEqual(res.hintsExpired, [], 'Advancing clock past policy expiresAt must invalidate memoized capabilityHints');
  // Identify should run once in snapshot 1 + once in fresh recheck snapshot
  a.ok(res.identifyCalls <= 3, `Expected identifyCalls <= 3 across 100+ checks, got ${res.identifyCalls}`);
});

test('A1.2: fresh snapshot sees policy revocation immediately and separate users never share memoized authority', () => {
  const { domain, docs, now, policyIds } = makeDocsAndRunner();
  // User A has ACTIVITY_SAVE; User B does NOT
  const resAB = JSON.parse(domain.run(arg => {
    const pA = f4ActivitiesFunctionalPorts_({
      config: f4ExecutionConfig_(),
      identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 },
      settings: { commands: ['ACTIVITY_SAVE'], policyIds: arg.policyIds },
      clock: () => arg.now
    });
    const pB = f4ActivitiesFunctionalPorts_({
      config: f4ExecutionConfig_(),
      identity: { uid: 'UID_B', expiresAt: arg.now + 120000 },
      settings: { commands: ['ACTIVITY_SAVE'], policyIds: arg.policyIds },
      clock: () => arg.now
    });
    const aSave = pA.withSourceSnapshot(() => pA.commandAvailable('ACTIVITY_SAVE'));
    const bSave = pB.withSourceSnapshot(() => pB.commandAvailable('ACTIVITY_SAVE'));
    return { aSave, bSave };
  }, { now, policyIds }));
  a.equal(resAB.aSave, true);
  a.equal(resAB.bSave, false);

  // Resource isolation: authorizing resource A in a snapshot must NOT authorize excluded resource B
  docs['presentationCycles/CYC_ALLOWED'] = { id: 'CYC_ALLOWED', status: 'OPEN', recordMode: 'NEW_V2' };
  docs['presentationCycles/CYC_DENIED'] = { id: 'CYC_DENIED', status: 'OPEN', recordMode: 'NEW_V2' };
  docs['canonicalActivities/ACT_ALLOWED'] = { id: 'ACT_ALLOWED', cycleRef: { kind: 'cycle', id: 'CYC_ALLOWED' }, cycleId: 'CYC_ALLOWED', status: 'SCHEDULED', recordMode: 'NEW_V2' };
  docs['canonicalActivities/ACT_DENIED'] = { id: 'ACT_DENIED', cycleRef: { kind: 'cycle', id: 'CYC_DENIED' }, cycleId: 'CYC_DENIED', status: 'SCHEDULED', recordMode: 'NEW_V2' };
  docs['memberAuthzPolicies/POL_EXTRA_0'].targets.resourceScope = { kind: 'ACTIVITIES', cycleIds: ['CYC_ALLOWED'] };
  const resIsolation = JSON.parse(domain.run(arg => {
    const pA = f4ActivitiesFunctionalPorts_({
      config: f4ExecutionConfig_(),
      identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 },
      settings: { commands: ['ACTIVITY_SAVE'], policyIds: arg.policyIds },
      clock: () => arg.now
    });
    return pA.withSourceSnapshot(() => {
      const ok = !!pA.readAuthority(['canonicalActivities/ACT_ALLOWED'], false, 'ACTIVITY_BOARD_READ');
      let deniedOther = false;
      try { pA.readAuthority(['canonicalActivities/ACT_DENIED'], false, 'ACTIVITY_BOARD_READ'); } catch { deniedOther = true; }
      return { ok, deniedOther };
    });
  }, { now, policyIds }));
  a.equal(resIsolation.ok, true);
  a.equal(resIsolation.deniedOther, true);
  docs['memberAuthzPolicies/POL_EXTRA_0'].targets.resourceScope = { kind: 'ACTIVITIES' };

  // Revoke POL_EXTRA_0 between snapshots -> fresh withSourceSnapshot / readWithAuthoritySnapshot sees revocation immediately
  docs['memberAuthzPolicies/POL_EXTRA_0'].active = false;
  const afterRevoke = JSON.parse(domain.run(arg => {
    const pA = f4ActivitiesFunctionalPorts_({
      config: f4ExecutionConfig_(),
      identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 },
      settings: { commands: ['ACTIVITY_SAVE'], policyIds: arg.policyIds },
      clock: () => arg.now
    });
    return pA.withSourceSnapshot(() => pA.commandAvailable('ACTIVITY_SAVE'));
  }, { now, policyIds }));
  a.equal(afterRevoke, false);

  // Thrown error during incomplete discovery must never be memoized
  delete docs['memberAggregateHeads/PES-000001'];
  a.throws(() => domain.run(arg => {
    const pA = f4ActivitiesFunctionalPorts_({
      config: f4ExecutionConfig_(),
      identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 },
      settings: { commands: ['ACTIVITY_SAVE'], policyIds: arg.policyIds },
      clock: () => arg.now
    });
    return pA.capabilityHints('ACTIVITIES');
  }, { now, policyIds }), /M13_AUTHZ_DENIED|AUTHORIZATION_DENIED/);
});
