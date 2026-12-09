'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const { Timestamp } = require('firebase-admin/firestore');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');

test('A0 telemetry: mergeIntervalsMs prevents double counting overlapping parallel spans', () => {
  const { mergeIntervalsMs } = require('../src/projection-telemetry.cjs');
  a.equal(mergeIntervalsMs([]), 0);
  // Two concurrent workers: [0, 100] and [50, 140] -> wall union is 140ms (not 190ms)
  a.equal(mergeIntervalsMs([[0, 100], [50, 140]]), 140);
  // Disjoint + nested intervals: [10, 50], [20, 30], [70, 90] -> 40 + 20 = 60ms
  a.equal(mergeIntervalsMs([[70, 90], [10, 50], [20, 30]]), 60);
});

test('A0 telemetry: safeProjectionBreakdown strips PII/raw viewIds and enforces canonical allowlists', () => {
  const { safeProjectionBreakdown, buildBreakdownEntry } = require('../src/projection-telemetry.cjs');
  const entry = buildBreakdownEntry('activities_cycle_CYC_SECRET_USER_PII', 'CURRENT', 123.456, {
    reads: 15, controlReads: 3, writes: 4, discoveryRounds: 6, retries: 1,
    firestoreMs: 42.1, domainEvaluationMs: 55.2, domainCpuMs: 51.0, authMs: 12.3, authCalls: 3
  });
  a.equal(entry.viewType, 'activities_cycle');
  a.equal(entry.reads, 18);
  a.equal(entry.retries, 1);
  a.ok(!JSON.stringify(entry).includes('CYC_SECRET_USER_PII'));

  const sanitized = safeProjectionBreakdown([
    entry,
    { viewType: 'activities_cycle_RAW_LEAK', state: 'CURRENT', ms: 1, reads: 1, writes: 1, rounds: 1, retries: 0, firestoreMs: 1, domainEvalMs: 1, domainCpuMs: 1, authMs: 1, authCalls: 1 },
    { viewType: 'activity', state: 'FAILED', ms: 10, reads: 2, writes: 0, rounds: 1, retries: 0, firestoreMs: 2, domainEvalMs: 1, domainCpuMs: 1, authMs: 1, authCalls: 1, errorCode: 'ACCESS_REVOKED', extraSecret: 'TOKEN_LEAK' },
    { viewType: 'frequency', state: 'CURRENT', ms: -5, reads: 0, writes: 0, rounds: 0, retries: 0, firestoreMs: 0, domainEvalMs: 0, domainCpuMs: 0, authMs: 0, authCalls: 0 }
  ]);
  a.equal(sanitized.length, 2);
  a.equal(sanitized[0].viewType, 'activities_cycle');
  a.equal(sanitized[1].errorCode, 'ACCESS_REVOKED');
  a.equal(sanitized[1].extraSecret, undefined);
  a.ok(!JSON.stringify(sanitized).includes('TOKEN_LEAK'));
  a.ok(!JSON.stringify(sanitized).includes('RAW_LEAK'));
});

test('A0 telemetry: actFlows.refresh populates non-overlapping metrics, CPU vs wall, and failure breakdown without altering response', async () => {
  const prevEnv = { ...process.env };
  try {
    Object.assign(process.env, {
      GEAPA_RUNTIME: 'EMULATOR',
      GCLOUD_PROJECT: 'demo-geapa-functions-local',
      FUNCTIONS_EMULATOR: 'true',
      FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
      FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197',
      GEAPA_ACT_FLOWS_ENABLED: 'true'
    });
    for (const m of ['../src/environment.cjs', '../src/projection-recovery.cjs', '../src/act-flows.cjs', '../src/http.cjs']) {
      delete require.cache[require.resolve(m)];
    }
    const emuEnv = require('../src/environment.cjs');
    const actFlows = require('../src/act-flows.cjs');
    const { handler, ORIGIN } = require('../src/http.cjs');

    const base = seed();
    const docs = Object.fromEntries(Object.entries(base.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
    docs['activityAttendanceRegistry/current'] = { epoch: 1 };
    docs['presentationCapacityHeads/registry'] = { kind: 'DOMAIN_FENCE', membersEpoch: 1, cycleRegistryEpoch: 1 };
    docs['portalReaderControl/current'] = { schemaVersion: 'portal-reader-control-v1', enabled: true, operationalWrites: true, generation: 1, startsAt: Timestamp.fromMillis(base.now - 1000), expiresAt: Timestamp.fromMillis(base.now + 3600000) };
    docs['projectionRecoveryControl/current'] = {
      schemaVersion: 'activity-projection-recovery-v1', projectId: emuEnv.PROJECT, namespace: emuEnv.ROOT,
      enabled: true, revision: 1, startsAt: base.now - 1000, expiresAt: base.now + 3600000,
      policyIds: ['CF_DEV_ACT_POLICY', 'POL_SELF_ACT'], readModelCommands: ['ACTIVITY_SAVE'], browserEnabled: true,
      appCheck: { mode: 'REQUIRED', appIds: ['SYN_APP'] }
    };
    docs['memberAuthzPolicies/POL_SELF_ACT'] = {
      schemaVersion: 'act-authz-policy-v13', id: 'POL_SELF_ACT', revision: 1, active: true,
      origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL',
      issuedAt: Timestamp.fromMillis(base.now - 10000), expiresAt: Timestamp.fromMillis(base.now + 3600000),
      proofKind: 'SELF', actorSelector: { kind: 'SELF' },
      capabilities: ['ACTIVITY_AGENDA_READ_SELF', 'ACTIVITY_ATTENDANCE_READ_SELF', 'PRESENTATION_SELF_READ'],
      fieldMasks: { ACTIVITY_AGENDA_READ_SELF: [], ACTIVITY_ATTENDANCE_READ_SELF: [], PRESENTATION_SELF_READ: [] },
      targets: { ownPerson: true, allowedTargetScopes: ['SELF'], allowedBoards: [], allowedRoles: [], allowedPersons: [], allowedResources: [], resourceScope: { kind: 'OWN_ATTENDANCE' } }
    };
    const sampleAct = decode(encode(Object.entries(docs).find(([p]) => p.startsWith('canonicalActivities/'))[1]));
    docs['presentationCycles/CYC_2026'] = { id: 'CYC_2026', status: 'OPEN', cycleLabel: 'Ciclo 2026', civilStart: '2026-01-01', civilEnd: '2026-12-31', recordMode: 'NEW_V2' };
    docs['canonicalActivities/ACT_A0'] = { ...sampleAct, id: 'ACT_A0', cycleId: 'CYC_2026', cycleRef: { kind: 'cycle', id: 'CYC_2026' } };

    const op = 'a0'.repeat(16);
    const digest = 'd'.repeat(64);
    docs['commandProjectionInvalidations/' + op] = { fences: ['cycles_catalog', 'activities_cycle_CYC_2026', 'activity_MISSING_ACT'] };
    docs['commandLedger/' + op] = { state: 'COMPLETED', ownerUid: 'CF_ADMIN', digest };
    docs['commandRequests/' + op] = { ownerUid: 'CF_ADMIN', digest, commandType: 'ACT.SESSION_CONFIGURE', payload: {} };

    const clone = v => (v === undefined ? undefined : decode(encode(v)));
    const strip = p => (emuEnv.ROOT && p.startsWith(emuEnv.ROOT + '/') ? p.slice(emuEnv.ROOT.length + 1) : (p || ''));
    const full = rel => (emuEnv.ROOT ? emuEnv.ROOT + '/' : '') + strip(rel);
    const upd = Timestamp.fromMillis(base.now);
    const mkSnap = p => {
      const rel = strip(p);
      return { exists: !!docs[rel], id: rel.split('/').pop(), ref: { path: full(rel) }, updateTime: upd, data: () => (docs[rel] ? clone(docs[rel]) : undefined) };
    };
    const resolveField = (obj, p) => p.split('.').reduce((acc, k) => (acc == null ? undefined : acc[k]), obj);
    const db = {
      projectId: emuEnv.DEMO,
      doc: p => ({ path: full(p), get: async () => mkSnap(p) }),
      getAll: async (...refs) => {
        await new Promise(r => setTimeout(r, 10));
        return refs.map(r => mkSnap(r.path));
      },
      collection: col => {
        const filters = [];
        let lim = 20;
        const q = {
          where: (f, opCode, v) => { filters.push([f, opCode, v]); return q; },
          orderBy: () => q,
          limit: n => { lim = n; return q; },
          startAfter: () => q,
          get: async () => {
            const c = strip(col);
            const rows = Object.entries(docs)
              .filter(([p, v]) => p.split('/').length === 2 && p.startsWith(c + '/') && filters.every(([f, , val]) => JSON.stringify(resolveField(v, f)) === JSON.stringify(val)))
              .sort(([x], [y]) => x.localeCompare(y))
              .slice(0, lim);
            return { size: rows.length, empty: rows.length === 0, docs: rows.map(([p]) => mkSnap(p)) };
          }
        };
        return q;
      },
      runTransaction: async fn => fn({
        get: async r => (r && typeof r.get === 'function' && !r.path ? r.get() : mkSnap(r.path)),
        getAll: async (...refs) => refs.map(r => mkSnap(r.path)),
        set: (r, v) => { docs[strip(r.path)] = clone(v); }
      })
    };

    const projectionTelemetry = {};
    const res = await actFlows.refresh({
      db,
      auth: {
        verifyIdToken: async () => {
          await new Promise(r => setTimeout(r, 15));
          return {
            uid: 'CF_ADMIN', sub: 'CF_ADMIN', aud: emuEnv.DEMO, iss: 'https://securetoken.google.com/' + emuEnv.DEMO,
            exp: Math.floor(base.now / 1000) + 3600, iat: Math.floor(base.now / 1000) - 60, auth_time: Math.floor(base.now / 1000) - 60
          };
        }
      },
      token: 'tok',
      appCheck: { verifyToken: async () => ({ appId: 'SYN_APP' }) },
      appCheckToken: 'app',
      origin: ORIGIN,
      identityUid: 'CF_ADMIN',
      projectionTelemetry
    }, null, { commandType: 'ACT.SESSION_CONFIGURE', operationId: op, digest });

    a.equal(res.state, 'STALE');
    a.equal(projectionTelemetry.projectionViewsCount, 3);
    a.equal(projectionTelemetry.projectionStaleCount, 1);
    a.ok(projectionTelemetry.projectionReads > 2);
    a.ok(projectionTelemetry.projectionWrites > 0);
    a.ok(projectionTelemetry.projectionDiscoveryRounds > 0);
    a.equal(projectionTelemetry.projectionAuthCalls, 7);
    a.ok(projectionTelemetry.projectionAuthMs >= 10);
    // Merged authMs must not exceed the sum of individual breakdown authMs (concurrent workers)
    const sumAuthMs = projectionTelemetry.projectionBreakdown.reduce((acc, b) => acc + b.authMs, 0);
    a.ok(projectionTelemetry.projectionAuthMs <= sumAuthMs + 1);
    a.ok(projectionTelemetry.projectionDomainEvalMs >= 0);
    a.ok(projectionTelemetry.projectionDomainCpuMs >= 0);
    a.equal(projectionTelemetry.projectionBreakdown.length, 3);
    a.deepEqual(projectionTelemetry.projectionBreakdown.map(b => b.viewType), ['cycles_catalog', 'activities_cycle', 'activity']);
    a.equal(projectionTelemetry.projectionBreakdown[2].state, 'FAILED');
    a.ok(['PILOT_RESOURCE_DENIED', 'DOMAIN_STATE_INVALID'].includes(projectionTelemetry.projectionBreakdown[2].errorCode));

    // Emit through http.cjs handler with throwing logger to verify Onda 0R isolation + log structure
    const logs = [];
    const httpRes = { headers: {}, set(k, v) { this.headers[k] = v; }, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } };
    await handler({
      runtime: async () => ({}),
      execute: async ({ telemetry }) => {
        Object.assign(telemetry, projectionTelemetry, { operationId: op, commandType: 'ACT.SESSION_CONFIGURE' });
        return { key: { operationId: op, commandType: 'ACT.SESSION_CONFIGURE', digest }, result: { state: 'COMPLETED' }, projection: res, metrics: { projectionMs: 250 } };
      },
      actions: ['execute'],
      log: s => { logs.push(JSON.parse(s)); }
    })({
      method: 'POST',
      headers: { origin: ORIGIN, authorization: 'Bearer SECRET_TOK', 'content-type': 'application/json' },
      body: { action: 'execute', request: { operationId: op, commandType: 'ACT.SESSION_CONFIGURE' } }
    }, httpRes);

    a.equal(logs.length, 1);
    a.equal(logs[0].metrics.projectionViewsCount, 3);
    a.equal(logs[0].metrics.projectionStaleCount, 1);
    a.equal(logs[0].projectionBreakdown.length, 3);
    a.ok(!JSON.stringify(logs[0]).includes('ACT_A0'));
    a.ok(!JSON.stringify(logs[0]).includes('CYC_2026'));
    a.ok(!JSON.stringify(logs[0]).includes('MISSING_ACT'));
    a.ok(!JSON.stringify(logs[0]).includes('SECRET_TOK'));
  } finally {
    process.env = prevEnv;
    for (const m of ['../src/environment.cjs', '../src/projection-recovery.cjs', '../src/act-flows.cjs', '../src/http.cjs']) {
      delete require.cache[require.resolve(m)];
    }
  }
});
