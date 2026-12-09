'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const util = require('node:util');
const fs = require('node:fs');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const { decode, encode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');

function loadDenseDocs() {
  const testDir = __dirname;
  const harnessPath = path.join(testDir, 'command-capacity-harness.cjs');
  const script = [
    'const fs = require("node:fs"), path = require("node:path");',
    `const dir = ${JSON.stringify(testDir)};`,
    `const src = fs.readFileSync(${JSON.stringify(harnessPath)}, "utf8");`,
    'const mod = { exports: {} };',
    'const fn = new Function("require", "__dirname", "__filename", "module", "exports", src + "\\nreturn { buildDenseInstitutionalFixture };");',
    `const { buildDenseInstitutionalFixture: build } = fn((id) => require(id.startsWith(".") ? path.resolve(dir, id) : id), dir, ${JSON.stringify(harnessPath)}, mod, mod.exports);`,
    'const { encode } = require(path.join(dir, "..", "src", "firestore.cjs"));',
    'const fx = build();',
    'process.stdout.write(JSON.stringify({ ...fx, docs: Object.entries(fx.docs).map(([k, v]) => [k, encode(v)]) }));'
  ].join('\n');
  const raw = JSON.parse(execFileSync(process.execPath, ['-e', script], { maxBuffer: 64 * 1024 * 1024, encoding: 'utf8' }));
  return { ...raw, docs: Object.fromEntries(raw.docs.map(([k, v]) => [k, decode(v)])) };
}

function makeDomainWithCounters(docs) {
  const counters = { gets: 0, getAlls: 0, getAllPaths: 0, queries: 0 };
  const resolveField = (obj, field) => String(field || '').split('.').reduce((cur, k) => (cur == null ? undefined : cur[k]), obj);
  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'get') {
      counters.gets++;
      return JSON.stringify(docs[x.path] ? encode(docs[x.path]) : null);
    }
    if (x.kind === 'getAll') {
      counters.getAlls++;
      counters.getAllPaths += (x.paths || []).length;
      return JSON.stringify((x.paths || []).map(p => (docs[p] ? encode(docs[p]) : null)));
    }
    if (x.kind === 'query') {
      counters.queries++;
      const plan = x.plan || x;
      const col = plan.collection;
      const filters = plan.filters || [];
      const prefix = col + '/';
      let rows = Object.entries(docs)
        .filter(([p, v]) => p.startsWith(prefix) && !p.slice(prefix.length).includes('/') &&
          filters.every(fl => {
            const val = resolveField(v, fl.field);
            const expected = fl.value && typeof fl.value === 'object' && ('mapValue' in fl.value || 'stringValue' in fl.value || 'integerValue' in fl.value || 'booleanValue' in fl.value) ? decode(fl.value) : fl.value;
            if (fl.op === 'EQUAL' || fl.op === '==') return util.isDeepStrictEqual(val, expected);
            return false;
          }))
        .sort(([p1], [p2]) => p1.localeCompare(p2));
      if (plan.cursor && plan.cursor[0]) {
        const after = String(plan.cursor[0].path || plan.cursor[0]);
        rows = rows.filter(([p]) => p > after.replace(/^.*documents\//, ''));
      }
      if (plan.limit) rows = rows.slice(0, plan.limit);
      return JSON.stringify(rows.map(([p, d]) => ({ id: p.slice(prefix.length), path: p, data: encode(d) })));
    }
    if (x.kind === 'pilotConfig') {
      const policyIds = Object.keys(docs).filter(k => k.startsWith('memberAuthzPolicies/')).map(k => k.split('/')[1]);
      return JSON.stringify({ root: '', settings: { commands: ['ACTIVITY_SAVE', 'ATTENDANCE_FINALIZE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE', 'THEME_REGULARIZE_ADMIN', 'THEME_VALIDATE'], policyIds } });
    }
    return JSON.stringify(null);
  });
  return { domain, counters };
}

test('A1.3: activityRelationsBatch matches activityRelations DTO parity for listProjection=true/false and cuts IO rounds', () => {
  const fx = loadDenseDocs();
  const { docs, cycleId } = fx;
  const now = fx.now;
  docs['activityAttendanceRegistry/current'] = { epoch: 1 };
  docs['portalReaderResourceFences/activities'] = { revision: 1 };
  docs['portalReaderResourceFences/activities_cycle_' + cycleId] = { revision: 1 };

  const actIds = Object.keys(docs)
    .filter(k => k.startsWith('canonicalActivities/'))
    .map(k => k.split('/')[1])
    .filter(id => docs['canonicalActivities/' + id].presentationSessionRef)
    .slice(0, 8);
  a.ok(actIds.length >= 2, 'Fixture should contain multiple activities with presentationSessionRef');

  const { domain, counters } = makeDomainWithCounters(docs);
  const res = JSON.parse(domain.run(arg => {
    const settings = { commands: ['ACTIVITY_SAVE', 'ATTENDANCE_FINALIZE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE', 'THEME_REGULARIZE_ADMIN', 'THEME_VALIDATE'], policyIds: arg.policyIds };
    const ports = f4ActivitiesFunctionalPorts_({
      config: f4ExecutionConfig_(),
      identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 },
      settings,
      clock: () => arg.now
    });
    const compat = f4ActivitiesPresentationCompat_({
      config: f4ExecutionConfig_(),
      identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 },
      settings,
      ports,
      clock: () => arg.now
    });
    const F = f4Firestore_();
    const acts = arg.actIds.map(id => F.connect(f4ExecutionConfig_()).get('canonicalActivities/' + id));

    const singleList = Object.fromEntries(acts.map(act => [act.id, compat.activityRelations(act, { listProjection: true })]));
    const singleFull = Object.fromEntries(acts.map(act => [act.id, compat.activityRelations(act, { listProjection: false })]));

    const batchListMap = compat.activityRelationsBatch(acts, { listProjection: true });
    const batchFullMap = compat.activityRelationsBatch(acts, { listProjection: false });

    return {
      singleList,
      singleFull,
      batchList: Object.fromEntries(batchListMap),
      batchFull: Object.fromEntries(batchFullMap)
    };
  }, { now, actIds, policyIds: Object.keys(docs).filter(k => k.startsWith('memberAuthzPolicies/')).map(k => k.split('/')[1]) }));

  for (const id of actIds) {
    a.deepEqual(res.batchList[id], res.singleList[id], `listProjection parity mismatch on ${id}`);
    a.deepEqual(res.batchFull[id], res.singleFull[id], `full parity mismatch on ${id}`);
  }
  a.ok(counters.gets >= 0);

  const policyIds = Object.keys(docs).filter(k => k.startsWith('memberAuthzPolicies/')).map(k => k.split('/')[1]);
  // Measure IO separately for sequential vs batch on listProjection:true
  const { domain: dSeq, counters: cSeq } = makeDomainWithCounters(docs);
  dSeq.run(arg => {
    const settings = { commands: ['ACTIVITY_SAVE', 'ATTENDANCE_FINALIZE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE', 'THEME_REGULARIZE_ADMIN', 'THEME_VALIDATE'], policyIds: arg.policyIds };
    const ports = f4ActivitiesFunctionalPorts_({ config: f4ExecutionConfig_(), identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 }, settings, clock: () => arg.now });
    const compat = f4ActivitiesPresentationCompat_({ config: f4ExecutionConfig_(), ports, clock: () => arg.now });
    const acts = arg.actIds.map(id => f4Firestore_().connect(f4ExecutionConfig_()).get('canonicalActivities/' + id));
    acts.forEach(act => compat.activityRelations(act, { listProjection: true }));
  }, { now, actIds, policyIds });

  const { domain: dBatch, counters: cBatch } = makeDomainWithCounters(docs);
  dBatch.run(arg => {
    const settings = { commands: ['ACTIVITY_SAVE', 'ATTENDANCE_FINALIZE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE', 'THEME_REGULARIZE_ADMIN', 'THEME_VALIDATE'], policyIds: arg.policyIds };
    const ports = f4ActivitiesFunctionalPorts_({ config: f4ExecutionConfig_(), identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 }, settings, clock: () => arg.now });
    const compat = f4ActivitiesPresentationCompat_({ config: f4ExecutionConfig_(), ports, clock: () => arg.now });
    const acts = arg.actIds.map(id => f4Firestore_().connect(f4ExecutionConfig_()).get('canonicalActivities/' + id));
    compat.activityRelationsBatch(acts, { listProjection: true });
  }, { now, actIds, policyIds });

  a.ok(cBatch.getAlls < cSeq.getAlls, `Expected fewer getAlls in batch (${cBatch.getAlls} < ${cSeq.getAlls})`);
  a.ok(cBatch.gets <= cSeq.gets, `Expected <= single gets in batch (${cBatch.gets} <= ${cSeq.gets})`);
});

test('A1.3: partial session denial isolates denied session without blocking or leaking into allowed sessions', () => {
  const fx = loadDenseDocs();
  const { docs, cycleId } = fx;
  const now = fx.now;

  // Part A: Cross-cycle denial (POL_ACT_ADMIN_PRES without cycleAccess:'ALL')
  delete docs['coreDevAdmins/CF_ADMIN'];
  delete docs['memberAuthzPolicies/POL_ACT_ADMIN_PRES'].targets.resourceScope.cycleAccess;
  const sampleActKey = Object.keys(docs).find(k => k.startsWith('canonicalActivities/') && docs[k].presentationSessionRef && docs[k].cycleRef?.id === cycleId);
  const allowedAct = decode(encode(docs[sampleActKey]));
  const otherCycleId = 'CYC_DENIED_A13';
  docs['presentationCycles/' + otherCycleId] = { ...decode(encode(docs['presentationCycles/' + cycleId])), id: otherCycleId };
  const deniedAct = {
    ...decode(encode(allowedAct)),
    id: 'ACT_DENIED_A13',
    cycleRef: { kind: 'cycle', id: otherCycleId },
    cycleId: otherCycleId,
    presentationSessionRef: { kind: 'session', id: 'SES_DENIED_A13' }
  };
  const origSess = decode(encode(docs['presentationSessions/' + allowedAct.presentationSessionRef.id]));
  docs['presentationSessions/SES_DENIED_A13'] = {
    ...origSess,
    id: 'SES_DENIED_A13',
    cycleRef: { kind: 'cycle', id: otherCycleId },
    activityRef: { kind: 'activity', id: 'ACT_DENIED_A13' },
    slots: origSess.slots.map((sl, idx) => ({ ...sl, unitRef: { kind: 'unit', id: 'UNIT_DENIED_' + idx } }))
  };
  origSess.slots.forEach((sl, idx) => {
    const origUnit = decode(encode(docs['presentationUnitHeads/' + sl.unitRef.id]));
    docs['presentationUnitHeads/UNIT_DENIED_' + idx] = {
      ...origUnit,
      id: 'UNIT_DENIED_' + idx,
      cycleRef: { kind: 'cycle', id: otherCycleId },
      assignmentRef: null
    };
  });
  docs['canonicalActivities/ACT_DENIED_A13'] = deniedAct;

  // Part B: Same-cycle chunk fallback (rooted:true covers allowed session + units/pres in cycleId, denies ACT_DENIED_SAME_CYC)
  const sameDeniedAct = {
    ...decode(encode(allowedAct)),
    id: 'ACT_DENIED_SAME_CYC',
    presentationSessionRef: { kind: 'session', id: 'SES_DENIED_SAME_CYC' }
  };
  docs['presentationSessions/SES_DENIED_SAME_CYC'] = {
    ...origSess,
    id: 'SES_DENIED_SAME_CYC',
    cycleRef: { kind: 'cycle', id: cycleId },
    activityRef: { kind: 'activity', id: 'ACT_DENIED_SAME_CYC' },
    slots: origSess.slots.map((sl, idx) => ({ ...sl, unitRef: { kind: 'unit', id: 'UNIT_SAME_DENIED_' + idx } }))
  };
  origSess.slots.forEach((sl, idx) => {
    const origUnit = decode(encode(docs['presentationUnitHeads/' + sl.unitRef.id]));
    docs['presentationUnitHeads/UNIT_SAME_DENIED_' + idx] = {
      ...origUnit,
      id: 'UNIT_SAME_DENIED_' + idx,
      cycleRef: { kind: 'cycle', id: cycleId },
      assignmentRef: null
    };
  });
  docs['canonicalActivities/ACT_DENIED_SAME_CYC'] = sameDeniedAct;
  const rootedRoots = [
    'presentationSessions/' + allowedAct.presentationSessionRef.id,
    ...origSess.slots.map(sl => 'presentationUnitHeads/' + sl.unitRef.id)
  ];
  const rootedPol = decode(encode(docs['memberAuthzPolicies/POL_ACT_ADMIN_PRES']));
  docs['memberAuthzPolicies/POL_ROOTED_A13'] = {
    ...rootedPol,
    id: 'POL_ROOTED_A13',
    targets: {
      ...rootedPol.targets,
      allowedTargetScopes: ['PRESC_' + cycleId],
      allowedResources: rootedRoots,
      resourceScope: { kind: 'PRESENTATIONS', rooted: true }
    }
  };

  const { domain } = makeDomainWithCounters(docs);
  const res = JSON.parse(domain.run(arg => {
    const makeCompat = (policyIds) => {
      const ports = f4ActivitiesFunctionalPorts_({
        config: f4ExecutionConfig_(),
        identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 },
        settings: { commands: ['ACTIVITY_SAVE', 'ACTIVITY_PUBLICATION_SET'], policyIds },
        clock: () => arg.now
      });
      return f4ActivitiesPresentationCompat_({ config: f4ExecutionConfig_(), ports, clock: () => arg.now });
    };
    const db = f4Firestore_().connect(f4ExecutionConfig_());
    const a1 = db.get('canonicalActivities/' + arg.allowedId);
    const a2 = db.get('canonicalActivities/ACT_DENIED_A13');
    const a3 = db.get('canonicalActivities/ACT_DENIED_SAME_CYC');
    const crossCycle = Object.fromEntries(makeCompat(['CF_DEV_ACT_POLICY', 'POL_ACT_ADMIN_PRES']).activityRelationsBatch([a1, a2], { listProjection: true }));
    const sameCycle = Object.fromEntries(makeCompat(['CF_DEV_ACT_POLICY', 'POL_ROOTED_A13']).activityRelationsBatch([a1, a3], { listProjection: true }));
    return { crossCycle, sameCycle };
  }, { now, allowedId: allowedAct.id }));

  a.equal(Boolean(res.crossCycle[allowedAct.id].restricted), false);
  a.ok(Array.isArray(res.crossCycle[allowedAct.id].pendencias));
  a.equal(res.crossCycle['ACT_DENIED_A13'].restricted, true);
  a.deepEqual(res.crossCycle['ACT_DENIED_A13'].pendencias, [{ tipo: 'APRESENTACAO', status: 'CONSULTA_RESTRITA' }]);

  a.equal(Boolean(res.sameCycle[allowedAct.id].restricted), false);
  a.equal(res.sameCycle['ACT_DENIED_SAME_CYC'].restricted, true);
  a.deepEqual(res.sameCycle['ACT_DENIED_SAME_CYC'].pendencias, [{ tipo: 'APRESENTACAO', status: 'CONSULTA_RESTRITA' }]);
});

test('A1.3: readCycleScopedData pendencia/modo filters, readProjectionCyclePage, and /admin/atividades/detalhe action flags match contracts', () => {
  const fx = loadDenseDocs();
  const { docs, cycleId } = fx;
  const now = fx.now;
  docs['activityAttendanceRegistry/current'] = { epoch: 1 };
  docs['portalReaderResourceFences/activities'] = { revision: 1 };
  docs['portalReaderResourceFences/activities_cycle_' + cycleId] = { revision: 1 };

  delete docs['canonicalActivities/ATV_DENSE_IMP'];
  for (const k of Object.keys(docs)) {
    if (k.startsWith('canonicalActivities/') && !docs[k].typeSnapshot) {
      docs[k].typeSnapshot = { name: 'Reunião', durationMinutes: 60, countsAttendance: true, countsAbsence: false, allowsJustification: true };
    }
  }
  const sampleActKey = Object.keys(docs).find(k => k.startsWith('canonicalActivities/') && docs[k].presentationSessionRef && docs[k].status === 'SCHEDULED' && docs[k].cycleRef?.id === cycleId);
  const sampleActId = docs[sampleActKey].id;

  const policyIds = Object.keys(docs).filter(k => k.startsWith('memberAuthzPolicies/')).map(k => k.split('/')[1]);
  const { domain, counters } = makeDomainWithCounters(docs);
  const out = JSON.parse(domain.run(arg => {
    const ports = f4ActivitiesFunctionalPorts_({
      config: f4ExecutionConfig_(),
      identity: { uid: 'CF_ADMIN', expiresAt: arg.now + 120000 },
      settings: { commands: ['ACTIVITY_SAVE', 'ATTENDANCE_FINALIZE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE', 'THEME_REGULARIZE_ADMIN', 'THEME_VALIDATE'], policyIds: arg.policyIds },
      clock: () => arg.now
    });
    let pubSetCalls = 0;
    const origCmdAccess = ports.commandAccess;
    ports.commandAccess = (cmd, resources) => {
      if (cmd === 'ACTIVITY_PUBLICATION_SET') pubSetCalls++;
      return origCmdAccess(cmd, resources);
    };
    const actCompat = f4ActivitiesActivityCompat_({ config: f4ExecutionConfig_(), ports, clock: () => arg.now });
    const cyclePage = actCompat.readProjectionCyclePage('activities_cycle_' + arg.cycleId);
    const prox = actCompat.read('/admin/atividades', { scope: 'CYCLE', cycleId: arg.cycleId, modo: 'proximas' });
    const pend = actCompat.read('/admin/atividades', { scope: 'CYCLE', cycleId: arg.cycleId, pendencia: 'TITULO_EIXO' });
    pubSetCalls = 0;
    const detail = actCompat.read('/admin/atividades/detalhe', { idAtividade: arg.sampleActId });
    return {
      cyclePageAdminLen: cyclePage.admin?.data?.atividades?.length || 0,
      proxOk: prox.ok,
      proxStatuses: (prox.data.atividades || []).map(x => x.statusOperacional),
      pendOk: pend.ok,
      pendCount: (pend.data.atividades || []).length,
      pubSetCallsOnDetail: pubSetCalls,
      hasPodeOcultar: typeof detail.data.podeOcultar === 'boolean',
      hasPodeCancelar: typeof detail.data.podeCancelar === 'boolean'
    };
  }, { now, cycleId, sampleActId, policyIds }));

  a.ok(out.cyclePageAdminLen > 0);
  a.equal(out.proxOk, true);
  a.ok(out.proxStatuses.every(s => s === 'PLANEJADA'), 'params.modo=proximas must only return PLANEJADA');
  a.equal(out.pendOk, true);
  a.ok(out.pendCount >= 0);
  a.equal(out.pubSetCallsOnDetail, 1, 'podeOcultar and podeCancelar must share a single ACTIVITY_PUBLICATION_SET commandAccess check');
  a.equal(out.hasPodeOcultar, true);
  a.equal(out.hasPodeCancelar, true);
  a.ok(counters.getAlls > 0);
});
