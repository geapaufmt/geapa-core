'use strict';
const { test } = require('node:test');
const a = require('node:assert/strict');
const util = require('node:util');
const { seed } = require('./fixtures.cjs');
const { decode, encode } = require('../src/firestore.cjs');
const { createDomain } = require('../src/domain.cjs');
const { readerQuery } = require('../src/reader-query.cjs');
const { queryPlan } = require('../src/query.cjs');
const env = require('../src/environment.cjs');

const ref = (kind, id, parent) => (parent ? { kind, id, parent } : { kind, id });
const clone = v => (v === undefined ? undefined : decode(encode(v)));
const nodeConfig = { environment: 'DEV', projectId: env.PROJECT, database: '(default)', host: 'firestore.googleapis.com', port: 443 };
const stripRoot = p => (env.ROOT && p.startsWith(env.ROOT + '/')) ? p.slice(env.ROOT.length + 1) : p;

const COMMANDS = [
  'ACTIVITY_SAVE', 'ACTIVITY_PUBLICATION_SET', 'ACTIVITY_REALIZE', 'ACTIVITY_REPLACE',
  'ACTIVITY_ADMIN_REVIEW', 'ATTENDANCE_ROSTER_APPLY', 'ATTENDANCE_SAVE_DRAFT',
  'ATTENDANCE_FINALIZE', 'ATTENDANCE_REOPEN', 'ACTIVITY_RECTIFICATION_PROPOSE',
  'ACTIVITY_RECTIFICATION_DECIDE', 'ACTIVITY_RECTIFICATION_REVOKE',
  'THEME_REGULARIZE_ADMIN', 'MEMBER_PRESENTATION_ACTIVITY_CREATE',
  'CYCLE_CREATE', 'CYCLE_GOVERNANCE_EDIT', 'ACTIVITY_SEMESTER_SAVE',
  'CYCLE_FREQUENCY_PLAN_SAVE', 'CYCLE_FREQUENCY_PLAN_APPROVE', 'CYCLE_FREQUENCY_PLAN_RECOGNIZE',
  'CONFIG_DRAFT_SAVE', 'PORTAL_OPERATIONAL_PREFERENCE_SET'
];

function createHarness(customize = () => {}) {
  const f = seed();
  const now = f.now;
  const docs = Object.fromEntries(Object.entries(f.docs).map(([p, v]) => [p, decode({ mapValue: v })]));
  for (const p of Object.keys(docs)) {
    if (p.startsWith('coreDevAdmins/') || p.startsWith('presentationCycles/') || p.startsWith('canonicalActivities/') || p.startsWith('presentationUnitHeads/') || p.startsWith('academicSemesters/')) {
      delete docs[p];
    }
  }
  const put = (col, id, data) => { docs[col + '/' + id] = { id, revision: 1, schemaVersion: 'act-v2-candidate', recordMode: 'NEW_V2', ...data }; };

  docs['memberAuthzPolicies/CF_DEV_ACT_POLICY'] = {
    ...clone(docs['memberAuthzPolicies/CF_DEV_ACT_POLICY']),
    capabilities: ['ACTIVITY_BOARD_READ', 'ACTIVITY_MANAGE', 'ACTIVITY_REALIZATION_MANAGE'],
    fieldMasks: { ACTIVITY_BOARD_READ: [], ACTIVITY_MANAGE: [], ACTIVITY_REALIZATION_MANAGE: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['ACTIVITIES'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: [], resourceScope: { kind: 'ACTIVITIES' } }
  };
  docs['memberAuthzPolicies/POL_PRES_ADMIN'] = {
    schemaVersion: 'act-authz-policy-v13', id: 'POL_PRES_ADMIN', revision: 1, active: true,
    origin: 'ACT_CANONICAL_APPROVAL', approvalRef: 'SYN_APPROVAL',
    issuedAt: decode({ timestampValue: new Date(now - 10000).toISOString() }),
    expiresAt: decode({ timestampValue: new Date(now + 3600000).toISOString() }),
    proofKind: 'ROLE', actorSelector: { kind: 'ROLE', roleKey: 'DIRETOR_ADMINISTRATIVO', group: 'DIRETORIA', actorScope: 'ADMINISTRACAO' },
    capabilities: ['PRESENTATION_BOARD_READ', 'PRESENTATION_THEME_REVIEW', 'PRESENTATION_PLAN_MANAGE', 'PRESENTATION_REALIZATION_RECOGNIZE'],
    fieldMasks: { PRESENTATION_BOARD_READ: [], PRESENTATION_THEME_REVIEW: [], PRESENTATION_PLAN_MANAGE: [], PRESENTATION_REALIZATION_RECOGNIZE: [] },
    targets: { ownPerson: false, allowedTargetScopes: ['PRESENTATIONS_PLAN'], allowedBoards: [], allowedRoles: [], allowedPersons: ['PES-000001'], allowedResources: [], resourceScope: { kind: 'PRESENTATIONS', cycleAccess: 'ALL' } }
  };
  const policyIds = ['CF_DEV_ACT_POLICY', 'POL_PRES_ADMIN'];

  put('presentationCapacityHeads', 'registry', { kind: 'DOMAIN_FENCE', membersEpoch: 1, cycleRegistryEpoch: 1 });
  put('activityAttendanceRegistry', 'current', { epoch: 1 });
  put('activityFrequencyPeriods', 'PER_1', { approved: true, label: 'Periodo 1', civilStart: '2026-01-01', civilEnd: '2026-12-31', unit: 'ACTIVITY', justifiedMode: 'EXCLUDE', excusedMode: 'EXCLUDE' });
  put('activityPolicies', 'POL_ATT', {
    approved: true, active: true, cycleRef: ref('cycle', 'CYC_01'), label: 'Padrao',
    frequencyBasis: { periodRef: ref('frequencyPeriod', 'PER_1'), unit: 'ACTIVITY', justifiedMode: 'EXCLUDE', excusedMode: 'EXCLUDE' },
    opensBeforeMinutes: 1440, closesAfterMinutes: 1440, previousJustificationDays: 2, justificationAfterDays: 2, acceptLateJustification: true
  });

  customize(docs, { now, put, clone, ref });

  const metrics = { docReads: 0, queryCalls: 0, queryDocs: 0, queries: [] };
  const resetMetrics = () => { metrics.docReads = 0; metrics.queryCalls = 0; metrics.queryDocs = 0; metrics.queries = []; };
  const resolveField = (obj, path) => path.split('.').reduce((acc, k) => (acc == null ? undefined : acc[k]), obj);

  const domain = createDomain(raw => {
    const x = JSON.parse(raw);
    if (x.kind === 'query') {
      metrics.queryCalls++;
      const fakeDb = {
        doc: p => ({ _path: p }),
        collection: () => ({ where() { return this; }, orderBy() { return this; }, limit() { return this; }, startAfter() { return this; } })
      };
      readerQuery(fakeDb, x.plan, decode);

      let rows = Object.entries(docs).filter(([p, v]) =>
        p.split('/').length === 2 &&
        p.startsWith(x.plan.collection + '/') &&
        x.plan.filters.every(fl => util.isDeepStrictEqual(resolveField(v, fl.field), decode(fl.value)))
      );

      // Firestore excludes documents missing any ordered field.
      const order = x.plan.order || [{ field: '__name__', direction: 'ASCENDING' }];
      const explicitOrderFields = order.filter(o => o.field !== '__name__').map(o => o.field);
      rows = rows.filter(([, v]) => explicitOrderFields.every(f => resolveField(v, f) !== undefined && resolveField(v, f) !== null));

      const cmpTuple = (aEntry, bEntry) => {
        for (const o of order) {
          const av = o.field === '__name__' ? aEntry[0] : String(resolveField(aEntry[1], o.field));
          const bv = o.field === '__name__' ? bEntry[0] : String(resolveField(bEntry[1], o.field));
          if (av !== bv) {
            const c = av < bv ? -1 : 1;
            return o.direction === 'DESCENDING' ? -c : c;
          }
        }
        return 0;
      };
      rows.sort(cmpTuple);

      const fullPrefix = 'projects/' + nodeConfig.projectId + '/databases/(default)/documents/' + (env.ROOT ? env.ROOT + '/' : '');
      if (x.plan.cursor && x.plan.cursor.length) {
        const cursorValues = x.plan.cursor.map((part, idx) => {
          if (part.referenceValue) return part.referenceValue.slice(fullPrefix.length);
          return String(decode(part));
        });
        rows = rows.filter(entry => {
          for (let i = 0; i < order.length; i++) {
            const o = order[i];
            const ev = o.field === '__name__' ? entry[0] : String(resolveField(entry[1], o.field));
            const cv = cursorValues[i];
            if (ev !== cv) {
              return o.direction === 'DESCENDING' ? ev < cv : ev > cv;
            }
          }
          return false;
        });
      }

      const sliced = rows.slice(0, x.plan.limit);
      metrics.queryDocs += sliced.length;
      metrics.queries.push({ collection: x.plan.collection, limit: x.plan.limit, returned: sliced.length, order });
      return JSON.stringify(sliced.map(([path, data]) => ({ path, data: encode(data) })));
    }
    if (x.kind === 'get') {
      metrics.docReads++;
      const p = stripRoot(x.path);
      return JSON.stringify(docs[p] ? encode(docs[p]) : null);
    }
    if (x.kind === 'getAll') {
      metrics.docReads += (x.paths || []).length;
      return JSON.stringify((x.paths || []).map(rawPath => { const p = stripRoot(rawPath); return docs[p] ? encode(docs[p]) : null; }));
    }
    if (x.kind === 'write') return JSON.stringify(null);
    if (x.kind === 'guard' || x.kind === 'inspect') return JSON.stringify({ environment: 'DEV', projectId: nodeConfig.projectId, database: '(default)', readSet: [] });
    if (x.kind === 'auditClock' || x.kind === 'preparationClock') return JSON.stringify(now);
    if (x.kind === 'pilotConfig') return JSON.stringify({ root: env.ROOT, executor: 'CANONICAL_READ_ONLY', settings: { commands: COMMANDS, policyIds } });
    throw Error('UNEXPECTED_IO_' + x.kind);
  });

  function read(route, params = {}, uid = 'CF_ADMIN') {
    resetMetrics();
    const res = JSON.parse(domain.run(arg => {
      nodeIdentity({ uid: arg.uid, expiresAt: arg.now + 60000 });
      return nodeActRead({ route: arg.route, params: arg.params });
    }, { route, params, uid, now }));
    return { result: res, metrics: { ...metrics } };
  }

  return { docs, now, read };
}

test('cycles pagination: few records (< pageSize) returns all without nextCursor', () => {
  const h = createHarness((docs, { put }) => {
    put('presentationCycles', 'CYC_01', { status: 'OPEN', cycleLabel: 'Ciclo 01', civilStart: '2026-01-01', civilEnd: '2026-12-31' });
    put('presentationCycles', 'CYC_02', { status: 'DRAFT', cycleLabel: 'Ciclo 02', civilStart: '2027-01-01', civilEnd: '2027-12-31' });
  });
  const res = h.read('/admin/ciclos-semestres', {});
  a.equal(res.result.ok, true);
  a.equal(res.result.data.cycles.length, 2);
  a.equal(res.result.data.pagination.page, 1);
  a.equal(res.result.data.pagination.pageSize, 15);
  a.equal(res.result.data.pagination.hasMore, false);
  a.equal(res.result.data.pagination.nextCursor, null);
  a.deepEqual(res.result.data.paginationConfig, { parameterId: 'CICLOS_ITENS_POR_PAGINA', pageSize: 15, allowedPageSizes: [10, 15, 20, 25], source: 'DEFAULT_FALLBACK' });
});

test('cycles pagination: traverses 35 cycles across pages using CICLOS_ITENS_POR_PAGINA without full scan or duplicates', () => {
  const h = createHarness((docs, { put, ref }) => {
    docs['institutionalOperationalParameters/CICLOS_ITENS_POR_PAGINA'] = { schemaVersion: 'institutional-operational-parameter-v1', id: 'CICLOS_ITENS_POR_PAGINA', revision: 2, value: 10, mode: 'DIRECT' };
    for (let i = 1; i <= 35; i++) {
      const id = 'CYC_' + String(i).padStart(2, '0');
      put('presentationCycles', id, {
        status: i % 3 === 0 ? 'CLOSED' : i % 2 === 0 ? 'DRAFT' : 'OPEN',
        recordMode: i === 35 ? 'HISTORICAL_PARTIAL' : 'NEW_V2',
        cycleLabel: 'Ciclo ' + String(i).padStart(2, '0'),
        civilStart: i === 34 ? null : '2026-' + String(((i - 1) % 12) + 1).padStart(2, '0') + '-01',
        civilEnd: '2026-12-31',
        academicSemesterRefs: i === 1 ? [ref('academicSemester', 'SEM_1')] : []
      });
    }
    put('academicSemesters', 'SEM_1', { label: '2026/1', civilStart: '2026-01-01', civilEnd: '2026-06-30', status: 'ACTIVE', cycleId: 'CYC_01' });
  });

  const seen = [];
  let cursor = undefined;
  for (let expectedPage = 1; expectedPage <= 4; expectedPage++) {
    const r = h.read('/admin/ciclos-semestres', cursor ? { cursor } : {});
    const d = r.result.data;
    a.equal(d.pagination.page, expectedPage);
    a.equal(d.pagination.pageSize, 10);
    a.equal(d.pagination.hasPrev, expectedPage > 1);
    a.equal(d.cycles.length, expectedPage < 4 ? 10 : 5);
    // Single bounded query on presentationCycles per page (limit 11), never scanning all 35
    const cycQueries = r.metrics.queries.filter(q => q.collection === 'presentationCycles');
    a.equal(cycQueries.length, 1);
    a.equal(cycQueries[0].limit, 11);
    seen.push(...d.cycles.map(c => c.id));
    if (expectedPage < 4) {
      a.equal(d.pagination.hasMore, true);
      a.ok(d.pagination.nextCursor);
      cursor = d.pagination.nextCursor;
    } else {
      a.equal(d.pagination.hasMore, false);
      a.equal(d.pagination.nextCursor, null);
    }
  }
  a.equal(seen.length, 35);
  a.equal(new Set(seen).size, 35);
  a.ok(seen.includes('CYC_34')); // Missing civilStart included in canonical order
  a.ok(seen.includes('CYC_35')); // HISTORICAL_PARTIAL included
});

test('cycles pagination: deterministic tie-breaking on equal civilStart in start-desc and start-asc', () => {
  const h = createHarness((docs, { put }) => {
    docs['institutionalOperationalParameters/CICLOS_ITENS_POR_PAGINA'] = { schemaVersion: 'institutional-operational-parameter-v1', id: 'CICLOS_ITENS_POR_PAGINA', revision: 1, value: 10, mode: 'DIRECT' };
    for (let i = 1; i <= 15; i++) {
      put('presentationCycles', 'SYN_' + String(i).padStart(2, '0'), {
        status: 'OPEN',
        cycleLabel: 'Sintético ' + i,
        civilStart: i <= 12 ? '2026-01-01' : '2027-01-01',
        civilEnd: '2027-12-31'
      });
    }
  });

  const p1 = h.read('/admin/ciclos-semestres', { order: 'start-desc' }).result.data;
  a.equal(p1.cycles.length, 10);
  a.equal(p1.pagination.hasMore, true);
  a.deepEqual(p1.cycles.slice(0, 3).map(c => c.id), ['SYN_15', 'SYN_14', 'SYN_13']);
  const p2 = h.read('/admin/ciclos-semestres', { order: 'start-desc', cursor: p1.pagination.nextCursor }).result.data;
  a.equal(p2.cycles.length, 5);
  a.equal(p2.pagination.hasMore, false);
  const allDesc = [...p1.cycles, ...p2.cycles].map(c => c.id);
  a.equal(new Set(allDesc).size, 15);
  a.deepEqual(allDesc, [
    'SYN_15', 'SYN_14', 'SYN_13',
    'SYN_12', 'SYN_11', 'SYN_10', 'SYN_09', 'SYN_08', 'SYN_07', 'SYN_06', 'SYN_05', 'SYN_04', 'SYN_03', 'SYN_02', 'SYN_01'
  ]);

  const asc1 = h.read('/admin/ciclos-semestres', { order: 'start-asc' }).result.data;
  const asc2 = h.read('/admin/ciclos-semestres', { order: 'start-asc', cursor: asc1.pagination.nextCursor }).result.data;
  a.deepEqual([...asc1.cycles, ...asc2.cycles].map(c => c.id), [
    'SYN_01', 'SYN_02', 'SYN_03', 'SYN_04', 'SYN_05', 'SYN_06', 'SYN_07', 'SYN_08', 'SYN_09', 'SYN_10', 'SYN_11', 'SYN_12',
    'SYN_13', 'SYN_14', 'SYN_15'
  ]);
});

test('cycles pagination: status & search filters, client pageSize rejection, invalid cursor & fence/parameter invalidation', () => {
  const h = createHarness((docs, { put }) => {
    docs['institutionalOperationalParameters/CICLOS_ITENS_POR_PAGINA'] = { schemaVersion: 'institutional-operational-parameter-v1', id: 'CICLOS_ITENS_POR_PAGINA', revision: 1, value: 10, mode: 'DIRECT' };
    docs['portalReaderResourceFences/cycles_catalog'] = { schemaVersion: 'portal-reader-resource-fence-v1', id: 'cycles_catalog', revision: 3 };
    for (let i = 1; i <= 24; i++) {
      put('presentationCycles', 'CYC_' + String(i).padStart(2, '0'), {
        status: i % 2 === 0 ? 'OPEN' : 'DRAFT',
        cycleLabel: i % 4 === 0 ? 'Ciclo Especial ' + i : 'Ciclo Comum ' + i,
        civilStart: '2026-01-01',
        civilEnd: '2026-12-31'
      });
    }
  });

  // Status + search filter with pagination
  const filtered1 = h.read('/admin/ciclos-semestres', { status: 'OPEN', search: 'Especial' }).result.data;
  a.equal(filtered1.cycles.length, 6);
  a.equal(filtered1.pagination.hasMore, false);

  // Reject client pageSize manipulation
  a.throws(() => h.read('/admin/ciclos-semestres', { pageSize: 50 }), /VALIDATION_ERROR/);
  a.throws(() => h.read('/admin/ciclos-semestres', { pageSize: 10 }), /VALIDATION_ERROR/);

  // Reject invalid cursor
  a.throws(() => h.read('/admin/ciclos-semestres', { cursor: { bad: true } }), /COMMAND_PAYLOAD_INVALID/);
  a.throws(() => h.read('/admin/ciclos-semestres', { cursor: { scopeKey: 'wrong', pageSize: 10, fenceRevision: 3, direction: 'NEXT', afterId: 'CYC_01' } }), /STALE_REVISION/);

  // Valid cursor on page 1
  const page1 = h.read('/admin/ciclos-semestres', {}).result.data;
  a.ok(page1.pagination.nextCursor);

  // Filter change invalidates cursor
  a.throws(() => h.read('/admin/ciclos-semestres', { status: 'OPEN', cursor: page1.pagination.nextCursor }), /STALE_REVISION/);

  // Parameter change (CICLOS_ITENS_POR_PAGINA -> 15) invalidates cursor
  h.docs['institutionalOperationalParameters/CICLOS_ITENS_POR_PAGINA'].value = 15;
  a.throws(() => h.read('/admin/ciclos-semestres', { cursor: page1.pagination.nextCursor }), /STALE_REVISION/);

  // Restore pageSize, simulate cycle added during navigation (fence bump) -> invalidates cursor
  h.docs['institutionalOperationalParameters/CICLOS_ITENS_POR_PAGINA'].value = 10;
  h.docs['portalReaderResourceFences/cycles_catalog'].revision = 4;
  a.throws(() => h.read('/admin/ciclos-semestres', { cursor: page1.pagination.nextCursor }), /STALE_REVISION/);
});

test('C4: /atividades/modelo/membros-apresentadores resolves O(1) with cycleId, filters unitHeads by cycleRef, and exits early without SCOPE_TOO_LARGE across 100+ cycles', () => {
  const h = createHarness((docs, { now, put, clone, ref }) => {
    const typeBase = {
      name: 'Apresentação de Membro', countsAttendance: true, countsAbsence: true, allowsJustification: true,
      durationMinutes: 60, visibility: 'MEMBERS', status: 'ACTIVE', attendancePolicyRef: ref('attendancePolicy', 'POL_ATT'),
      portalModel: { type: 'APRESENTACAO', subtype: 'APRESENTACAO_MEMBRO', memberPresentation: true, principalRole: 'APRESENTADOR' }
    };
    put('activityTypes', 'TYP_MEMBRO', typeBase);
    for (let i = 1; i <= 110; i++) {
      const cid = 'CYC_' + String(i).padStart(3, '0');
      put('presentationCycles', cid, { status: i <= 65 ? 'OPEN' : 'DRAFT', cycleLabel: 'Ciclo ' + i, civilStart: '2026-01-01', civilEnd: '2026-12-31' });
      put('presentationUnitHeads', 'UNIT_' + cid, {
        cycleRef: ref('cycle', cid),
        personRef: ref('person', 'PES-000001'),
        obligationRef: ref('obligation', 'OB_' + cid)
      });
      put('presentationObligations', 'OB_' + cid, { incidenceState: 'INCIDENT', result: 'OPEN', cycleRef: ref('cycle', cid) });
    }
    docs['memberAuthzPolicies/POL_PRES_ADMIN'].targets.allowedTargetScopes.push('PRESC_CYC_001');
  });

  // 1) With explicit cycleId: O(1) cycle read + filtered unitHeads (1 doc, not 110!)
  const withCycle = h.read('/atividades/modelo/membros-apresentadores', { idConfig: 'TYP_MEMBRO', referencia: '2026-06-15', cycleId: 'CYC_001' });
  a.equal(withCycle.result.ok, true);
  a.equal(withCycle.result.data.membros.length, 1);
  a.equal(withCycle.result.data.membros[0].idCiclo, 'CYC_001');
  const unitQueries = withCycle.metrics.queries.filter(q => q.collection === 'presentationUnitHeads');
  a.equal(unitQueries.length, 1);
  a.equal(unitQueries[0].returned, 1);
  a.equal(withCycle.metrics.queries.filter(q => q.collection === 'presentationCycles').length, 0);

  // 2) Without cycleId across 65 OPEN cycles: early-exit returns UNAMBIGUOUS_OPEN_CYCLE_REQUIRED (CONFIG_CAPABILITY_DISABLED), NOT SCOPE_TOO_LARGE
  a.throws(
    () => h.read('/atividades/modelo/membros-apresentadores', { idConfig: 'TYP_MEMBRO', referencia: '2026-06-15' }),
    err => err.code === 'CONFIG_CAPABILITY_DISABLED'
  );

  // 3) queryPlan allowlist accepts presentationUnitHeads(cycleRef) and presentationCycles(status)
  const fakeDb = { doc: p => ({ _path: p }), collection: () => ({ where() { return this; }, orderBy() { return this; }, limit() { return this; }, startAfter() { return this; } }) };
  queryPlan(fakeDb, { collection: 'presentationUnitHeads', filters: [{ field: 'cycleRef', op: 'EQUAL', value: encode({ kind: 'cycle', id: 'CYC_001' }) }], limit: 20, order: [{ field: '__name__', direction: 'ASCENDING' }] }, decode, false);
  queryPlan(fakeDb, { collection: 'presentationCycles', filters: [{ field: 'status', op: 'EQUAL', value: encode('OPEN') }], limit: 20, order: [{ field: '__name__', direction: 'ASCENDING' }] }, decode, false);
});

test('Codex regression: search tolerates >80-char labels, filtered scan bounds doc cache (<720) with continuation across pages, and cycleFor fails closed on non-exhausted >200 OPEN cycles', () => {
  const h = createHarness((docs, { put }) => {
    docs['institutionalOperationalParameters/CICLOS_ITENS_POR_PAGINA'] = {
      schemaVersion: 'institutional-operational-parameter-v1',
      id: 'CICLOS_ITENS_POR_PAGINA',
      revision: 2,
      value: 25,
      mode: 'DIRECT'
    };
    put('activityTypes', 'TYP_MEMBRO', {
      name: 'Apresentação de Membro', countsAttendance: true, countsAbsence: true, allowsJustification: true,
      durationMinutes: 60, visibility: 'MEMBERS', status: 'ACTIVE', attendancePolicyRef: { kind: 'attendancePolicy', id: 'POL_ATT' },
      portalModel: { type: 'APRESENTACAO', subtype: 'APRESENTACAO_MEMBRO', memberPresentation: true, principalRole: 'APRESENTADOR' }
    });
    for (let i = 1; i <= 250; i++) {
      put('presentationPolicyReferences', 'POL_REF_' + i, { usage: 'CYCLE', approved: true, active: false, label: 'Ref ' + i });
    }
    for (let i = 1; i <= 405; i++) {
      const cid = 'CYC_' + String(i).padStart(3, '0');
      put('presentationCycles', cid, {
        status: i <= 210 ? 'OPEN' : 'DRAFT',
        cycleLabel: i === 405
          ? 'Ciclo institucional muito longo ' + 'X'.repeat(55) + ' UNICO_ALVO_405'
          : 'Ciclo de apresentacao regular numero ' + String(i).padStart(3, '0') + ' com titulo extenso',
        civilStart: i === 1 ? '2026-01-01' : i === 205 ? '2026-01-01' : '2027-01-01',
        civilEnd: i === 1 ? '2026-12-31' : i === 205 ? '2026-12-31' : '2027-12-31'
      });
    }
  });

  // Search >80-char labels & bound filtered scan to 160 cycle docs per page even at pageSize=25 with 250 dependency docs
  const page1 = h.read('/admin/ciclos-semestres', { search: 'UNICO_ALVO_405' }).result.data;
  a.equal(page1.cycles.length, 0);
  a.equal(page1.pagination.hasMore, true);
  a.equal(page1.pagination.nextCursor.afterId, 'CYC_160');

  const page2 = h.read('/admin/ciclos-semestres', { search: 'UNICO_ALVO_405', cursor: page1.pagination.nextCursor }).result.data;
  a.equal(page2.cycles.length, 0);
  a.equal(page2.pagination.hasMore, true);
  a.equal(page2.pagination.nextCursor.afterId, 'CYC_320');

  const page3 = h.read('/admin/ciclos-semestres', { search: 'UNICO_ALVO_405', cursor: page2.pagination.nextCursor }).result.data;
  a.equal(page3.cycles.length, 1);
  a.equal(page3.cycles[0].id, 'CYC_405');
  a.equal(page3.pagination.hasMore, false);

  // Without cycleId, >200 OPEN cycles where match 1 is in page 1 and match 2 is at position 205 must fail closed (SCOPE_TOO_LARGE)
  a.throws(
    () => h.read('/atividades/modelo/membros-apresentadores', { idConfig: 'TYP_MEMBRO', referencia: '2026-06-15' }),
    err => err.code === 'SCOPE_TOO_LARGE' && err.reasonCode === 'OPEN_CYCLE_SCAN_INCOMPLETE'
  );
});
