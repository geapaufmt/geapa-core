'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const { Timestamp } = require('firebase-admin/firestore');
const { encode, decode } = require('../src/firestore.cjs');
const { queryPlan } = require('../src/query.cjs');
const { readerQuery } = require('../src/reader-query.cjs');
const { memberQuery } = require('../src/member-query.cjs');
const { createDomain } = require('../src/domain.cjs');
const { PROJECT, ROOT } = require('../src/environment.cjs');
const {
  normalizeIndex,
  validateCanonicalIntegrity,
  compareIndexes
} = require('../scripts/compare-firestore-indexes.cjs');

const CANONICAL_PATH = path.resolve(__dirname, '../firestore.indexes.json');
const GOVERNANCE_PATH = path.resolve(__dirname, '../docs/firestore-indexes-governance.json');

const canonicalDoc = JSON.parse(fs.readFileSync(CANONICAL_PATH, 'utf8'));
const governanceDoc = JSON.parse(fs.readFileSync(GOVERNANCE_PATH, 'utf8'));
const canonicalIndexes = canonicalDoc.indexes.map(normalizeIndex);

function makeRecordingDb(captured) {
  return {
    doc(p) {
      return { path: p, id: p.split('/').pop() };
    },
    collection(colPath) {
      const stripped = ROOT && colPath.startsWith(ROOT + '/') ? colPath.slice(ROOT.length + 1) : colPath;
      const collectionGroup = stripped.split('/').pop();
      const record = {
        collectionPath: stripped,
        collectionGroup,
        scope: 'COLLECTION',
        wheres: [],
        orders: [],
        limit: null,
        startAfterCount: 0
      };
      captured.push(record);
      const q = {
        where(field, op, value) {
          record.wheres.push({
            field: typeof field === 'string' ? field : '__name__',
            op,
            value
          });
          return q;
        },
        orderBy(field, direction = 'asc') {
          record.orders.push({
            field: typeof field === 'string' ? field : '__name__',
            direction: direction === 'desc' ? 'DESCENDING' : 'ASCENDING'
          });
          return q;
        },
        limit(n) {
          record.limit = n;
          return q;
        },
        startAfter(...vals) {
          record.startAfterCount = vals.length;
          return q;
        }
      };
      return q;
    }
  };
}

function analyzeQuerySemantics(record) {
  const eqFields = new Set();
  const arrayFields = new Set();
  const rangeFields = new Set();

  for (const w of record.wheres) {
    if (w.op === '==') eqFields.add(w.field);
    else if (w.op === 'array-contains') arrayFields.add(w.field);
    else if (['<', '<=', '>', '>=', '!='].includes(w.op)) rangeFields.add(w.field);
    else throw new Error(`UNSUPPORTED_OPERATOR_IN_COVERAGE: ${w.op}`);
  }

  // Firestore appends __name__ automatically using the direction of the last orderBy, or ASCENDING.
  const effectiveOrder = record.orders.map((o) => ({ ...o }));
  if (!effectiveOrder.some((o) => o.field === '__name__')) {
    const lastDir = effectiveOrder.length ? effectiveOrder[effectiveOrder.length - 1].direction : 'ASCENDING';
    effectiveOrder.push({ field: '__name__', direction: lastDir });
  }

  return {
    collectionGroup: record.collectionGroup,
    scope: record.scope || 'COLLECTION',
    eqFields,
    arrayFields,
    rangeFields,
    effectiveOrder
  };
}

function requiresCompositeIndex(record) {
  const sem = analyzeQuerySemantics(record);
  if (sem.scope === 'COLLECTION_GROUP') {
    const emptyFilters = sem.eqFields.size === 0 && sem.arrayFields.size === 0 && sem.rangeFields.size === 0;
    if (emptyFilters && sem.effectiveOrder.length === 1 && sem.effectiveOrder[0].field === '__name__') {
      return false;
    }
    return true;
  }

  // Single-field indexes in COLLECTION mode:
  // 1) No equality/array filters, optional inequality on X, orderBy [__name__ ASC] or [X dir, __name__ sameDir]
  if (sem.eqFields.size === 0 && sem.arrayFields.size === 0) {
    if (sem.rangeFields.size === 0 && sem.effectiveOrder.length === 1 &&
      sem.effectiveOrder[0].field === '__name__' && sem.effectiveOrder[0].direction === 'ASCENDING') {
      return false;
    }
    if (sem.effectiveOrder.length === 2 && sem.effectiveOrder[1].field === '__name__' &&
      sem.effectiveOrder[0].direction === sem.effectiveOrder[1].direction) {
      if (sem.rangeFields.size === 0 || (sem.rangeFields.size === 1 && sem.rangeFields.has(sem.effectiveOrder[0].field))) {
        return false;
      }
    }
  }

  // 2) Exactly one equality or one array-contains filter, no range filters, and orderBy [__name__ ASC]
  if (sem.rangeFields.size === 0 && sem.effectiveOrder.length === 1 &&
    sem.effectiveOrder[0].field === '__name__' && sem.effectiveOrder[0].direction === 'ASCENDING') {
    if ((sem.eqFields.size === 1 && sem.arrayFields.size === 0) ||
      (sem.eqFields.size === 0 && sem.arrayFields.size === 1)) {
      return false;
    }
  }

  return true;
}

function indexCoversQuery(record, index) {
  const sem = analyzeQuerySemantics(record);
  if (index.collectionGroup !== sem.collectionGroup || index.queryScope !== sem.scope) return false;

  // Firestore allows equality/array fields in any permutation as the index prefix,
  // followed by the ordered fields (including inequality field first and __name__ tie-breaker).
  const prefixCount = sem.eqFields.size + sem.arrayFields.size;
  if (index.fields.length !== prefixCount + sem.effectiveOrder.length) return false;

  const matchedPrefix = new Set();
  for (let i = 0; i < prefixCount; i++) {
    const f = index.fields[i];
    if (matchedPrefix.has(f.fieldPath)) return false;
    matchedPrefix.add(f.fieldPath);
    if (sem.arrayFields.has(f.fieldPath)) {
      if (f.arrayConfig !== 'CONTAINS') return false;
    } else if (sem.eqFields.has(f.fieldPath)) {
      if (f.order !== 'ASCENDING' && f.order !== 'DESCENDING') return false;
    } else {
      return false;
    }
  }

  for (let j = 0; j < sem.effectiveOrder.length; j++) {
    const f = index.fields[prefixCount + j];
    const o = sem.effectiveOrder[j];
    if (f.fieldPath !== o.field || f.order !== o.direction) return false;
  }

  // In Firestore, when a range/inequality filter is present, the first orderBy field must be a range field.
  if (sem.rangeFields.size > 0 && !sem.rangeFields.has(sem.effectiveOrder[0]?.field)) return false;
  for (const rf of sem.rangeFields) {
    if (!sem.effectiveOrder.some((o) => o.field === rf)) return false;
  }
  return true;
}

function findCoveringIndex(record, indexes = canonicalIndexes) {
  return indexes.find((idx) => indexCoversQuery(record, idx)) || null;
}

function assertQueryCovered(record, label, indexes = canonicalIndexes) {
  const needsComposite = requiresCompositeIndex(record);
  const covering = findCoveringIndex(record, indexes);
  if (needsComposite && !covering) {
    const sem = analyzeQuerySemantics(record);
    assert.fail(
      `Missing composite index for ${label}: collectionGroup=${sem.collectionGroup}, ` +
      `eq=[${[...sem.eqFields].join(',')}], array=[${[...sem.arrayFields].join(',')}], ` +
      `range=[${[...sem.rangeFields].join(',')}], order=${JSON.stringify(sem.effectiveOrder)}`
    );
  }
  return { needsComposite, covering };
}

function docPrefix(col) {
  return `projects/${PROJECT}/databases/(default)/documents/${ROOT ? ROOT + '/' : ''}${col}/`;
}

function sampleFilterValue(collection, field) {
  if (field === 'cycleRef') return encode({ kind: 'cycle', id: 'CYC_2026' });
  if (field === 'personRef') return encode({ kind: 'person', id: 'PES-000001' });
  if (field === 'unitRef') return encode({ kind: 'unit', id: 'UNIT_01' });
  if (field === 'presentationRef') return encode({ kind: 'presentation', id: 'APR-2026-1-0001' });
  if (field === 'activityRef') return encode({ resolution: 'RESOLVED', ref: { kind: 'activity', id: 'ATV-2026-1-0001' } });
  if (field === 'ownerPersonRef') return encode('PES-000001');
  if (field === 'personRef.ref.id') return encode('PES-000001');
  if (field === 'activityRef.id') return encode('ATV-2026-1-0001');
  if (field === 'idDiretoria') return encode('DIR_2026');
  if (field === 'boardId') return encode('DIR_2026');
  if (field === 'cycleId') return encode('CYC_2026');
  if (field === 'academicSemesterId') return encode('SEM_2026_1');
  if (field === 'state') return encode('PENDING');
  if (field === 'status') return encode(collection === 'canonicalActivities' ? 'OCCURRED' : collection === 'presentationCycles' ? 'OPEN' : 'PENDENTE');
  if (field === 'workflowState') return encode('WAITING');
  if (field === 'usage') return encode('MATERIAL_PROVIDER');
  if (field === 'recordMode') return encode('HISTORICAL_PARTIAL');
  if (field === 'idPessoa') return encode('PES-000001');
  if (field === 'holderId') return encode('PES-000001');
  if (field === 'effect') return encode('REGULAR_ENROLLMENT_VERIFIED');
  if (field === 'areaScopeKey') return encode('ADMINISTRACAO');
  if (field === 'action') return encode('GRANT_ISSUE');
  throw new Error(`NO_SAMPLE_FILTER_VALUE_FOR ${collection}.${field}`);
}

test('Canonical firestore.indexes.json and governance metadata pass structural integrity', () => {
  const integrity = validateCanonicalIntegrity(canonicalDoc, governanceDoc);
  assert.equal(integrity.valid, true, JSON.stringify(integrity.errors));
  assert.equal(integrity.count, 69);

  // Explicit verification of Q9 (ASCENDING) and preserved historical sibling (DESCENDING).
  const q9Asc = canonicalIndexes.find((idx) =>
    idx.collectionGroup === 'calendarAssignments' &&
    idx.queryScope === 'COLLECTION' &&
    JSON.stringify(idx.fields) === JSON.stringify([
      { fieldPath: 'unitRef', order: 'ASCENDING' },
      { fieldPath: 'createdAt', order: 'DESCENDING' },
      { fieldPath: '__name__', order: 'ASCENDING' }
    ])
  );
  const q9Desc = canonicalIndexes.find((idx) =>
    idx.collectionGroup === 'calendarAssignments' &&
    idx.queryScope === 'COLLECTION' &&
    JSON.stringify(idx.fields) === JSON.stringify([
      { fieldPath: 'unitRef', order: 'ASCENDING' },
      { fieldPath: 'createdAt', order: 'DESCENDING' },
      { fieldPath: '__name__', order: 'DESCENDING' }
    ])
  );
  assert.ok(q9Asc && q9Asc.hasExplicitName, 'Q9 ASC index must have explicit __name__: ASCENDING');
  assert.ok(q9Desc && q9Desc.hasExplicitName, 'Historical calendarAssignments DESC index must be preserved');
});

test('src/query.cjs: every allowed collection and filter shape is covered', () => {
  const captured = [];
  const db = makeRecordingDb(captured);
  const ascOrder = [{ field: '__name__', direction: 'ASCENDING' }];

  const cases = [
    { collection: 'calendarAssignments', filters: [{ field: 'cycleRef', op: 'EQUAL', value: sampleFilterValue('calendarAssignments', 'cycleRef') }], limit: 1 },
    { collection: 'canonicalActivities', filters: [], limit: 100 },
    { collection: 'canonicalActivities', filters: [{ field: 'cycleRef', op: 'EQUAL', value: sampleFilterValue('canonicalActivities', 'cycleRef') }], limit: 100 },
    { collection: 'canonicalActivities', filters: [{ field: 'recordMode', op: 'EQUAL', value: sampleFilterValue('canonicalActivities', 'recordMode') }], limit: 100 },
    { collection: 'presentationArtifacts', filters: [], limit: 100 },
    { collection: 'presentationArtifacts', filters: [{ field: 'activityRef', op: 'EQUAL', value: sampleFilterValue('presentationArtifacts', 'activityRef') }], limit: 100 },
    { collection: 'activityAttendance', filters: [{ field: 'ownerPersonRef', op: 'EQUAL', value: sampleFilterValue('activityAttendance', 'ownerPersonRef') }], limit: 20 },
    { collection: 'memberAggregateHeads', filters: [], limit: 20 },
    { collection: 'presentationSessions', filters: [{ field: 'cycleRef', op: 'EQUAL', value: sampleFilterValue('presentationSessions', 'cycleRef') }], limit: 20 },
    { collection: 'presentationObligations', filters: [{ field: 'cycleRef', op: 'EQUAL', value: sampleFilterValue('presentationObligations', 'cycleRef') }], limit: 20 },
    { collection: 'activityTypes', filters: [], limit: 20 },
    { collection: 'academicSemesters', filters: [], limit: 20 },
    { collection: 'presentationCycles', filters: [], limit: 20 },
    { collection: 'presentationCycles', filters: [{ field: 'status', op: 'EQUAL', value: sampleFilterValue('presentationCycles', 'status') }], limit: 20 },
    { collection: 'presentationUnitHeads', filters: [], limit: 20 },
    { collection: 'presentationUnitHeads', filters: [{ field: 'cycleRef', op: 'EQUAL', value: sampleFilterValue('presentationUnitHeads', 'cycleRef') }], limit: 20 },
    { collection: 'presentationCorrectionOpportunities', filters: [{ field: 'presentationRef', op: 'EQUAL', value: sampleFilterValue('presentationCorrectionOpportunities', 'presentationRef') }], limit: 20 },
    { collection: 'activityPolicies', filters: [], limit: 20 },
    { collection: 'activityRectificationProposals', filters: [{ field: 'activityRef.id', op: 'EQUAL', value: sampleFilterValue('activityRectificationProposals', 'activityRef.id') }], limit: 20 },
    { collection: 'memberFunctions', filters: [{ field: 'idDiretoria', op: 'EQUAL', value: sampleFilterValue('memberFunctions', 'idDiretoria') }], limit: 20 },
    { collection: 'memberCourseCatalog', filters: [], limit: 100 },
    { collection: 'memberEvidenceAttestations', filters: [{ field: 'holderId', op: 'EQUAL', value: sampleFilterValue('memberEvidenceAttestations', 'holderId') }], limit: 20 },
    { collection: 'memberEvidenceAttestations', filters: [{ field: 'effect', op: 'EQUAL', value: sampleFilterValue('memberEvidenceAttestations', 'effect') }], limit: 100 }
  ];

  // Ensure every collection listed in src/query.cjs is exercised.
  const querySrc = fs.readFileSync(path.resolve(__dirname, '../src/query.cjs'), 'utf8');
  const match = /\!\[([^\]]+)\]\.includes\(plan\.collection\)/.exec(querySrc);
  assert.ok(match, 'Unable to parse allowed collection list from src/query.cjs');
  const sourceCollections = [...match[1].matchAll(/'([^']+)'/g)].map((m) => m[1]).sort();
  const testedCollections = [...new Set(cases.map((c) => c.collection))].sort();
  assert.deepEqual(testedCollections, sourceCollections);

  for (const c of cases) {
    const startIdx = captured.length;
    queryPlan(db, {
      collection: c.collection,
      filters: c.filters,
      order: ascOrder,
      limit: c.limit,
      ...(c.collection === 'calendarAssignments' ? {} : { cursor: [{ referenceValue: docPrefix(c.collection) + 'DOC_01' }] })
    }, decode, false);
    assert.equal(captured.length, startIdx + 1);
    assertQueryCovered(captured[startIdx], `query.cjs:${c.collection}:${c.filters.map((f) => f.field).join('+') || 'ALL'}`);
  }
});

test('src/reader-query.cjs: every static shape, composite filter, dynamic subcollection and Q9 tie-breaker is covered', () => {
  const captured = [];
  const db = makeRecordingDb(captured);
  const src = fs.readFileSync(path.resolve(__dirname, '../src/reader-query.cjs'), 'utf8');

  // Parse shapes object dynamically from src/reader-query.cjs so any added shape must be covered.
  const shapesMatch = /const\s+material\s*=\s*(\[[\s\S]*?\]);[\s\S]*?const\s+shapes\s*=\s*(\{[\s\S]*?\});/.exec(src);
  assert.ok(shapesMatch, 'Could not parse shapes map from src/reader-query.cjs');
  const materialCols = JSON.parse(shapesMatch[1].replace(/'/g, '"'));
  const shapesObj = Function(`"use strict"; return (${shapesMatch[2]});`)();
  for (const m of materialCols) shapesObj[m] = [['presentationRef']];

  let compositeCount = 0;
  let singleFieldCount = 0;

  for (const [collection, shapeList] of Object.entries(shapesObj)) {
    for (const shape of shapeList) {
      const order = collection === 'calendarAssignments'
        ? [{ field: 'createdAt', direction: 'DESCENDING' }, { field: '__name__', direction: 'ASCENDING' }]
        : [{ field: '__name__', direction: 'ASCENDING' }];
      const cursor = collection === 'calendarAssignments'
        ? [encode(Timestamp.fromMillis(1700000000000)), { referenceValue: docPrefix(collection) + 'DOC_01' }]
        : [{ referenceValue: docPrefix(collection) + 'DOC_01' }];
      const filters = shape.map((field) => ({
        field,
        op: 'EQUAL',
        value: sampleFilterValue(collection, field)
      }));

      const idxBefore = captured.length;
      readerQuery(db, { collection, filters, order, limit: 20, cursor }, decode);
      assert.equal(captured.length, idxBefore + 1);
      const res = assertQueryCovered(captured[idxBefore], `reader-query.cjs:${collection}:${shape.join('+') || 'ALL'}`);
      if (res.needsComposite) compositeCount++;
      else singleFieldCount++;
    }
  }

  // Dynamic subcollection: presentationCycles/<cycleId>/configRevisions
  const cfgBefore = captured.length;
  readerQuery(db, {
    collection: 'presentationCycles/CYC_2026/configRevisions',
    filters: [],
    order: [{ field: '__name__', direction: 'ASCENDING' }],
    limit: 21,
    cursor: [{ referenceValue: docPrefix('presentationCycles/CYC_2026/configRevisions') + 'REV_1' }]
  }, decode);
  assertQueryCovered(captured[cfgBefore], 'reader-query.cjs:configRevisions:ALL');

  // presentationCycles start-desc and start-asc single-field orders
  for (const dir of ['DESCENDING', 'ASCENDING']) {
    const cycBefore = captured.length;
    readerQuery(db, {
      collection: 'presentationCycles',
      filters: [],
      order: [{ field: 'civilStart', direction: dir }, { field: '__name__', direction: dir }],
      limit: 25,
      cursor: [encode('2026-01-01'), { referenceValue: docPrefix('presentationCycles') + 'CYC_01' }]
    }, decode);
    const cycCov = assertQueryCovered(captured[cycBefore], `reader-query.cjs:presentationCycles:civilStart_${dir}`);
    assert.equal(cycCov.needsComposite, false);
  }

  // Verify the 3 composite shapes in reader-query.cjs specifically hit composite indexes.
  assert.equal(compositeCount, 3);
  assert.ok(singleFieldCount >= 28);
});

test('src/member-query.cjs: all 16 voluntary request combinations, profile corrections, and unit heads are covered', () => {
  const captured = [];
  const db = makeRecordingDb(captured);

  // 1) memberAuthBindings
  {
    const idx = captured.length;
    memberQuery(db, {
      collection: 'memberAuthBindings',
      filters: [{ field: 'idPessoa', op: 'EQUAL', value: encode('PES-000001') }],
      order: [{ field: '__name__', direction: 'ASCENDING' }],
      limit: 2
    }, decode);
    assertQueryCovered(captured[idx], 'member-query.cjs:memberAuthBindings');
  }

  // 1b) memberCurrentStates (dynamic /admin/pessoas discovery: state ==, orderBy __name__ ASC)
  {
    const idx = captured.length;
    memberQuery(db, {
      collection: 'memberCurrentStates',
      filters: [{ field: 'state', op: 'EQUAL', value: encode('MEMBRO_INGRESSANTE') }],
      order: [{ field: '__name__', direction: 'ASCENDING' }],
      limit: 20,
      cursor: [{ referenceValue: `projects/${PROJECT}/databases/(default)/documents/${ROOT ? ROOT + '/' : ''}memberCurrentStates/PES-000100` }]
    }, decode);
    const cov = assertQueryCovered(captured[idx], 'member-query.cjs:memberCurrentStates');
    assert.equal(cov.needsComposite, false);
  }

  // 2) presentationUnitHeads (personRef ==, orderBy id ASC)
  {
    const idx = captured.length;
    memberQuery(db, {
      collection: 'presentationUnitHeads',
      filters: [{ field: 'personRef', op: 'EQUAL', value: encode({ kind: 'person', id: 'PES-000001' }) }],
      order: [{ field: 'id', direction: 'ASCENDING' }],
      limit: 20,
      cursor: [encode('UNIT_01')]
    }, decode);
    const cov = assertQueryCovered(captured[idx], 'member-query.cjs:presentationUnitHeads');
    assert.equal(cov.needsComposite, true);
  }

  // 3) memberAggregateHeads & memberEnrollments (no filter and id >)
  for (const col of ['memberAggregateHeads', 'memberEnrollments']) {
    for (const filters of [[], [{ field: 'id', op: 'GREATER_THAN', value: encode('ID_001') }]]) {
      const idx = captured.length;
      memberQuery(db, {
        collection: col,
        filters,
        order: [{ field: 'id', direction: 'ASCENDING' }],
        limit: 20
      }, decode);
      assertQueryCovered(captured[idx], `member-query.cjs:${col}:${filters.length ? 'id>' : 'ALL'}`);
    }
  }

  // 4) memberProfileCorrections: all 4 subsets of [status, field] + optional id > + both permutations
  const mpcFields = ['status', 'field'];
  for (let mask = 0; mask < 4; mask++) {
    const selected = mpcFields.filter((_, i) => mask & (1 << i));
    const ordersToTest = selected.length === 2 ? [selected, [...selected].reverse()] : [selected];
    for (const perm of ordersToTest) {
      for (const withIdGt of [false, true]) {
        const filters = perm.map((f) => ({
          field: f,
          op: 'EQUAL',
          value: encode(f === 'status' ? 'PENDENTE' : 'displayName')
        }));
        if (withIdGt) filters.push({ field: 'id', op: 'GREATER_THAN', value: encode('CORR_001') });
        const idx = captured.length;
        memberQuery(db, {
          collection: 'memberProfileCorrections',
          filters,
          order: [{ field: 'id', direction: 'ASCENDING' }],
          limit: 10
        }, decode);
        assertQueryCovered(captured[idx], `member-query.cjs:memberProfileCorrections:${perm.join('+') || 'ALL'}:idGt=${withIdGt}`);
      }
    }
  }

  // 5) memberVoluntaryRequests: all 16 subsets of [status, modality, personId, semesterId] + createdAt range bounds
  const mvrFields = ['status', 'modality', 'personId', 'semesterId'];
  const sampleMvrVal = {
    status: 'EM_ANALISE',
    modality: 'DESLIGAMENTO_APOS_HOMOLOGACAO',
    personId: 'PES-000001',
    semesterId: 'SEM_2026_1'
  };
  const rangeVariants = [
    [],
    [{ field: 'createdAt', op: 'GREATER_THAN_OR_EQUAL', value: encode(Timestamp.fromMillis(1700000000000)) }],
    [{ field: 'createdAt', op: 'LESS_THAN', value: encode(Timestamp.fromMillis(1700100000000)) }],
    [
      { field: 'createdAt', op: 'GREATER_THAN_OR_EQUAL', value: encode(Timestamp.fromMillis(1700000000000)) },
      { field: 'createdAt', op: 'LESS_THAN', value: encode(Timestamp.fromMillis(1700100000000)) }
    ]
  ];

  let mvrCases = 0;
  for (let mask = 0; mask < 16; mask++) {
    const selected = mvrFields.filter((_, i) => mask & (1 << i));
    const ordersToTest = selected.length >= 2 ? [selected, [...selected].reverse()] : [selected];
    for (const perm of ordersToTest) {
      for (const range of rangeVariants) {
        const filters = [
          ...perm.map((f) => ({ field: f, op: 'EQUAL', value: encode(sampleMvrVal[f]) })),
          ...range
        ];
        const idx = captured.length;
        memberQuery(db, {
          collection: 'memberVoluntaryRequests',
          filters,
          order: [{ field: 'createdAt', direction: 'DESCENDING' }, { field: 'id', direction: 'ASCENDING' }],
          limit: 10,
          cursor: [encode(Timestamp.fromMillis(1700050000000)), encode('a'.repeat(32))]
        }, decode);
        const cov = assertQueryCovered(captured[idx], `member-query.cjs:memberVoluntaryRequests:${perm.join('+') || 'ALL'}:range=${range.length}`);
        assert.equal(cov.needsComposite, true);
        mvrCases++;
      }
    }
  }
  assert.ok(mvrCases >= 64);

  // Confirm documented unreferenced syntactic branch: memberVoluntaryRequests with id > has no composite index because callers use cursor [Timestamp, id].
  const syntacticIdx = captured.length;
  memberQuery(db, {
    collection: 'memberVoluntaryRequests',
    filters: [{ field: 'id', op: 'GREATER_THAN', value: encode('REQ_001') }],
    order: [{ field: 'createdAt', direction: 'DESCENDING' }, { field: 'id', direction: 'ASCENDING' }],
    limit: 10
  }, decode);
  assert.equal(findCoveringIndex(captured[syntacticIdx]), null);
  assert.ok(
    governanceDoc.unreferencedSyntacticBranches.some(
      (b) => b.module === 'backend/functions-node/src/member-query.cjs' && b.collectionGroup === 'memberVoluntaryRequests'
    ),
    'Unreferenced id > branch on memberVoluntaryRequests must remain documented in governance metadata'
  );
});

test('Domain query contracts (117_act_query_contracts.gs & 138_act_configured_jobs.gs): active specs covered and dormant/custody explicitly accounted', () => {
  const domain = createDomain(() => 'null');
  const qInfo = JSON.parse(domain.run(`() => {
    const q = f4ActivitiesQueries_({ authorize(){}, revalidate(){}, sanitize(){}, cursor:{}, db:{} });
    return { specs: q.specs, collections: q.collections };
  }`));

  const dormantIds = new Set(governanceDoc.dormantQueriesNotProvisionedInProd.map((d) => d.queryId));
  const custodyIds = new Set(governanceDoc.blockedCustodySpecs.map((b) => b.queryId));

  const uncoveredActive = [];
  const observedDormant = [];

  for (const [id, sp] of Object.entries(qInfo.specs)) {
    const base = id.split('-')[0];
    const route = sp[2];
    if (route === 'CUSTODY') {
      assert.ok(custodyIds.has(id), `Blocked CUSTODY spec ${id} must be documented in governance`);
      continue;
    }

    let col = qInfo.collections[id] || qInfo.collections[base];
    if (id === 'Q12-admin') col = 'presentationBoardViews';
    if (id === 'Q13-core') col = 'presentationCorrectionOpportunities';
    if (id === 'Q24-review') col = 'presentationMaterialReviews';
    if (id === 'Q25-reconcile') col = 'commandReconciliation';

    const whereFields = sp[0].split(' ').filter(Boolean);
    if (col === 'presentationMemberViews' && route === 'OWN') {
      col = 'items';
      if (!whereFields.includes('personId')) whereFields.push('personId');
      if (!whereFields.includes('schemaVersion')) whereFields.push('schemaVersion');
    }
    if (route === 'AGENDA' || route === 'DRAFT') {
      if (!whereFields.includes('schemaVersion')) whereFields.push('schemaVersion');
    }
    if (['Q20', 'Q21', 'Q24-items'].includes(id)) {
      const idx = whereFields.indexOf('parentRef');
      if (idx >= 0) whereFields.splice(idx, 1);
      col = id === 'Q21' ? 'configRevisions' : id === 'Q20' ? 'revisions' : 'items';
    }

    const orders = sp[1].split(',').map((v) => ({
      field: v.trim().split(' ')[0],
      direction: v.includes('DESC') ? 'DESCENDING' : 'ASCENDING'
    }));
    if (!orders.some((o) => o.field === '__name__')) {
      orders.push({ field: '__name__', direction: 'ASCENDING' });
    }

    const syntheticRecord = {
      collectionGroup: col,
      scope: 'COLLECTION',
      wheres: whereFields.map((f) => ({ field: f, op: '==', value: 'x' })),
      orders
    };

    const needsComposite = requiresCompositeIndex(syntheticRecord);
    const hit = findCoveringIndex(syntheticRecord);
    if (needsComposite && !hit) {
      if (dormantIds.has(id)) {
        observedDormant.push(id);
      } else {
        uncoveredActive.push({ id, col, whereFields, orders });
      }
    }
  }

  assert.deepEqual(uncoveredActive, [], 'Active non-dormant domain specs missing PROD index coverage');
  assert.deepEqual(observedDormant.sort(), [...dormantIds].sort(), 'Dormant query set drifted from governance doc');

  // Also validate 138_act_configured_jobs.gs dynamic queries (Q22 THEMATIC_TACIT and Q13S CORRECTION_EXPIRE).
  assertQueryCovered({
    collectionGroup: 'presentationThematicRequests',
    scope: 'COLLECTION',
    wheres: [
      { field: 'cycleRef', op: '==' },
      { field: 'clockState', op: '==' },
      { field: 'nextEvaluationAt', op: '<=' }
    ],
    orders: [{ field: 'nextEvaluationAt', direction: 'ASCENDING' }, { field: '__name__', direction: 'ASCENDING' }]
  }, '138_act_configured_jobs.gs:THEMATIC_TACIT');

  assertQueryCovered({
    collectionGroup: 'presentationCorrectionOpportunities',
    scope: 'COLLECTION',
    wheres: [
      { field: 'status', op: '==' },
      { field: 'dueAt', op: '<' }
    ],
    orders: [{ field: 'dueAt', direction: 'ASCENDING' }, { field: '__name__', direction: 'ASCENDING' }]
  }, '138_act_configured_jobs.gs:CORRECTION_EXPIRE');
});

test('Negative controls: removing Q9, dropping an MVR index, flipping scope or direction fails detection', () => {
  // 1) Removing Q9 ASC while keeping historical DESC variant MUST fail coverage for calendarAssignments.
  const withoutQ9 = canonicalIndexes.filter((idx) => !(
    idx.collectionGroup === 'calendarAssignments' &&
    idx.fields.at(-1)?.fieldPath === '__name__' &&
    idx.fields.at(-1)?.order === 'ASCENDING'
  ));
  const captured = [];
  const db = makeRecordingDb(captured);
  readerQuery(db, {
    collection: 'calendarAssignments',
    filters: [{ field: 'unitRef', op: 'EQUAL', value: sampleFilterValue('calendarAssignments', 'unitRef') }],
    order: [{ field: 'createdAt', direction: 'DESCENDING' }, { field: '__name__', direction: 'ASCENDING' }],
    limit: 20
  }, decode);
  assert.equal(findCoveringIndex(captured[0], withoutQ9), null, 'Historical DESC index must NOT falsely cover Q9 ASC');

  // 2) Removing one of the 16 memberVoluntaryRequests indexes MUST fail coverage.
  const mvrIdxPos = canonicalIndexes.findIndex((idx) =>
    idx.collectionGroup === 'memberVoluntaryRequests' &&
    idx.fields.length === 5 &&
    idx.fields[0].fieldPath === 'status' &&
    idx.fields[1].fieldPath === 'personId'
  );
  assert.ok(mvrIdxPos >= 0);
  const withoutOneMvr = canonicalIndexes.filter((_, i) => i !== mvrIdxPos);
  const cap2 = [];
  memberQuery(makeRecordingDb(cap2), {
    collection: 'memberVoluntaryRequests',
    filters: [
      { field: 'status', op: 'EQUAL', value: encode('EM_ANALISE') },
      { field: 'personId', op: 'EQUAL', value: encode('PES-000001') }
    ],
    order: [{ field: 'createdAt', direction: 'DESCENDING' }, { field: 'id', direction: 'ASCENDING' }],
    limit: 10
  }, decode);
  assert.equal(findCoveringIndex(cap2[0], withoutOneMvr), null);

  // 3) Comparator detects scope difference, ordering difference, non-READY state, and undocumented extra in PROD.
  const mutatedCloud = JSON.parse(JSON.stringify(canonicalDoc.indexes)).map((idx, i) => ({
    ...idx,
    name: `projects/portal-geapa/databases/(default)/collectionGroups/${idx.collectionGroup}/indexes/IDX_${i}`,
    state: i === 0 ? 'CREATING' : 'READY'
  }));
  const q9Pos = mutatedCloud.findIndex((idx) =>
    idx.collectionGroup === 'calendarAssignments' && idx.fields.at(-1)?.order === 'ASCENDING'
  );
  mutatedCloud[q9Pos].queryScope = 'COLLECTION_GROUP';
  const cmp = compareIndexes({
    canonical: canonicalDoc,
    snapshot: mutatedCloud,
    governance: governanceDoc,
    environment: 'PROD',
    requireReadyState: true
  });
  assert.equal(cmp.status, 'FAIL');
  assert.ok(cmp.notReadyCount >= 1);
  assert.ok(cmp.scopeDifferencesCount >= 1);
  assert.ok(cmp.criticalDivergenceCount >= 3);
});
