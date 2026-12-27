'use strict';
// Closed-list, zero-PII internal telemetry for peopleDirectoryControl COMPARE mode.
// Strictly non-PROD; never returned to callers, never stores target/actor IDs or role keys.
const ROUTE_TO_OPERATION = Object.freeze({
  '/admin/pessoas': 'LIST',
  '/admin/pessoas/detalhe': 'DETAIL',
  '/admin/pessoas/rga': 'RGA',
  '/admin/pessoas/historico-minimo': 'HISTORICAL_MINIMUM'
});
const ALLOWED_OPERATIONS = new Set(Object.values(ROUTE_TO_OPERATION));
const ALLOWED_SCOPES = new Set(['PRE_FILTER_COHORT', 'SINGLE_TARGET', 'ACTOR_ONLY', 'NONE']);
const ALLOWED_OUTCOMES = new Set([
  'COMPARED', 'NORMAL_DENIAL', 'NOT_EVALUATED_SAFE_LIMIT', 'CONFIG_OR_EXECUTION_ERROR', 'COLLECTION_ERROR'
]);
const ALLOWED_DIVERGENCES = new Set([
  'MATCH', 'INTENDED_DECISION_15', 'INTENDED_ROLE_COVERAGE', 'INTENDED_RESTRICTION', 'INTENDED_MASK_CHANGE',
  'UNEXPECTED_GAIN', 'UNEXPECTED_LOSS', 'UNEXPECTED_FIELD_GAIN', 'UNEXPECTED_FIELD_LOSS',
  'EVALUATION_ERROR', 'NOT_EVALUATED_SAFE_LIMIT'
]);
const ALLOWED_COVERAGE_LIMITS = new Set([
  'TARGET_COHORT_NOT_READ_ON_LEGACY_DENIAL',
  'TARGET_DETAIL_NOT_READ_ON_LEGACY_DENIAL',
  'TARGET_RGA_NOT_READ_ON_LEGACY_DENIAL',
  'HISTORICAL_TARGETS_NOT_READ_IN_COMPARE',
  'HISTORICAL_ROUTE_EGRESSO_DESLIGADO_ONLY',
  'EMPTY_COHORT',
  'MISSING_TARGET_STATE',
  'COMPARE_BUCKET_CAP_REACHED'
]);
const ALLOWED_ERROR_CODES = new Set([
  'CONTROL_OR_CATALOG_INVALID',
  'COMPARE_EVALUATOR_ERROR',
  'COMPARE_COLLECTION_ERROR',
  'COMPARE_SINK_ERROR'
]);
const ALLOWED_COLLECTION_STATUSES = new Set(['COLLECTED', 'PARTIAL_CAPPED', 'COLLECTION_FAILED']);
const MAX_COMPARE_ENTRIES = 64;

function inc(map, key, amount = 1) {
  if (!Number.isSafeInteger(amount) || amount <= 0) return;
  map[key] = (map[key] || 0) + amount;
}

function buildDirectoryCompareTelemetry(route, store) {
  const operation = ROUTE_TO_OPERATION[route] || null;
  if (!operation) return null;
  const ctrl = store?.finalDirectoryControl || null;
  const controlRevision = Number.isSafeInteger(ctrl?.revision) && ctrl.revision >= 1 ? ctrl.revision : null;
  const catalogVersionPresent = Boolean(typeof ctrl?.catalogVersionId === 'string' && ctrl.catalogVersionId.length > 0);
  const entries = Array.isArray(store?.finalDirectoryCompare) ? store.finalDirectoryCompare : [];
  const capped = store?.finalDirectoryCompareCapped === true;
  const failed = store?.finalDirectoryCompareFailed === true;

  if (failed || entries.length === 0) {
    return safeDirectoryCompare({
      schemaVersion: 'directory-compare-telemetry-v1',
      operation,
      controlRevision,
      catalogVersionPresent,
      requests: 1,
      evaluatedGroups: 0,
      processedTargets: 0,
      scope: 'NONE',
      outcomeCounts: { COLLECTION_ERROR: 1 },
      divergenceCounts: {},
      targetDivergenceCounts: {},
      coverageLimits: capped ? ['COMPARE_BUCKET_CAP_REACHED'] : [],
      technicalErrorCodes: ['COMPARE_COLLECTION_ERROR'],
      collectionStatus: 'COLLECTION_FAILED'
    });
  }

  let evaluatedGroups = 0;
  let processedTargets = 0;
  let sawActorOnly = false;
  let sawTarget = false;
  let sawFailure = false;
  const outcomeCounts = {};
  const divergenceCounts = {};
  const targetDivergenceCounts = {};
  const coverageSet = new Set();
  const errorSet = new Set();

  if (capped) coverageSet.add('COMPARE_BUCKET_CAP_REACHED');

  for (const raw of entries.slice(0, MAX_COMPARE_ENTRIES)) {
    if (!raw || typeof raw !== 'object') {
      sawFailure = true;
      errorSet.add('COMPARE_COLLECTION_ERROR');
      inc(outcomeCounts, 'COLLECTION_ERROR', 1);
      continue;
    }
    if (raw.__collectionFailure === true) {
      sawFailure = true;
      const errCode = ALLOWED_ERROR_CODES.has(raw.errorCode) ? raw.errorCode : 'COMPARE_EVALUATOR_ERROR';
      errorSet.add(errCode);
      inc(outcomeCounts, 'COLLECTION_ERROR', 1);
      continue;
    }
    const outcome = ALLOWED_OUTCOMES.has(raw.outcomeKind) ? raw.outcomeKind : 'CONFIG_OR_EXECUTION_ERROR';
    const divergence = ALLOWED_DIVERGENCES.has(raw.divergenceClass) ? raw.divergenceClass : 'EVALUATION_ERROR';
    const isActorOnly = raw.targetCategory === 'ACTOR_ONLY' || raw.targetOrigin === 'NONE';
    const count = isActorOnly
      ? 0
      : (Number.isSafeInteger(raw.targetCount) && raw.targetCount >= 0 && raw.targetCount <= 5000 ? raw.targetCount : 0);

    evaluatedGroups += 1;
    processedTargets += count;
    if (isActorOnly) sawActorOnly = true;
    else if (count > 0) sawTarget = true;

    inc(outcomeCounts, outcome, 1);
    inc(divergenceCounts, divergence, 1);
    if (count > 0) inc(targetDivergenceCounts, divergence, count);

    if (typeof raw.coverageLimit === 'string' && ALLOWED_COVERAGE_LIMITS.has(raw.coverageLimit)) {
      coverageSet.add(raw.coverageLimit);
    }
    if (typeof raw.errorCode === 'string' && ALLOWED_ERROR_CODES.has(raw.errorCode)) {
      errorSet.add(raw.errorCode);
    } else if (outcome === 'CONFIG_OR_EXECUTION_ERROR') {
      errorSet.add('CONTROL_OR_CATALOG_INVALID');
    }
  }

  let scope = 'NONE';
  if (sawTarget) scope = operation === 'LIST' ? 'PRE_FILTER_COHORT' : 'SINGLE_TARGET';
  else if (sawActorOnly) scope = 'ACTOR_ONLY';

  const collectionStatus = sawFailure
    ? 'COLLECTION_FAILED'
    : (capped ? 'PARTIAL_CAPPED' : 'COLLECTED');

  return safeDirectoryCompare({
    schemaVersion: 'directory-compare-telemetry-v1',
    operation,
    controlRevision,
    catalogVersionPresent,
    requests: 1,
    evaluatedGroups,
    processedTargets,
    scope,
    outcomeCounts,
    divergenceCounts,
    targetDivergenceCounts,
    coverageLimits: [...coverageSet].sort(),
    technicalErrorCodes: [...errorSet].sort(),
    collectionStatus
  });
}

function safeCountMap(raw, allowedKeys) {
  const out = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out;
  for (const [k, v] of Object.entries(raw)) {
    if (allowedKeys.has(k) && Number.isSafeInteger(v) && v > 0 && v <= 100000) {
      out[k] = v;
    }
  }
  return out;
}

function safeDirectoryCompare(raw) {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null;
  if (raw.schemaVersion !== 'directory-compare-telemetry-v1') return null;
  if (!ALLOWED_OPERATIONS.has(raw.operation)) return null;
  if (!ALLOWED_SCOPES.has(raw.scope)) return null;
  if (!ALLOWED_COLLECTION_STATUSES.has(raw.collectionStatus)) return null;
  if (!Number.isSafeInteger(raw.requests) || raw.requests !== 1) return null;
  if (!Number.isSafeInteger(raw.evaluatedGroups) || raw.evaluatedGroups < 0 || raw.evaluatedGroups > MAX_COMPARE_ENTRIES) return null;
  if (!Number.isSafeInteger(raw.processedTargets) || raw.processedTargets < 0 || raw.processedTargets > 50000) return null;
  const controlRevision = Number.isSafeInteger(raw.controlRevision) && raw.controlRevision >= 1 ? raw.controlRevision : null;
  const coverageLimits = Array.isArray(raw.coverageLimits)
    ? [...new Set(raw.coverageLimits.filter(c => ALLOWED_COVERAGE_LIMITS.has(c)))].sort()
    : [];
  const technicalErrorCodes = Array.isArray(raw.technicalErrorCodes)
    ? [...new Set(raw.technicalErrorCodes.filter(c => ALLOWED_ERROR_CODES.has(c)))].sort()
    : [];
  return {
    schemaVersion: 'directory-compare-telemetry-v1',
    operation: raw.operation,
    controlRevision,
    catalogVersionPresent: raw.catalogVersionPresent === true,
    requests: 1,
    evaluatedGroups: raw.evaluatedGroups,
    processedTargets: raw.processedTargets,
    scope: raw.scope,
    outcomeCounts: safeCountMap(raw.outcomeCounts, ALLOWED_OUTCOMES),
    divergenceCounts: safeCountMap(raw.divergenceCounts, ALLOWED_DIVERGENCES),
    targetDivergenceCounts: safeCountMap(raw.targetDivergenceCounts, ALLOWED_DIVERGENCES),
    coverageLimits,
    technicalErrorCodes,
    collectionStatus: raw.collectionStatus
  };
}

module.exports = {
  ROUTE_TO_OPERATION,
  MAX_COMPARE_ENTRIES,
  buildDirectoryCompareTelemetry,
  safeDirectoryCompare
};
