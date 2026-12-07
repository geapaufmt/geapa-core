'use strict';

// Read-only Firestore composite index comparator.
// Never creates, updates, deletes, or deploys indexes (firebase deploy --force is strictly forbidden).
const fs = require('node:fs');
const path = require('node:path');
const cp = require('node:child_process');

const DEFAULT_CANONICAL = path.resolve(__dirname, '../firestore.indexes.json');
const DEFAULT_GOVERNANCE = path.resolve(__dirname, '../docs/firestore-indexes-governance.json');

function readJsonClean(filePath) {
  const raw = fs.readFileSync(filePath, 'utf8').replace(/^\uFEFF/, '');
  return JSON.parse(raw);
}

function extractCollectionGroup(raw) {
  if (typeof raw?.collectionGroup === 'string' && raw.collectionGroup.trim()) {
    return raw.collectionGroup.trim();
  }
  if (typeof raw?.name === 'string') {
    const m = /\/collectionGroups\/([^/]+)\/indexes\//.exec(raw.name);
    if (m) return m[1];
  }
  throw new Error('INDEX_COLLECTION_GROUP_MISSING: ' + JSON.stringify(raw));
}

function normalizeFields(rawFields) {
  if (!Array.isArray(rawFields) || rawFields.length === 0) {
    throw new Error('INDEX_FIELDS_EMPTY');
  }
  const explicit = rawFields.map((f) => {
    if (!f || typeof f.fieldPath !== 'string' || !f.fieldPath) {
      throw new Error('INDEX_FIELD_INVALID: ' + JSON.stringify(f));
    }
    if (f.arrayConfig) {
      return { fieldPath: f.fieldPath, arrayConfig: f.arrayConfig };
    }
    if (f.order === 'ASCENDING' || f.order === 'DESCENDING') {
      return { fieldPath: f.fieldPath, order: f.order };
    }
    throw new Error('INDEX_FIELD_MODE_INVALID: ' + JSON.stringify(f));
  });

  const hasExplicitName = explicit[explicit.length - 1].fieldPath === '__name__';
  const effective = explicit.map((f) => ({ ...f }));
  if (!hasExplicitName) {
    const last = effective[effective.length - 1];
    // Firestore defaults implicit __name__ to the direction of the last scalar field (or ASCENDING after arrayConfig).
    const inferredOrder = last.order === 'DESCENDING' ? 'DESCENDING' : 'ASCENDING';
    effective.push({ fieldPath: '__name__', order: inferredOrder });
  }
  return { explicit, effective, hasExplicitName };
}

function normalizeIndex(raw) {
  const collectionGroup = extractCollectionGroup(raw);
  const queryScope = raw.queryScope || 'COLLECTION';
  const { explicit, effective, hasExplicitName } = normalizeFields(raw.fields || []);
  return {
    collectionGroup,
    queryScope,
    fields: effective,
    explicitFields: explicit,
    hasExplicitName,
    state: raw.state || null,
    name: raw.name || null
  };
}

function canonicalKey(norm) {
  return JSON.stringify([norm.collectionGroup, norm.queryScope, norm.fields]);
}

function fieldPathSignature(norm) {
  return JSON.stringify(norm.fields.map((f) => f.fieldPath));
}

function fieldPathAndScopeKey(norm) {
  return JSON.stringify([norm.collectionGroup, norm.queryScope, norm.fields.map((f) => f.fieldPath)]);
}

function fieldPathOnlyKey(norm) {
  return JSON.stringify([norm.collectionGroup, norm.fields.map((f) => f.fieldPath)]);
}

function toIndexList(input) {
  if (Array.isArray(input)) return input;
  if (input && Array.isArray(input.indexes)) return input.indexes;
  throw new Error('INDEX_LIST_FORMAT_INVALID');
}

function validateCanonicalIntegrity(canonicalDoc, governanceDoc) {
  const rawList = toIndexList(canonicalDoc);
  const normalized = rawList.map(normalizeIndex);
  const errors = [];

  const seen = new Set();
  for (let i = 0; i < normalized.length; i++) {
    const idx = normalized[i];
    const key = canonicalKey(idx);
    if (seen.has(key)) {
      errors.push({ code: 'DUPLICATE_CANONICAL_INDEX', index: idx });
    }
    seen.add(key);

    // Enforce explicit __name__ whenever it is explicit in Firestore or differs from preceding scalar field.
    const rawFields = rawList[i].fields || [];
    const lastNonName = rawFields.filter((f) => f.fieldPath !== '__name__').at(-1);
    const tail = idx.fields[idx.fields.length - 1];
    if (tail?.fieldPath === '__name__' && lastNonName?.order && tail.order !== lastNonName.order && !idx.hasExplicitName) {
      errors.push({ code: 'MISSING_EXPLICIT_NAME_TIE_BREAKER', index: idx });
    }
    if (!idx.hasExplicitName) {
      errors.push({ code: 'IMPLICIT_NAME_NOT_EXPLICIT_IN_CANONICAL', index: idx });
    }
  }

  // Ensure Q9 (ASCENDING) and its historical DESCENDING sibling are both present.
  const q9Asc = normalized.find((x) =>
    x.collectionGroup === 'calendarAssignments' &&
    x.queryScope === 'COLLECTION' &&
    JSON.stringify(x.fields) === JSON.stringify([
      { fieldPath: 'unitRef', order: 'ASCENDING' },
      { fieldPath: 'createdAt', order: 'DESCENDING' },
      { fieldPath: '__name__', order: 'ASCENDING' }
    ])
  );
  const q9Desc = normalized.find((x) =>
    x.collectionGroup === 'calendarAssignments' &&
    x.queryScope === 'COLLECTION' &&
    JSON.stringify(x.fields) === JSON.stringify([
      { fieldPath: 'unitRef', order: 'ASCENDING' },
      { fieldPath: 'createdAt', order: 'DESCENDING' },
      { fieldPath: '__name__', order: 'DESCENDING' }
    ])
  );
  if (!q9Asc) errors.push({ code: 'Q9_ASC_INDEX_MISSING' });
  if (!q9Desc) errors.push({ code: 'Q9_HISTORICAL_DESC_INDEX_MISSING' });

  if (governanceDoc) {
    const dormantCount = (governanceDoc.dormantQueriesNotProvisionedInProd || []).length;
    if (dormantCount !== 4) {
      errors.push({ code: 'DORMANT_METADATA_COUNT_MISMATCH', expected: 4, actual: dormantCount });
    }
    for (const d of governanceDoc.dormantQueriesNotProvisionedInProd || []) {
      const dn = normalizeIndex(d.index);
      if (seen.has(canonicalKey(dn))) {
        errors.push({ code: 'DORMANT_INDEX_MUST_NOT_BE_IN_CANONICAL_PROD', queryId: d.queryId });
      }
    }
  }

  return { valid: errors.length === 0, count: normalized.length, errors, normalized };
}

function compareIndexes({ canonical, snapshot, governance = null, environment = 'PROD', requireReadyState = true }) {
  const env = String(environment || 'PROD').toUpperCase();
  if (!['DEV', 'PROD', 'CANONICAL'].includes(env)) {
    throw new Error('INVALID_ENVIRONMENT: ' + environment);
  }

  const canonicalList = toIndexList(canonical).map(normalizeIndex);
  const snapshotList = toIndexList(snapshot).map(normalizeIndex);

  const canonicalByKey = new Map(canonicalList.map((idx) => [canonicalKey(idx), idx]));
  const snapshotByKey = new Map();
  for (const s of snapshotList) {
    const k = canonicalKey(s);
    if (!snapshotByKey.has(k)) snapshotByKey.set(k, []);
    snapshotByKey.get(k).push(s);
  }

  const dormantSet = new Map();
  for (const entry of governance?.dormantQueriesNotProvisionedInProd || []) {
    const norm = normalizeIndex(entry.index);
    dormantSet.set(canonicalKey(norm), entry);
  }

  const prodOnlySet = new Map();
  for (const entry of governance?.prodOnlyHistoricalIndexes || []) {
    const norm = normalizeIndex(entry.index);
    prodOnlySet.set(canonicalKey(norm), entry);
  }

  const equivalent = [];
  const notReady = [];
  const missingInCloud = [];
  const criticalMissing = [];
  const documentedEnvironmentDiff = [];
  const extraInCloud = [];
  const documentedDormant = [];
  const undocumentedExtra = [];
  const scopeDifferences = [];
  const orderingDifferences = [];
  const incompatibleDefinitions = [];

  for (const c of canonicalList) {
    const key = canonicalKey(c);
    const hits = snapshotByKey.get(key);
    if (hits && hits.length > 0) {
      const readyHit = hits.find((h) => h.state === 'READY');
      if (!requireReadyState || readyHit || hits.every((h) => h.state === null)) {
        equivalent.push({ canonical: c, cloud: readyHit || hits[0] });
      } else {
        notReady.push({ canonical: c, cloud: hits[0], state: hits[0].state });
      }
      continue;
    }

    missingInCloud.push(c);
    const envDoc = env === 'DEV' ? prodOnlySet.get(key) : null;
    if (envDoc) {
      documentedEnvironmentDiff.push({ index: c, category: envDoc.category, reason: envDoc.reason });
    } else {
      criticalMissing.push(c);
    }

    // Diagnose partial matches in snapshot (scope / ordering / array vs order incompatibility)
    for (const s of snapshotList) {
      if (s.collectionGroup !== c.collectionGroup) continue;
      if (fieldPathOnlyKey(s) === fieldPathOnlyKey(c) && s.queryScope !== c.queryScope) {
        scopeDifferences.push({
          canonical: c,
          cloud: s,
          documented: !!envDoc || dormantSet.has(canonicalKey(s))
        });
      } else if (fieldPathAndScopeKey(s) === fieldPathAndScopeKey(c)) {
        const hasTypeConflict = s.fields.some((sf, idx) => Boolean(sf.arrayConfig) !== Boolean(c.fields[idx].arrayConfig));
        if (hasTypeConflict) {
          incompatibleDefinitions.push({
            canonical: c,
            cloud: s,
            reason: 'ARRAY_CONFIG_VS_ORDER_CONFLICT',
            documented: !!envDoc || dormantSet.has(canonicalKey(s))
          });
        } else {
          orderingDifferences.push({
            canonical: c,
            cloud: s,
            documented: !!envDoc || dormantSet.has(canonicalKey(s))
          });
        }
      }
    }
  }

  for (const s of snapshotList) {
    const key = canonicalKey(s);
    if (requireReadyState && s.state && s.state !== 'READY' && !notReady.some((n) => canonicalKey(n.cloud) === key)) {
      notReady.push({ canonical: canonicalByKey.get(key) || null, cloud: s, state: s.state });
    }
    if (canonicalByKey.has(key)) continue;

    extraInCloud.push(s);
    const dormant = env === 'DEV' ? dormantSet.get(key) : null;
    if (dormant) {
      documentedDormant.push({ index: s, queryId: dormant.queryId, reason: dormant.reason });
    } else {
      undocumentedExtra.push(s);
    }
  }

  const criticalScopeDiffs = scopeDifferences.filter((d) => !d.documented);
  const criticalOrderDiffs = orderingDifferences.filter((d) => !d.documented);
  const criticalIncompatible = incompatibleDefinitions.filter((d) => !d.documented);

  const criticalDivergenceCount =
    criticalMissing.length +
    notReady.length +
    undocumentedExtra.length +
    criticalScopeDiffs.length +
    criticalOrderDiffs.length +
    criticalIncompatible.length;

  return {
    schemaVersion: 1,
    readOnly: true,
    environment: env,
    canonicalCount: canonicalList.length,
    cloudCount: snapshotList.length,
    equivalentCount: equivalent.length,
    notReadyCount: notReady.length,
    missingInCloudCount: missingInCloud.length,
    criticalMissingCount: criticalMissing.length,
    documentedEnvironmentDiffCount: documentedEnvironmentDiff.length,
    extraInCloudCount: extraInCloud.length,
    documentedDormantCount: documentedDormant.length,
    undocumentedExtraCount: undocumentedExtra.length,
    scopeDifferencesCount: scopeDifferences.length,
    orderingDifferencesCount: orderingDifferences.length,
    incompatibleDefinitionsCount: incompatibleDefinitions.length,
    criticalDivergenceCount,
    status: criticalDivergenceCount === 0 ? 'PASS' : 'FAIL',
    equivalent: equivalent.map((x) => ({
      collectionGroup: x.canonical.collectionGroup,
      queryScope: x.canonical.queryScope,
      fields: x.canonical.fields,
      cloudName: x.cloud.name || null,
      state: x.cloud.state || null
    })),
    notReady,
    criticalMissing,
    documentedEnvironmentDiff,
    documentedDormant,
    undocumentedExtra,
    scopeDifferences,
    orderingDifferences,
    incompatibleDefinitions
  };
}

function fetchGcloudCompositeIndexesReadOnly(projectId, account) {
  if (!/^[a-z0-9-]+$/.test(projectId || '')) {
    throw new Error('INVALID_PROJECT_ID: ' + projectId);
  }
  const args = [
    'firestore',
    'indexes',
    'composite',
    'list',
    `--project=${projectId}`,
    '--database=(default)',
    '--format=json'
  ];
  if (account) args.push(`--account=${account}`);
  const bin = process.platform === 'win32' ? 'gcloud.cmd' : 'gcloud';
  const stdout = cp.execFileSync(bin, args, {
    encoding: 'utf8',
    shell: process.platform === 'win32',
    maxBuffer: 10 * 1024 * 1024
  });
  return JSON.parse(stdout.replace(/^\uFEFF/, ''));
}

function parseArgs(argv) {
  const forbidden = ['--force', '--deploy', '--create', '--delete', '--update', '--apply'];
  for (const tok of argv) {
    if (forbidden.includes(tok)) {
      throw new Error('FORBIDDEN_MUTATION_FLAG: ' + tok);
    }
  }
  const out = {
    canonical: DEFAULT_CANONICAL,
    governance: DEFAULT_GOVERNANCE,
    snapshot: null,
    project: null,
    account: null,
    env: null,
    out: null,
    selfCheck: false
  };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--self-check') { out.selfCheck = true; continue; }
    if (a === '--canonical') { out.canonical = path.resolve(argv[++i]); continue; }
    if (a === '--governance') { out.governance = path.resolve(argv[++i]); continue; }
    if (a === '--snapshot') { out.snapshot = path.resolve(argv[++i]); continue; }
    if (a === '--project') { out.project = argv[++i]; continue; }
    if (a === '--account') { out.account = argv[++i]; continue; }
    if (a === '--env') { out.env = argv[++i]; continue; }
    if (a === '--out') { out.out = path.resolve(argv[++i]); continue; }
    throw new Error('UNKNOWN_ARGUMENT: ' + a);
  }
  return out;
}

if (require.main === module) {
  try {
    const opts = parseArgs(process.argv.slice(2));
    const canonicalDoc = readJsonClean(opts.canonical);
    const governanceDoc = fs.existsSync(opts.governance) ? readJsonClean(opts.governance) : null;
    const integrity = validateCanonicalIntegrity(canonicalDoc, governanceDoc);
    if (!integrity.valid) {
      console.error(JSON.stringify({ status: 'FAIL', stage: 'CANONICAL_INTEGRITY', errors: integrity.errors }, null, 2));
      process.exit(1);
    }
    if (opts.selfCheck && !opts.snapshot && !opts.project) {
      const selfReport = compareIndexes({
        canonical: canonicalDoc,
        snapshot: canonicalDoc,
        governance: governanceDoc,
        environment: 'CANONICAL',
        requireReadyState: false
      });
      if (opts.out) fs.writeFileSync(opts.out, JSON.stringify(selfReport, null, 2) + '\n');
      console.log(JSON.stringify({
        status: selfReport.status,
        selfCheck: true,
        canonicalCount: integrity.count,
        criticalDivergenceCount: selfReport.criticalDivergenceCount
      }, null, 2));
      process.exit(selfReport.criticalDivergenceCount === 0 ? 0 : 1);
    }

    let snapshotDoc;
    if (opts.snapshot) {
      snapshotDoc = readJsonClean(opts.snapshot);
    } else if (opts.project) {
      snapshotDoc = fetchGcloudCompositeIndexesReadOnly(opts.project, opts.account);
    } else {
      throw new Error('SNAPSHOT_OR_PROJECT_REQUIRED');
    }

    const env = opts.env || (opts.project === 'geapa-convergencia-dev' ? 'DEV' : 'PROD');
    const report = compareIndexes({
      canonical: canonicalDoc,
      snapshot: snapshotDoc,
      governance: governanceDoc,
      environment: env,
      requireReadyState: true
    });

    if (opts.out) {
      fs.mkdirSync(path.dirname(opts.out), { recursive: true });
      fs.writeFileSync(opts.out, JSON.stringify(report, null, 2) + '\n');
    }
    console.log(JSON.stringify({
      status: report.status,
      environment: report.environment,
      canonicalCount: report.canonicalCount,
      cloudCount: report.cloudCount,
      equivalentCount: report.equivalentCount,
      notReadyCount: report.notReadyCount,
      criticalMissingCount: report.criticalMissingCount,
      documentedEnvironmentDiffCount: report.documentedEnvironmentDiffCount,
      documentedDormantCount: report.documentedDormantCount,
      undocumentedExtraCount: report.undocumentedExtraCount,
      scopeDifferencesCount: report.scopeDifferencesCount,
      orderingDifferencesCount: report.orderingDifferencesCount,
      incompatibleDefinitionsCount: report.incompatibleDefinitionsCount,
      criticalDivergenceCount: report.criticalDivergenceCount
    }, null, 2));
    process.exit(report.criticalDivergenceCount === 0 ? 0 : 1);
  } catch (err) {
    console.error('COMPARE_INDEXES_ERROR:', err && err.message ? err.message : err);
    process.exit(1);
  }
}

module.exports = {
  normalizeIndex,
  canonicalKey,
  validateCanonicalIntegrity,
  compareIndexes,
  readJsonClean
};
