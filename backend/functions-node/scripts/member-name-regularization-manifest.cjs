'use strict';
/**
 * Institutional Member Nominal Consolidation & Full-Name Regularization Planner & Authorized CAS Applier.
 *
 * Strictly separates dry-run planning from authorized CAS writes:
 *  - Dry-run is the default mode (zero Firestore writes).
 *  - Supports both v1 (`member-name-regularization-manifest-v1`) and consolidated
 *    v2 (`member-nominal-consolidation-manifest-v2`, adding `givenNames`,
 *    nullable `familyNames` for mononyms, and synchronized formal `displayName`).
 *  - Never invents surnames, never alters manually reviewed CSV splits, and
 *    never copies Google Account display names automatically.
 *  - Never overwrites `memberPrivateProfiles` (preserving `preferredName`).
 *  - Uses PR #87 batch dependency preloading + 64-round safety ceiling.
 *  - PROD (`portal-geapa`) refuses `--apply` unless ALL explicit authorization flags,
 *    environment confirmation (`--environment PROD`), `--approval-ref`, and SHA-256
 *    approved manifest parity check pass, with PII-free resumable `memberAudit`.
 */
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const cp = require('node:child_process');
const { Firestore, Timestamp } = require(path.join(__dirname, '../node_modules/@google-cloud/firestore'));
const { OAuth2Client } = require(path.join(__dirname, '../node_modules/google-auth-library'));
const { createDomain } = require('../src/domain.cjs');
const { encode: encodeFirestoreValue } = require('../src/firestore.cjs');
const {
  APPROVAL_REF_REGEX,
  SHA256_HEX_REGEX,
  SYNTHETIC_PES_THRESHOLD,
  PES_REGEX,
  resolveEnvironmentTarget
} = require('./institutional-code-manifest.cjs');

const SCHEMA_VERSION = 'member-name-regularization-manifest-v1';
const SCHEMA_VERSION_CONSOLIDATED = 'member-nominal-consolidation-manifest-v2';
const SUPPORTED_SCHEMA_VERSIONS = new Set([SCHEMA_VERSION, SCHEMA_VERSION_CONSOLIDATED]);
const APPLY_OPERATIONS = new Set(['REGULARIZE_DISPLAY_NAME', 'REGULARIZE_NOMINAL_STRUCTURE']);

function collapseNameSpaces(value) {
  return typeof value === 'string' ? value.trim().replace(/\s+/g, ' ') : '';
}

function countNameTokens(value) {
  return String(value || '')
    .trim()
    .split(/\s+/)
    .filter(Boolean).length;
}

function composeFullName(givenNames, familyNames) {
  const given = collapseNameSpaces(givenNames);
  const family = familyNames === null || familyNames === undefined ? '' : collapseNameSpaces(familyNames);
  if (!given) return '';
  return family ? given + ' ' + family : given;
}

function isValidStructuredNominal(givenNames, familyNames, displayName) {
  if (typeof givenNames !== 'string' || givenNames.length > 120 || /[\x00-\x1f<>]/.test(givenNames)) return false;
  const given = collapseNameSpaces(givenNames);
  if (!given || given !== givenNames) return false;
  let family = null;
  if (familyNames !== null && familyNames !== undefined) {
    if (typeof familyNames !== 'string' || familyNames.length > 120 || /[\x00-\x1f<>]/.test(familyNames)) return false;
    const famClean = collapseNameSpaces(familyNames);
    if (famClean !== familyNames) return false;
    family = famClean || null;
  }
  const composed = family ? given + ' ' + family : given;
  if (composed.length > 180) return false;
  if (displayName !== undefined && displayName !== null) {
    if (typeof displayName !== 'string' || displayName !== composed) return false;
  }
  return true;
}

function isValidFullDisplayName(value, options = {}) {
  if (typeof value !== 'string') return false;
  const trimmed = value.trim();
  const minTokens = options.allowMononym === true ? 1 : 2;
  const minLen = options.allowMononym === true ? 1 : 3;
  return (
    trimmed.length >= minLen &&
    trimmed.length <= 180 &&
    !/[\x00-\x1f<>]/.test(trimmed) &&
    countNameTokens(trimmed) >= minTokens
  );
}

function isValidSourceRef(value) {
  return typeof value === 'string' && /^[A-Za-z0-9][A-Za-z0-9._:/-]{2,120}$/.test(value.trim());
}

function canonicalizeValue(v) {
  if (Array.isArray(v)) return v.map(canonicalizeValue);
  if (v && typeof v === 'object') {
    return Object.fromEntries(
      Object.keys(v)
        .sort()
        .filter(k => v[k] !== undefined)
        .map(k => [k, canonicalizeValue(v[k])])
    );
  }
  return v;
}

function computeNameManifestDigest(manifest) {
  if (!manifest || typeof manifest !== 'object') {
    throw new Error('APPROVED_NAME_MANIFEST_INVALID');
  }
  const core = canonicalizeValue({
    schemaVersion: manifest.schemaVersion || SCHEMA_VERSION,
    summary: manifest.summary || null,
    entries: Array.isArray(manifest.entries) ? manifest.entries : []
  });
  return crypto.createHash('sha256').update(JSON.stringify(core)).digest('hex');
}

function parseAjusteDeNomesCsv(csvText) {
  const lines = String(csvText || '').replace(/^\uFEFF/, '').replace(/\r/g, '').split('\n').filter(Boolean);
  if (!lines.length) return [];
  lines.shift();
  const seen = new Set();
  const rows = [];
  for (let i = 0; i < lines.length; i++) {
    const parts = lines[i].split(',');
    if (parts.length < 4) throw new Error('BAD_CSV_ROW_' + (i + 2));
    const idPessoa = parts[0].trim();
    if (!idPessoa || seen.has(idPessoa)) throw new Error('DUPLICATE_OR_INVALID_CSV_ID:' + idPessoa);
    seen.add(idPessoa);
    const fullName = collapseNameSpaces(parts[1]);
    const givenNames = collapseNameSpaces(parts[2]);
    const rawFam = collapseNameSpaces(parts[3]);
    const familyNames = rawFam || null;
    if (!isValidStructuredNominal(givenNames, familyNames, fullName)) {
      throw new Error('INVALID_CSV_NOMINAL_SPLIT:' + idPessoa);
    }
    rows.push({
      idPessoa,
      fullName,
      givenNames,
      familyNames,
      sourceRef: 'PLANILHA_PESSOAS_V2_AJUSTE_DE_NOMES'
    });
  }
  return rows;
}

function planNameRegularization({
  projectId,
  identities,
  currentStates = new Map(),
  aggregateHeads = new Map(),
  privateProfiles = new Map(),
  includeSyntheticPes = false
}) {
  const entries = [];
  const incompleteByState = {};
  let totalIdentities = 0;
  let excludedCount = 0;
  let completeCount = 0;
  let incompleteCount = 0;
  let preservedPreferredNameCount = 0;

  const sortedIds = [...identities.keys()].sort((a, b) => a.localeCompare(b));
  for (const id of sortedIds) {
    totalIdentities++;
    const doc = identities.get(id);
    const pesMatch = PES_REGEX.exec(String(id || ''));
    const isSyntheticPes = Boolean(pesMatch && Number(pesMatch[1]) >= SYNTHETIC_PES_THRESHOLD);
    if (!doc || doc.technicalAccount === true || (isSyntheticPes && !includeSyntheticPes)) {
      excludedCount++;
      continue;
    }

    const displayName = String(doc.displayName || '').trim();
    const tokenCount = countNameTokens(displayName);
    const st = currentStates.get(id)?.state || 'UNKNOWN';
    const priv = privateProfiles.get(id) || null;
    const hasPreferredName = typeof priv?.preferredName === 'string' && priv.preferredName.trim().length > 0;
    if (hasPreferredName) preservedPreferredNameCount++;

    if (tokenCount >= 2) {
      completeCount++;
      continue;
    }

    incompleteCount++;
    incompleteByState[st] = (incompleteByState[st] || 0) + 1;
    const head = aggregateHeads.get(id) || null;
    entries.push({
      idPessoa: id,
      institutionalCode: doc.institutionalCode || null,
      state: st,
      origin: doc.origin || null,
      currentDisplayName: displayName,
      tokenCount,
      expectedRevision: doc.revision || 0,
      headRevision: head?.revision || 0,
      hasPreferredName,
      operation: 'PENDING_INSTITUTIONAL_SOURCE',
      proposedDisplayName: null,
      sourceRef: null
    });
  }

  return {
    schemaVersion: SCHEMA_VERSION,
    generatedAtUtc: new Date().toISOString(),
    summary: {
      projectId,
      totalIdentities,
      excludedCount,
      completeCount,
      incompleteCount,
      incompleteByState,
      preservedPreferredNameCount,
      recoverableFromCanonicalFirestoreCount: 0,
      readyToApplyCount: 0
    },
    entries
  };
}

function planNominalConsolidation({
  projectId,
  identities,
  currentStates = new Map(),
  aggregateHeads = new Map(),
  privateProfiles = new Map(),
  sourceRows = [],
  includeSyntheticPes = false
}) {
  const sourceById = new Map((sourceRows || []).map(r => [r.idPessoa, r]));
  const entries = [];
  const excludedHistoricalDuplicates = [];
  const byState = {};
  const pendingSourceIds = [];
  let totalIdentities = 0;
  let excludedCount = 0;
  let alreadySynchronizedCount = 0;
  let readyToApplyCount = 0;
  let displayNameChangeCount = 0;
  let structuredOnlyCount = 0;
  let preservedPreferredNameCount = 0;

  const sortedIds = [...identities.keys()].sort((a, b) => a.localeCompare(b));
  for (const id of sortedIds) {
    totalIdentities++;
    const doc = identities.get(id);
    const pesMatch = PES_REGEX.exec(String(id || ''));
    const isSyntheticPes = Boolean(pesMatch && Number(pesMatch[1]) >= SYNTHETIC_PES_THRESHOLD);
    if (!doc || doc.technicalAccount === true || (isSyntheticPes && !includeSyntheticPes)) {
      excludedCount++;
      continue;
    }

    const st = currentStates.get(id)?.state || 'UNKNOWN';
    const priv = privateProfiles.get(id) || null;
    const hasPreferredName = typeof priv?.preferredName === 'string' && priv.preferredName.trim().length > 0;
    if (hasPreferredName) preservedPreferredNameCount++;

    const head = aggregateHeads.get(id) || null;
    const curDisplay = collapseNameSpaces(doc.displayName || '');
    const curGiven = Object.hasOwn(doc, 'givenNames') ? doc.givenNames : null;
    const curFamily = Object.hasOwn(doc, 'familyNames') ? (doc.familyNames ?? null) : undefined;
    const src = sourceById.get(id) || null;

    if (!src) {
      if (Object.hasOwn(doc, 'givenNames') && isValidStructuredNominal(doc.givenNames, doc.familyNames ?? null, curDisplay)) {
        alreadySynchronizedCount++;
        continue;
      }
      pendingSourceIds.push(id);
      byState[st] = (byState[st] || 0) + 1;
      entries.push({
        idPessoa: id,
        institutionalCode: doc.institutionalCode || null,
        state: st,
        origin: doc.origin || null,
        currentDisplayName: curDisplay,
        expectedRevision: doc.revision || 0,
        headRevision: head?.revision || 0,
        hasPreferredName,
        operation: 'PENDING_INSTITUTIONAL_SOURCE',
        proposedDisplayName: null,
        givenNames: null,
        familyNames: null,
        sourceRef: null
      });
      continue;
    }

    const sameDisplay = curDisplay === src.fullName;
    const sameStructured =
      Object.hasOwn(doc, 'givenNames') &&
      curGiven === src.givenNames &&
      curFamily === (src.familyNames ?? null);

    if (sameDisplay && sameStructured) {
      alreadySynchronizedCount++;
      continue;
    }

    readyToApplyCount++;
    if (!sameDisplay) displayNameChangeCount++;
    else structuredOnlyCount++;
    byState[st] = (byState[st] || 0) + 1;

    entries.push({
      idPessoa: id,
      institutionalCode: doc.institutionalCode || null,
      state: st,
      origin: doc.origin || null,
      currentDisplayName: curDisplay,
      expectedRevision: doc.revision || 0,
      headRevision: head?.revision || 0,
      hasPreferredName,
      operation: 'REGULARIZE_NOMINAL_STRUCTURE',
      proposedDisplayName: src.fullName,
      givenNames: src.givenNames,
      familyNames: src.familyNames ?? null,
      willChangeDisplayName: !sameDisplay,
      sourceRef: src.sourceRef || 'PLANILHA_PESSOAS_V2_AJUSTE_DE_NOMES'
    });
  }

  for (const row of sourceById.values()) {
    if (!identities.has(row.idPessoa)) {
      excludedHistoricalDuplicates.push({
        idPessoa: row.idPessoa,
        reason: 'ABSENT_IN_CANONICAL_FIRESTORE_DO_NOT_RECREATE'
      });
    }
  }

  return {
    schemaVersion: SCHEMA_VERSION_CONSOLIDATED,
    generatedAtUtc: new Date().toISOString(),
    summary: {
      projectId,
      totalIdentities,
      excludedCount,
      alreadySynchronizedCount,
      readyToApplyCount,
      displayNameChangeCount,
      structuredOnlyCount,
      pendingSourceCount: pendingSourceIds.length,
      pendingSourceIds,
      excludedHistoricalDuplicatesCount: excludedHistoricalDuplicates.length,
      byState,
      preservedPreferredNameCount
    },
    excludedHistoricalDuplicates,
    entries
  };
}

function validateProdNameApplyOptions(projectId, options = {}) {
  const targetEnv = resolveEnvironmentTarget(projectId, options.database || '(default)');
  if (projectId === 'portal-geapa') {
    if (options.authorizeProd !== true) {
      throw new Error('PROD_WRITE_FORBIDDEN_IN_CAMPAIGN: --authorize-prod required');
    }
    if (options.confirmEnvironment !== 'PROD') {
      throw new Error('PROD_ENVIRONMENT_CONFIRMATION_REQUIRED');
    }
    if (typeof options.approvalRef !== 'string' || !APPROVAL_REF_REGEX.test(options.approvalRef)) {
      throw new Error('PROD_APPROVAL_REF_REQUIRED');
    }
    if (options.includeSyntheticPes === true) {
      throw new Error('SYNTHETIC_PES_FORBIDDEN_IN_PROD');
    }
  } else if (projectId !== 'geapa-convergencia-dev') {
    throw new Error('UNSUPPORTED_PROJECT:' + projectId);
  }

  const approved = options.approvedManifest;
  if (!approved || typeof approved !== 'object' || !SUPPORTED_SCHEMA_VERSIONS.has(approved.schemaVersion)) {
    throw new Error('APPROVED_NAME_MANIFEST_REQUIRED');
  }
  if (approved.summary?.projectId !== projectId) {
    throw new Error('APPROVED_NAME_MANIFEST_PROJECT_MISMATCH');
  }
  if (projectId === 'portal-geapa') {
    if (typeof options.approvedManifestSha256 !== 'string' || !SHA256_HEX_REGEX.test(options.approvedManifestSha256)) {
      throw new Error('APPROVED_NAME_MANIFEST_SHA256_REQUIRED');
    }
    const digest = computeNameManifestDigest(approved);
    if (digest !== options.approvedManifestSha256) {
      throw new Error('APPROVED_NAME_MANIFEST_DIGEST_MISMATCH:' + digest);
    }
    const hasSynthetic = (approved.entries || []).some(e => {
      const m = PES_REGEX.exec(String(e?.idPessoa || ''));
      return m && Number(m[1]) >= SYNTHETIC_PES_THRESHOLD;
    });
    if (hasSynthetic) {
      throw new Error('SYNTHETIC_PES_FORBIDDEN_IN_PROD');
    }
  }

  for (const e of approved.entries || []) {
    if (!APPLY_OPERATIONS.has(e.operation)) continue;
    const hasStructured = Object.hasOwn(e, 'givenNames') || e.operation === 'REGULARIZE_NOMINAL_STRUCTURE';
    if (hasStructured) {
      if (!isValidStructuredNominal(e.givenNames, e.familyNames ?? null, e.proposedDisplayName)) {
        throw new Error('INVALID_PROPOSED_DISPLAY_NAME:' + e.idPessoa);
      }
    } else if (!isValidFullDisplayName(e.proposedDisplayName, { allowMononym: false })) {
      throw new Error('INVALID_PROPOSED_DISPLAY_NAME:' + e.idPessoa);
    }
    if (!isValidSourceRef(e.sourceRef)) {
      throw new Error('SOURCE_REF_REQUIRED:' + e.idPessoa);
    }
  }
  return targetEnv;
}

function buildRegularizationWritesInDomain(cache, id, expectedRevision, headRevision, nominalInput, now, environment) {
  const input = typeof nominalInput === 'string'
    ? { nextDisplayName: nominalInput.trim(), includeStructured: false, nextGivenNames: null, nextFamilyNames: null }
    : {
        nextDisplayName: String(nominalInput.displayName || '').trim(),
        includeStructured: Boolean(nominalInput.includeStructured),
        nextGivenNames: nominalInput.givenNames ?? null,
        nextFamilyNames: nominalInput.familyNames ?? null
      };

  const missing = new Set();
  const domain = createDomain(raw => {
    const q = JSON.parse(raw);
    if (q.kind === 'get') {
      if (!cache.has(q.path)) missing.add(q.path);
      const v = cache.get(q.path);
      return JSON.stringify(v ? encodeFirestoreValue(v) : null);
    }
    if (q.kind === 'getAll') {
      for (const p of q.paths) {
        if (!cache.has(p)) missing.add(p);
      }
      if (missing.size > 0) return JSON.stringify(q.paths.map(() => null));
      return JSON.stringify(q.paths.map(p => (cache.get(p) ? encodeFirestoreValue(cache.get(p)) : null)));
    }
    if (['inspect', 'guard'].includes(q.kind)) return JSON.stringify(environment);
    if (q.kind === 'pilotConfig') {
      return JSON.stringify({ root: '', shared: true, executor: 'CANONICAL_READ_ONLY', settings: { commands: [], policyIds: [], jobs: [] } });
    }
    throw new Error('UNEXPECTED_NAME_REG_IO_' + q.kind);
  });

  try {
    const encoded = JSON.parse(domain.run(
      `(x) => {
        const C = f4Core_(), F = f4Firestore_(), N = C.need;
        const rawCtl = nodeRead('memberAuthorityControl/MEMBERS');
        N(rawCtl, 'M13_AUTHORITY_DENIED');
        const control = f4MemberAuthority_().validate(rawCtl);
        N(control.mode === 'CANONICAL' && control.activeWriterVersion === 'M13', 'M13_AUTHORITY_DENIED');
        const M = f4MemberModel_(true, control), R = f4MemberRepository_(control);
        const curHead = nodeRead('memberAggregateHeads/' + x.id);
        const curId = nodeRead('memberIdentities/' + x.id);
        N(curId && curId.revision === x.idRev, 'IDENTITY_REVISION_CONFLICT');
        N(curHead && curHead.revision === x.headRev, 'HEAD_REVISION_CONFLICT');
        N(!curId.technicalAccount, 'TECHNICAL_ACCOUNT_FORBIDDEN');
        const loaded = R.load(nodeRead, x.id);
        N(loaded.reg.revision === curHead.revision, 'HEAD_REVISION_CONFLICT');
        const patchId = {
          ...curId,
          revision: curId.revision + 1,
          displayName: x.nextDisplayName,
          ...(x.includeStructured ? { givenNames: x.nextGivenNames, familyNames: x.nextFamilyNames } : {})
        };
        const nextId = M.validate('memberIdentities', patchId);
        loaded.docs['memberIdentities/' + x.id] = nextId;
        M.graph(loaded.docs);
        const nextRev = curHead.revision + 1;
        const out = R.projections(loaded.docs, x.id, nextRev, x.now, loaded);
        const deletes = [];
        const nextKeys = new Set(Object.keys(out));
        for (const col of ['memberCurrentFunctions', 'memberCurrentDirectors']) {
          const idx = nodeRead(col + '/' + x.id + '/index/current');
          for (const itemId of idx?.ids || []) {
            const p = col + '/' + x.id + '/items/' + itemId;
            if (!nextKeys.has(p)) deletes.push(p);
            if (col === 'memberCurrentFunctions') {
              const proof = 'memberFunctionProofs/' + x.id + '/items/' + itemId;
              if (!nextKeys.has(proof)) deletes.push(proof);
            }
          }
        }
        const pending = {
          ['memberIdentities/' + x.id]: nextId,
          ['memberAggregateHeads/' + x.id]: { ...curHead, revision: nextRev }
        };
        if (typeof f4CoreDomainInvalidation_ === 'function' && Object.hasOwn(out, 'memberCurrentStates/' + x.id)) {
          f4CoreDomainInvalidation_(nodeRead, pending, x.id, x.now);
        }
        return {
          writes: Object.fromEntries(Object.entries({ ...pending, ...out }).map(([p, d]) => [p, F.encode(d)])),
          deletes
        };
      }`,
      {
        id,
        idRev: expectedRevision,
        headRev: headRevision,
        nextDisplayName: input.nextDisplayName,
        includeStructured: input.includeStructured,
        nextGivenNames: input.nextGivenNames,
        nextFamilyNames: input.nextFamilyNames,
        now
      }
    ));
    if (missing.size > 0) return { missing: [...missing] };
    return { missing: [], ...encoded };
  } catch (err) {
    if (missing.size > 0) return { missing: [...missing] };
    throw err;
  }
}

async function preloadAggregateDependencies(loadPaths, cache, id, curHead) {
  await loadPaths([
    ...(Array.isArray(curHead?.paths) ? curHead.paths : []),
    'memberCurrentFunctions/' + id + '/index/current',
    'memberCurrentDirectors/' + id + '/index/current',
    'memberTransitionQueue/' + id,
    'presentationCapacityHeads/registry',
    'presentationMemberViews/' + id
  ]);

  const preloadDeps = new Set();
  for (const p of Array.isArray(curHead?.paths) ? curHead.paths : []) {
    if (p.startsWith('memberFunctions/')) {
      const fn = cache.get(p);
      if (fn?.idDiretoria) {
        preloadDeps.add('memberBoardHeads/' + fn.idDiretoria);
        preloadDeps.add('memberGovernanceBoards/' + fn.idDiretoria);
      }
      if (fn?.idTermo) {
        preloadDeps.add('memberGovernanceBoardTerms/' + fn.idTermo);
        preloadDeps.add('memberGovernanceTerms/' + fn.idTermo);
      }
      if (fn?.idCargo) {
        preloadDeps.add('memberRoleCatalog/' + fn.idCargo);
      }
    }
  }
  for (const col of ['memberCurrentFunctions', 'memberCurrentDirectors']) {
    const idx = cache.get(col + '/' + id + '/index/current');
    for (const itemId of idx?.ids || []) {
      preloadDeps.add(col + '/' + id + '/items/' + itemId);
      if (col === 'memberCurrentFunctions') {
        preloadDeps.add('memberFunctionProofs/' + id + '/items/' + itemId);
      }
    }
  }
  if (preloadDeps.size > 0) {
    await loadPaths([...preloadDeps]);
  }
}

async function applyEntryTransaction(db, entry, now, environment, TsCtor, auditId = null) {
  const { decode } = require('../src/firestore.cjs');
  const id = entry.idPessoa;
  const includeStructured = Object.hasOwn(entry, 'givenNames') || entry.operation === 'REGULARIZE_NOMINAL_STRUCTURE';
  const nextName = entry.proposedDisplayName.trim();
  const nextGiven = includeStructured ? entry.givenNames : null;
  const nextFamily = includeStructured ? (entry.familyNames ?? null) : null;

  return db.runTransaction(async tx => {
    const cache = new Map();
    const loadPaths = async paths => {
      const uncached = [...new Set(paths)].filter(p => !cache.has(p));
      for (let i = 0; i < uncached.length; i += 180) {
        const chunk = uncached.slice(i, i + 180);
        const refs = chunk.map(p => db.doc(p));
        const snaps = typeof tx.getAll === 'function'
          ? await tx.getAll(...refs)
          : await Promise.all(refs.map(r => tx.get(r)));
        chunk.forEach((p, idx) => cache.set(p, snaps[idx].exists ? snaps[idx].data() : null));
      }
    };

    const initialPaths = [
      'memberIdentities/' + id,
      'memberAggregateHeads/' + id,
      'memberAuthorityControl/MEMBERS',
      'portalReaderResourceFences/members_operations'
    ];
    if (auditId) initialPaths.push('memberAudit/' + auditId);
    await loadPaths(initialPaths);

    const sNow = Math.floor(now / 1000);
    const nsNow = (now - sNow * 1000) * 1e6;
    const stampNow = new TsCtor(sNow, nsNow);

    const curId = cache.get('memberIdentities/' + id);
    if (!curId) throw new Error('IDENTITY_MISSING:' + id);

    const displayAlreadySynced = String(curId.displayName || '').trim() === nextName;
    const structuredAlreadySynced = !includeStructured || (
      Object.hasOwn(curId, 'givenNames') &&
      curId.givenNames === nextGiven &&
      (curId.familyNames ?? null) === nextFamily
    );
    if (displayAlreadySynced && structuredAlreadySynced) {
      if (auditId) {
        const curAudit = cache.get('memberAudit/' + auditId);
        if (curAudit) {
          tx.set(db.doc('memberAudit/' + auditId), {
            ...curAudit,
            noop: (curAudit.noop || 0) + 1,
            updatedAt: stampNow
          });
        }
      }
      return { status: 'NOOP' };
    }
    if (Number.isSafeInteger(entry.expectedRevision) && curId.revision !== entry.expectedRevision) {
      throw new Error('IDENTITY_REVISION_CONFLICT:' + id);
    }
    const curHead = cache.get('memberAggregateHeads/' + id);
    if (curHead && Number.isSafeInteger(entry.headRevision) && curHead.revision !== entry.headRevision) {
      throw new Error('HEAD_REVISION_CONFLICT:' + id);
    }
    await preloadAggregateDependencies(loadPaths, cache, id, curHead);

    let planOut = null;
    for (let round = 0; round < 64; round++) {
      planOut = buildRegularizationWritesInDomain(
        cache,
        id,
        entry.expectedRevision,
        entry.headRevision,
        {
          displayName: nextName,
          includeStructured,
          givenNames: nextGiven,
          familyNames: nextFamily
        },
        now,
        environment
      );
      if (!planOut.missing?.length) break;
      await loadPaths(planOut.missing);
    }
    if (!planOut || planOut.missing?.length) {
      throw new Error('MISSING_DOMAIN_READ_PATHS:' + (planOut?.missing || []).join(','));
    }

    // Note: memberPrivateProfiles is NEVER written by this script; preferredName stays untouched.
    for (const [docPath, encodedDoc] of Object.entries(planOut.writes || {})) {
      if (docPath.startsWith('memberPrivateProfiles/')) {
        throw new Error('PRIVATE_PROFILE_MUTATION_FORBIDDEN');
      }
      tx.set(db.doc(docPath), decode(encodedDoc, TsCtor));
    }
    for (const delPath of planOut.deletes || []) {
      if (typeof tx.delete === 'function') {
        tx.delete(db.doc(delPath));
      }
    }

    const fence = cache.get('portalReaderResourceFences/members_operations');
    if (fence) {
      tx.set(db.doc('portalReaderResourceFences/members_operations'), {
        schemaVersion: 'portal-reader-resource-fence-v1',
        id: 'members_operations',
        revision: (Number.isSafeInteger(fence.revision) ? fence.revision : 0) + 1,
        updatedAt: stampNow
      });
    }

    if (auditId) {
      const curAudit = cache.get('memberAudit/' + auditId);
      if (curAudit) {
        const prevIds = Array.isArray(curAudit.appliedPersonIds) ? curAudit.appliedPersonIds : [];
        const nextIds = prevIds.includes(id) ? prevIds : [...prevIds, id];
        tx.set(db.doc('memberAudit/' + auditId), {
          ...curAudit,
          applied: (curAudit.applied || 0) + 1,
          appliedPersonIds: nextIds,
          updatedAt: stampNow
        });
      }
    }
    return { status: 'APPLIED', idPessoa: id };
  });
}

async function applyAuthorizedNameRegularization(db, projectId, options = {}) {
  const environment = validateProdNameApplyOptions(projectId, options);
  const manifest = options.approvedManifest;
  const manifestDigest = options.approvedManifestSha256 || computeNameManifestDigest(manifest);
  const now = Number.isSafeInteger(options.now) ? options.now : Date.now();
  const TsCtor = options.Timestamp || Timestamp;
  const sNow = Math.floor(now / 1000);
  const stampNow = new TsCtor(sNow, (now - sNow * 1000) * 1e6);
  const toApply = (manifest.entries || []).filter(e => APPLY_OPERATIONS.has(e.operation));

  // Initialize deterministic, strictly PII-free resumable audit BEFORE mutations.
  const auditId = crypto
    .createHash('sha256')
    .update(JSON.stringify({ kind: 'MEMBER_NAME_REGULARIZATION_APPLY', projectId, approvalRef: options.approvalRef || 'DEV_RUN', manifestDigest }))
    .digest('hex')
    .slice(0, 32);

  await db.runTransaction(async tx => {
    const [authSnap, auditSnap] = await Promise.all([
      tx.get(db.doc('memberAuthorityControl/MEMBERS')),
      tx.get(db.doc('memberAudit/' + auditId))
    ]);
    const ctl = authSnap.exists ? authSnap.data() : null;
    if (!ctl || ctl.mode !== 'CANONICAL' || ctl.activeWriterVersion !== 'M13') {
      throw new Error('M13_AUTHORITY_DENIED');
    }
    const oldAudit = auditSnap?.exists ? auditSnap.data() : null;
    tx.set(db.doc('memberAudit/' + auditId), {
      schemaVersion: 'member-name-regularization-audit-v1',
      kind: 'MEMBER_NAME_REGULARIZATION_APPLY',
      status: 'IN_PROGRESS',
      projectId,
      environment: environment.environment,
      approvalRef: options.approvalRef || null,
      manifestDigestSha256: manifestDigest,
      applied: oldAudit?.applied || 0,
      noop: oldAudit?.noop || 0,
      appliedPersonIds: Array.isArray(oldAudit?.appliedPersonIds) ? oldAudit.appliedPersonIds : [],
      startedAt: oldAudit?.startedAt || stampNow,
      updatedAt: stampNow,
      executedAt: oldAudit?.executedAt || stampNow
    });
  });

  let applied = 0;
  let noop = 0;
  const appliedPersonIds = [];
  for (const entry of toApply) {
    const res = await applyEntryTransaction(db, entry, now, environment, TsCtor, auditId);
    if (res.status === 'APPLIED') {
      applied++;
      appliedPersonIds.push(entry.idPessoa);
    } else {
      noop++;
    }
  }

  await db.runTransaction(async tx => {
    const auditSnap = await tx.get(db.doc('memberAudit/' + auditId));
    const oldAudit = auditSnap?.exists ? auditSnap.data() : null;
    const prevIds = Array.isArray(oldAudit?.appliedPersonIds) ? oldAudit.appliedPersonIds : [];
    const mergedIds = [...new Set([...prevIds, ...appliedPersonIds])];
    tx.set(db.doc('memberAudit/' + auditId), {
      schemaVersion: 'member-name-regularization-audit-v1',
      kind: 'MEMBER_NAME_REGULARIZATION_APPLY',
      status: 'COMPLETED',
      projectId,
      environment: environment.environment,
      approvalRef: options.approvalRef || null,
      manifestDigestSha256: manifestDigest,
      applied: oldAudit?.applied ?? applied,
      noop: oldAudit?.noop ?? noop,
      appliedPersonIds: mergedIds,
      startedAt: oldAudit?.startedAt || stampNow,
      updatedAt: stampNow,
      executedAt: stampNow
    });
  });

  return { applied, noop, auditId, manifestDigestSha256: manifestDigest };
}

function getAccessToken(projectId) {
  const account = projectId === 'portal-geapa' ? 'geapaufmt@gmail.com' : 'geapadev@gmail.com';
  return cp.execFileSync('gcloud.cmd', ['auth', 'print-access-token', '--account=' + account], {
    encoding: 'utf8',
    shell: true
  }).trim();
}

async function loadFromFirestore(db, projectId, options = {}) {
  const { includeSyntheticPes = false, sourceRows = null, consolidated = false } = options;
  const [idSnap, stSnap, headSnap, privSnap] = await Promise.all([
    db.collection('memberIdentities').get(),
    db.collection('memberCurrentStates').get(),
    db.collection('memberAggregateHeads').get(),
    db.collection('memberPrivateProfiles').get()
  ]);
  const common = {
    projectId,
    identities: new Map(idSnap.docs.map(d => [d.id, d.data()])),
    currentStates: new Map(stSnap.docs.map(d => [d.id, d.data()])),
    aggregateHeads: new Map(headSnap.docs.map(d => [d.id, d.data()])),
    privateProfiles: new Map(privSnap.docs.map(d => [d.id, d.data()])),
    includeSyntheticPes
  };
  if (consolidated || Array.isArray(sourceRows)) {
    return planNominalConsolidation({ ...common, sourceRows: sourceRows || [] });
  }
  return planNameRegularization(common);
}

function parseFlagValue(args, flag) {
  const idx = args.indexOf(flag);
  if (idx < 0) return null;
  if (idx + 1 >= args.length) throw new Error('MISSING_FLAG_VALUE:' + flag);
  return args[idx + 1];
}

async function main() {
  const args = process.argv.slice(2);
  const projectId = parseFlagValue(args, '--project');
  if (!['geapa-convergencia-dev', 'portal-geapa'].includes(projectId)) {
    throw new Error('Specify --project geapa-convergencia-dev or --project portal-geapa');
  }
  const apply = args.includes('--apply');
  const consolidated = args.includes('--consolidated');
  const sourceCsvPath = parseFlagValue(args, '--source-csv');
  const authorizeProd = args.includes('--authorize-prod');
  const confirmEnvironment = parseFlagValue(args, '--environment');
  const approvalRef = parseFlagValue(args, '--approval-ref');
  const approvedManifestPath = parseFlagValue(args, '--approved-manifest');
  const approvedManifestSha256 = parseFlagValue(args, '--approved-manifest-sha256');
  const includeSyntheticPes = args.includes('--include-synthetic-pes');
  const outPath = parseFlagValue(args, '--out');

  const sourceRows = sourceCsvPath
    ? parseAjusteDeNomesCsv(fs.readFileSync(path.resolve(sourceCsvPath), 'utf8'))
    : null;

  const approvedManifest = approvedManifestPath
    ? JSON.parse(fs.readFileSync(path.resolve(approvedManifestPath), 'utf8'))
    : null;

  if (apply) {
    validateProdNameApplyOptions(projectId, {
      authorizeProd,
      confirmEnvironment,
      approvalRef,
      approvedManifest,
      approvedManifestSha256,
      includeSyntheticPes
    });
  }

  const authClient = new OAuth2Client();
  authClient.setCredentials({ access_token: getAccessToken(projectId) });
  const db = new Firestore({ projectId, authClient });

  const manifest = await loadFromFirestore(db, projectId, { includeSyntheticPes, sourceRows, consolidated });
  const manifestDigestSha256 = computeNameManifestDigest(manifest);
  let applyResult = null;
  if (apply) {
    applyResult = await applyAuthorizedNameRegularization(db, projectId, {
      authorizeProd,
      confirmEnvironment,
      approvalRef,
      approvedManifest,
      approvedManifestSha256,
      includeSyntheticPes
    });
  }
  if (outPath) {
    fs.mkdirSync(path.dirname(outPath), { recursive: true });
    fs.writeFileSync(outPath, JSON.stringify({ ...manifest, manifestDigestSha256, applyResult }, null, 2));
  }
  // Never print raw displayName / PII to stdout
  console.log(JSON.stringify({ schemaVersion: manifest.schemaVersion, summary: manifest.summary, manifestDigestSha256, applyResult }, null, 2));
}

if (require.main === module) {
  main().catch(err => {
    console.error(err);
    process.exit(1);
  });
}

module.exports = {
  SCHEMA_VERSION,
  SCHEMA_VERSION_CONSOLIDATED,
  SUPPORTED_SCHEMA_VERSIONS,
  APPLY_OPERATIONS,
  collapseNameSpaces,
  countNameTokens,
  composeFullName,
  isValidStructuredNominal,
  isValidFullDisplayName,
  isValidSourceRef,
  computeNameManifestDigest,
  parseAjusteDeNomesCsv,
  planNameRegularization,
  planNominalConsolidation,
  validateProdNameApplyOptions,
  buildRegularizationWritesInDomain,
  preloadAggregateDependencies,
  applyAuthorizedNameRegularization
};
