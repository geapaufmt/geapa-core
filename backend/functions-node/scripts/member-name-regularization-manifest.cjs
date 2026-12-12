'use strict';
/**
 * Institutional Member Full-Name Regularization Planner & Authorized CAS Applier.
 *
 * Strictly separates dry-run planning from authorized CAS writes:
 *  - Dry-run is the default mode (zero Firestore writes).
 *  - Never invents surnames or copies Google Account display names automatically.
 *  - Never overwrites legitimate `memberPrivateProfiles.preferredName`.
 *  - PROD (`portal-geapa`) refuses `--apply` unless ALL explicit authorization flags,
 *    environment confirmation (`--environment PROD`), `--approval-ref`, and SHA-256
 *    approved manifest parity check pass, with PII-free `memberAudit`.
 *
 * Usage:
 *   node scripts/member-name-regularization-manifest.cjs --project geapa-convergencia-dev [--out <path>]
 *   node scripts/member-name-regularization-manifest.cjs --project portal-geapa [--out <path>]
 *   node scripts/member-name-regularization-manifest.cjs --project portal-geapa --apply --authorize-prod --environment PROD --approval-ref <REF> --approved-manifest <path> --approved-manifest-sha256 <sha256> [--out <path>]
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

function countNameTokens(value) {
  return String(value || '')
    .trim()
    .split(/\s+/)
    .filter(Boolean).length;
}

function isValidFullDisplayName(value) {
  if (typeof value !== 'string') return false;
  const trimmed = value.trim();
  return (
    trimmed.length >= 3 &&
    trimmed.length <= 180 &&
    !/[\x00-\x1f<>]/.test(trimmed) &&
    countNameTokens(trimmed) >= 2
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
  if (!approved || typeof approved !== 'object' || approved.schemaVersion !== SCHEMA_VERSION) {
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
    if (e.operation !== 'REGULARIZE_DISPLAY_NAME') continue;
    if (!isValidFullDisplayName(e.proposedDisplayName)) {
      throw new Error('INVALID_PROPOSED_DISPLAY_NAME:' + e.idPessoa);
    }
    if (!isValidSourceRef(e.sourceRef)) {
      throw new Error('SOURCE_REF_REQUIRED:' + e.idPessoa);
    }
  }
  return targetEnv;
}

function buildRegularizationWritesInDomain(cache, id, expectedRevision, headRevision, nextDisplayName, now, environment) {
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
        const nextId = M.validate('memberIdentities', { ...curId, revision: curId.revision + 1, displayName: x.nextDisplayName });
        loaded.docs['memberIdentities/' + x.id] = nextId;
        M.graph(loaded.docs);
        const nextRev = curHead.revision + 1;
        const out = R.projections(loaded.docs, x.id, nextRev, x.now, loaded);
        const pending = {
          ['memberIdentities/' + x.id]: nextId,
          ['memberAggregateHeads/' + x.id]: { ...curHead, revision: nextRev }
        };
        if (typeof f4CoreDomainInvalidation_ === 'function' && Object.hasOwn(out, 'memberCurrentStates/' + x.id)) {
          f4CoreDomainInvalidation_(nodeRead, pending, x.id, x.now);
        }
        return { writes: Object.fromEntries(Object.entries({ ...pending, ...out }).map(([p, d]) => [p, F.encode(d)])) };
      }`,
      { id, idRev: expectedRevision, headRev: headRevision, nextDisplayName: nextDisplayName.trim(), now }
    ));
    if (missing.size > 0) return { missing: [...missing] };
    return { missing: [], ...encoded };
  } catch (err) {
    if (missing.size > 0) return { missing: [...missing] };
    throw err;
  }
}

async function applyEntryTransaction(db, entry, now, environment, TsCtor, auditId = null) {
  const { decode } = require('../src/firestore.cjs');
  const id = entry.idPessoa;
  const nextName = entry.proposedDisplayName.trim();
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
    if (curId && String(curId.displayName || '').trim() === nextName) {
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
    if (curHead?.paths) await loadPaths(curHead.paths);

    let planOut = null;
    for (let hop = 0; hop < 8; hop++) {
      planOut = buildRegularizationWritesInDomain(
        cache,
        id,
        entry.expectedRevision,
        entry.headRevision,
        nextName,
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
  const toApply = (manifest.entries || []).filter(e => e.operation === 'REGULARIZE_DISPLAY_NAME');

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

async function loadFromFirestore(db, projectId, includeSyntheticPes = false) {
  const [idSnap, stSnap, headSnap, privSnap] = await Promise.all([
    db.collection('memberIdentities').get(),
    db.collection('memberCurrentStates').get(),
    db.collection('memberAggregateHeads').get(),
    db.collection('memberPrivateProfiles').get()
  ]);
  return planNameRegularization({
    projectId,
    identities: new Map(idSnap.docs.map(d => [d.id, d.data()])),
    currentStates: new Map(stSnap.docs.map(d => [d.id, d.data()])),
    aggregateHeads: new Map(headSnap.docs.map(d => [d.id, d.data()])),
    privateProfiles: new Map(privSnap.docs.map(d => [d.id, d.data()])),
    includeSyntheticPes
  });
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
  const authorizeProd = args.includes('--authorize-prod');
  const confirmEnvironment = parseFlagValue(args, '--environment');
  const approvalRef = parseFlagValue(args, '--approval-ref');
  const approvedManifestPath = parseFlagValue(args, '--approved-manifest');
  const approvedManifestSha256 = parseFlagValue(args, '--approved-manifest-sha256');
  const includeSyntheticPes = args.includes('--include-synthetic-pes');
  const outPath = parseFlagValue(args, '--out');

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

  const manifest = await loadFromFirestore(db, projectId, includeSyntheticPes);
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
  console.log(JSON.stringify({ summary: manifest.summary, manifestDigestSha256, applyResult }, null, 2));
}

if (require.main === module) {
  main().catch(err => {
    console.error(err);
    process.exit(1);
  });
}

module.exports = {
  SCHEMA_VERSION,
  countNameTokens,
  isValidFullDisplayName,
  isValidSourceRef,
  computeNameManifestDigest,
  planNameRegularization,
  validateProdNameApplyOptions,
  applyAuthorizedNameRegularization
};
