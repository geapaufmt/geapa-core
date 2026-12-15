#!/usr/bin/env node
'use strict';
/**
 * Canonical Idempotent CAS Operational Configuration Applier (Etapa 2B-2D).
 *
 * Guarantees:
 *  - Dry-run is the default mode (`--dry-run`, ZERO Firestore writes).
 *  - Explicit CAS per document (`expectedRevision` + optional `expectedBeforeSha256`) inside ONE atomic transaction.
 *  - Guardrails for Etapa 2B-2D:
 *      * Refuses enabling `PEOPLE_CADASTRAL_*` policies, `PEOPLE_CADASTRAL_READ` capability, or `/admin/pessoas/dados-cadastrais`.
 *      * Preserves `memberOperationalConfig/notifications.mode === 'DRY_RUN'`.
 *  - Refuses PROD (`portal-geapa`) `--apply` unless ALL explicit safety gates pass:
 *    `--project portal-geapa --apply --authorize-prod --environment PROD --approval-ref <REF> --approved-manifest-sha256 <SHA256> --snapshot-file <PATH>`.
 *  - Writes strictly PII-free audit (`memberAudit/{auditId}`) and skips audit/writes on idempotent replay (`noop: true`).
 */
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const cp = require('node:child_process');
const { Firestore, Timestamp } = require(path.join(__dirname, '../node_modules/@google-cloud/firestore'));
const { OAuth2Client } = require(path.join(__dirname, '../node_modules/google-auth-library'));
const { APPROVAL_REF_REGEX, SHA256_HEX_REGEX, resolveEnvironmentTarget } = require('./institutional-code-manifest.cjs');

const MANIFEST_SCHEMA = 'geapa-operational-config-manifest-v1';

function canonicalizeValue(v) {
  if (v && typeof v === 'object') {
    if (typeof v.toMillis === 'function') {
      return { __timestampMs: v.toMillis() };
    }
    if (Number.isSafeInteger(v._seconds) && Number.isSafeInteger(v._nanoseconds) && Object.keys(v).every(k => k === '_seconds' || k === '_nanoseconds')) {
      return { __timestampMs: v._seconds * 1000 + Math.floor(v._nanoseconds / 1e6) };
    }
  }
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

function hydrateTimestamps(v, TsCtor = Timestamp) {
  if (Array.isArray(v)) return v.map(x => hydrateTimestamps(x, TsCtor));
  if (v && typeof v === 'object') {
    if (typeof v.toMillis === 'function') return v;
    const keys = Object.keys(v);
    if (keys.length === 1 && keys[0] === '__timestampMs' && Number.isSafeInteger(v.__timestampMs)) {
      return TsCtor.fromMillis(v.__timestampMs);
    }
    if (
      keys.length === 2 &&
      Number.isSafeInteger(v._seconds) &&
      Number.isSafeInteger(v._nanoseconds) &&
      keys.every(k => k === '_seconds' || k === '_nanoseconds')
    ) {
      return new TsCtor(v._seconds, v._nanoseconds);
    }
    return Object.fromEntries(keys.map(k => [k, hydrateTimestamps(v[k], TsCtor)]));
  }
  return v;
}

function stableHash(v) {
  return crypto.createHash('sha256').update(JSON.stringify(canonicalizeValue(v))).digest('hex');
}

function computeOperationalConfigManifestDigest(manifest) {
  if (!manifest || typeof manifest !== 'object') {
    throw new Error('OP_CONFIG_MANIFEST_INVALID');
  }
  const core = canonicalizeValue({
    schemaVersion: manifest.schemaVersion,
    projectId: manifest.projectId,
    docs: Array.isArray(manifest.docs) ? manifest.docs : []
  });
  return crypto.createHash('sha256').update(JSON.stringify(core)).digest('hex');
}

function assertEtapa2bcdGuardrails(entry) {
  const docPath = String(entry?.path || '');
  const after = entry?.after;
  if (!after || typeof after !== 'object' || Array.isArray(after)) {
    throw new Error('OP_CONFIG_AFTER_INVALID:' + docPath);
  }
  if (docPath.startsWith('memberAuthzPolicies/PEOPLE_CADASTRAL_')) {
    throw new Error('OP_CONFIG_FORBIDDEN_CADASTRAL_POLICY:' + docPath);
  }
  if (Array.isArray(after.capabilities) && after.capabilities.includes('PEOPLE_CADASTRAL_READ')) {
    throw new Error('OP_CONFIG_FORBIDDEN_CADASTRAL_CAPABILITY:' + docPath);
  }
  if (docPath === 'memberOperationalConfig/portal' && Array.isArray(after.policyIds)) {
    if (after.policyIds.some(id => String(id).startsWith('PEOPLE_CADASTRAL_'))) {
      throw new Error('OP_CONFIG_FORBIDDEN_PORTAL_CADASTRAL_POLICY');
    }
  }
  if (docPath === 'projectionRecoveryControl/current') {
    const specRoutes = Array.isArray(after.specializedReaders?.routes) ? after.specializedReaders.routes : [];
    if (specRoutes.includes('/admin/pessoas/dados-cadastrais')) {
      throw new Error('OP_CONFIG_FORBIDDEN_CADASTRAL_ROUTE');
    }
    if (Array.isArray(after.policyIds) && after.policyIds.some(id => String(id).startsWith('PEOPLE_CADASTRAL_'))) {
      throw new Error('OP_CONFIG_FORBIDDEN_PRC_CADASTRAL_POLICY');
    }
  }
  if (docPath === 'memberOperationalConfig/notifications' && after.mode !== 'DRY_RUN') {
    throw new Error('OP_CONFIG_FORBIDDEN_NOTIFICATIONS_LIVE_MODE');
  }
}

function validateOperationalConfigManifest(manifest, expectedProjectId) {
  if (!manifest || manifest.schemaVersion !== MANIFEST_SCHEMA || !Array.isArray(manifest.docs) || !manifest.docs.length) {
    throw new Error('OP_CONFIG_MANIFEST_SCHEMA_INVALID');
  }
  if (expectedProjectId && manifest.projectId !== expectedProjectId) {
    throw new Error('OP_CONFIG_PROJECT_MISMATCH:' + manifest.projectId);
  }
  const seen = new Set();
  for (const entry of manifest.docs) {
    if (!entry || typeof entry.path !== 'string' || !entry.path.includes('/')) {
      throw new Error('OP_CONFIG_PATH_INVALID');
    }
    if (entry.path === 'portalReaderResourceFences/members_operations') {
      throw new Error('OP_CONFIG_FENCE_MANAGED_AUTOMATICALLY');
    }
    if (seen.has(entry.path)) {
      throw new Error('OP_CONFIG_DUPLICATE_PATH:' + entry.path);
    }
    seen.add(entry.path);
    if (!Number.isSafeInteger(entry.expectedRevision) || entry.expectedRevision < 0) {
      throw new Error('OP_CONFIG_EXPECTED_REVISION_REQUIRED:' + entry.path);
    }
    assertEtapa2bcdGuardrails(entry);
  }
}

function resolveDocDecision(entry, currentDoc) {
  const actualRev = currentDoc && Number.isSafeInteger(currentDoc.revision) ? currentDoc.revision : 0;
  const alreadyMatches = currentDoc && stableHash(currentDoc) === stableHash(entry.after);
  if (alreadyMatches) {
    return { action: 'ALREADY_CONSISTENT', reason: 'IDEMPOTENT_REPLAY', actualRevision: actualRev };
  }
  if (actualRev !== entry.expectedRevision) {
    return {
      action: 'CAS_REVISION_CONFLICT',
      reason: 'REVISION_MISMATCH',
      expectedRevision: entry.expectedRevision,
      actualRevision: actualRev
    };
  }
  if (entry.expectedBeforeSha256 && currentDoc && stableHash(currentDoc) !== entry.expectedBeforeSha256) {
    return { action: 'CAS_REVISION_CONFLICT', reason: 'BEFORE_HASH_MISMATCH', actualRevision: actualRev };
  }
  const expectedAfterRev = entry.expectedRevision + 1;
  if (!Number.isSafeInteger(entry.after.revision) || entry.after.revision !== expectedAfterRev) {
    return { action: 'CAS_REVISION_CONFLICT', reason: 'AFTER_REVISION_INVALID', actualRevision: actualRev };
  }
  return { action: 'APPLY', reason: entry.expectedRevision === 0 ? 'CREATE_NEW' : 'UPDATE_REVISION', actualRevision: actualRev };
}

async function planOperationalConfigDryRun(db, manifest, projectId) {
  validateOperationalConfigManifest(manifest, projectId);
  const snaps = await db.getAll(...manifest.docs.map(d => db.doc(d.path)));
  const items = [];
  const counts = { total: manifest.docs.length, apply: 0, alreadyConsistent: 0, casConflict: 0 };
  manifest.docs.forEach((entry, idx) => {
    const cur = snaps[idx]?.exists ? snaps[idx].data() : null;
    const dec = resolveDocDecision(entry, cur);
    if (dec.action === 'APPLY') counts.apply++;
    else if (dec.action === 'ALREADY_CONSISTENT') counts.alreadyConsistent++;
    else counts.casConflict++;
    items.push({ path: entry.path, action: dec.action, reason: dec.reason, expectedRevision: entry.expectedRevision, actualRevision: dec.actualRevision });
  });
  return {
    schemaVersion: 'geapa-op-config-dry-run-v1',
    projectId,
    manifestDigestSha256: computeOperationalConfigManifestDigest(manifest),
    counts,
    items
  };
}

function validateApplyGate(projectId, manifest, digest, options = {}) {
  const emulator = Boolean(options.emulatorHost || process.env.FIRESTORE_EMULATOR_HOST);
  const env = emulator && !['geapa-convergencia-dev', 'portal-geapa'].includes(projectId)
    ? { environment: 'EMULATOR', projectId }
    : resolveEnvironmentTarget(projectId);

  let loadedSnapshot = null;
  if (options.snapshotFile) {
    const snapPath = path.resolve(options.snapshotFile);
    if (!fs.existsSync(snapPath)) {
      throw new Error('PROD_OP_CONFIG_SNAPSHOT_NOT_FOUND');
    }
    const snap = JSON.parse(fs.readFileSync(snapPath, 'utf8'));
    if (!snap || typeof snap !== 'object') {
      throw new Error('PROD_OP_CONFIG_SNAPSHOT_INVALID');
    }
    for (const d of manifest.docs) {
      if (!Object.hasOwn(snap, d.path)) {
        throw new Error('PROD_OP_CONFIG_SNAPSHOT_INCOMPLETE:' + d.path);
      }
    }
    loadedSnapshot = snap;
  }

  if (env.environment === 'PROD') {
    if (options.authorizeProd !== true || options.confirmEnvironment !== 'PROD') {
      throw new Error('PROD_OP_CONFIG_BLOCKED_MISSING_AUTHORIZATION');
    }
    if (!APPROVAL_REF_REGEX.test(String(options.approvalRef || ''))) {
      throw new Error('PROD_OP_CONFIG_REQUIRES_APPROVAL_REF');
    }
    if (!SHA256_HEX_REGEX.test(String(options.approvedManifestSha256 || '')) || options.approvedManifestSha256 !== digest) {
      throw new Error('PROD_OP_CONFIG_MANIFEST_DIGEST_MISMATCH');
    }
    if (!loadedSnapshot) {
      throw new Error('PROD_OP_CONFIG_REQUIRES_SNAPSHOT');
    }
  } else if (options.approvedManifestSha256 && options.approvedManifestSha256 !== digest) {
    throw new Error('DEV_OP_CONFIG_MANIFEST_DIGEST_MISMATCH');
  }
  return { env, loadedSnapshot };
}

async function applyOperationalConfigManifest(db, projectId, options = {}) {
  const manifest = options.approvedManifest;
  validateOperationalConfigManifest(manifest, projectId);
  const digest = computeOperationalConfigManifestDigest(manifest);
  const dryRun = await planOperationalConfigDryRun(db, manifest, projectId);
  if (dryRun.counts.casConflict > 0) {
    throw new Error('CAS_REVISION_CONFLICT');
  }
  if (!options.apply || dryRun.counts.apply === 0) {
    return {
      mode: options.apply ? 'apply' : 'dry-run',
      projectId,
      applied: false,
      noop: dryRun.counts.apply === 0,
      manifestDigestSha256: digest,
      counts: dryRun.counts,
      items: dryRun.items
    };
  }

  const { env, loadedSnapshot } = validateApplyGate(projectId, manifest, digest, options);
  const now = Number.isSafeInteger(options.now) ? options.now : Date.now();
  const TsCtor = options.Timestamp || Timestamp;
  const sNow = Math.floor(now / 1000);
  const stampNow = new TsCtor(sNow, (now - sNow * 1000) * 1e6);
  const auditId = crypto
    .createHash('sha256')
    .update(JSON.stringify({ kind: 'OP_CONFIG_MANIFEST_APPLY', projectId, approvalRef: options.approvalRef || 'DEV_RUN', manifestDigestSha256: digest }))
    .digest('hex')
    .slice(0, 32);

  const result = await db.runTransaction(async tx => {
    const readPaths = manifest.docs.map(d => d.path);
    const hasFence = readPaths.includes('portalReaderResourceFences/members_operations');
    if (!hasFence) readPaths.push('portalReaderResourceFences/members_operations');
    const snaps = await Promise.all(readPaths.map(p => tx.get(db.doc(p))));
    const writes = [];
    let alreadyConsistent = 0;

    for (let i = 0; i < manifest.docs.length; i++) {
      const entry = manifest.docs[i];
      const cur = snaps[i]?.exists ? snaps[i].data() : null;
      const dec = resolveDocDecision(entry, cur);
      if (dec.action === 'CAS_REVISION_CONFLICT') {
        throw new Error('CAS_REVISION_CONFLICT:' + entry.path);
      }
      if (dec.action === 'APPLY') {
        if (loadedSnapshot && stableHash(loadedSnapshot[entry.path] ?? null) !== stableHash(cur)) {
          throw new Error('PROD_OP_CONFIG_SNAPSHOT_MISMATCH:' + entry.path);
        }
        const dataToWrite = hydrateTimestamps(entry.after, TsCtor);
        writes.push({ path: entry.path, data: dataToWrite });
      } else {
        alreadyConsistent++;
      }
    }

    if (!writes.length) {
      return { applied: false, noop: true, writtenPaths: [], alreadyConsistent };
    }

    for (const w of writes) {
      tx.set(db.doc(w.path), w.data);
    }
    if (!hasFence) {
      const fenceSnap = snaps[manifest.docs.length];
      if (fenceSnap?.exists) {
        const fence = fenceSnap.data();
        tx.set(db.doc('portalReaderResourceFences/members_operations'), {
          schemaVersion: 'portal-reader-resource-fence-v1',
          id: 'members_operations',
          revision: (Number.isSafeInteger(fence.revision) ? fence.revision : 0) + 1,
          updatedAt: stampNow
        });
      }
    }
    tx.set(db.doc('memberAudit/' + auditId), {
      schemaVersion: 'member-op-config-audit-v1',
      kind: 'OP_CONFIG_MANIFEST_APPLY',
      auditId,
      projectId,
      environment: env.environment,
      approvalRef: options.approvalRef || null,
      manifestDigestSha256: digest,
      writtenPaths: writes.map(w => w.path),
      createdAt: stampNow
    });
    return { applied: true, noop: false, writtenPaths: writes.map(w => w.path), alreadyConsistent };
  });

  return {
    mode: 'apply',
    projectId,
    auditId: result.applied ? auditId : null,
    manifestDigestSha256: digest,
    ...result
  };
}

function getAccessToken(projectId) {
  const account = projectId === 'portal-geapa' ? 'geapaufmt@gmail.com' : 'geapadev@gmail.com';
  return cp.execFileSync('gcloud.cmd', ['auth', 'print-access-token', '--account=' + account], {
    encoding: 'utf8',
    shell: true
  }).trim();
}

function parseArgs(argv) {
  const out = { manifest: '', project: '', apply: false, authorizeProd: false, environment: '', approvalRef: '', approvedManifestSha256: '', snapshotFile: '' };
  const args = argv.slice(2);
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--apply') out.apply = true;
    else if (a === '--dry-run') out.apply = false;
    else if (a === '--authorize-prod') out.authorizeProd = true;
    else if (a === '--project' && args[i + 1]) out.project = args[++i];
    else if (a.startsWith('--project=')) out.project = a.slice('--project='.length);
    else if (a === '--manifest' && args[i + 1]) out.manifest = args[++i];
    else if (a.startsWith('--manifest=')) out.manifest = a.slice('--manifest='.length);
    else if (a === '--environment' && args[i + 1]) out.environment = args[++i];
    else if (a.startsWith('--environment=')) out.environment = a.slice('--environment='.length);
    else if (a === '--confirm-environment' && args[i + 1]) out.environment = args[++i];
    else if (a.startsWith('--confirm-environment=')) out.environment = a.slice('--confirm-environment='.length);
    else if (a === '--approval-ref' && args[i + 1]) out.approvalRef = args[++i];
    else if (a.startsWith('--approval-ref=')) out.approvalRef = a.slice('--approval-ref='.length);
    else if (a === '--approved-manifest-sha256' && args[i + 1]) out.approvedManifestSha256 = args[++i];
    else if (a.startsWith('--approved-manifest-sha256=')) out.approvedManifestSha256 = a.slice('--approved-manifest-sha256='.length);
    else if (a === '--snapshot-file' && args[i + 1]) out.snapshotFile = args[++i];
    else if (a.startsWith('--snapshot-file=')) out.snapshotFile = a.slice('--snapshot-file='.length);
  }
  return out;
}

async function main() {
  const args = parseArgs(process.argv);
  if (!['geapa-convergencia-dev', 'portal-geapa'].includes(args.project) || !args.manifest) {
    throw new Error('Uso: --project <geapa-convergencia-dev|portal-geapa> --manifest <path> [--dry-run|--apply]');
  }
  const manifest = JSON.parse(fs.readFileSync(path.resolve(args.manifest), 'utf8'));
  let db;
  if (process.env.FIRESTORE_EMULATOR_HOST) {
    db = new Firestore({ projectId: args.project });
  } else {
    const authClient = new OAuth2Client();
    authClient.setCredentials({ access_token: getAccessToken(args.project) });
    db = new Firestore({ projectId: args.project, authClient });
  }
  const res = await applyOperationalConfigManifest(db, args.project, {
    approvedManifest: manifest,
    apply: args.apply,
    authorizeProd: args.authorizeProd,
    confirmEnvironment: args.environment,
    approvalRef: args.approvalRef,
    approvedManifestSha256: args.approvedManifestSha256,
    snapshotFile: args.snapshotFile
  });
  console.log(JSON.stringify(res, null, 2));
}

if (require.main === module) {
  main().catch(err => {
    console.error(err?.message || err);
    process.exit(1);
  });
}

module.exports = {
  MANIFEST_SCHEMA,
  stableHash,
  hydrateTimestamps,
  computeOperationalConfigManifestDigest,
  validateOperationalConfigManifest,
  planOperationalConfigDryRun,
  applyOperationalConfigManifest,
  parseArgs
};
