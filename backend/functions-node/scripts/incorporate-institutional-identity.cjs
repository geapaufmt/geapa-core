#!/usr/bin/env node
'use strict';
/**
 * Controlled & Idempotent Institutional Identity V1 Incorporator.
 *
 * Guarantees:
 *  - Preview (`--preview`, default) executes ZERO Firestore writes and outputs canonical SHA-256 digest.
 *  - DEV (`geapa-convergencia-dev` or Firestore Emulator) allows `--apply` with CAS + PII-free audit.
 *  - PROD (`portal-geapa`) refuses `--apply` unless ALL explicit safety gates pass:
 *    `--project=portal-geapa`, `--authorize-prod`, `--environment=PROD` (or `--confirm-environment=PROD`),
 *    `--approval-ref=<VALID>`, `--approved-manifest-sha256=<HEX>`, and `--snapshot-file=<PATH>`
 *    containing pre-operation snapshots for all target paths.
 *  - Enforces per-document CAS revisions inside the single atomic Firestore transaction.
 *  - Writes zero-PII `institutionalIdentityAudit/{operationId}` when mutations occur (`noop: true` skips audit).
 */
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const cp = require('node:child_process');
const { planInstitutionalIncorporation } = require('../src/institutional-incorporation.cjs');
const { APPROVAL_REF_REGEX, SHA256_HEX_REGEX, resolveEnvironmentTarget } = require('./institutional-code-manifest.cjs');

const TARGET_PATHS = Object.freeze([
  'institutionalIdentity/current',
  'institutionalIdentityHistory/current',
  'institutionalCourseIndex/current',
  'publicInstitutional/current',
  'institutionalDirectory/identity',
  'memberOperationalConfig/registration',
  'memberOperationalConfig/mailBrand',
  'memberCourseCatalog/AGRONOMIA_UFMT_SINOP'
]);

const VOLATILE_DIGEST_KEYS = new Set(['updatedAt', 'publishedAt', 'at', 'sourceHash']);

function canonicalizeValue(v, stripVolatile = false) {
  if (v && typeof v === 'object') {
    if (typeof v.toMillis === 'function') {
      return { __timestampMs: v.toMillis() };
    }
    if (Number.isSafeInteger(v._seconds) && Number.isSafeInteger(v._nanoseconds) && Object.keys(v).every(k => k === '_seconds' || k === '_nanoseconds')) {
      return { __timestampMs: v._seconds * 1000 + Math.floor(v._nanoseconds / 1e6) };
    }
  }
  if (Array.isArray(v)) return v.map(x => canonicalizeValue(x, stripVolatile));
  if (v && typeof v === 'object') {
    return Object.fromEntries(
      Object.keys(v)
        .sort()
        .filter(k => v[k] !== undefined && (!stripVolatile || !VOLATILE_DIGEST_KEYS.has(k)))
        .map(k => [k, canonicalizeValue(v[k], stripVolatile)])
    );
  }
  return v;
}

function stableHashExact(v) {
  return crypto.createHash('sha256').update(JSON.stringify(canonicalizeValue(v ?? null, false))).digest('hex');
}

function normalizeExpectedRevisions(writes, docs) {
  const expectedRevisions = {};
  for (const w of writes) {
    const existing = docs[w.path];
    expectedRevisions[w.path] = existing && Number.isSafeInteger(existing.revision) ? existing.revision : 0;
  }
  return expectedRevisions;
}

function computeIncorporationManifestDigest({ projectId, publishPublic, expectedRevisions, writes }) {
  const core = canonicalizeValue({
    schemaVersion: 'geapa-institutional-incorporation-manifest-v1',
    projectId,
    publishPublic: Boolean(publishPublic),
    expectedRevisions: expectedRevisions || {},
    writes: (writes || []).map(w => ({ path: w.path, revision: w.data?.revision ?? null, data: w.data }))
  }, true);
  return crypto.createHash('sha256').update(JSON.stringify(core)).digest('hex');
}

function parseArgs(argv) {
  const out = {
    preview: true,
    apply: false,
    publishPublic: false,
    project: '',
    authorizeProd: false,
    environment: '',
    approvalRef: '',
    approvedManifestSha256: '',
    snapshotFile: ''
  };
  const args = argv.slice(2);
  for (let i = 0; i < args.length; i++) {
    const arg = args[i];
    if (arg === '--apply') {
      out.apply = true;
      out.preview = false;
    } else if (arg === '--preview') {
      out.preview = true;
      out.apply = false;
    } else if (arg === '--publish-public') {
      out.publishPublic = true;
    } else if (arg === '--authorize-prod') {
      out.authorizeProd = true;
    } else if (arg === '--project' && args[i + 1]) {
      out.project = args[++i].trim();
    } else if (arg.startsWith('--project=')) {
      out.project = arg.slice('--project='.length).trim();
    } else if (arg === '--environment' && args[i + 1]) {
      out.environment = args[++i].trim();
    } else if (arg.startsWith('--environment=')) {
      out.environment = arg.slice('--environment='.length).trim();
    } else if (arg === '--confirm-environment' && args[i + 1]) {
      out.environment = args[++i].trim();
    } else if (arg.startsWith('--confirm-environment=')) {
      out.environment = arg.slice('--confirm-environment='.length).trim();
    } else if (arg === '--approval-ref' && args[i + 1]) {
      out.approvalRef = args[++i].trim();
    } else if (arg.startsWith('--approval-ref=')) {
      out.approvalRef = arg.slice('--approval-ref='.length).trim();
    } else if (arg === '--approved-manifest-sha256' && args[i + 1]) {
      out.approvedManifestSha256 = args[++i].trim();
    } else if (arg.startsWith('--approved-manifest-sha256=')) {
      out.approvedManifestSha256 = arg.slice('--approved-manifest-sha256='.length).trim();
    } else if (arg === '--snapshot-file' && args[i + 1]) {
      out.snapshotFile = args[++i].trim();
    } else if (arg.startsWith('--snapshot-file=')) {
      out.snapshotFile = arg.slice('--snapshot-file='.length).trim();
    }
  }
  return out;
}

function validateApplyGate(projectId, digest, writes, options = {}) {
  const emulator = Boolean(options.emulatorHost || process.env.FIRESTORE_EMULATOR_HOST);
  const env = emulator && !['geapa-convergencia-dev', 'portal-geapa'].includes(projectId)
    ? { environment: 'EMULATOR', projectId }
    : resolveEnvironmentTarget(projectId);

  let loadedSnapshot = null;
  if (options.snapshotFile) {
    const snapPath = path.resolve(options.snapshotFile);
    if (!fs.existsSync(snapPath)) {
      throw new Error('PROD_INCORPORATION_SNAPSHOT_NOT_FOUND');
    }
    const snap = JSON.parse(fs.readFileSync(snapPath, 'utf8'));
    if (!snap || typeof snap !== 'object') {
      throw new Error('PROD_INCORPORATION_SNAPSHOT_INVALID');
    }
    for (const w of writes) {
      if (!Object.hasOwn(snap, w.path)) {
        throw new Error('PROD_INCORPORATION_SNAPSHOT_INCOMPLETE:' + w.path);
      }
    }
    loadedSnapshot = snap;
  }

  if (env.environment === 'PROD') {
    if (options.authorizeProd !== true || options.confirmEnvironment !== 'PROD') {
      throw new Error('PROD_INCORPORATION_BLOCKED_MISSING_AUTHORIZATION');
    }
    if (!APPROVAL_REF_REGEX.test(String(options.approvalRef || ''))) {
      throw new Error('PROD_INCORPORATION_REQUIRES_APPROVAL_REF');
    }
    if (!SHA256_HEX_REGEX.test(String(options.approvedManifestSha256 || '')) || options.approvedManifestSha256 !== digest) {
      throw new Error('PROD_INCORPORATION_MANIFEST_DIGEST_MISMATCH');
    }
    if (!loadedSnapshot) {
      throw new Error('PROD_INCORPORATION_REQUIRES_SNAPSHOT');
    }
  } else if (options.approvedManifestSha256 && options.approvedManifestSha256 !== digest) {
    throw new Error('DEV_INCORPORATION_MANIFEST_DIGEST_MISMATCH');
  }
  return { env, loadedSnapshot };
}

async function planAndApplyInstitutionalIncorporation(db, projectId, options = {}) {
  const now = Number.isSafeInteger(options.now) ? options.now : Date.now();
  const publishPublic = Boolean(options.publishPublic);
  const docs = {};

  if (options.preloadedDocs) {
    Object.assign(docs, options.preloadedDocs);
  } else {
    const snaps = await db.getAll(...TARGET_PATHS.map(p => db.doc(p)));
    TARGET_PATHS.forEach((p, i) => {
      if (snaps[i]?.exists) docs[p] = snaps[i].data();
    });
    const courseSnap = await db.collection('memberCourseCatalog').limit(100).get();
    for (const d of courseSnap.docs) docs['memberCourseCatalog/' + d.id] = d.data();
  }

  const plan = planInstitutionalIncorporation({ docs, now, publishPublic });
  const expectedRevisions = normalizeExpectedRevisions(plan.writes, docs);
  const manifestDigestSha256 = computeIncorporationManifestDigest({
    projectId,
    publishPublic,
    expectedRevisions,
    writes: plan.writes
  });

  if (!options.apply || plan.noop) {
    return {
      mode: options.apply ? 'apply' : 'preview',
      projectId,
      applied: false,
      noop: plan.noop,
      summary: plan.summary,
      paths: plan.writes.map(w => w.path),
      expectedRevisions,
      manifestDigestSha256
    };
  }

  const { env, loadedSnapshot } = validateApplyGate(projectId, manifestDigestSha256, plan.writes, options);
  const operationId = crypto
    .createHash('sha256')
    .update(JSON.stringify({ kind: 'INSTITUTIONAL_INCORPORATION_APPLY', projectId, approvalRef: options.approvalRef || 'DEV_RUN', manifestDigestSha256 }))
    .digest('hex')
    .slice(0, 32);

  await db.runTransaction(async tx => {
    const auditPath = 'institutionalIdentityAudit/' + operationId;
    const allReadPaths = [...plan.writes.map(w => w.path), auditPath];
    const snaps = await Promise.all(allReadPaths.map(p => tx.get(db.doc(p))));
    for (let i = 0; i < plan.writes.length; i++) {
      const w = plan.writes[i];
      const current = snaps[i];
      const liveDoc = current?.exists ? current.data() : null;
      if (loadedSnapshot && stableHashExact(loadedSnapshot[w.path] ?? null) !== stableHashExact(liveDoc)) {
        throw new Error('PROD_INCORPORATION_SNAPSHOT_MISMATCH:' + w.path);
      }
      const actualRev = liveDoc && Number.isSafeInteger(liveDoc.revision) ? liveDoc.revision : 0;
      const expectedBefore = expectedRevisions[w.path] ?? 0;
      if (actualRev !== expectedBefore) {
        throw new Error('CAS_REVISION_CONFLICT:' + w.path);
      }
      const nextExpected = expectedBefore + 1;
      if (w.data.revision && w.data.revision !== nextExpected && current?.exists) {
        throw new Error('CAS_REVISION_CONFLICT:' + w.path);
      }
    }
    for (const w of plan.writes) {
      tx.set(db.doc(w.path), w.data);
    }
    tx.set(db.doc(auditPath), {
      schemaVersion: 'institutional-incorporation-audit-v1',
      kind: 'INSTITUTIONAL_INCORPORATION_APPLY',
      operationId,
      projectId,
      environment: env.environment,
      approvalRef: options.approvalRef || null,
      manifestDigestSha256,
      publishPublic,
      paths: plan.writes.map(w => w.path),
      expectedRevisions,
      at: now
    });
  });

  return {
    mode: 'apply',
    projectId,
    applied: true,
    noop: false,
    operationId,
    summary: plan.summary,
    paths: plan.writes.map(w => w.path),
    expectedRevisions,
    manifestDigestSha256
  };
}

function getAccessToken(projectId) {
  const account = projectId === 'portal-geapa' ? 'geapaufmt@gmail.com' : 'geapadev@gmail.com';
  return cp.execFileSync('gcloud.cmd', ['auth', 'print-access-token', '--account=' + account], {
    encoding: 'utf8',
    shell: true
  }).trim();
}

async function main() {
  const args = parseArgs(process.argv);
  const projectId = args.project || 'geapa-convergencia-dev';
  let db;
  if (process.env.FIRESTORE_EMULATOR_HOST) {
    const { initializeApp, getApps } = require('firebase-admin/app');
    const { getFirestore } = require('firebase-admin/firestore');
    if (!getApps().length) initializeApp({ projectId });
    db = getFirestore();
  } else {
    const { Firestore } = require(path.join(__dirname, '../node_modules/@google-cloud/firestore'));
    const { OAuth2Client } = require(path.join(__dirname, '../node_modules/google-auth-library'));
    const authClient = new OAuth2Client();
    authClient.setCredentials({ access_token: getAccessToken(projectId) });
    db = new Firestore({ projectId, authClient });
  }

  const out = await planAndApplyInstitutionalIncorporation(db, projectId, {
    apply: args.apply,
    publishPublic: args.publishPublic,
    authorizeProd: args.authorizeProd,
    confirmEnvironment: args.environment,
    approvalRef: args.approvalRef,
    approvedManifestSha256: args.approvedManifestSha256,
    snapshotFile: args.snapshotFile
  });
  console.log(JSON.stringify(out, null, 2));
}

if (require.main === module) {
  main().catch(err => {
    console.error(err?.message || err);
    process.exit(1);
  });
}

module.exports = {
  TARGET_PATHS,
  parseArgs,
  computeIncorporationManifestDigest,
  validateApplyGate,
  planAndApplyInstitutionalIncorporation
};
