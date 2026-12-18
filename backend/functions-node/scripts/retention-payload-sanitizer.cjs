#!/usr/bin/env node
'use strict';

// Controlled RET-05 payload sanitizer for terminal memberProfileCorrections and memberEnrollments (>90 days).
// Defaults strictly to --dry-run, supports real pagination, digest-bound manifests, CAS transactional revalidation,
// and blocks destructive writes in PROD.
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const { planPayloadRedaction } = require('../src/retention-prep.cjs');

const MANIFEST_SCHEMA = 'retention-payload-sanitizer-manifest-v1';

function parseArgs(argv) {
  const args = {
    dryRun: true,
    project: process.env.GCLOUD_PROJECT || process.env.GOOGLE_CLOUD_PROJECT || 'geapa-convergencia-dev',
    environment: process.env.GEAPA_ENVIRONMENT || null,
    pageSize: 200,
    maxPages: 50,
    personPrefix: '',
    operationId: crypto.randomBytes(16).toString('hex'),
    manifestOut: null,
    manifestIn: null,
    manifestDigest: null
  };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--apply') args.dryRun = false;
    else if (a === '--dry-run') args.dryRun = true;
    else if (a === '--project' && argv[i + 1]) args.project = argv[++i];
    else if (a === '--environment' && argv[i + 1]) args.environment = argv[++i];
    else if (a === '--page-size' && argv[i + 1]) args.pageSize = Math.max(1, Math.min(500, Number(argv[++i]) || 200));
    else if (a === '--max-pages' && argv[i + 1]) args.maxPages = Math.max(1, Math.min(500, Number(argv[++i]) || 50));
    else if (a === '--person-prefix' && argv[i + 1]) args.personPrefix = argv[++i];
    else if (a === '--operation-id' && argv[i + 1]) args.operationId = argv[++i];
    else if (a === '--manifest-out' && argv[i + 1]) args.manifestOut = argv[++i];
    else if (a === '--manifest-in' && argv[i + 1]) args.manifestIn = argv[++i];
    else if (a === '--manifest-digest' && argv[i + 1]) args.manifestDigest = argv[++i];
  }
  return args;
}

function computeManifestDigest(m) {
  return crypto.createHash('sha256').update(JSON.stringify({
    schemaVersion: m.schemaVersion,
    environment: m.environment,
    projectId: m.projectId,
    rootPrefix: m.rootPrefix,
    targets: m.targets
  }), 'utf8').digest('hex');
}

async function scanCollection(db, FieldPath, collectionPath, pageSize, maxPages, personPrefix) {
  const out = [];
  let lastDoc = null;
  let pages = 0;
  while (pages < maxPages) {
    let q = db.collection(collectionPath).orderBy(FieldPath.documentId(), 'asc').limit(pageSize);
    if (lastDoc) q = q.startAfter(lastDoc);
    const snap = await q.get();
    if (snap.empty) break;
    pages++;
    for (const d of snap.docs) {
      const data = d.data();
      if (personPrefix && !String(data.personId || '').startsWith(personPrefix)) continue;
      out.push({ id: d.id, ...data });
    }
    if (snap.docs.length < pageSize) break;
    lastDoc = snap.docs[snap.docs.length - 1];
  }
  return { docs: out, pages };
}

async function runPayloadSanitizer(opts = {}) {
  const args = { ...parseArgs(process.argv.slice(2)), ...opts };
  const resolvedEnv = args.environment || (args.project === 'portal-geapa' ? 'PROD' : 'DEV');
  if ((args.project === 'portal-geapa' || resolvedEnv === 'PROD') && !args.dryRun) {
    throw new Error('RETENTION_BLOCKED: RET-05 payload sanitization in PROD is prohibited until formal Etapa 3D.5 authorization.');
  }
  const { initializeApp, getApps } = require('firebase-admin/app');
  const { getFirestore, FieldPath } = require('firebase-admin/firestore');
  if (!getApps().length) initializeApp({ projectId: args.project });
  const db = getFirestore();
  const rootPrefix = (opts.rootPrefix ?? process.env.GEAPA_FIRESTORE_ROOT ?? '').replace(/\/+$/, '');
  const rootSlash = rootPrefix ? `${rootPrefix}/` : '';
  const now = Number.isSafeInteger(args.now) ? args.now : Date.now();

  let targets = [];
  let skippedBreakdown = {};
  let pageCount = 0;
  let manifestDigest = null;

  if (args.manifestIn) {
    const m = JSON.parse(fs.readFileSync(args.manifestIn, 'utf8'));
    if (m.schemaVersion !== MANIFEST_SCHEMA) throw new Error('SANITIZER_MANIFEST_SCHEMA_INVALID');
    if (m.projectId !== args.project || m.rootPrefix !== rootPrefix) throw new Error('SANITIZER_MANIFEST_ENV_MISMATCH');
    const calc = computeManifestDigest(m);
    if (m.manifestDigest !== calc || (args.manifestDigest && args.manifestDigest !== calc)) {
      throw new Error('SANITIZER_MANIFEST_DIGEST_MISMATCH');
    }
    targets = m.targets || [];
    skippedBreakdown = m.skippedBreakdown || {};
    manifestDigest = calc;
  } else {
    const corrScan = await scanCollection(db, FieldPath, rootSlash + 'memberProfileCorrections', args.pageSize, args.maxPages, args.personPrefix);
    const enrScan = await scanCollection(db, FieldPath, rootSlash + 'memberEnrollments', args.pageSize, args.maxPages, args.personPrefix);
    pageCount = corrScan.pages + enrScan.pages;
    const plan = planPayloadRedaction({ corrections: corrScan.docs, enrollments: enrScan.docs }, args.operationId, now);
    targets = plan.writes.map((w) => ({
      path: w.path,
      expectedRevision: w.expectedRevision,
      personId: w.data.personId,
      targetSchema: w.data.schemaVersion
    }));
    skippedBreakdown = plan.skipped.reduce((acc, s) => {
      acc[s.reason] = (acc[s.reason] || 0) + 1;
      return acc;
    }, {});
    const manifest = {
      schemaVersion: MANIFEST_SCHEMA,
      environment: resolvedEnv,
      projectId: args.project,
      rootPrefix,
      generatedAt: now,
      targets,
      skippedBreakdown
    };
    manifest.manifestDigest = computeManifestDigest(manifest);
    manifestDigest = manifest.manifestDigest;
    if (args.manifestOut) {
      fs.mkdirSync(path.dirname(args.manifestOut), { recursive: true });
      fs.writeFileSync(args.manifestOut, JSON.stringify(manifest, null, 2) + '\n', 'utf8');
    }
  }

  let appliedCount = 0;
  let alreadyRedactedCount = 0;
  let skippedConcurrentCount = 0;

  if (!args.dryRun && args.project !== 'portal-geapa' && resolvedEnv !== 'PROD') {
    for (const t of targets) {
      const outcome = await db.runTransaction(async (tx) => {
        const ref = db.doc(rootSlash + t.path);
        const snap = await tx.get(ref);
        if (!snap.exists) return 'SKIPPED_CONCURRENT';
        const cur = { id: snap.id, ...snap.data() };
        if (String(cur.schemaVersion || '').endsWith('-v2-redacted')) return 'ALREADY_REDACTED';
        if ((cur.revision || 1) !== t.expectedRevision) return 'SKIPPED_CONCURRENT';
        const isCorr = t.path.startsWith('memberProfileCorrections/');
        const plan = planPayloadRedaction(isCorr ? { corrections: [cur], enrollments: [] } : { corrections: [], enrollments: [cur] }, args.operationId, now);
        if (!plan.writes.length) return 'SKIPPED_CONCURRENT';
        const w = plan.writes[0];
        tx.set(ref, w.data);
        const auditId = crypto.createHash('sha256').update(JSON.stringify({ kind: 'RET05_REDACT', path: t.path, op: args.operationId })).digest('hex').slice(0, 32);
        tx.set(db.doc(rootSlash + 'memberAudit/' + auditId), {
          schemaVersion: 'member-retention-audit-v1',
          event: 'RET05_PAYLOAD_REDACTED',
          personId: w.data.personId,
          scopes: ['RET-05'],
          operationId: args.operationId,
          approvalRef: 'RET05_SANITIZER',
          deletedCount: 0,
          purgedAt: now
        });
        return 'APPLIED';
      });
      if (outcome === 'APPLIED') appliedCount++;
      else if (outcome === 'ALREADY_REDACTED') alreadyRedactedCount++;
      else skippedConcurrentCount++;
    }
  }

  return {
    schemaVersion: 'retention-payload-sanitizer-report-v1',
    environment: resolvedEnv,
    project: args.project,
    rootPrefix,
    dryRun: args.dryRun,
    pageCount,
    manifestDigest,
    eligibleCount: targets.length,
    appliedCount,
    alreadyRedactedCount,
    skippedConcurrentCount,
    skippedBreakdown
  };
}

if (require.main === module) {
  runPayloadSanitizer()
    .then((r) => console.log(JSON.stringify(r, null, 2)))
    .catch((err) => {
      console.error(err.message || err);
      process.exit(1);
    });
}

module.exports = { MANIFEST_SCHEMA, runPayloadSanitizer, parseArgs, computeManifestDigest };
