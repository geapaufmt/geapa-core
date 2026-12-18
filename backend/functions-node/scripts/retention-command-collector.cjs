#!/usr/bin/env node
'use strict';

// Hardened operational collector for expired commandRequests (RET-07) and transient payloads.
// Features real cursor pagination, full eligibility manifest with SHA-256 digest,
// per-item transactional revalidation before delete, safe interruption/resumption via checkpoints,
// idempotent retries, and strict block against destructive execution in PROD.
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const { planExpiredCommandRequests } = require('../src/retention-prep.cjs');

const MANIFEST_SCHEMA = 'retention-command-collector-manifest-v1';

function toMs(v) {
  if (!v) return null;
  if (typeof v === 'number') return v;
  if (typeof v.toMillis === 'function') return v.toMillis();
  if (typeof v._seconds === 'number') return v._seconds * 1000 + Math.floor((v._nanoseconds || 0) / 1e6);
  const p = Date.parse(String(v));
  return Number.isFinite(p) ? p : null;
}

function isLeaseActive(ld, now = Date.now()) {
  if (!ld) return false;
  if (ld.state === 'TERMINAL' || ld.active === false) return false;
  if (ld.state === 'CLAIMED' || ld.state === 'RECONCILIATION_REQUIRED') return true;
  const dl = toMs(ld.deadline ?? ld.leaseUntil);
  if (ld.state === 'RELEASED') return dl !== null && dl > now;
  return dl === null ? true : dl > now;
}

function isReconciliationActive(rd) {
  if (!rd) return false;
  return rd.active !== false && rd.pending !== false;
}

function computeManifestDigest(manifest) {
  const payload = {
    schemaVersion: manifest.schemaVersion,
    environment: manifest.environment,
    projectId: manifest.projectId,
    rootPrefix: manifest.rootPrefix,
    prefix: manifest.prefix || null,
    eligible: manifest.eligible
  };
  return crypto.createHash('sha256').update(JSON.stringify(payload), 'utf8').digest('hex');
}

function parseArgs(argv) {
  const args = {
    dryRun: true,
    project: process.env.GCLOUD_PROJECT || process.env.GOOGLE_CLOUD_PROJECT || 'geapa-convergencia-dev',
    environment: process.env.GEAPA_ENVIRONMENT || null,
    pageSize: 200,
    maxPages: 50,
    maxDeletes: null,
    prefix: '',
    manifestOut: null,
    manifestIn: null,
    manifestDigest: null,
    checkpointFile: null
  };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--apply') args.dryRun = false;
    else if (a === '--dry-run') args.dryRun = true;
    else if (a === '--project' && argv[i + 1]) args.project = argv[++i];
    else if (a === '--environment' && argv[i + 1]) args.environment = argv[++i];
    else if (a === '--page-size' && argv[i + 1]) args.pageSize = Math.max(1, Math.min(500, Number(argv[++i]) || 200));
    else if (a === '--limit' && argv[i + 1]) args.pageSize = Math.max(1, Math.min(500, Number(argv[++i]) || 200));
    else if (a === '--max-pages' && argv[i + 1]) args.maxPages = Math.max(1, Math.min(500, Number(argv[++i]) || 50));
    else if (a === '--max-deletes' && argv[i + 1]) args.maxDeletes = Math.max(1, Number(argv[++i]));
    else if (a === '--prefix' && argv[i + 1]) args.prefix = argv[++i];
    else if (a === '--manifest-out' && argv[i + 1]) args.manifestOut = argv[++i];
    else if (a === '--manifest-in' && argv[i + 1]) args.manifestIn = argv[++i];
    else if (a === '--manifest-digest' && argv[i + 1]) args.manifestDigest = argv[++i];
    else if (a === '--checkpoint-file' && argv[i + 1]) args.checkpointFile = argv[++i];
  }
  return args;
}

function loadCheckpoint(checkpointFile) {
  if (!checkpointFile || !fs.existsSync(checkpointFile)) {
    return {
      processedPaths: [],
      deletedPaths: [],
      alreadyDeletedPaths: [],
      skippedConcurrentPaths: [],
      completed: false,
      updatedAt: null
    };
  }
  return JSON.parse(fs.readFileSync(checkpointFile, 'utf8'));
}

function saveCheckpoint(checkpointFile, cp) {
  if (!checkpointFile) return;
  cp.updatedAt = Date.now();
  fs.mkdirSync(path.dirname(checkpointFile), { recursive: true });
  fs.writeFileSync(checkpointFile, JSON.stringify(cp, null, 2) + '\n', 'utf8');
}

async function scanCollectionPaginated(db, FieldPath, collectionPath, pageSize, maxPages, prefix) {
  const docs = [];
  let lastDoc = null;
  let pages = 0;
  while (pages < maxPages) {
    let q = db.collection(collectionPath).orderBy(FieldPath.documentId(), 'asc').limit(pageSize);
    if (lastDoc) q = q.startAfter(lastDoc);
    const snap = await q.get();
    if (snap.empty) break;
    pages++;
    for (const d of snap.docs) {
      if (!prefix || d.id.startsWith(prefix)) docs.push(d);
    }
    if (snap.docs.length < pageSize) break;
    lastDoc = snap.docs[snap.docs.length - 1];
  }
  return { docs, pages };
}

async function runCollector(opts = {}) {
  const args = { ...parseArgs(process.argv.slice(2)), ...opts };
  const resolvedEnv = args.environment || (args.project === 'portal-geapa' ? 'PROD' : 'DEV');
  if ((args.project === 'portal-geapa' || resolvedEnv === 'PROD') && !args.dryRun) {
    throw new Error('RETENTION_BLOCKED: Destructive commandRequests purge in PROD is prohibited until formal Etapa 3D.5 authorization.');
  }

  const { initializeApp, getApps } = require('firebase-admin/app');
  const { getFirestore, FieldPath } = require('firebase-admin/firestore');
  if (!getApps().length) initializeApp({ projectId: args.project });
  const db = getFirestore();
  const rootPrefix = (opts.rootPrefix ?? process.env.GEAPA_FIRESTORE_ROOT ?? '').replace(/\/+$/, '');
  const rootSlash = rootPrefix ? `${rootPrefix}/` : '';
  const now = Number.isSafeInteger(args.now) ? args.now : Date.now();
  const runId = args.runId || crypto.randomBytes(8).toString('hex');

  let eligible = [];
  let skippedBreakdown = {};
  let scannedRequests = 0;
  let scannedTransient = 0;
  let pageCount = 0;
  let manifestDigest = null;

  if (args.manifestIn) {
    const m = JSON.parse(fs.readFileSync(args.manifestIn, 'utf8'));
    if (m.schemaVersion !== MANIFEST_SCHEMA) throw new Error('COLLECTOR_MANIFEST_SCHEMA_INVALID');
    if (m.projectId !== args.project || m.rootPrefix !== rootPrefix) throw new Error('COLLECTOR_MANIFEST_ENV_MISMATCH');
    const calc = computeManifestDigest(m);
    if (m.manifestDigest !== calc) throw new Error('COLLECTOR_MANIFEST_DIGEST_MISMATCH');
    if (args.manifestDigest && args.manifestDigest !== calc) throw new Error('COLLECTOR_MANIFEST_DIGEST_MISMATCH');
    eligible = m.eligible || [];
    skippedBreakdown = m.skippedBreakdown || {};
    scannedRequests = m.scannedRequests || 0;
    scannedTransient = m.scannedTransient || 0;
    pageCount = m.pageCount || 0;
    manifestDigest = calc;
  } else {
    const reqScan = await scanCollectionPaginated(db, FieldPath, rootSlash + 'commandRequests', args.pageSize, args.maxPages, args.prefix);
    pageCount += reqScan.pages;
    const commandRequests = reqScan.docs.map((d) => ({ operationId: d.id, ...d.data() }));
    scannedRequests = commandRequests.length;
    const ops = commandRequests.map((r) => r.operationId);

    const ledgerByOp = {};
    const commandTombstonesByOp = {};
    const activeLeasesByOp = {};
    const reconciliationByOp = {};

    for (let i = 0; i < ops.length; i += 100) {
      const batch = ops.slice(i, i + 100);
      const [ledDocs, tombDocs, leaseDocs, recDocs] = await Promise.all([
        db.getAll(...batch.map((op) => db.doc(rootSlash + 'commandLedger/' + op))),
        db.getAll(...batch.map((op) => db.doc(rootSlash + 'commandTombstones/' + op))),
        db.getAll(...batch.map((op) => db.doc(rootSlash + 'commandLeases/' + op))),
        db.getAll(...batch.map((op) => db.doc(rootSlash + 'commandReconciliation/' + op)))
      ]);
      batch.forEach((op, idx) => {
        if (ledDocs[idx].exists) ledgerByOp[op] = ledDocs[idx].data();
        if (tombDocs[idx].exists) commandTombstonesByOp[op] = tombDocs[idx].data();
        if (leaseDocs[idx].exists && isLeaseActive(leaseDocs[idx].data(), now)) activeLeasesByOp[op] = true;
        if (recDocs[idx].exists && isReconciliationActive(recDocs[idx].data())) reconciliationByOp[op] = true;
      });
    }

    const transientDocs = [];
    for (const col of ['memberPreparedIntents', 'devProtectedInputs', 'memberAdmissionTickets']) {
      const tScan = await scanCollectionPaginated(db, FieldPath, rootSlash + col, args.pageSize, args.maxPages, args.prefix);
      pageCount += tScan.pages;
      for (const d of tScan.docs) {
        transientDocs.push({ path: `${col}/${d.id}`, expiresAt: d.data().expiresAt || null });
      }
    }
    scannedTransient = transientDocs.length;

    const plan = planExpiredCommandRequests({
      commandRequests,
      commandLedgerByOp: ledgerByOp,
      commandTombstonesByOp,
      activeLeasesByOp,
      reconciliationByOp,
      transientDocs
    }, now);

    eligible = plan.eligible;
    skippedBreakdown = plan.skipped.reduce((acc, s) => {
      acc[s.reason] = (acc[s.reason] || 0) + 1;
      return acc;
    }, {});

    const manifest = {
      schemaVersion: MANIFEST_SCHEMA,
      runId,
      environment: resolvedEnv,
      projectId: args.project,
      rootPrefix,
      prefix: args.prefix || null,
      generatedAt: now,
      pageCount,
      scannedRequests,
      scannedTransient,
      eligible,
      skippedBreakdown
    };
    manifest.manifestDigest = computeManifestDigest(manifest);
    manifestDigest = manifest.manifestDigest;
    if (args.manifestOut) {
      fs.mkdirSync(path.dirname(args.manifestOut), { recursive: true });
      fs.writeFileSync(args.manifestOut, JSON.stringify(manifest, null, 2) + '\n', 'utf8');
    }
  }

  const execution = {
    applied: false,
    deletedCount: 0,
    alreadyDeletedCount: 0,
    skippedConcurrentCount: 0,
    interruptedByMaxDeletes: false,
    completed: args.dryRun
  };

  if (!args.dryRun && args.project !== 'portal-geapa' && resolvedEnv !== 'PROD') {
    execution.applied = true;
    const cp = loadCheckpoint(args.checkpointFile);
    const processedSet = new Set(cp.processedPaths || []);
    const deletedSet = new Set(cp.deletedPaths || []);
    const alreadySet = new Set(cp.alreadyDeletedPaths || []);
    const skippedConcSet = new Set(cp.skippedConcurrentPaths || []);

    let deletesThisRun = 0;
    for (const item of eligible) {
      if (processedSet.has(item.path)) continue;
      if (args.maxDeletes !== null && deletesThisRun >= args.maxDeletes) {
        execution.interruptedByMaxDeletes = true;
        break;
      }
      const outcome = await db.runTransaction(async (tx) => {
        const targetRef = db.doc(rootSlash + item.path);
        const targetSnap = await tx.get(targetRef);
        if (!targetSnap.exists) return 'ALREADY_DELETED';

        if (item.path.startsWith('commandRequests/')) {
          const op = item.operationId || item.path.slice('commandRequests/'.length);
          const [ledSnap, tombSnap, leaseSnap, recSnap] = await Promise.all([
            tx.get(db.doc(rootSlash + 'commandLedger/' + op)),
            tx.get(db.doc(rootSlash + 'commandTombstones/' + op)),
            tx.get(db.doc(rootSlash + 'commandLeases/' + op)),
            tx.get(db.doc(rootSlash + 'commandReconciliation/' + op))
          ]);
          const led = ledSnap.exists ? ledSnap.data() : null;
          const tomb = tombSnap.exists ? tombSnap.data() : null;
          const purgeAfter = toMs(led?.requestPurgeAfter);
          if (
            !led ||
            !['COMPLETED', 'FAILED'].includes(led.state) ||
            !(purgeAfter !== null && purgeAfter <= now) ||
            !tomb ||
            tomb.operationId !== op ||
            (leaseSnap.exists && isLeaseActive(leaseSnap.data(), now)) ||
            (recSnap.exists && isReconciliationActive(recSnap.data()))
          ) {
            return 'SKIPPED_CONCURRENT';
          }
        } else {
          const exp = toMs(targetSnap.data()?.expiresAt);
          if (!(exp !== null && exp <= now)) return 'SKIPPED_CONCURRENT';
        }
        tx.delete(targetRef);
        return 'DELETED';
      });

      processedSet.add(item.path);
      if (outcome === 'DELETED') {
        deletesThisRun++;
        deletedSet.add(item.path);
        execution.deletedCount++;
      } else if (outcome === 'ALREADY_DELETED') {
        alreadySet.add(item.path);
        execution.alreadyDeletedCount++;
      } else {
        skippedConcSet.add(item.path);
        execution.skippedConcurrentCount++;
      }
      cp.processedPaths = [...processedSet];
      cp.deletedPaths = [...deletedSet];
      cp.alreadyDeletedPaths = [...alreadySet];
      cp.skippedConcurrentPaths = [...skippedConcSet];
      cp.completed = false;
      saveCheckpoint(args.checkpointFile, cp);
    }

    execution.completed = !execution.interruptedByMaxDeletes && eligible.every((e) => processedSet.has(e.path));
    cp.completed = execution.completed;
    saveCheckpoint(args.checkpointFile, cp);
  }

  return {
    schemaVersion: 'retention-command-collector-report-v2',
    runId,
    environment: resolvedEnv,
    project: args.project,
    rootPrefix,
    dryRun: args.dryRun,
    pageCount,
    manifestDigest,
    scannedRequests,
    scannedTransient,
    eligibleCount: eligible.length,
    skippedCount: Object.values(skippedBreakdown).reduce((a, b) => a + b, 0),
    eligibleSample: eligible.slice(0, 20),
    skippedBreakdown,
    execution
  };
}

if (require.main === module) {
  runCollector()
    .then((report) => {
      console.log(JSON.stringify(report, null, 2));
    })
    .catch((err) => {
      console.error(err.message || err);
      process.exit(1);
    });
}

module.exports = {
  MANIFEST_SCHEMA,
  runCollector,
  parseArgs,
  computeManifestDigest,
  isLeaseActive,
  isReconciliationActive
};
