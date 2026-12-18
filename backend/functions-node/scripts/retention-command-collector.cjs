#!/usr/bin/env node
'use strict';

// Controlled collector for expired commandRequests (RET-07) and RET-05 payload triage.
// Defaults strictly to --dry-run and refuses destructive writes in PROD unless
// an explicit future 3D.5 operational gate is authorized.
const { planExpiredCommandRequests } = require('../src/retention-prep.cjs');

function toMs(v) {
  if (!v) return null;
  if (typeof v === 'number') return v;
  if (typeof v.toMillis === 'function') return v.toMillis();
  if (typeof v._seconds === 'number') return v._seconds * 1000;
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

function parseArgs(argv) {
  const args = { dryRun: true, project: process.env.GCLOUD_PROJECT || process.env.GOOGLE_CLOUD_PROJECT || 'geapa-convergencia-dev', limit: 200 };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--apply') args.dryRun = false;
    else if (a === '--dry-run') args.dryRun = true;
    else if (a === '--project' && argv[i + 1]) args.project = argv[++i];
    else if (a === '--limit' && argv[i + 1]) args.limit = Math.max(1, Math.min(500, Number(argv[++i]) || 200));
  }
  return args;
}

async function runCollector(opts = {}) {
  const args = { ...parseArgs(process.argv.slice(2)), ...opts };
  if (args.project === 'portal-geapa' && !args.dryRun) {
    throw new Error('RETENTION_BLOCKED: Destructive commandRequests purge in PROD is prohibited until formal Etapa 3D.5 authorization.');
  }
  const { initializeApp, getApps } = require('firebase-admin/app');
  const { getFirestore, FieldPath } = require('firebase-admin/firestore');
  if (!getApps().length) initializeApp({ projectId: args.project });
  const db = getFirestore();
  const rootPrefix = process.env.GEAPA_FIRESTORE_ROOT ? `${process.env.GEAPA_FIRESTORE_ROOT}/` : '';

  const reqSnap = await db.collection(rootPrefix + 'commandRequests').orderBy(FieldPath.documentId(), 'asc').limit(args.limit).get();
  const commandRequests = reqSnap.docs.map((d) => ({ operationId: d.id, ...d.data() }));
  const ops = commandRequests.map((r) => r.operationId);

  const ledgerByOp = {};
  const commandTombstonesByOp = {};
  const activeLeasesByOp = {};
  const reconciliationByOp = {};

  const now = Number.isSafeInteger(args.now) ? args.now : Date.now();

  for (let i = 0; i < ops.length; i += 100) {
    const batch = ops.slice(i, i + 100);
    const [ledDocs, tombDocs, leaseDocs, recDocs] = await Promise.all([
      db.getAll(...batch.map((op) => db.doc(rootPrefix + 'commandLedger/' + op))),
      db.getAll(...batch.map((op) => db.doc(rootPrefix + 'commandTombstones/' + op))),
      db.getAll(...batch.map((op) => db.doc(rootPrefix + 'commandLeases/' + op))),
      db.getAll(...batch.map((op) => db.doc(rootPrefix + 'commandReconciliation/' + op)))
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
    const snap = await db.collection(rootPrefix + col).orderBy(FieldPath.documentId(), 'asc').limit(Math.min(100, args.limit)).get();
    for (const d of snap.docs) {
      transientDocs.push({ path: `${col}/${d.id}`, expiresAt: d.data().expiresAt || null });
    }
  }
  const plan = planExpiredCommandRequests({
    commandRequests,
    commandLedgerByOp: ledgerByOp,
    commandTombstonesByOp,
    activeLeasesByOp,
    reconciliationByOp,
    transientDocs
  }, now);

  if (!args.dryRun && args.project !== 'portal-geapa') {
    for (let i = 0; i < plan.eligible.length; i += 200) {
      const wb = db.batch();
      for (const item of plan.eligible.slice(i, i + 200)) {
        wb.delete(db.doc(rootPrefix + item.path));
      }
      await wb.commit();
    }
  }

  return {
    schemaVersion: 'retention-command-collector-report-v1',
    project: args.project,
    dryRun: args.dryRun,
    scannedRequests: commandRequests.length,
    scannedTransient: transientDocs.length,
    eligibleCount: plan.eligible.length,
    skippedCount: plan.skipped.length,
    eligibleSample: plan.eligible.slice(0, 20),
    skippedBreakdown: plan.skipped.reduce((acc, s) => {
      acc[s.reason] = (acc[s.reason] || 0) + 1;
      return acc;
    }, {})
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

module.exports = { runCollector, parseArgs, isLeaseActive, isReconciliationActive };
