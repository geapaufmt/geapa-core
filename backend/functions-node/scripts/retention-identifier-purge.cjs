#!/usr/bin/env node
'use strict';

// Controlled RET-03 identifier purge runner (RGA / CPF / CPF+RGA) with authoritative
// approval/enrollment discovery, positive eligibility checks, zero-PII external ledger export,
// and strict PROD block.
const crypto = require('node:crypto');
const fs = require('node:fs');
const {
  evaluateRetentionReadiness,
  runSyntheticPurge
} = require('../src/retention-prep.cjs');
const {
  reconcileLedgerFromTombstones,
  writePendingSyncReceipt,
  readPendingSyncReceipt,
  readLedgerGcs,
  writeLedgerGcs,
  writeLedgerBatchGcs,
  readLedgerBatchesGcs
} = require('../src/retention-ledger.cjs');

function parseArgs(argv) {
  const args = {
    dryRun: true,
    reconcileLedger: false,
    project: process.env.GCLOUD_PROJECT || process.env.GOOGLE_CLOUD_PROJECT || 'geapa-convergencia-dev',
    environment: process.env.GEAPA_ENVIRONMENT || null,
    personId: null,
    scopes: ['RGA'],
    approvalRef: null,
    operationId: crypto.randomBytes(16).toString('hex'),
    certificationClear: false,
    certificationPending: false,
    administrativeHoldClear: false,
    activeHold: false,
    approvalIds: [],
    ledgerOut: null,
    gcsUri: null,
    pendingReceipt: null
  };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--apply') args.dryRun = false;
    else if (a === '--dry-run') args.dryRun = true;
    else if (a === '--reconcile-ledger') args.reconcileLedger = true;
    else if (a === '--project' && argv[i + 1]) args.project = argv[++i];
    else if (a === '--environment' && argv[i + 1]) args.environment = argv[++i];
    else if (a === '--person-id' && argv[i + 1]) args.personId = argv[++i];
    else if (a === '--scope' && argv[i + 1]) args.scopes = argv[++i].split(',').map((s) => s.trim().toUpperCase()).filter(Boolean);
    else if (a === '--approval-ref' && argv[i + 1]) args.approvalRef = argv[++i];
    else if (a === '--operation-id' && argv[i + 1]) args.operationId = argv[++i];
    else if (a === '--certification-clear') args.certificationClear = true;
    else if (a === '--certification-pending') args.certificationPending = true;
    else if (a === '--admin-hold-clear') args.administrativeHoldClear = true;
    else if (a === '--active-hold') args.activeHold = true;
    else if (a === '--approval-ids' && argv[i + 1]) args.approvalIds = argv[++i].split(',').map((s) => s.trim()).filter(Boolean);
    else if (a === '--ledger-out' && argv[i + 1]) args.ledgerOut = argv[++i];
    else if (a === '--gcs-uri' && argv[i + 1]) args.gcsUri = argv[++i];
    else if (a === '--pending-receipt' && argv[i + 1]) args.pendingReceipt = argv[++i];
  }
  return args;
}

async function discoverPersonDocs(db, rootSlash, personId) {
  const [enrSnap, apSnap, corrSnap] = await Promise.all([
    db.collection(rootSlash + 'memberEnrollments').where('personId', '==', personId).get(),
    db.collection(rootSlash + 'memberAdmissionApprovals').where('personId', '==', personId).get(),
    db.collection(rootSlash + 'memberProfileCorrections').where('personId', '==', personId).get()
  ]);
  return {
    knownEnrollments: enrSnap.docs.map((d) => ({ id: d.id, ...d.data() })),
    knownApprovals: apSnap.docs.map((d) => ({ id: d.id, ...d.data() })),
    knownCorrections: corrSnap.docs.map((d) => ({ id: d.id, ...d.data() }))
  };
}

function assertPendingReceiptSatisfied(pending, { project, environment, rootPrefix, rec }) {
  if (pending.projectId !== project || pending.environment !== environment || pending.rootPrefix !== rootPrefix) {
    const err = new Error('LEDGER_PENDING_UNSATISFIED: Receipt scope (project/environment/rootPrefix) does not match reconciliation parameters.');
    err.code = 'LEDGER_PENDING_UNSATISFIED';
    throw err;
  }
  const destMap = {
    LOCAL_FILE: Boolean(rec.destinations && rec.destinations.file),
    GCS: Boolean(rec.destinations && rec.destinations.gcs)
  };
  const missingTargets = (pending.externalTargets || []).filter((t) => !destMap[t]);
  if (missingTargets.length) {
    const err = new Error(`LEDGER_PENDING_UNSATISFIED: Required external destinations not synchronized (${missingTargets.join(', ')}).`);
    err.code = 'LEDGER_PENDING_UNSATISFIED';
    throw err;
  }
  const confirmedIds = new Set(rec.entryIds || []);
  const missingTombstones = (pending.tombstoneIds || []).filter((id) => !confirmedIds.has(id));
  if (missingTombstones.length) {
    const err = new Error(`LEDGER_PENDING_UNSATISFIED: Pending tombstones missing from confirmed ledger (${missingTombstones.join(', ')}).`);
    err.code = 'LEDGER_PENDING_UNSATISFIED';
    throw err;
  }
}

async function reconcileExternalLedgerCli(opts = {}) {
  const args = { ...parseArgs(process.argv.slice(2)), ...opts };
  const resolvedEnv = args.environment || (args.project === 'portal-geapa' ? 'PROD' : 'DEV');
  if (!args.ledgerOut && !args.gcsUri) {
    throw new Error('COMMAND_PAYLOAD_INVALID: External zero-PII ledger destination (--ledger-out or --gcs-uri) is required for --reconcile-ledger');
  }
  const rootPrefix = (opts.rootPrefix ?? process.env.GEAPA_FIRESTORE_ROOT ?? '').replace(/\/+$/, '');
  const pendingPath = args.pendingReceipt || (args.ledgerOut ? `${args.ledgerOut}.pending.json` : null);
  let pendingReceipt = null;
  if (pendingPath && fs.existsSync(pendingPath)) {
    pendingReceipt = readPendingSyncReceipt(pendingPath);
    if (pendingReceipt.projectId !== args.project || pendingReceipt.environment !== resolvedEnv || pendingReceipt.rootPrefix !== rootPrefix) {
      const err = new Error('LEDGER_PENDING_UNSATISFIED: Receipt scope (project/environment/rootPrefix) does not match reconciliation parameters.');
      err.code = 'LEDGER_PENDING_UNSATISFIED';
      throw err;
    }
    if (args.personId && pendingReceipt.personId !== args.personId) {
      const err = new Error(`LEDGER_PENDING_UNSATISFIED: Receipt personId (${pendingReceipt.personId}) does not match --person-id (${args.personId}).`);
      err.code = 'LEDGER_PENDING_UNSATISFIED';
      throw err;
    }
    const targetSatisfied = {
      LOCAL_FILE: Boolean(args.ledgerOut),
      GCS: Boolean(args.gcsUri)
    };
    const missingTargets = (pendingReceipt.externalTargets || []).filter((t) => !targetSatisfied[t]);
    if (missingTargets.length) {
      const err = new Error(`LEDGER_PENDING_UNSATISFIED: Required external destinations missing (${missingTargets.join(', ')}).`);
      err.code = 'LEDGER_PENDING_UNSATISFIED';
      throw err;
    }
  }

  const { initializeApp, getApps } = require('firebase-admin/app');
  const { getFirestore } = require('firebase-admin/firestore');
  if (!getApps().length) initializeApp({ projectId: args.project });
  const db = args.db || getFirestore();
  const rootSlash = rootPrefix ? `${rootPrefix}/` : '';
  const now = Number.isSafeInteger(args.now) ? args.now : Date.now();

  let ref = db.collection(rootSlash + 'memberPrivacyPurgeTombstones');
  if (args.personId) ref = ref.where('personId', '==', args.personId);
  const snap = await ref.get();
  const tombstones = snap.docs.map((d) => ({ id: d.id, ...d.data() }));

  const rec = await reconcileLedgerFromTombstones({
    environment: resolvedEnv,
    projectId: args.project,
    rootPrefix,
    tombstones,
    ledgerOut: args.ledgerOut,
    gcsUri: args.gcsUri,
    gcsMode: args.gcsMode,
    readGcsFn: args.readGcsFn,
    writeGcsFn: args.writeGcsFn,
    writeBatchGcsFn: args.writeBatchGcsFn || writeLedgerBatchGcs,
    readBatchesGcsFn: args.readBatchesGcsFn || readLedgerBatchesGcs,
    storageAdapter: args.storageAdapter || null,
    now
  });

  let pendingCleared = false;
  if (pendingReceipt) {
    assertPendingReceiptSatisfied(pendingReceipt, {
      project: args.project,
      environment: resolvedEnv,
      rootPrefix,
      rec
    });
    fs.unlinkSync(pendingPath);
    pendingCleared = true;
  }

  return {
    schemaVersion: 'retention-external-ledger-reconcile-v1',
    status: 'EXTERNAL_LEDGER_CONFIRMED',
    environment: resolvedEnv,
    project: args.project,
    confirmed: rec.confirmed,
    ledgerDigest: rec.ledgerDigest,
    entryCount: rec.entryCount,
    destinations: rec.destinations,
    pendingCleared
  };
}

async function runIdentifierPurgeCli(opts = {}) {
  const args = { ...parseArgs(process.argv.slice(2)), ...opts };
  const resolvedEnv = args.environment || (args.project === 'portal-geapa' ? 'PROD' : 'DEV');
  if (args.reconcileLedger) return reconcileExternalLedgerCli(args);
  if ((args.project === 'portal-geapa' || resolvedEnv === 'PROD') && !args.dryRun) {
    throw new Error('RETENTION_BLOCKED: Destructive identifier purge in PROD is prohibited until formal Etapa 3D.5 authorization.');
  }
  if (!args.personId) throw new Error('COMMAND_PAYLOAD_INVALID: --person-id is required');
  if (!args.scopes.length || !args.scopes.every((s) => ['CPF', 'RGA'].includes(s))) {
    throw new Error('COMMAND_PAYLOAD_INVALID: --scope must be RGA, CPF, or CPF,RGA');
  }
  if (!args.dryRun && !args.approvalRef) {
    throw new Error('COMMAND_PAYLOAD_INVALID: --approval-ref is required for --apply');
  }
  if (!args.dryRun && !args.ledgerOut && !args.gcsUri) {
    throw new Error('COMMAND_PAYLOAD_INVALID: External zero-PII ledger destination (--ledger-out or --gcs-uri) is required for --apply');
  }
  const pendingPath = args.pendingReceipt || (args.ledgerOut ? `${args.ledgerOut}.pending.json` : null);
  if (!args.dryRun && !pendingPath) {
    throw new Error('COMMAND_PAYLOAD_INVALID: Durable pending-receipt destination (--pending-receipt or --ledger-out) is required for --apply');
  }

  const { initializeApp, getApps } = require('firebase-admin/app');
  const { getFirestore } = require('firebase-admin/firestore');
  if (!getApps().length) initializeApp({ projectId: args.project });
  const db = args.db || getFirestore();
  const rootPrefix = (opts.rootPrefix ?? process.env.GEAPA_FIRESTORE_ROOT ?? '').replace(/\/+$/, '');
  const rootSlash = rootPrefix ? `${rootPrefix}/` : '';
  const now = Number.isSafeInteger(args.now) ? args.now : Date.now();

  const discovered = await discoverPersonDocs(db, rootSlash, args.personId);
  const readiness = await evaluateRetentionReadiness(db, args.personId, {
    now,
    certificationClear: args.certificationClear,
    certificationPending: args.certificationPending,
    administrativeHoldClear: args.administrativeHoldClear,
    activeHold: args.activeHold,
    approvalIds: args.approvalIds,
    knownEnrollments: discovered.knownEnrollments,
    knownApprovals: discovered.knownApprovals,
    knownCorrections: discovered.knownCorrections
  });

  if (args.dryRun) {
    return {
      schemaVersion: 'retention-identifier-purge-report-v1',
      environment: resolvedEnv,
      project: args.project,
      dryRun: true,
      scopes: args.scopes,
      readiness
    };
  }

  const result = await runSyntheticPurge(db, {
    personId: args.personId,
    operationId: args.operationId,
    approvalRef: args.approvalRef,
    scopes: args.scopes,
    now,
    certificationPending: args.certificationPending,
    certificationClear: args.certificationClear,
    activeHold: args.activeHold,
    administrativeHoldClear: args.administrativeHoldClear,
    approvalIds: args.approvalIds,
    knownEnrollments: discovered.knownEnrollments,
    knownApprovals: discovered.knownApprovals,
    knownCorrections: discovered.knownCorrections
  });

  let ledgerResult = null;
  try {
    ledgerResult = await reconcileLedgerFromTombstones({
      environment: resolvedEnv,
      projectId: args.project,
      rootPrefix,
      tombstones: result.tombstones || [],
      ledgerOut: args.ledgerOut,
      gcsUri: args.gcsUri,
      gcsMode: args.gcsMode,
      readGcsFn: args.readGcsFn,
      writeGcsFn: args.writeGcsFn,
      writeBatchGcsFn: args.writeBatchGcsFn || writeLedgerBatchGcs,
      readBatchesGcsFn: args.readBatchesGcsFn || readLedgerBatchesGcs,
      storageAdapter: args.storageAdapter || null,
      now
    });
  } catch (err) {
    const pendingData = {
      environment: resolvedEnv,
      projectId: args.project,
      rootPrefix,
      personId: args.personId,
      scopes: args.scopes,
      operationId: args.operationId,
      approvalRef: args.approvalRef,
      tombstoneIds: (result.tombstones || []).map((t) => t.id || `${t.personId}_${t.scope}`),
      failedAt: now,
      reasonCode: String(err?.code || err?.message || 'EXTERNAL_LEDGER_WRITE_FAILED').slice(0, 120),
      externalTargets: [args.ledgerOut ? 'LOCAL_FILE' : null, args.gcsUri ? 'GCS' : null].filter(Boolean)
    };
    writePendingSyncReceipt(pendingPath, pendingData);
    const pendingErr = new Error(
      `LEDGER_SYNC_PENDING: Purge applied in Firestore for ${args.personId} (${args.operationId}), but external zero-PII ledger confirmation failed (${pendingData.reasonCode}). Run --reconcile-ledger to confirm durability before declaring completion.`
    );
    pendingErr.code = 'LEDGER_SYNC_PENDING';
    pendingErr.status = 'LEDGER_SYNC_PENDING';
    pendingErr.pendingReceiptPath = pendingPath;
    pendingErr.pending = pendingData;
    throw pendingErr;
  }

  return {
    schemaVersion: 'retention-identifier-purge-report-v1',
    status: 'PURGE_CONFIRMED_EXTERNAL_LEDGER',
    environment: resolvedEnv,
    project: args.project,
    dryRun: false,
    scopes: args.scopes,
    result,
    ledger: ledgerResult
  };
}

if (require.main === module) {
  runIdentifierPurgeCli()
    .then((r) => console.log(JSON.stringify(r, null, 2)))
    .catch((err) => {
      console.error(err.message || err);
      process.exit(1);
    });
}

module.exports = { runIdentifierPurgeCli, reconcileExternalLedgerCli, discoverPersonDocs, parseArgs };
