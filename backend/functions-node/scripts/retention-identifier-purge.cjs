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
  buildLedger,
  mergeLedgerEntries,
  readLedgerFile,
  writeLedgerFile,
  readLedgerGcs,
  writeLedgerGcs
} = require('../src/retention-ledger.cjs');

function parseArgs(argv) {
  const args = {
    dryRun: true,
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
    gcsUri: null
  };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--apply') args.dryRun = false;
    else if (a === '--dry-run') args.dryRun = true;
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

async function runIdentifierPurgeCli(opts = {}) {
  const args = { ...parseArgs(process.argv.slice(2)), ...opts };
  const resolvedEnv = args.environment || (args.project === 'portal-geapa' ? 'PROD' : 'DEV');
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

  const { initializeApp, getApps } = require('firebase-admin/app');
  const { getFirestore } = require('firebase-admin/firestore');
  if (!getApps().length) initializeApp({ projectId: args.project });
  const db = getFirestore();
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
    knownApprovals: discovered.knownApprovals
  });

  let ledgerResult = null;
  if (args.ledgerOut || args.gcsUri) {
    const fileExisting = args.ledgerOut && fs.existsSync(args.ledgerOut) ? readLedgerFile(args.ledgerOut).entries : [];
    let gcsExisting = [];
    let gcsGen = 0;
    if (args.gcsUri) {
      const priorGcs = await readLedgerGcs(args.gcsUri, { allowMissing: true, withGeneration: true });
      gcsExisting = priorGcs.ledger ? priorGcs.ledger.entries : [];
      gcsGen = priorGcs.generation || 0;
    }
    const merged = mergeLedgerEntries(mergeLedgerEntries(fileExisting, gcsExisting), result.tombstones || []);
    const ledger = buildLedger({
      environment: resolvedEnv,
      projectId: args.project,
      rootPrefix,
      entries: merged,
      exportedAt: now
    });
    if (args.ledgerOut) ledgerResult = writeLedgerFile(args.ledgerOut, ledger);
    if (args.gcsUri) ledgerResult = { ...(ledgerResult || {}), gcs: await writeLedgerGcs(args.gcsUri, ledger, { ifGenerationMatch: gcsGen }) };
  }

  return {
    schemaVersion: 'retention-identifier-purge-report-v1',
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

module.exports = { runIdentifierPurgeCli, discoverPersonDocs, parseArgs };
