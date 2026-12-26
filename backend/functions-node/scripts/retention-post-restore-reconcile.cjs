#!/usr/bin/env node
'use strict';

// Post-restore suppression runner (A4/D9).
// Reads the external zero-PII ledger (stored outside Firestore/PITR), validates digest & zero-PII rules,
// restores any lost Firestore tombstones, and atomically suppresses reintroduced CPF/RGA/claims/projections.
const crypto = require('node:crypto');
const { runPostRestoreSuppression } = require('../src/retention-prep.cjs');
const { readLedgerFile, readLedgerGcs, readLedgerBatchesGcs } = require('../src/retention-ledger.cjs');
const { discoverPersonDocs } = require('./retention-identifier-purge.cjs');

function parseArgs(argv) {
  const args = {
    dryRun: true,
    project: process.env.GCLOUD_PROJECT || process.env.GOOGLE_CLOUD_PROJECT || 'geapa-convergencia-dev',
    environment: process.env.GEAPA_ENVIRONMENT || null,
    ledgerIn: null,
    gcsUri: null,
    personId: null
  };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--apply') args.dryRun = false;
    else if (a === '--dry-run') args.dryRun = true;
    else if (a === '--project' && argv[i + 1]) args.project = argv[++i];
    else if (a === '--environment' && argv[i + 1]) args.environment = argv[++i];
    else if (a === '--ledger-in' && argv[i + 1]) args.ledgerIn = argv[++i];
    else if (a === '--gcs-uri' && argv[i + 1]) args.gcsUri = argv[++i];
    else if (a === '--person-id' && argv[i + 1]) args.personId = argv[++i];
  }
  return args;
}

async function runPostRestoreReconcile(opts = {}) {
  const args = { ...parseArgs(process.argv.slice(2)), ...opts };
  const resolvedEnv = args.environment || (args.project === 'portal-geapa' ? 'PROD' : 'DEV');
  if ((args.project === 'portal-geapa' || resolvedEnv === 'PROD') && !args.dryRun) {
    throw new Error('RETENTION_BLOCKED: Post-restore suppression apply in PROD requires explicit Etapa 3D.5 authorization.');
  }
  if (!args.ledgerIn && !args.gcsUri) {
    throw new Error('COMMAND_PAYLOAD_INVALID: --ledger-in or --gcs-uri is required');
  }

  const { initializeApp, getApps } = require('firebase-admin/app');
  const { getFirestore } = require('firebase-admin/firestore');
  if (!getApps().length) initializeApp({ projectId: args.project });
  const db = args.db || getFirestore();
  const rootPrefix = (opts.rootPrefix ?? process.env.GEAPA_FIRESTORE_ROOT ?? '').replace(/\/+$/, '');
  const rootSlash = rootPrefix ? `${rootPrefix}/` : '';
  const now = Number.isSafeInteger(args.now) ? args.now : Date.now();

  let ledger;
  if (args.gcsUri) {
    if (args.gcsMode === 'LEGACY_SINGLE_OBJECT') {
      ledger = await readLedgerGcs(args.gcsUri);
    } else {
      const consolidated = await readLedgerBatchesGcs(args.gcsUri, {
        environment: resolvedEnv,
        projectId: args.project,
        rootPrefix,
        storageAdapter: args.storageAdapter || null
      });
      ledger = consolidated.ledger;
    }
  } else {
    ledger = readLedgerFile(args.ledgerIn);
  }
  if (ledger.projectId !== args.project || ledger.rootPrefix !== rootPrefix) {
    throw new Error('LEDGER_ENV_MISMATCH');
  }

  const byPerson = new Map();
  for (const e of ledger.entries) {
    if (args.personId && e.personId !== args.personId) continue;
    if (!byPerson.has(e.personId)) byPerson.set(e.personId, []);
    byPerson.get(e.personId).push(e);
  }

  const results = [];
  for (const [personId, entries] of byPerson.entries()) {
    const discovered = await discoverPersonDocs(db, rootSlash, personId);
    if (args.dryRun) {
      results.push({ personId, scopesInLedger: entries.map((x) => x.scope), mode: 'DRY_RUN_READY' });
      continue;
    }
    const op = crypto.randomBytes(16).toString('hex');
    const res = await runPostRestoreSuppression(db, {
      personId,
      operationId: op,
      now,
      approvalIds: [],
      externalTombstones: entries,
      knownEnrollments: discovered.knownEnrollments,
      knownApprovals: discovered.knownApprovals
    });
    results.push({ personId, ...res });
  }

  return {
    schemaVersion: 'retention-post-restore-reconcile-report-v1',
    environment: resolvedEnv,
    project: args.project,
    ledgerDigest: ledger.ledgerDigest,
    dryRun: args.dryRun,
    checkedPersons: byPerson.size,
    results
  };
}

if (require.main === module) {
  runPostRestoreReconcile()
    .then((r) => console.log(JSON.stringify(r, null, 2)))
    .catch((err) => {
      console.error(err.message || err);
      process.exit(1);
    });
}

module.exports = { runPostRestoreReconcile, parseArgs };
