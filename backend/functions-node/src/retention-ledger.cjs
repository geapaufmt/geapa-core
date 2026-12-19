'use strict';

// Zero-PII external ledger for RET-03 purge tombstones stored outside Firestore/PITR scope.
// Guarantees deterministic integrity digest and explicitly forbids CPF, RGA, email or unsalted hashes.
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');

const LEDGER_SCHEMA = 'member-privacy-purge-ledger-v1';
const ALLOWED_ENTRY_KEYS = Object.freeze([
  'id',
  'personId',
  'scope',
  'purgedAt',
  'policyCode',
  'operationId',
  'approvalRef',
  'personRevisionAtPurge',
  'suppressReimport'
]);
const FORBIDDEN_KEY_PATTERN = /(cpf|rga|email|phone|value|claimhash|registrationdigest|basevaluehash|password|token)/i;

function canonicalizeEntries(entries) {
  return [...entries]
    .map((e) => {
      const clean = {};
      for (const k of ALLOWED_ENTRY_KEYS) clean[k] = e[k];
      return clean;
    })
    .sort((a, b) => String(a.id).localeCompare(String(b.id)));
}

function computeLedgerDigest(entries) {
  const ordered = canonicalizeEntries(entries);
  return crypto.createHash('sha256').update(JSON.stringify(ordered), 'utf8').digest('hex');
}

function assertZeroPiiEntry(entry) {
  if (!entry || typeof entry !== 'object' || Array.isArray(entry)) {
    throw new Error('LEDGER_ENTRY_INVALID');
  }
  const keys = Object.keys(entry);
  for (const k of keys) {
    if (FORBIDDEN_KEY_PATTERN.test(k) || !ALLOWED_ENTRY_KEYS.includes(k)) {
      throw new Error(`LEDGER_FORBIDDEN_FIELD:${k}`);
    }
  }
  if (!/^[A-Za-z0-9_-]{1,64}$/.test(String(entry.id || ''))) throw new Error('LEDGER_ENTRY_INVALID:id');
  if (!/^[A-Za-z0-9_-]{1,48}$/.test(String(entry.personId || ''))) throw new Error('LEDGER_ENTRY_INVALID:personId');
  if (!['CPF', 'RGA'].includes(entry.scope)) throw new Error('LEDGER_ENTRY_INVALID:scope');
  if (entry.id !== `${entry.personId}_${entry.scope}`) throw new Error('LEDGER_ENTRY_ID_MISMATCH');
  if (!Number.isSafeInteger(entry.purgedAt) || entry.purgedAt <= 0) throw new Error('LEDGER_ENTRY_INVALID:purgedAt');
  if (entry.policyCode !== 'RET-03') throw new Error('LEDGER_ENTRY_INVALID:policyCode');
  if (!/^[a-f0-9]{32}$/.test(String(entry.operationId || ''))) throw new Error('LEDGER_ENTRY_INVALID:operationId');
  if (!/^[A-Za-z0-9_-]{1,48}$/.test(String(entry.approvalRef || ''))) throw new Error('LEDGER_ENTRY_INVALID:approvalRef');
  if (!Number.isSafeInteger(entry.personRevisionAtPurge) || entry.personRevisionAtPurge < 1) {
    throw new Error('LEDGER_ENTRY_INVALID:personRevisionAtPurge');
  }
  if (entry.suppressReimport !== true) throw new Error('LEDGER_ENTRY_INVALID:suppressReimport');
  // Reject any accidental raw email or hex64 hash inside identifier-like string fields.
  for (const field of ['personId', 'approvalRef', 'id']) {
    const val = String(entry[field]);
    if (val.includes('@') || /^[a-f0-9]{64}$/i.test(val)) {
      throw new Error(`LEDGER_FORBIDDEN_VALUE:${field}`);
    }
  }
}

function assertZeroPiiLedger(ledger) {
  if (!ledger || typeof ledger !== 'object' || Array.isArray(ledger)) {
    throw new Error('LEDGER_SCHEMA_INVALID');
  }
  if (ledger.schemaVersion !== LEDGER_SCHEMA) throw new Error('LEDGER_SCHEMA_INVALID:schemaVersion');
  if (!['DEV', 'PROD', 'SYNTHETIC_LOCAL'].includes(ledger.environment)) throw new Error('LEDGER_SCHEMA_INVALID:environment');
  if (!/^[a-z0-9-]{4,64}$/.test(String(ledger.projectId || ''))) throw new Error('LEDGER_SCHEMA_INVALID:projectId');
  if (typeof ledger.rootPrefix !== 'string') throw new Error('LEDGER_SCHEMA_INVALID:rootPrefix');
  if (!Array.isArray(ledger.entries)) throw new Error('LEDGER_SCHEMA_INVALID:entries');
  if (ledger.entryCount !== ledger.entries.length) throw new Error('LEDGER_COUNT_MISMATCH');
  const seen = new Set();
  for (const entry of ledger.entries) {
    assertZeroPiiEntry(entry);
    if (seen.has(entry.id)) throw new Error(`LEDGER_DUPLICATE_ENTRY:${entry.id}`);
    seen.add(entry.id);
  }
  const expectedDigest = computeLedgerDigest(ledger.entries);
  if (ledger.ledgerDigest !== expectedDigest) {
    throw new Error('LEDGER_DIGEST_MISMATCH');
  }
  return ledger;
}

function buildLedger({ environment, projectId, rootPrefix = '', entries = [], exportedAt = Date.now() }) {
  const ordered = canonicalizeEntries(entries);
  const ledger = {
    schemaVersion: LEDGER_SCHEMA,
    environment,
    projectId,
    rootPrefix,
    exportedAt,
    entryCount: ordered.length,
    ledgerDigest: computeLedgerDigest(ordered),
    entries: ordered
  };
  return assertZeroPiiLedger(ledger);
}

function mergeLedgerEntries(existingEntries, newTombstones) {
  const map = new Map();
  for (const e of (existingEntries || [])) {
    const clean = {};
    for (const k of ALLOWED_ENTRY_KEYS) clean[k] = e[k];
    assertZeroPiiEntry(clean);
    map.set(clean.id, clean);
  }
  for (const t of (newTombstones || [])) {
    const clean = {
      id: t.id || `${t.personId}_${t.scope}`,
      personId: t.personId,
      scope: t.scope,
      purgedAt: t.purgedAt,
      policyCode: t.policyCode || 'RET-03',
      operationId: t.operationId,
      approvalRef: t.approvalRef,
      personRevisionAtPurge: t.personRevisionAtPurge,
      suppressReimport: t.suppressReimport === true
    };
    assertZeroPiiEntry(clean);
    map.set(clean.id, clean);
  }
  return canonicalizeEntries([...map.values()]);
}

function writeLedgerFile(filePath, ledger) {
  assertZeroPiiLedger(ledger);
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  const tmpPath = `${filePath}.${process.pid}.${Date.now()}.tmp`;
  fs.writeFileSync(tmpPath, JSON.stringify(ledger, null, 2) + '\n', 'utf8');
  fs.renameSync(tmpPath, filePath);
  const verified = readLedgerFile(filePath);
  if (verified.ledgerDigest !== ledger.ledgerDigest) {
    throw new Error('LEDGER_READBACK_DIGEST_MISMATCH');
  }
  return { path: filePath, ledgerDigest: verified.ledgerDigest, entryCount: verified.entryCount, confirmed: true };
}

const PENDING_RECEIPT_SCHEMA = 'member-privacy-purge-ledger-pending-v1';
const ALLOWED_PENDING_KEYS = Object.freeze([
  'schemaVersion',
  'environment',
  'projectId',
  'rootPrefix',
  'personId',
  'scopes',
  'operationId',
  'approvalRef',
  'tombstoneIds',
  'failedAt',
  'reasonCode',
  'externalTargets'
]);

function assertZeroPiiPendingReceipt(receipt) {
  if (!receipt || typeof receipt !== 'object' || Array.isArray(receipt)) {
    throw new Error('LEDGER_PENDING_INVALID');
  }
  for (const k of Object.keys(receipt)) {
    if (FORBIDDEN_KEY_PATTERN.test(k) || !ALLOWED_PENDING_KEYS.includes(k)) {
      throw new Error(`LEDGER_PENDING_FORBIDDEN_FIELD:${k}`);
    }
  }
  if (receipt.schemaVersion !== PENDING_RECEIPT_SCHEMA) throw new Error('LEDGER_PENDING_INVALID:schemaVersion');
  if (!['DEV', 'PROD', 'SYNTHETIC_LOCAL'].includes(receipt.environment)) throw new Error('LEDGER_PENDING_INVALID:environment');
  if (!/^[a-z0-9-]{4,64}$/.test(String(receipt.projectId || ''))) throw new Error('LEDGER_PENDING_INVALID:projectId');
  if (typeof receipt.rootPrefix !== 'string') throw new Error('LEDGER_PENDING_INVALID:rootPrefix');
  if (!/^[A-Za-z0-9_-]{1,48}$/.test(String(receipt.personId || ''))) throw new Error('LEDGER_PENDING_INVALID:personId');
  if (!Array.isArray(receipt.scopes) || !receipt.scopes.length || !receipt.scopes.every((s) => ['CPF', 'RGA'].includes(s))) {
    throw new Error('LEDGER_PENDING_INVALID:scopes');
  }
  if (!/^[a-f0-9]{32}$/.test(String(receipt.operationId || ''))) throw new Error('LEDGER_PENDING_INVALID:operationId');
  if (!/^[A-Za-z0-9_-]{1,48}$/.test(String(receipt.approvalRef || ''))) throw new Error('LEDGER_PENDING_INVALID:approvalRef');
  if (!Array.isArray(receipt.tombstoneIds) || !receipt.tombstoneIds.every((id) => /^[A-Za-z0-9_-]{1,64}$/.test(String(id || '')) && !/^[a-f0-9]{64}$/i.test(String(id || '')))) {
    throw new Error('LEDGER_PENDING_INVALID:tombstoneIds');
  }
  if (!Number.isSafeInteger(receipt.failedAt) || receipt.failedAt <= 0) throw new Error('LEDGER_PENDING_INVALID:failedAt');
  if (typeof receipt.reasonCode !== 'string' || !receipt.reasonCode.trim()) throw new Error('LEDGER_PENDING_INVALID:reasonCode');
  if (!Array.isArray(receipt.externalTargets)) throw new Error('LEDGER_PENDING_INVALID:externalTargets');
  for (const field of ['personId', 'approvalRef']) {
    const val = String(receipt[field]);
    if (val.includes('@') || /^[a-f0-9]{64}$/i.test(val)) throw new Error(`LEDGER_PENDING_FORBIDDEN_VALUE:${field}`);
  }
  return receipt;
}

function writePendingSyncReceipt(receiptPath, pending) {
  const clean = assertZeroPiiPendingReceipt({ schemaVersion: PENDING_RECEIPT_SCHEMA, ...pending });
  fs.mkdirSync(path.dirname(receiptPath), { recursive: true });
  const tmpPath = `${receiptPath}.${process.pid}.${Date.now()}.tmp`;
  fs.writeFileSync(tmpPath, JSON.stringify(clean, null, 2) + '\n', 'utf8');
  fs.renameSync(tmpPath, receiptPath);
  return { path: receiptPath, receipt: clean };
}

function readPendingSyncReceipt(receiptPath) {
  return assertZeroPiiPendingReceipt(JSON.parse(fs.readFileSync(receiptPath, 'utf8')));
}

async function reconcileLedgerFromTombstones({
  environment,
  projectId,
  rootPrefix = '',
  tombstones = [],
  ledgerOut = null,
  gcsUri = null,
  readGcsFn = readLedgerGcs,
  writeGcsFn = writeLedgerGcs,
  maxGcsRetries = 3,
  now = Date.now()
}) {
  if (!ledgerOut && !gcsUri) {
    throw new Error('COMMAND_PAYLOAD_INVALID: External zero-PII ledger destination (--ledger-out or --gcs-uri) is required');
  }
  const destinations = {};
  let finalLedger = null;

  if (ledgerOut) {
    const localExisting = fs.existsSync(ledgerOut) ? readLedgerFile(ledgerOut).entries : [];
    const mergedLocal = mergeLedgerEntries(localExisting, tombstones);
    finalLedger = buildLedger({ environment, projectId, rootPrefix, entries: mergedLocal, exportedAt: now });
    destinations.file = writeLedgerFile(ledgerOut, finalLedger);
  }

  if (gcsUri) {
    let lastErr = null;
    for (let attempt = 1; attempt <= Math.max(1, maxGcsRetries); attempt++) {
      try {
        const priorGcs = await readGcsFn(gcsUri, { allowMissing: true, withGeneration: true });
        const gcsExisting = priorGcs?.ledger ? priorGcs.ledger.entries : [];
        const localEntries = finalLedger ? finalLedger.entries : [];
        const merged = mergeLedgerEntries(mergeLedgerEntries(localEntries, gcsExisting), tombstones);
        finalLedger = buildLedger({ environment, projectId, rootPrefix, entries: merged, exportedAt: now });
        destinations.gcs = await writeGcsFn(gcsUri, finalLedger, { ifGenerationMatch: priorGcs?.generation || 0 });
        if (ledgerOut) {
          destinations.file = writeLedgerFile(ledgerOut, finalLedger);
        }
        lastErr = null;
        break;
      } catch (err) {
        lastErr = err;
        const msg = String(err?.code || err?.message || '');
        if (!/412|precondition|generation/i.test(msg) || attempt === Math.max(1, maxGcsRetries)) {
          throw err;
        }
      }
    }
    if (lastErr) throw lastErr;
  }

  return {
    confirmed: true,
    ledgerDigest: finalLedger.ledgerDigest,
    entryCount: finalLedger.entryCount,
    entryIds: finalLedger.entries.map((e) => e.id),
    destinations
  };
}

function readLedgerFile(filePath) {
  const ledger = JSON.parse(fs.readFileSync(filePath, 'utf8'));
  return assertZeroPiiLedger(ledger);
}

function parseGcsUri(uri) {
  const m = /^gs:\/\/([a-z0-9][a-z0-9._-]{1,220})\/(.+)$/.exec(String(uri || ''));
  if (!m) throw new Error('LEDGER_GCS_URI_INVALID');
  return { bucket: m[1], objectPath: m[2] };
}

async function writeLedgerGcs(gcsUri, ledger, options = {}) {
  assertZeroPiiLedger(ledger);
  const { bucket, objectPath } = parseGcsUri(gcsUri);
  const { getStorage } = require('firebase-admin/storage');
  const file = getStorage().bucket(bucket).file(objectPath);
  const saveOpts = {
    contentType: 'application/json; charset=utf-8',
    resumable: false,
    metadata: {
      cacheControl: 'no-store',
      metadata: {
        schemaVersion: LEDGER_SCHEMA,
        ledgerDigest: ledger.ledgerDigest,
        entryCount: String(ledger.entryCount)
      }
    }
  };
  if (options.ifGenerationMatch !== undefined && options.ifGenerationMatch !== null) {
    saveOpts.preconditionOpts = { ifGenerationMatch: options.ifGenerationMatch };
  }
  await file.save(JSON.stringify(ledger, null, 2) + '\n', saveOpts);
  return { gcsUri, ledgerDigest: ledger.ledgerDigest, entryCount: ledger.entryCount };
}

async function readLedgerGcs(gcsUri, options = {}) {
  const { bucket, objectPath } = parseGcsUri(gcsUri);
  const { getStorage } = require('firebase-admin/storage');
  const file = getStorage().bucket(bucket).file(objectPath);
  const [exists] = await file.exists();
  if (!exists) {
    if (options.allowMissing) return { ledger: null, generation: 0 };
    throw new Error('LEDGER_GCS_NOT_FOUND');
  }
  const [meta] = await file.getMetadata();
  const [buf] = await file.download();
  const ledger = assertZeroPiiLedger(JSON.parse(buf.toString('utf8')));
  if (options.withGeneration) return { ledger, generation: meta.generation || 0 };
  return ledger;
}

module.exports = {
  LEDGER_SCHEMA,
  PENDING_RECEIPT_SCHEMA,
  ALLOWED_ENTRY_KEYS,
  computeLedgerDigest,
  assertZeroPiiEntry,
  assertZeroPiiLedger,
  assertZeroPiiPendingReceipt,
  buildLedger,
  mergeLedgerEntries,
  writeLedgerFile,
  readLedgerFile,
  writePendingSyncReceipt,
  readPendingSyncReceipt,
  reconcileLedgerFromTombstones,
  writeLedgerGcs,
  readLedgerGcs
};
