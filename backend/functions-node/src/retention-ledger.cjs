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
  fs.writeFileSync(filePath, JSON.stringify(ledger, null, 2) + '\n', 'utf8');
  return { path: filePath, ledgerDigest: ledger.ledgerDigest, entryCount: ledger.entryCount };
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
  ALLOWED_ENTRY_KEYS,
  computeLedgerDigest,
  assertZeroPiiEntry,
  assertZeroPiiLedger,
  buildLedger,
  mergeLedgerEntries,
  writeLedgerFile,
  readLedgerFile,
  writeLedgerGcs,
  readLedgerGcs
};
