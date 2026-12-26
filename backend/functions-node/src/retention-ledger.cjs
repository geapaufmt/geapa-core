'use strict';

// Zero-PII external ledger for RET-03 purge tombstones stored outside Firestore/PITR scope.
// Guarantees deterministic integrity digest and explicitly forbids CPF, RGA, email or unsalted hashes.
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');

const LEDGER_SCHEMA = 'member-privacy-purge-ledger-v1';
const BATCH_SCHEMA = 'member-privacy-purge-batch-v1';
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

function entriesEqual(a, b) {
  return ALLOWED_ENTRY_KEYS.every((k) => a[k] === b[k]);
}

function isValidRecoverySupersession(earlier, later) {
  return Boolean(
    earlier &&
    later &&
    earlier.id === later.id &&
    earlier.personId === later.personId &&
    earlier.scope === later.scope &&
    earlier.policyCode === 'RET-03' &&
    later.policyCode === 'RET-03' &&
    earlier.suppressReimport === true &&
    later.suppressReimport === true &&
    later.approvalRef === 'POST_RESTORE_SUPPRESSION' &&
    later.purgedAt > earlier.purgedAt &&
    later.personRevisionAtPurge >= earlier.personRevisionAtPurge
  );
}

function resolveEntryFold(prev, incoming) {
  if (!prev || entriesEqual(prev, incoming)) return incoming;
  if (isValidRecoverySupersession(prev, incoming)) return incoming;
  if (isValidRecoverySupersession(incoming, prev)) return prev;
  throw new Error(`LEDGER_BATCH_CONFLICT:ENTRY_DIVERGENCE:${incoming.id}`);
}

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
  gcsMode = undefined,
  readGcsFn = undefined,
  writeGcsFn = undefined,
  writeBatchGcsFn = writeLedgerBatchGcs,
  readBatchesGcsFn = readLedgerBatchesGcs,
  storageAdapter = null,
  maxGcsRetries = 3,
  now = Date.now()
}) {
  const effectiveMode = gcsMode || ((readGcsFn || writeGcsFn) && !storageAdapter ? 'LEGACY_SINGLE_OBJECT' : 'IMMUTABLE_BATCH');
  const legacyRead = readGcsFn || readLedgerGcs;
  const legacyWrite = writeGcsFn || writeLedgerGcs;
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
    if (effectiveMode === 'IMMUTABLE_BATCH') {
      const existingGcs = await readBatchesGcsFn(gcsUri, {
        allowMissing: true,
        environment,
        projectId,
        rootPrefix,
        storageAdapter
      });
      const existingById = new Map((existingGcs?.ledger?.entries || []).map((e) => [e.id, e]));
      const tombstoneEntries = mergeLedgerEntries([], tombstones);
      for (const e of tombstoneEntries) {
        resolveEntryFold(existingById.get(e.id), e);
      }
      const candidatesById = new Map();
      for (const e of (finalLedger ? finalLedger.entries : [])) {
        candidatesById.set(e.id, resolveEntryFold(candidatesById.get(e.id), e));
      }
      for (const e of tombstoneEntries) {
        candidatesById.set(e.id, resolveEntryFold(candidatesById.get(e.id), e));
      }
      const entriesToWrite = [];
      for (const e of candidatesById.values()) {
        const inGcs = existingById.get(e.id);
        if (!inGcs) {
          entriesToWrite.push(e);
          continue;
        }
        const winner = resolveEntryFold(inGcs, e);
        if (!entriesEqual(winner, inGcs)) {
          entriesToWrite.push(winner);
        }
      }
      const grouped = new Map();
      for (const e of entriesToWrite) {
        if (!grouped.has(e.operationId)) grouped.set(e.operationId, []);
        grouped.get(e.operationId).push(e);
      }
      const batchReceipts = [];
      for (const [operationId, entries] of grouped.entries()) {
        const batch = buildBatch({
          environment,
          projectId,
          rootPrefix,
          batchId: operationId,
          entries,
          createdAt: now
        });
        const receipt = await writeBatchGcsFn(gcsUri, batch, { storageAdapter });
        batchReceipts.push(receipt);
      }
      const consolidated = await readBatchesGcsFn(gcsUri, {
        allowMissing: entriesToWrite.length === 0 && existingById.size === 0,
        environment,
        projectId,
        rootPrefix,
        exportedAt: now,
        storageAdapter
      });
      const confirmedById = new Map((consolidated?.ledger?.entries || []).map((e) => [e.id, e]));
      for (const e of candidatesById.values()) {
        const confirmedEntry = confirmedById.get(e.id);
        if (!confirmedEntry || (!entriesEqual(confirmedEntry, e) && !isValidRecoverySupersession(e, confirmedEntry))) {
          throw new Error(`LEDGER_GCS_CONFIRMATION_MISSING:${e.id}`);
        }
      }
      finalLedger = consolidated.ledger || buildLedger({ environment, projectId, rootPrefix, entries: [], exportedAt: now });
      destinations.gcs = {
        mode: 'IMMUTABLE_BATCH',
        batchPrefix: resolveBatchPrefixUri(gcsUri),
        batchCount: batchReceipts.length,
        batches: batchReceipts,
        consolidatedBatchCount: consolidated.batchCount || 0,
        legacyEntryCount: consolidated.legacyEntryCount || 0,
        ledgerDigest: finalLedger.ledgerDigest,
        entryCount: finalLedger.entryCount,
        confirmed: true
      };
      if (ledgerOut) {
        destinations.file = writeLedgerFile(ledgerOut, finalLedger);
      }
    } else {
      let lastErr = null;
      for (let attempt = 1; attempt <= Math.max(1, maxGcsRetries); attempt++) {
        try {
          const priorGcs = await legacyRead(gcsUri, { allowMissing: true, withGeneration: true });
          const gcsExisting = priorGcs?.ledger ? priorGcs.ledger.entries : [];
          const localEntries = finalLedger ? finalLedger.entries : [];
          const merged = mergeLedgerEntries(mergeLedgerEntries(localEntries, gcsExisting), tombstones);
          finalLedger = buildLedger({ environment, projectId, rootPrefix, entries: merged, exportedAt: now });
          destinations.gcs = await legacyWrite(gcsUri, finalLedger, { ifGenerationMatch: priorGcs?.generation || 0 });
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

function resolveBatchPrefixUri(gcsUri) {
  const { bucket, objectPath } = parseGcsUri(gcsUri);
  let base = objectPath.replace(/\/+$/, '');
  if (base.endsWith('.json')) {
    const idx = base.lastIndexOf('/');
    base = idx >= 0 ? base.slice(0, idx) : '';
  }
  if (base === 'batches' || base.endsWith('/batches')) {
    return `gs://${bucket}/${base}/`;
  }
  return `gs://${bucket}/${base ? base + '/' : ''}batches/`;
}

function resolveLegacyLedgerObjectPath(gcsUri) {
  const { bucket, objectPath } = parseGcsUri(gcsUri);
  const trimmed = objectPath.replace(/\/+$/, '');
  if (trimmed.endsWith('.json') && !trimmed.startsWith('batches/') && !trimmed.includes('/batches/')) {
    return { bucket, objectPath: trimmed };
  }
  return null;
}

function assertZeroPiiBatch(batch) {
  if (!batch || typeof batch !== 'object' || Array.isArray(batch)) {
    throw new Error('LEDGER_BATCH_INVALID');
  }
  if (batch.schemaVersion !== BATCH_SCHEMA) throw new Error('LEDGER_BATCH_INVALID:schemaVersion');
  if (!/^[a-f0-9]{32}$/.test(String(batch.batchId || ''))) throw new Error('LEDGER_BATCH_INVALID:batchId');
  if (!['DEV', 'PROD', 'SYNTHETIC_LOCAL'].includes(batch.environment)) throw new Error('LEDGER_BATCH_INVALID:environment');
  if (!/^[a-z0-9-]{4,64}$/.test(String(batch.projectId || ''))) throw new Error('LEDGER_BATCH_INVALID:projectId');
  if (typeof batch.rootPrefix !== 'string') throw new Error('LEDGER_BATCH_INVALID:rootPrefix');
  if (!Number.isSafeInteger(batch.createdAt) || batch.createdAt <= 0) throw new Error('LEDGER_BATCH_INVALID:createdAt');
  if (!Array.isArray(batch.entries) || batch.entries.length === 0) throw new Error('LEDGER_BATCH_INVALID:entries');
  if (batch.entryCount !== batch.entries.length) throw new Error('LEDGER_BATCH_COUNT_MISMATCH');
  const seen = new Set();
  for (const e of batch.entries) {
    assertZeroPiiEntry(e);
    if (seen.has(e.id)) throw new Error(`LEDGER_DUPLICATE_ENTRY:${e.id}`);
    seen.add(e.id);
  }
  if (batch.batchDigest !== computeLedgerDigest(batch.entries)) {
    throw new Error('LEDGER_BATCH_DIGEST_MISMATCH');
  }
  return batch;
}

function buildBatch({ environment, projectId, rootPrefix = '', batchId, entries = [], createdAt = Date.now() }) {
  const ordered = canonicalizeEntries(entries);
  const batch = {
    schemaVersion: BATCH_SCHEMA,
    batchId,
    environment,
    projectId,
    rootPrefix,
    createdAt,
    entryCount: ordered.length,
    batchDigest: computeLedgerDigest(ordered),
    entries: ordered
  };
  return assertZeroPiiBatch(batch);
}

function defaultGcsStorageAdapter() {
  const { getStorage } = require('firebase-admin/storage');
  return {
    async createImmutable(bucket, objectPath, body, metadata) {
      const file = getStorage().bucket(bucket).file(objectPath);
      await file.save(body, {
        contentType: 'application/json; charset=utf-8',
        resumable: false,
        preconditionOpts: { ifGenerationMatch: 0 },
        metadata: { cacheControl: 'no-store', metadata }
      });
    },
    async getObject(bucket, objectPath) {
      const file = getStorage().bucket(bucket).file(objectPath);
      const [exists] = await file.exists();
      if (!exists) return null;
      const [buf] = await file.download();
      return buf.toString('utf8');
    },
    async listObjects(bucket, prefix) {
      const [files] = await getStorage().bucket(bucket).getFiles({ prefix });
      return files.map((f) => f.name).filter((n) => n.endsWith('.json')).sort();
    }
  };
}

function isPreconditionError(err) {
  const code = Number(err?.code || err?.status || err?.response?.statusCode || 0);
  if (code === 412) return true;
  return /\b412\b|precondition|already exists/i.test(String(err?.message || ''));
}

// Writes an immutable batch object (<prefix>/batches/<batchId>.json) with ifGenerationMatch: 0.
// Requires ONLY storage.objects.create (+ objectViewer on idempotent re-run); ZERO delete permission.
async function writeLedgerBatchGcs(gcsUri, batch, options = {}) {
  assertZeroPiiBatch(batch);
  const prefixUri = resolveBatchPrefixUri(gcsUri);
  const { bucket, objectPath: prefixPath } = parseGcsUri(prefixUri);
  const objectPath = `${prefixPath}${batch.batchId}.json`;
  const objectUri = `gs://${bucket}/${objectPath}`;
  const adapter = options.storageAdapter || defaultGcsStorageAdapter();
  const payload = JSON.stringify(batch, null, 2) + '\n';
  const meta = {
    schemaVersion: BATCH_SCHEMA,
    batchId: batch.batchId,
    batchDigest: batch.batchDigest,
    entryCount: String(batch.entryCount)
  };
  try {
    await adapter.createImmutable(bucket, objectPath, payload, meta);
    return { gcsUri: objectUri, batchId: batch.batchId, batchDigest: batch.batchDigest, entryCount: batch.entryCount, idempotent: false, confirmed: true };
  } catch (err) {
    if (!isPreconditionError(err)) throw err;
    const raw = await adapter.getObject(bucket, objectPath);
    if (!raw) throw new Error(`LEDGER_BATCH_CONFLICT:PRECONDITION_WITHOUT_OBJECT:${batch.batchId}`);
    const existing = assertZeroPiiBatch(JSON.parse(raw));
    if (
      existing.batchDigest !== batch.batchDigest ||
      existing.environment !== batch.environment ||
      existing.projectId !== batch.projectId ||
      existing.rootPrefix !== batch.rootPrefix
    ) {
      throw new Error(`LEDGER_BATCH_CONFLICT:${batch.batchId}`);
    }
    return { gcsUri: objectUri, batchId: existing.batchId, batchDigest: existing.batchDigest, entryCount: existing.entryCount, idempotent: true, confirmed: true };
  }
}

// Lists and consolidates all immutable batch objects under <prefix>/batches/ (plus any legacy
// single-object ledger.json outside /batches/) into a deterministic member-privacy-purge-ledger-v1
// view, rejecting tampered digests or illegal conflicting duplicate entries.
async function readLedgerBatchesGcs(gcsUri, options = {}) {
  const prefixUri = resolveBatchPrefixUri(gcsUri);
  const { bucket, objectPath: prefixPath } = parseGcsUri(prefixUri);
  const adapter = options.storageAdapter || defaultGcsStorageAdapter();
  const byId = new Map();
  let env = options.environment || null;
  let proj = options.projectId || null;
  let rootPrefix = options.rootPrefix !== undefined ? options.rootPrefix : null;
  let maxCreatedAt = 0;
  let legacyEntryCount = 0;

  const legacy = resolveLegacyLedgerObjectPath(gcsUri);
  if (legacy) {
    const legacyRaw = await adapter.getObject(legacy.bucket, legacy.objectPath);
    if (legacyRaw) {
      const legacyLedger = assertZeroPiiLedger(JSON.parse(legacyRaw));
      if (env !== null && legacyLedger.environment !== env) throw new Error(`LEDGER_ENV_MISMATCH:${legacy.objectPath}`);
      if (proj !== null && legacyLedger.projectId !== proj) throw new Error(`LEDGER_ENV_MISMATCH:${legacy.objectPath}`);
      if (rootPrefix !== null && legacyLedger.rootPrefix !== rootPrefix) throw new Error(`LEDGER_ENV_MISMATCH:${legacy.objectPath}`);
      env = legacyLedger.environment;
      proj = legacyLedger.projectId;
      rootPrefix = legacyLedger.rootPrefix;
      if (legacyLedger.exportedAt > maxCreatedAt) maxCreatedAt = legacyLedger.exportedAt;
      legacyEntryCount = legacyLedger.entries.length;
      for (const entry of legacyLedger.entries) {
        byId.set(entry.id, resolveEntryFold(byId.get(entry.id), entry));
      }
    }
  }

  const names = (await adapter.listObjects(bucket, prefixPath)).filter((n) => n.endsWith('.json')).sort();
  if (!names.length && legacyEntryCount === 0) {
    if (options.allowMissing) {
      return { ledger: null, batchCount: 0, batchIds: [], legacyEntryCount: 0, batchPrefix: prefixUri };
    }
    throw new Error('LEDGER_GCS_NOT_FOUND');
  }

  const parsedBatches = [];
  for (const name of names) {
    const raw = await adapter.getObject(bucket, name);
    if (!raw) throw new Error(`LEDGER_BATCH_MISSING_ON_READ:${name}`);
    const batch = assertZeroPiiBatch(JSON.parse(raw));
    if (env !== null && batch.environment !== env) throw new Error(`LEDGER_ENV_MISMATCH:${name}`);
    if (proj !== null && batch.projectId !== proj) throw new Error(`LEDGER_ENV_MISMATCH:${name}`);
    if (rootPrefix !== null && batch.rootPrefix !== rootPrefix) throw new Error(`LEDGER_ENV_MISMATCH:${name}`);
    env = batch.environment;
    proj = batch.projectId;
    rootPrefix = batch.rootPrefix;
    if (batch.createdAt > maxCreatedAt) maxCreatedAt = batch.createdAt;
    parsedBatches.push(batch);
  }
  parsedBatches.sort((a, b) => (a.createdAt - b.createdAt) || a.batchId.localeCompare(b.batchId));

  const batchIds = [];
  for (const batch of parsedBatches) {
    batchIds.push(batch.batchId);
    for (const entry of batch.entries) {
      byId.set(entry.id, resolveEntryFold(byId.get(entry.id), entry));
    }
  }
  const ledger = buildLedger({
    environment: env,
    projectId: proj,
    rootPrefix: rootPrefix || '',
    entries: [...byId.values()],
    exportedAt: options.exportedAt || maxCreatedAt || Date.now()
  });
  return { ledger, batchCount: batchIds.length, batchIds, legacyEntryCount, batchPrefix: prefixUri };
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
  BATCH_SCHEMA,
  PENDING_RECEIPT_SCHEMA,
  ALLOWED_ENTRY_KEYS,
  computeLedgerDigest,
  assertZeroPiiEntry,
  assertZeroPiiLedger,
  assertZeroPiiBatch,
  assertZeroPiiPendingReceipt,
  buildLedger,
  buildBatch,
  mergeLedgerEntries,
  resolveBatchPrefixUri,
  writeLedgerFile,
  readLedgerFile,
  writePendingSyncReceipt,
  readPendingSyncReceipt,
  reconcileLedgerFromTombstones,
  writeLedgerBatchGcs,
  readLedgerBatchesGcs,
  writeLedgerGcs,
  readLedgerGcs
};
