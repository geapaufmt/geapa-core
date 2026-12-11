'use strict';
/**
 * Institutional Code (`GEAPA-XXXXXX`) Attribution Planner & Idempotent DEV Applier.
 *
 * Strictly separates dry-run planning from CAS application:
 *  - PROD (`portal-geapa`) is STRICTLY READ-ONLY in this script (`--apply` is refused).
 *  - DEV (`geapa-convergencia-dev`) allows `--apply` inside per-person CAS transactions.
 *  - Manifest entries contain ZERO PII (no displayName, email, RGA, or CPF).
 *
 * Usage:
 *   node scripts/institutional-code-manifest.cjs --project geapa-convergencia-dev [--out <path>]
 *   node scripts/institutional-code-manifest.cjs --project geapa-convergencia-dev --apply [--include-synthetic-pes] [--out <path>]
 *   node scripts/institutional-code-manifest.cjs --project portal-geapa [--out <path>]
 */
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const cp = require('node:child_process');
const { Firestore, Timestamp } = require(path.join(__dirname, '../node_modules/@google-cloud/firestore'));
const { OAuth2Client } = require(path.join(__dirname, '../node_modules/google-auth-library'));
const { createDomain } = require('../src/domain.cjs');

const CODE_REGEX = /^GEAPA-(?!000000$)([0-9]{6})$/;
const PES_REGEX = /^PES-([0-9]{6})$/;
const P_HEX_REGEX = /^P_[a-f0-9]{32}$/;
const MAX_CODE_NUMBER = 999999;
const SYNTHETIC_PES_THRESHOLD = 900000;

function formatInstitutionalCode(n) {
  if (!Number.isSafeInteger(n) || n < 1 || n > MAX_CODE_NUMBER) {
    throw new Error('INSTITUTIONAL_CODE_OUT_OF_RANGE:' + n);
  }
  return 'GEAPA-' + String(n).padStart(6, '0');
}

function institutionalCodeClaimId(code) {
  // Matches Core C.hash({ kind: 'INSTITUTIONAL_CODE', value: code }) (sorted keys: kind, value).
  return crypto
    .createHash('sha256')
    .update(JSON.stringify({ kind: 'INSTITUTIONAL_CODE', value: code }))
    .digest('hex');
}

function parseCodeNumber(code) {
  const m = CODE_REGEX.exec(String(code || ''));
  return m ? Number(m[1]) : null;
}

function planInstitutionalCodeAttribution(inputs) {
  const {
    projectId = 'unknown',
    identities = [],
    historicalPesIds = [],
    existingClaims = {},
    existingCounter = null,
    includeSyntheticPes = false
  } = inputs || {};

  const counterLastIssued = Number.isSafeInteger(existingCounter?.lastIssued) ? existingCounter.lastIssued : 0;
  const reservedNumbers = new Set([0]);
  const codeToOwners = new Map();
  let historicalMaxRegular = Math.min(counterLastIssued, SYNTHETIC_PES_THRESHOLD - 1);

  const registerCodeOwner = (code, ownerId) => {
    const num = parseCodeNumber(code);
    if (num !== null) {
      reservedNumbers.add(num);
      if (num < SYNTHETIC_PES_THRESHOLD && num > historicalMaxRegular) {
        historicalMaxRegular = num;
      }
      if (!codeToOwners.has(code)) codeToOwners.set(code, new Set());
      codeToOwners.get(code).add(ownerId);
    }
  };

  for (const pesId of historicalPesIds) {
    const m = PES_REGEX.exec(String(pesId || ''));
    if (!m) continue;
    const n = Number(m[1]);
    if (n === 0) continue;
    reservedNumbers.add(n);
    if (n < SYNTHETIC_PES_THRESHOLD && n > historicalMaxRegular) {
      historicalMaxRegular = n;
    }
  }

  for (const [claimHash, claim] of Object.entries(existingClaims)) {
    if (!claim || typeof claim !== 'object') continue;
    if (typeof claim.code === 'string') {
      registerCodeOwner(claim.code, claim.idPessoa || 'CLAIM:' + claimHash);
    }
  }

  const normalized = [...identities]
    .filter(Boolean)
    .sort((a, b) => String(a.id).localeCompare(String(b.id)));

  for (const rec of normalized) {
    const pesMatch = PES_REGEX.exec(rec.id);
    if (pesMatch) {
      const n = Number(pesMatch[1]);
      if (n > 0) {
        reservedNumbers.add(n);
        if (n < SYNTHETIC_PES_THRESHOLD && n > historicalMaxRegular) {
          historicalMaxRegular = n;
        }
      }
    }
    if (rec.data?.institutionalCode) {
      registerCodeOwner(rec.data.institutionalCode, rec.id);
    }
  }

  const baselineMaxRegular = historicalMaxRegular;
  const nextRegularStart = baselineMaxRegular + 1;
  const pendingP = [];
  const entriesById = new Map();
  let conflicts = [];

  for (const rec of normalized) {
    const id = rec.id;
    const d = rec.data || {};
    const existingCode = d.institutionalCode || null;
    const headRev = Number.isSafeInteger(rec.headRevision) ? rec.headRevision : null;
    const identityRev = Number.isSafeInteger(d.revision) ? d.revision : null;
    const baseEntry = {
      idPessoa: id,
      kind: PES_REGEX.test(id) ? 'PES' : P_HEX_REGEX.test(id) ? 'P_HEX' : 'OTHER',
      active: d.active === true,
      technicalAccount: d.technicalAccount === true,
      expectedRevision: identityRev,
      headRevision: headRev,
      profileRevision: Number.isSafeInteger(rec.profileSourceRevision) ? rec.profileSourceRevision : null,
      statusViewRevision: Number.isSafeInteger(rec.statusSourceRevision) ? rec.statusSourceRevision : null,
      previousState: {
        hasInstitutionalCode: Boolean(existingCode),
        institutionalCode: existingCode
      },
      conflicts: []
    };

    if (d.technicalAccount === true) {
      entriesById.set(id, {
        ...baseEntry,
        eligibility: 'EXCLUDED',
        operation: 'SKIP',
        proposedCode: null,
        criterion: 'EXCLUDED_TECHNICAL_ACCOUNT'
      });
      continue;
    }

    if (existingCode) {
      const valid = CODE_REGEX.test(existingCode);
      const owners = codeToOwners.get(existingCode);
      if (!valid) baseEntry.conflicts.push('INVALID_EXISTING_CODE');
      if (owners && owners.size > 1) baseEntry.conflicts.push('DUPLICATE_EXISTING_CODE');
      const claimId = institutionalCodeClaimId(existingCode);
      const claim = existingClaims[claimId];
      if (claim && claim.idPessoa !== id) baseEntry.conflicts.push('CLAIM_OWNED_BY_OTHER');
      const needsClaim = !claim || (claim.idPessoa === id && claim.active !== true);
      entriesById.set(id, {
        ...baseEntry,
        eligibility: 'ELIGIBLE',
        operation: baseEntry.conflicts.length ? 'CONFLICT' : needsClaim ? 'ENSURE_CLAIM_ONLY' : 'NOOP',
        proposedCode: existingCode,
        criterion: 'PRESERVE_EXISTING_CODE'
      });
      if (baseEntry.conflicts.length) conflicts.push({ idPessoa: id, reasons: baseEntry.conflicts });
      continue;
    }

    const pesMatch = PES_REGEX.exec(id);
    if (pesMatch) {
      const n = Number(pesMatch[1]);
      if (n === 0) {
        baseEntry.conflicts.push('PES_000000_RESERVED');
        conflicts.push({ idPessoa: id, reasons: baseEntry.conflicts });
        entriesById.set(id, {
          ...baseEntry,
          eligibility: 'ELIGIBLE',
          operation: 'CONFLICT',
          proposedCode: null,
          criterion: 'PES_000000_RESERVED'
        });
        continue;
      }
      if (n >= SYNTHETIC_PES_THRESHOLD && !includeSyntheticPes) {
        entriesById.set(id, {
          ...baseEntry,
          eligibility: 'EXCLUDED',
          operation: 'SKIP',
          proposedCode: null,
          criterion: 'EXCLUDED_SYNTHETIC_PES'
        });
        continue;
      }
      const code = formatInstitutionalCode(n);
      const owners = codeToOwners.get(code);
      const pesClaim = existingClaims[institutionalCodeClaimId(code)];
      if (owners && [...owners].some(o => o !== id)) baseEntry.conflicts.push('CODE_ALREADY_OWNED');
      if (pesClaim && pesClaim.idPessoa !== id) baseEntry.conflicts.push('CLAIM_OWNED_BY_OTHER');
      if (baseEntry.conflicts.length) conflicts.push({ idPessoa: id, reasons: baseEntry.conflicts });
      registerCodeOwner(code, id);
      entriesById.set(id, {
        ...baseEntry,
        eligibility: 'ELIGIBLE',
        operation: baseEntry.conflicts.length ? 'CONFLICT' : 'ASSIGN_INSTITUTIONAL_CODE',
        proposedCode: code,
        criterion: n >= SYNTHETIC_PES_THRESHOLD ? 'PES_SYNTHETIC_PRESERVE_NUMERIC' : 'PES_PRESERVE_NUMERIC'
      });
      continue;
    }

    if (P_HEX_REGEX.test(id)) {
      pendingP.push({ rec, baseEntry });
      continue;
    }

    entriesById.set(id, {
      ...baseEntry,
      eligibility: 'EXCLUDED',
      operation: 'SKIP',
      proposedCode: null,
      criterion: 'EXCLUDED_NON_CANONICAL_OR_SYNTHETIC'
    });
  }

  pendingP.sort((a, b) => {
    const ta = Number.isSafeInteger(a.rec.createdAtMs) ? a.rec.createdAtMs : Infinity;
    const tb = Number.isSafeInteger(b.rec.createdAtMs) ? b.rec.createdAtMs : Infinity;
    if (ta !== tb) return ta - tb;
    return String(a.rec.id).localeCompare(String(b.rec.id));
  });

  let cursor = historicalMaxRegular;
  let exhausted = false;
  let lastAssignedRegular = historicalMaxRegular;
  let lastAssignedPersonId = existingCounter?.lastPersonId || null;

  for (const { rec, baseEntry } of pendingP) {
    let next = cursor + 1;
    while (
      next < SYNTHETIC_PES_THRESHOLD &&
      (reservedNumbers.has(next) || existingClaims[institutionalCodeClaimId(formatInstitutionalCode(next))])
    ) {
      next++;
    }
    if (next >= SYNTHETIC_PES_THRESHOLD || next > MAX_CODE_NUMBER) {
      exhausted = true;
      baseEntry.conflicts.push('INSTITUTIONAL_CODE_EXHAUSTED');
      conflicts.push({ idPessoa: rec.id, reasons: baseEntry.conflicts });
      entriesById.set(rec.id, {
        ...baseEntry,
        eligibility: 'ELIGIBLE',
        operation: 'CONFLICT',
        proposedCode: null,
        criterion: Number.isSafeInteger(rec.createdAtMs) ? 'P_SEQUENTIAL_CREATED_AT_THEN_ID' : 'P_SEQUENTIAL_DETERMINISTIC_ID'
      });
      continue;
    }
    cursor = next;
    const code = formatInstitutionalCode(next);
    registerCodeOwner(code, rec.id);
    lastAssignedRegular = Math.max(lastAssignedRegular, next);
    lastAssignedPersonId = rec.id;
    entriesById.set(rec.id, {
      ...baseEntry,
      eligibility: 'ELIGIBLE',
      operation: 'ASSIGN_INSTITUTIONAL_CODE',
      proposedCode: code,
      criterion: Number.isSafeInteger(rec.createdAtMs) ? 'P_SEQUENTIAL_CREATED_AT_THEN_ID' : 'P_SEQUENTIAL_DETERMINISTIC_ID'
    });
  }

  const entries = normalized.map(r => entriesById.get(r.id));
  const summary = {
    projectId,
    totalIdentities: entries.length,
    eligibleCount: entries.filter(e => e.eligibility === 'ELIGIBLE').length,
    excludedCount: entries.filter(e => e.eligibility === 'EXCLUDED').length,
    noopCount: entries.filter(e => e.operation === 'NOOP').length,
    claimSyncCount: entries.filter(e => e.operation === 'ENSURE_CLAIM_ONLY').length,
    assignCount: entries.filter(e => e.operation === 'ASSIGN_INSTITUTIONAL_CODE').length,
    conflictCount: conflicts.length,
    regularPesCount: entries.filter(e => e.kind === 'PES' && e.eligibility === 'ELIGIBLE' && e.criterion === 'PES_PRESERVE_NUMERIC').length,
    syntheticPesCount: entries.filter(e => e.kind === 'PES' && e.criterion.includes('SYNTHETIC')).length,
    pHexCount: entries.filter(e => e.kind === 'P_HEX').length,
    historicalMaxRegular: baselineMaxRegular,
    existingCounterLastIssued: counterLastIssued,
    nextSequenceStart: nextRegularStart,
    targetCounterLastIssued: Math.max(counterLastIssued, lastAssignedRegular),
    targetCounterLastPersonId: lastAssignedPersonId,
    targetCounterLastCode: Math.max(counterLastIssued, lastAssignedRegular) > 0
      ? formatInstitutionalCode(Math.max(counterLastIssued, lastAssignedRegular))
      : null,
    exhausted
  };

  return { schemaVersion: 'geapa-institutional-code-manifest-v1', summary, entries, conflicts };
}

function getAccessToken(projectId) {
  if (projectId === 'geapa-convergencia-dev' && process.env.GEAPA_DEV_ACCESS_TOKEN) {
    return process.env.GEAPA_DEV_ACCESS_TOKEN.trim();
  }
  if (projectId === 'portal-geapa' && process.env.GEAPA_PROD_ACCESS_TOKEN) {
    return process.env.GEAPA_PROD_ACCESS_TOKEN.trim();
  }
  const account = projectId === 'portal-geapa'
    ? (process.env.GEAPA_PROD_GCLOUD_ACCOUNT || 'geapaufmt@gmail.com')
    : (process.env.GEAPA_DEV_GCLOUD_ACCOUNT || 'geapadev@gmail.com');
  return cp.execFileSync('gcloud.cmd', ['auth', 'print-access-token', '--account', account], {
    encoding: 'utf8',
    shell: true
  }).trim();
}

async function loadFromFirestore(db, projectId, includeSyntheticPes) {
  const [idSnap, headSnap, profSnap, statusSnap, eventSnap, claimSnap, counterSnap] = await Promise.all([
    db.collection('memberIdentities').get(),
    db.collection('memberAggregateHeads').get(),
    db.collection('memberPortalProfiles').get(),
    db.collection('memberStatusViews').get(),
    db.collection('memberEvents').get(),
    db.collection('memberIdentifierClaims').get(),
    db.doc('memberInstitutionalCodeCounters/current').get()
  ]);

  const heads = new Map(headSnap.docs.map(d => [d.id, d.data()]));
  const profiles = new Map(profSnap.docs.map(d => [d.id, d.data()]));
  const statuses = new Map(statusSnap.docs.map(d => [d.id, d.data()]));
  const earliestEventMs = new Map();
  const historicalPesIds = new Set();

  for (const doc of eventSnap.docs) {
    const d = doc.data();
    const pid = d.idPessoa;
    if (PES_REGEX.test(pid)) historicalPesIds.add(pid);
    const ms = typeof d.effectiveDate === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(d.effectiveDate)
      ? Date.parse(d.effectiveDate + 'T12:00:00-04:00')
      : null;
    if (pid && ms && (!earliestEventMs.has(pid) || ms < earliestEventMs.get(pid))) {
      earliestEventMs.set(pid, ms);
    }
  }

  const existingClaims = {};
  for (const doc of claimSnap.docs) {
    existingClaims[doc.id] = doc.data();
  }

  const identities = idSnap.docs.map(doc => {
    const data = doc.data();
    const head = heads.get(doc.id);
    const profile = profiles.get(doc.id);
    const statusView = statuses.get(doc.id);
    return {
      id: doc.id,
      data,
      headRevision: head?.revision ?? null,
      profileSourceRevision: profile?.sourceRevision ?? null,
      statusSourceRevision: statusView?.sourceRevision ?? null,
      createdAtMs: earliestEventMs.get(doc.id) ?? null
    };
  });

  return planInstitutionalCodeAttribution({
    projectId,
    identities,
    historicalPesIds: [...historicalPesIds],
    existingClaims,
    existingCounter: counterSnap.exists ? counterSnap.data() : null,
    includeSyntheticPes
  });
}

function encodeFirestoreValue(v) {
  if (v === null) return { nullValue: 'NULL_VALUE' };
  if (v && typeof v.toMillis === 'function') {
    const s = Number.isInteger(v.seconds) ? v.seconds : Math.floor(v.toMillis() / 1000);
    const ns = Number.isInteger(v.nanoseconds) ? v.nanoseconds : (v.toMillis() - s * 1000) * 1e6;
    return {
      timestampValue: new Date(s * 1000).toISOString().replace('.000Z', '.' + String(ns).padStart(9, '0') + 'Z')
    };
  }
  if (v instanceof Date) {
    const ms = v.getTime();
    const s = Math.floor(ms / 1000);
    const ns = (ms - s * 1000) * 1e6;
    return {
      timestampValue: new Date(s * 1000).toISOString().replace('.000Z', '.' + String(ns).padStart(9, '0') + 'Z')
    };
  }
  if (Array.isArray(v)) return { arrayValue: { values: v.map(encodeFirestoreValue) } };
  if (typeof v === 'object') {
    return {
      mapValue: {
        fields: Object.fromEntries(Object.entries(v).map(([k, x]) => [k, encodeFirestoreValue(x)]))
      }
    };
  }
  if (typeof v === 'string') return { stringValue: v };
  if (typeof v === 'boolean') return { booleanValue: v };
  if (typeof v === 'number' && Number.isFinite(v)) {
    return Number.isInteger(v) ? { integerValue: String(v) } : { doubleValue: v };
  }
  throw new Error('UNSUPPORTED_FIRESTORE_VALUE:' + typeof v);
}

function decodeFirestoreValue(v, TsCtor = Timestamp) {
  if ('nullValue' in v) return null;
  if ('timestampValue' in v) {
    const s = v.timestampValue;
    const sec = Math.floor(Date.parse(s) / 1000);
    const ns = Number((s.match(/\.(\d+)Z$/)?.[1] || '').padEnd(9, '0'));
    return new TsCtor(sec, ns);
  }
  if ('mapValue' in v) {
    return Object.fromEntries(
      Object.entries(v.mapValue.fields || {}).map(([k, x]) => [k, decodeFirestoreValue(x, TsCtor)])
    );
  }
  if ('arrayValue' in v) return (v.arrayValue.values || []).map(x => decodeFirestoreValue(x, TsCtor));
  if ('integerValue' in v) return Number(v.integerValue);
  if ('doubleValue' in v) return v.doubleValue;
  if ('booleanValue' in v) return v.booleanValue;
  if ('stringValue' in v) return v.stringValue;
  throw new Error('UNSUPPORTED_ENCODED_VALUE');
}

function assertCanonicalWriterFence(authorityDoc) {
  if (
    !authorityDoc ||
    authorityDoc.schemaVersion !== 'member-authority-control-v13' ||
    authorityDoc.id !== 'MEMBERS' ||
    authorityDoc.mode !== 'CANONICAL' ||
    authorityDoc.activeWriterVersion !== 'M13'
  ) {
    throw Object.assign(new Error('M13_AUTHORITY_DENIED'), { code: 'M13_AUTHORITY_DENIED' });
  }
  return authorityDoc;
}

function computeCanonicalAttributionPlan(cache, id, idRev, headRev, code, claimHash, now, environment) {
  const missing = new Set();
  const domain = createDomain(raw => {
    const q = JSON.parse(raw);
    if (q.kind === 'get') {
      if (!cache.has(q.path)) {
        missing.add(q.path);
        return 'null';
      }
      const val = cache.get(q.path);
      return JSON.stringify(val ? encodeFirestoreValue(val) : null);
    }
    if (q.kind === 'getAll') {
      for (const p of q.paths) {
        if (!cache.has(p)) missing.add(p);
      }
      if (missing.size > 0) return JSON.stringify(q.paths.map(() => null));
      return JSON.stringify(q.paths.map(p => (cache.get(p) ? encodeFirestoreValue(cache.get(p)) : null)));
    }
    if (['inspect', 'guard'].includes(q.kind)) {
      return JSON.stringify(environment);
    }
    if (q.kind === 'pilotConfig') {
      return JSON.stringify({ root: '', shared: true, executor: 'CANONICAL_READ_ONLY', settings: { commands: [], policyIds: [], jobs: [] } });
    }
    throw new Error('UNEXPECTED_MANIFEST_IO_' + q.kind);
  });

  try {
    const encodedResult = JSON.parse(domain.run(
      `(x) => {
        const C = f4Core_(), F = f4Firestore_(), N = C.need;
        const rawCtl = nodeRead('memberAuthorityControl/MEMBERS');
        N(rawCtl, 'M13_AUTHORITY_DENIED');
        const control = f4MemberAuthority_().validate(rawCtl);
        N(control.mode === 'CANONICAL' && control.activeWriterVersion === 'M13', 'M13_AUTHORITY_DENIED');
        const M = f4MemberModel_(true, control), R = f4MemberRepository_(control);
        const curHead = nodeRead('memberAggregateHeads/' + x.id);
        const curId = nodeRead('memberIdentities/' + x.id);
        N(curId && (x.idRev === null || curId.revision === x.idRev), 'IDENTITY_REVISION_CONFLICT');
        N(curHead && (x.headRev === null || curHead.revision === x.headRev), 'HEAD_REVISION_CONFLICT');
        const loaded = R.load(nodeRead, x.id);
        N(loaded.reg.revision === curHead.revision, 'HEAD_REVISION_CONFLICT');
        const nextId = M.validate('memberIdentities', { ...curId, revision: curId.revision + 1, institutionalCode: x.code });
        loaded.docs['memberIdentities/' + x.id] = nextId;
        M.graph(loaded.docs);
        const nextRev = curHead.revision + 1;
        const out = R.projections(loaded.docs, x.id, nextRev, x.now, loaded);
        const pending = {
          ['memberIdentities/' + x.id]: nextId,
          ['memberAggregateHeads/' + x.id]: { ...curHead, revision: nextRev },
          ['memberIdentifierClaims/' + x.claimHash]: { idPessoa: x.id, identifierId: x.id, active: true }
        };
        if (control && typeof f4CoreDomainInvalidation_ === 'function' && Object.hasOwn(out, 'memberCurrentStates/' + x.id)) {
          f4CoreDomainInvalidation_(nodeRead, pending, x.id, x.now);
        }
        const deletes = [];
        if (control) {
          const nextKeys = new Set(Object.keys(out));
          for (const col of ['memberCurrentFunctions', 'memberCurrentDirectors']) {
            const idx = nodeRead(col + '/' + x.id + '/index/current');
            for (const itemId of idx?.ids || []) {
              const p = col + '/' + x.id + '/items/' + itemId;
              if (!nextKeys.has(p)) deletes.push(p);
              if (col === 'memberCurrentFunctions') {
                const proof = 'memberFunctionProofs/' + x.id + '/items/' + itemId;
                if (!nextKeys.has(proof)) deletes.push(proof);
              }
            }
          }
        }
        const writes = Object.fromEntries(Object.entries({ ...pending, ...out }).map(([p, d]) => [p, F.encode(d)]));
        return { writes, deletes };
      }`,
      { id, idRev, headRev, code, claimHash, now }
    ));
    if (missing.size > 0) return { missing: [...missing] };
    return { missing: [], ...encodedResult };
  } catch (err) {
    if (missing.size > 0) return { missing: [...missing] };
    throw err;
  }
}

async function applyDevManifest(db, projectId, manifest, options = {}) {
  if (projectId !== 'geapa-convergencia-dev') {
    throw new Error('PROD_WRITE_FORBIDDEN_IN_CAMPAIGN: --apply is allowed ONLY on geapa-convergencia-dev');
  }
  if (manifest.conflicts.length > 0) {
    throw new Error('MANIFEST_HAS_CONFLICTS:' + JSON.stringify(manifest.conflicts.slice(0, 5)));
  }

  const now = Number.isSafeInteger(options.now) ? options.now : Date.now();
  const TsCtor = options.Timestamp || Timestamp;
  const environment = options.environment || {
    environment: 'DEV',
    projectId: 'geapa-convergencia-dev',
    database: '(default)',
    host: 'firestore.googleapis.com',
    port: 443
  };
  const enableCounter = options.enableCounter !== false;

  // Step 1 (atomic counter reservation BEFORE individual P_ assignments):
  // Enforces the canonical M13 writer fence transactionally and guarantees neither concurrent
  // ingress nor partial retry can re-issue any code claimed by this manifest.
  await db.runTransaction(async tx => {
    const [authSnap, snap] = await Promise.all([
      tx.get(db.doc('memberAuthorityControl/MEMBERS')),
      tx.get(db.doc('memberInstitutionalCodeCounters/current'))
    ]);
    assertCanonicalWriterFence(authSnap.exists ? authSnap.data() : null);
    const ref = db.doc('memberInstitutionalCodeCounters/current');
    const old = snap.exists ? snap.data() : null;
    const oldLast = Number.isSafeInteger(old?.lastIssued) ? old.lastIssued : 0;
    const targetLast = Math.max(oldLast, manifest.summary.targetCounterLastIssued || 0);
    if (old && oldLast >= targetLast) return old;
    tx.set(ref, {
      schemaVersion: 'member-institutional-code-counter-v1',
      id: 'current',
      enabled: old?.enabled === true,
      revision: (Number.isSafeInteger(old?.revision) ? old.revision : 0) + 1,
      lastIssued: targetLast,
      maxNumber: MAX_CODE_NUMBER,
      lastPersonId: manifest.summary.targetCounterLastPersonId || old?.lastPersonId || null,
      lastCode: targetLast > 0 ? formatInstitutionalCode(targetLast) : (old?.lastCode || null)
    });
  });

  let applied = 0;
  let claimsSynced = 0;
  let skipped = 0;

  for (const entry of manifest.entries) {
    if (!['ASSIGN_INSTITUTIONAL_CODE', 'ENSURE_CLAIM_ONLY'].includes(entry.operation)) {
      skipped++;
      continue;
    }
    const id = entry.idPessoa;
    const code = entry.proposedCode;
    const claimHash = institutionalCodeClaimId(code);

    const outcome = await db.runTransaction(async tx => {
      const cache = new Map();
      const loadPaths = async paths => {
        const uncached = [...new Set(paths)].filter(p => !cache.has(p));
        for (let i = 0; i < uncached.length; i += 180) {
          const chunk = uncached.slice(i, i + 180);
          const refs = chunk.map(p => db.doc(p));
          const snaps = typeof tx.getAll === 'function'
            ? await tx.getAll(...refs)
            : await Promise.all(refs.map(r => tx.get(r)));
          chunk.forEach((p, idx) => cache.set(p, snaps[idx].exists ? snaps[idx].data() : null));
        }
      };

      await loadPaths([
        'memberIdentities/' + id,
        'memberAggregateHeads/' + id,
        'memberIdentifierClaims/' + claimHash,
        'memberAuthorityControl/MEMBERS',
        'portalReaderResourceFences/members_operations'
      ]);

      assertCanonicalWriterFence(cache.get('memberAuthorityControl/MEMBERS'));
      const curId = cache.get('memberIdentities/' + id);
      if (!curId) throw new Error('IDENTITY_MISSING:' + id);
      if (curId.technicalAccount === true) throw new Error('TECHNICAL_ACCOUNT_EXCLUDED:' + id);

      const curClaim = cache.get('memberIdentifierClaims/' + claimHash);
      if (curClaim && curClaim.idPessoa !== id) {
        throw new Error('CLAIM_COLLISION:' + code + ':' + id);
      }

      if (curId.institutionalCode === code && curClaim && curClaim.idPessoa === id && curClaim.active === true) {
        return 'NOOP';
      }
      if (curId.institutionalCode && curId.institutionalCode !== code) {
        throw new Error('CODE_ALREADY_SET_DIFFERENT:' + id + ':' + curId.institutionalCode);
      }

      if (curId.institutionalCode === code) {
        tx.set(db.doc('memberIdentifierClaims/' + claimHash), { idPessoa: id, identifierId: id, active: true });
        return 'CLAIM_SYNCED';
      }

      const curHead = cache.get('memberAggregateHeads/' + id);
      if (!curHead) {
        throw new Error('HEAD_MISSING:' + id);
      }
      await loadPaths([
        ...(Array.isArray(curHead.paths) ? curHead.paths : []),
        'memberCurrentFunctions/' + id + '/index/current',
        'memberCurrentDirectors/' + id + '/index/current',
        'memberTransitionQueue/' + id,
        'presentationCapacityHeads/registry',
        'presentationMemberViews/' + id
      ]);

      const preloadDeps = new Set();
      for (const p of Array.isArray(curHead.paths) ? curHead.paths : []) {
        if (p.startsWith('memberFunctions/')) {
          const fn = cache.get(p);
          if (fn?.idDiretoria) {
            preloadDeps.add('memberBoardHeads/' + fn.idDiretoria);
            preloadDeps.add('memberGovernanceBoards/' + fn.idDiretoria);
          }
          if (fn?.idTermo) {
            preloadDeps.add('memberGovernanceBoardTerms/' + fn.idTermo);
            preloadDeps.add('memberGovernanceTerms/' + fn.idTermo);
          }
          if (fn?.idCargo) {
            preloadDeps.add('memberRoleCatalog/' + fn.idCargo);
          }
        }
      }
      for (const col of ['memberCurrentFunctions', 'memberCurrentDirectors']) {
        const idx = cache.get(col + '/' + id + '/index/current');
        for (const itemId of idx?.ids || []) {
          preloadDeps.add(col + '/' + id + '/items/' + itemId);
          if (col === 'memberCurrentFunctions') {
            preloadDeps.add('memberFunctionProofs/' + id + '/items/' + itemId);
          }
        }
      }
      if (preloadDeps.size > 0) {
        await loadPaths([...preloadDeps]);
      }

      let plan = null;
      let lastMissing = [];
      for (let round = 0; round < 64; round++) {
        const res = computeCanonicalAttributionPlan(
          cache,
          id,
          entry.expectedRevision,
          entry.headRevision,
          code,
          claimHash,
          now,
          environment
        );
        if (!res.missing.length) {
          plan = res;
          break;
        }
        lastMissing = res.missing;
        await loadPaths(res.missing);
      }
      if (!plan) throw new Error('CANONICAL_PLAN_INCOMPLETE:' + id + ':' + lastMissing.join(','));

      for (const [docPath, encoded] of Object.entries(plan.writes)) {
        tx.set(db.doc(docPath), decodeFirestoreValue(encoded, TsCtor));
      }
      for (const delPath of plan.deletes) {
        tx.delete(db.doc(delPath));
      }

      const fence = cache.get('portalReaderResourceFences/members_operations');
      if (fence) {
        const s = Math.floor(now / 1000);
        const ns = (now - s * 1000) * 1e6;
        tx.set(db.doc('portalReaderResourceFences/members_operations'), {
          schemaVersion: 'portal-reader-resource-fence-v1',
          id: 'members_operations',
          revision: (Number.isSafeInteger(fence.revision) ? fence.revision : 0) + 1,
          updatedAt: new TsCtor(s, ns)
        });
      }
      return 'APPLIED';
    });

    if (outcome === 'APPLIED') applied++;
    else if (outcome === 'CLAIM_SYNCED') claimsSynced++;
    else skipped++;
  }

  let counterUpdate = null;
  if (enableCounter) {
    counterUpdate = await db.runTransaction(async tx => {
      const ref = db.doc('memberInstitutionalCodeCounters/current');
      const [authSnap, snap] = await Promise.all([
        tx.get(db.doc('memberAuthorityControl/MEMBERS')),
        tx.get(ref)
      ]);
      assertCanonicalWriterFence(authSnap.exists ? authSnap.data() : null);
      const old = snap.exists ? snap.data() : null;
      const oldLast = Number.isSafeInteger(old?.lastIssued) ? old.lastIssued : 0;
      const targetLast = Math.max(oldLast, manifest.summary.targetCounterLastIssued || 0);
      const nextDoc = {
        schemaVersion: 'member-institutional-code-counter-v1',
        id: 'current',
        enabled: true,
        revision: (Number.isSafeInteger(old?.revision) ? old.revision : 0) + 1,
        lastIssued: targetLast,
        maxNumber: MAX_CODE_NUMBER,
        lastPersonId: manifest.summary.targetCounterLastPersonId || old?.lastPersonId || null,
        lastCode: targetLast > 0 ? formatInstitutionalCode(targetLast) : (old?.lastCode || null)
      };
      if (old && old.enabled === true && old.lastIssued === nextDoc.lastIssued && old.lastCode === nextDoc.lastCode) {
        return old;
      }
      tx.set(ref, nextDoc);
      return nextDoc;
    });
  }

  return { applied, claimsSynced, skipped, counter: counterUpdate };
}

async function main() {
  const args = process.argv.slice(2);
  const projectIdx = args.indexOf('--project');
  const projectId = projectIdx >= 0 ? args[projectIdx + 1] : null;
  if (!['geapa-convergencia-dev', 'portal-geapa'].includes(projectId)) {
    throw new Error('Specify --project geapa-convergencia-dev or --project portal-geapa');
  }
  const apply = args.includes('--apply');
  if (apply && projectId !== 'geapa-convergencia-dev') {
    throw new Error('PROD_WRITE_FORBIDDEN_IN_CAMPAIGN: --apply is allowed ONLY on geapa-convergencia-dev');
  }
  const includeSyntheticPes = args.includes('--include-synthetic-pes');
  const outIdx = args.indexOf('--out');
  const outPath = outIdx >= 0 ? args[outIdx + 1] : null;

  const authClient = new OAuth2Client();
  authClient.setCredentials({ access_token: getAccessToken(projectId) });
  const db = new Firestore({ projectId, authClient });

  const manifest = await loadFromFirestore(db, projectId, includeSyntheticPes);
  let applyResult = null;
  if (apply) {
    applyResult = await applyDevManifest(db, projectId, manifest);
  }
  if (outPath) {
    fs.mkdirSync(path.dirname(outPath), { recursive: true });
    fs.writeFileSync(outPath, JSON.stringify({ ...manifest, applyResult }, null, 2));
  }
  console.log(JSON.stringify({ summary: manifest.summary, conflictSample: manifest.conflicts.slice(0, 5), applyResult }, null, 2));
  if (manifest.conflicts.length > 0) process.exitCode = 1;
}

if (require.main === module) {
  main().catch(err => {
    console.error(err);
    process.exit(1);
  });
}

module.exports = {
  CODE_REGEX,
  PES_REGEX,
  P_HEX_REGEX,
  MAX_CODE_NUMBER,
  SYNTHETIC_PES_THRESHOLD,
  formatInstitutionalCode,
  institutionalCodeClaimId,
  parseCodeNumber,
  planInstitutionalCodeAttribution,
  applyDevManifest
};
