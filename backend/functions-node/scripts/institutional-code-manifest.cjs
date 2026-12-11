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
const { Firestore } = require(path.join(__dirname, '../node_modules/@google-cloud/firestore'));
const { OAuth2Client } = require(path.join(__dirname, '../node_modules/google-auth-library'));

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
      const needsClaim = !claim || claim.idPessoa !== id || claim.active !== true;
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
      if (owners && ([...owners].some(o => o !== id))) {
        baseEntry.conflicts.push('CODE_ALREADY_OWNED');
        conflicts.push({ idPessoa: id, reasons: baseEntry.conflicts });
      }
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

async function applyDevManifest(db, projectId, manifest) {
  if (projectId !== 'geapa-convergencia-dev') {
    throw new Error('PROD_WRITE_FORBIDDEN_IN_CAMPAIGN: --apply is allowed ONLY on geapa-convergencia-dev');
  }
  if (manifest.conflicts.length > 0) {
    throw new Error('MANIFEST_HAS_CONFLICTS:' + JSON.stringify(manifest.conflicts.slice(0, 5)));
  }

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
      const idRef = db.doc('memberIdentities/' + id);
      const headRef = db.doc('memberAggregateHeads/' + id);
      const profRef = db.doc('memberPortalProfiles/' + id);
      const statusRef = db.doc('memberStatusViews/' + id);
      const claimRef = db.doc('memberIdentifierClaims/' + claimHash);

      const [idSnap, headSnap, profSnap, statusSnap, claimSnap] = await Promise.all([
        tx.get(idRef),
        tx.get(headRef),
        tx.get(profRef),
        tx.get(statusRef),
        tx.get(claimRef)
      ]);

      if (!idSnap.exists) throw new Error('IDENTITY_MISSING:' + id);
      const curId = idSnap.data();
      if (curId.technicalAccount === true) throw new Error('TECHNICAL_ACCOUNT_EXCLUDED:' + id);
      if (claimSnap.exists && claimSnap.data().idPessoa !== id) {
        throw new Error('CLAIM_COLLISION:' + code + ':' + id);
      }

      if (curId.institutionalCode === code && claimSnap.exists && claimSnap.data().idPessoa === id && claimSnap.data().active === true) {
        return 'NOOP';
      }
      if (curId.institutionalCode && curId.institutionalCode !== code) {
        throw new Error('CODE_ALREADY_SET_DIFFERENT:' + id + ':' + curId.institutionalCode);
      }

      if (!claimSnap.exists || claimSnap.data().active !== true) {
        tx.set(claimRef, { idPessoa: id, identifierId: id, active: true });
      }
      if (curId.institutionalCode === code) {
        return 'CLAIM_SYNCED';
      }

      if (entry.expectedRevision !== null && curId.revision !== entry.expectedRevision) {
        throw new Error('IDENTITY_REVISION_CONFLICT:' + id);
      }
      const curHead = headSnap.exists ? headSnap.data() : null;
      if (curHead && entry.headRevision !== null && curHead.revision !== entry.headRevision) {
        throw new Error('HEAD_REVISION_CONFLICT:' + id);
      }

      const nextIdRev = (Number.isSafeInteger(curId.revision) ? curId.revision : 0) + 1;
      tx.set(idRef, { ...curId, revision: nextIdRev, institutionalCode: code });

      const nextHeadRev = curHead ? curHead.revision + 1 : null;
      if (curHead) {
        tx.set(headRef, { ...curHead, revision: nextHeadRev });
      }
      if (profSnap.exists) {
        const curProf = profSnap.data();
        tx.set(profRef, {
          ...curProf,
          institutionalCode: code,
          ...(nextHeadRev !== null ? { sourceRevision: nextHeadRev } : {})
        });
      }
      if (statusSnap.exists) {
        const curStatus = statusSnap.data();
        tx.set(statusRef, {
          ...curStatus,
          institutionalCode: code,
          ...(nextHeadRev !== null ? { sourceRevision: nextHeadRev } : {})
        });
      }
      return 'APPLIED';
    });

    if (outcome === 'APPLIED') applied++;
    else if (outcome === 'CLAIM_SYNCED') claimsSynced++;
    else skipped++;
  }

  const counterUpdate = await db.runTransaction(async tx => {
    const ref = db.doc('memberInstitutionalCodeCounters/current');
    const snap = await tx.get(ref);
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
    tx.set(ref, nextDoc);
    return nextDoc;
  });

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
