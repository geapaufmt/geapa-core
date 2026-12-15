#!/usr/bin/env node
'use strict';
/**
 * Canonical Idempotent CAS Historical Cadastral Regularization Planner & Applier.
 *
 * Supports `geapa-historical-regularization-manifest-v1` manifests:
 *  - PHONE_E164
 *  - COURSE_RGA
 *  - ENTRY_SEMESTER
 *  - BIRTHPLACE_IBGE
 *  - LATTES_URL
 *  - ACADEMIC_HISTORY
 *
 * Guarantees:
 *  - Dry-run is the default mode (ZERO Firestore writes).
 *  - Batched Firestore preloading (<=180 docs/call) and 64-round safety ceiling.
 *  - Per-record CAS check (`expectedProfileRevision` & canonical `memberPrivateProfiles.revision`).
 *  - Never overwrites post-migration titular values or confirmed phones (`CONFIRMED`).
 *  - Idempotent on replay (`ALREADY_CONSISTENT` / `noop`).
 *  - Writes through canonical Core domain contracts (`f4MemberProfileContract_`,
 *    `f4MemberPortalViews_`, `f4MemberReadViews_`) + bumps `portalReaderResourceFences/members_operations`
 *    and records strictly PII-free resumable `memberAudit`.
 *  - Refuses PROD (`portal-geapa`) `--apply` without explicit authorization flags and SHA-256 parity.
 */
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const cp = require('node:child_process');
const { Firestore, Timestamp } = require(path.join(__dirname, '../node_modules/@google-cloud/firestore'));
const { OAuth2Client } = require(path.join(__dirname, '../node_modules/google-auth-library'));
const { createDomain } = require('../src/domain.cjs');
const { encode: encodeFirestoreValue } = require('../src/firestore.cjs');
const { APPROVAL_REF_REGEX, SHA256_HEX_REGEX, resolveEnvironmentTarget } = require('./institutional-code-manifest.cjs');

const MANIFEST_SCHEMA = 'geapa-historical-regularization-manifest-v1';
const SUPPORTED_KINDS = new Set([
  'PHONE_E164',
  'COURSE_RGA',
  'ENTRY_SEMESTER',
  'BIRTHPLACE_IBGE',
  'LATTES_URL',
  'ACADEMIC_HISTORY',
  'CONSOLIDATED_MULTI_FIELD'
]);
const FIELD_KINDS = new Set([
  'PHONE_E164',
  'COURSE_RGA',
  'ENTRY_SEMESTER',
  'BIRTHPLACE_IBGE',
  'LATTES_URL',
  'ACADEMIC_HISTORY'
]);
const ALLOWED_PATCH_KEYS = new Set([
  'phone',
  'phoneConfirmationStatus',
  'courseId',
  'entrySemester',
  'entrySemesterSource',
  'birthplace',
  'countryCode',
  'stateCode',
  'city',
  'municipalityCode',
  'birthCity',
  'lattes',
  'academicHistory'
]);
const BATCH_CHUNK_SIZE = 180;
const MAX_BATCH_ROUNDS = 64;

function canonicalizeValue(v) {
  if (Array.isArray(v)) return v.map(canonicalizeValue);
  if (v && typeof v === 'object') {
    return Object.fromEntries(
      Object.keys(v)
        .sort()
        .filter(k => v[k] !== undefined)
        .map(k => [k, canonicalizeValue(v[k])])
    );
  }
  return v;
}

function computeCadastralManifestDigest(manifest) {
  if (!manifest || typeof manifest !== 'object') {
    throw new Error('CADASTRAL_MANIFEST_INVALID');
  }
  const core = canonicalizeValue({
    schemaVersion: manifest.schemaVersion,
    kind: manifest.kind,
    records: Array.isArray(manifest.records) ? manifest.records : []
  });
  return crypto.createHash('sha256').update(JSON.stringify(core)).digest('hex');
}

function validatePatchObject(patch, errorSuffix) {
  if (typeof patch !== 'object' || Array.isArray(patch)) {
    throw new Error('CADASTRAL_MANIFEST_PATCH_INVALID:' + errorSuffix);
  }
  for (const k of Object.keys(patch)) {
    if (!ALLOWED_PATCH_KEYS.has(k)) {
      throw new Error('CADASTRAL_MANIFEST_PATCH_FIELD_FORBIDDEN:' + k);
    }
  }
  if (patch.phoneConfirmationStatus && patch.phoneConfirmationStatus !== 'HISTORICAL_UNCONFIRMED') {
    throw new Error('CADASTRAL_MANIFEST_CONFIRMED_PHONE_FORBIDDEN:' + errorSuffix);
  }
}

function validateManifestContract(manifest) {
  if (!manifest || manifest.schemaVersion !== MANIFEST_SCHEMA || !SUPPORTED_KINDS.has(manifest.kind)) {
    throw new Error('CADASTRAL_MANIFEST_SCHEMA_INVALID');
  }
  if (!Array.isArray(manifest.records)) {
    throw new Error('CADASTRAL_MANIFEST_RECORDS_INVALID');
  }
  const seen = new Set();
  for (const rec of manifest.records) {
    if (!rec || typeof rec.personId !== 'string' || !/^[A-Za-z0-9_-]{1,48}$/.test(rec.personId)) {
      throw new Error('CADASTRAL_MANIFEST_PERSON_INVALID');
    }
    if (seen.has(rec.personId)) throw new Error('CADASTRAL_MANIFEST_DUPLICATE_PERSON:' + rec.personId);
    seen.add(rec.personId);
    if (manifest.kind === 'CONSOLIDATED_MULTI_FIELD') {
      if (!Array.isArray(rec.fields)) {
        throw new Error('CADASTRAL_MANIFEST_FIELDS_INVALID:' + rec.personId);
      }
      const seenKinds = new Set();
      for (const f of rec.fields) {
        if (!f || !FIELD_KINDS.has(f.kind)) {
          throw new Error('CADASTRAL_MANIFEST_FIELD_KIND_INVALID:' + rec.personId);
        }
        if (seenKinds.has(f.kind)) {
          throw new Error('CADASTRAL_MANIFEST_DUPLICATE_FIELD_KIND:' + rec.personId + ':' + f.kind);
        }
        seenKinds.add(f.kind);
        if (f.proposedPatch !== undefined && f.proposedPatch !== null) {
          validatePatchObject(f.proposedPatch, rec.personId + ':' + f.kind);
        }
      }
    } else if (rec.proposedPatch !== undefined && rec.proposedPatch !== null) {
      validatePatchObject(rec.proposedPatch, rec.personId);
    }
  }
}

function normalizeText(v) {
  return typeof v === 'string' ? v.trim() : '';
}

function hasFieldValue(obj, key) {
  if (!obj || !Object.hasOwn(obj, key)) return false;
  const val = obj[key];
  if (val === null || val === undefined) return false;
  if (typeof val === 'string') return val.trim().length > 0;
  if (typeof val === 'object') return Object.keys(val).length > 0;
  return true;
}

function valuesEqual(a, b) {
  return JSON.stringify(canonicalizeValue(a ?? null)) === JSON.stringify(canonicalizeValue(b ?? null));
}

function isEligibleClassification(kind, classification, proposedPatch) {
  if (!proposedPatch || !Object.keys(proposedPatch).length) return false;
  if (classification === 'RECOVERABLE') return true;
  if (
    kind === 'PHONE_E164' &&
    classification === 'REQUIRES_CONFIRMATION' &&
    normalizeText(proposedPatch.phone) &&
    proposedPatch.phoneConfirmationStatus === 'HISTORICAL_UNCONFIRMED'
  ) {
    return true;
  }
  return false;
}

function birthplaceMatches(a, b) {
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
  const keys = ['countryCode', 'stateCode', 'municipalityCode', 'municipalityName', 'city', 'stateName', 'subdivisionName', 'isCustom'];
  const norm = (v) => (v === undefined ? null : v);
  for (const k of keys) {
    if (k in b && b[k] !== undefined && norm(a[k]) !== norm(b[k])) return false;
  }
  return true;
}

function evaluateConsolidatedRecord(rec, currentPriv, replayOpts = {}) {
  const fields = Array.isArray(rec.fields) ? rec.fields : [];
  if (!fields.length) {
    return { action: 'SKIP_INELIGIBLE', reason: 'EMPTY_FIELDS', patch: {}, appliedKinds: [], skippedSubFields: [] };
  }
  if (!currentPriv) {
    return { action: 'SKIP_MISSING_PROFILE', reason: 'PROFILE_NOT_FOUND', patch: {}, appliedKinds: [], skippedSubFields: [] };
  }
  if (!Number.isSafeInteger(rec.expectedProfileRevision) || rec.expectedProfileRevision < 0) {
    return {
      action: 'CAS_REVISION_CONFLICT',
      reason: 'EXPECTED_REVISION_REQUIRED',
      actualRevision: currentPriv.revision,
      patch: {},
      appliedKinds: [],
      skippedSubFields: []
    };
  }
  const hasPrevApply = replayOpts.previouslyApplied === true;
  const casMatchesExact = !Number.isSafeInteger(currentPriv.revision) || currentPriv.revision === rec.expectedProfileRevision;
  const casMatchesPostReplay = hasPrevApply && Number.isSafeInteger(currentPriv.revision) && currentPriv.revision === rec.expectedProfileRevision + 1;
  if (!casMatchesExact && !casMatchesPostReplay) {
    return {
      action: 'CAS_REVISION_CONFLICT',
      reason: 'REVISION_MISMATCH',
      expectedRevision: rec.expectedProfileRevision,
      actualRevision: currentPriv.revision,
      patch: {},
      appliedKinds: [],
      skippedSubFields: []
    };
  }

  const mergedPatch = {};
  const appliedKinds = [];
  const skippedSubFields = [];
  let alreadyConsistentCount = 0;
  let preservedCount = 0;
  const evalRevision = casMatchesPostReplay ? rec.expectedProfileRevision + 1 : rec.expectedProfileRevision;

  for (const f of fields) {
    const subDecision = evaluateRecordAction(
      f.kind,
      { ...rec, classification: f.classification, proposedPatch: f.proposedPatch, expectedProfileRevision: evalRevision },
      currentPriv,
      { previouslyApplied: false }
    );
    if (subDecision.action === 'APPLY') {
      if (casMatchesPostReplay) {
        return {
          action: 'CAS_REVISION_CONFLICT',
          reason: 'REVISION_MISMATCH',
          expectedRevision: rec.expectedProfileRevision,
          actualRevision: currentPriv.revision,
          patch: {},
          appliedKinds: [],
          skippedSubFields: []
        };
      }
      Object.assign(mergedPatch, subDecision.patch);
      appliedKinds.push(f.kind);
    } else if (subDecision.action === 'ALREADY_CONSISTENT') {
      alreadyConsistentCount++;
      skippedSubFields.push({ kind: f.kind, action: subDecision.action, reason: subDecision.reason });
    } else {
      if (subDecision.action === 'SKIP_TITULAR_PRESERVED') preservedCount++;
      skippedSubFields.push({ kind: f.kind, action: subDecision.action, reason: subDecision.reason });
    }
  }

  if (appliedKinds.length > 0) {
    if (!casMatchesExact) {
      return {
        action: 'CAS_REVISION_CONFLICT',
        reason: 'REVISION_MISMATCH',
        expectedRevision: rec.expectedProfileRevision,
        actualRevision: currentPriv.revision,
        patch: {},
        appliedKinds: [],
        skippedSubFields: []
      };
    }
    return { action: 'APPLY', reason: 'CONSOLIDATED_FIELDS_ELIGIBLE', patch: mergedPatch, appliedKinds, skippedSubFields };
  }
  if (alreadyConsistentCount > 0 && preservedCount === 0) {
    return { action: 'ALREADY_CONSISTENT', reason: 'IDEMPOTENT_REPLAY', patch: {}, appliedKinds: [], skippedSubFields };
  }
  if (preservedCount > 0) {
    return { action: 'SKIP_TITULAR_PRESERVED', reason: 'TITULAR_FIELDS_PRESERVED', patch: {}, appliedKinds: [], skippedSubFields };
  }
  return { action: 'SKIP_INELIGIBLE', reason: 'NO_ELIGIBLE_SUBFIELDS', patch: {}, appliedKinds: [], skippedSubFields };
}

function evaluateRecordAction(kind, rec, currentPriv, replayOpts = {}) {
  if (kind === 'CONSOLIDATED_MULTI_FIELD') {
    return evaluateConsolidatedRecord(rec, currentPriv, replayOpts);
  }
  const proposed = rec.proposedPatch || {};
  if (!isEligibleClassification(kind, rec.classification, proposed)) {
    return { action: 'SKIP_INELIGIBLE', reason: rec.classification || 'NOT_RECOVERABLE', patch: {} };
  }
  if (!currentPriv) {
    return { action: 'SKIP_MISSING_PROFILE', reason: 'PROFILE_NOT_FOUND', patch: {} };
  }
  if (!Number.isSafeInteger(rec.expectedProfileRevision) || rec.expectedProfileRevision < 0) {
    return {
      action: 'CAS_REVISION_CONFLICT',
      reason: 'EXPECTED_REVISION_REQUIRED',
      actualRevision: currentPriv.revision,
      patch: {}
    };
  }
  const hasPrevApply = replayOpts.previouslyApplied === true;
  const casMatchesExact = !Number.isSafeInteger(currentPriv.revision) || currentPriv.revision === rec.expectedProfileRevision;
  const casMatchesPostReplay = hasPrevApply && Number.isSafeInteger(currentPriv.revision) && currentPriv.revision === rec.expectedProfileRevision + 1;
  if (!casMatchesExact && !casMatchesPostReplay) {
    return {
      action: 'CAS_REVISION_CONFLICT',
      reason: 'REVISION_MISMATCH',
      expectedRevision: rec.expectedProfileRevision,
      actualRevision: currentPriv.revision,
      patch: {}
    };
  }

  // Titular preservation & idempotency check
  const patchToApply = {};
  if (kind === 'PHONE_E164') {
    const existingPhone = normalizeText(currentPriv.phone);
    const existingStatus = normalizeText(currentPriv.phoneConfirmationStatus);
    const targetPhone = normalizeText(proposed.phone);
    if (!targetPhone) return { action: 'SKIP_INELIGIBLE', reason: 'EMPTY_PHONE', patch: {} };
    if (existingPhone && existingPhone !== targetPhone) {
      return { action: 'SKIP_TITULAR_PRESERVED', reason: 'TITULAR_PHONE_PRESENT', patch: {} };
    }
    if (existingPhone === targetPhone && existingStatus === 'CONFIRMED') {
      return { action: 'ALREADY_CONSISTENT', reason: 'PHONE_CONFIRMED_BY_TITULAR', patch: {} };
    }
    if (existingPhone === targetPhone && existingStatus === (proposed.phoneConfirmationStatus || 'HISTORICAL_UNCONFIRMED')) {
      return { action: 'ALREADY_CONSISTENT', reason: 'IDEMPOTENT_REPLAY', patch: {} };
    }
    if (!casMatchesExact) {
      return { action: 'CAS_REVISION_CONFLICT', reason: 'REVISION_MISMATCH', expectedRevision: rec.expectedProfileRevision, actualRevision: currentPriv.revision, patch: {} };
    }
    patchToApply.phone = targetPhone;
    patchToApply.phoneConfirmationStatus = proposed.phoneConfirmationStatus || 'HISTORICAL_UNCONFIRMED';
  } else if (kind === 'COURSE_RGA') {
    const existingCourse = normalizeText(currentPriv.courseId);
    const targetCourse = normalizeText(proposed.courseId);
    if (!targetCourse) return { action: 'SKIP_INELIGIBLE', reason: 'EMPTY_COURSE', patch: {} };
    if (existingCourse === targetCourse) return { action: 'ALREADY_CONSISTENT', reason: 'IDEMPOTENT_REPLAY', patch: {} };
    if (existingCourse && existingCourse !== targetCourse) {
      return { action: 'SKIP_TITULAR_PRESERVED', reason: 'TITULAR_COURSE_PRESENT', patch: {} };
    }
    if (!casMatchesExact) {
      return { action: 'CAS_REVISION_CONFLICT', reason: 'REVISION_MISMATCH', expectedRevision: rec.expectedProfileRevision, actualRevision: currentPriv.revision, patch: {} };
    }
    patchToApply.courseId = targetCourse;
  } else if (kind === 'ENTRY_SEMESTER') {
    const existingSem = normalizeText(currentPriv.entrySemester);
    const targetSem = normalizeText(proposed.entrySemester);
    if (!targetSem) return { action: 'SKIP_INELIGIBLE', reason: 'EMPTY_ENTRY_SEMESTER', patch: {} };
    if (existingSem === targetSem) return { action: 'ALREADY_CONSISTENT', reason: 'IDEMPOTENT_REPLAY', patch: {} };
    if (existingSem && existingSem !== targetSem) {
      return { action: 'SKIP_TITULAR_PRESERVED', reason: 'TITULAR_ENTRY_SEMESTER_PRESENT', patch: {} };
    }
    if (!casMatchesExact) {
      return { action: 'CAS_REVISION_CONFLICT', reason: 'REVISION_MISMATCH', expectedRevision: rec.expectedProfileRevision, actualRevision: currentPriv.revision, patch: {} };
    }
    patchToApply.entrySemester = targetSem;
    if (proposed.entrySemesterSource) patchToApply.entrySemesterSource = proposed.entrySemesterSource;
  } else if (kind === 'BIRTHPLACE_IBGE') {
    if (Array.isArray(currentPriv.declinedComplementary) && currentPriv.declinedComplementary.includes('birthplace')) {
      return { action: 'SKIP_TITULAR_PRESERVED', reason: 'TITULAR_DECLINED_BIRTHPLACE', patch: {} };
    }
    if (hasFieldValue(currentPriv, 'birthplace')) {
      if (valuesEqual(currentPriv.birthplace, proposed.birthplace) || birthplaceMatches(currentPriv.birthplace, proposed.birthplace)) {
        return { action: 'ALREADY_CONSISTENT', reason: 'IDEMPOTENT_REPLAY', patch: {} };
      }
      return { action: 'SKIP_TITULAR_PRESERVED', reason: 'TITULAR_BIRTHPLACE_PRESENT', patch: {} };
    }
    const existingCity = normalizeText(currentPriv.city);
    const existingBirthCity = normalizeText(currentPriv.birthCity);
    const targetCity = normalizeText(proposed.birthplace?.municipalityName || proposed.city || proposed.birthCity);
    if (existingBirthCity && targetCity && existingBirthCity.toLowerCase() !== targetCity.toLowerCase()) {
      return { action: 'SKIP_TITULAR_PRESERVED', reason: 'TITULAR_BIRTH_CITY_PRESENT', patch: {} };
    }
    if (existingCity && targetCity && existingCity.toLowerCase() !== targetCity.toLowerCase()) {
      return { action: 'SKIP_TITULAR_PRESERVED', reason: 'TITULAR_CITY_PRESENT', patch: {} };
    }
    const flatKeys = ['countryCode', 'stateCode', 'city', 'municipalityCode', 'birthCity'];
    if (proposed.birthplace) {
      patchToApply.birthplace = proposed.birthplace;
    } else {
      const providedFlat = flatKeys.filter(k => hasFieldValue(proposed, k));
      if (providedFlat.length && providedFlat.every(k => normalizeText(String(currentPriv[k] ?? '')) === normalizeText(String(proposed[k])))) {
        return { action: 'ALREADY_CONSISTENT', reason: 'IDEMPOTENT_REPLAY', patch: {} };
      }
      for (const k of flatKeys) {
        if (hasFieldValue(proposed, k)) patchToApply[k] = proposed[k];
      }
    }
    if (!casMatchesExact) {
      return { action: 'CAS_REVISION_CONFLICT', reason: 'REVISION_MISMATCH', expectedRevision: rec.expectedProfileRevision, actualRevision: currentPriv.revision, patch: {} };
    }
    if (!Object.keys(patchToApply).length) {
      return { action: 'SKIP_INELIGIBLE', reason: 'EMPTY_BIRTHPLACE_PATCH', patch: {} };
    }
  } else if (kind === 'LATTES_URL') {
    const existingLattes = normalizeText(currentPriv.lattes);
    const targetLattes = normalizeText(proposed.lattes);
    if (!targetLattes) return { action: 'SKIP_INELIGIBLE', reason: 'EMPTY_LATTES', patch: {} };
    if (existingLattes === targetLattes) return { action: 'ALREADY_CONSISTENT', reason: 'IDEMPOTENT_REPLAY', patch: {} };
    if (existingLattes && existingLattes !== targetLattes) {
      return { action: 'SKIP_TITULAR_PRESERVED', reason: 'TITULAR_LATTES_PRESENT', patch: {} };
    }
    if (!casMatchesExact) {
      return { action: 'CAS_REVISION_CONFLICT', reason: 'REVISION_MISMATCH', expectedRevision: rec.expectedProfileRevision, actualRevision: currentPriv.revision, patch: {} };
    }
    patchToApply.lattes = targetLattes;
  } else if (kind === 'ACADEMIC_HISTORY') {
    const existingHist = normalizeText(currentPriv.academicHistory);
    const targetHist = normalizeText(proposed.academicHistory);
    if (!targetHist) return { action: 'SKIP_INELIGIBLE', reason: 'EMPTY_ACADEMIC_HISTORY', patch: {} };
    if (existingHist === targetHist) return { action: 'ALREADY_CONSISTENT', reason: 'IDEMPOTENT_REPLAY', patch: {} };
    if (existingHist && existingHist !== targetHist) {
      return { action: 'SKIP_TITULAR_PRESERVED', reason: 'TITULAR_ACADEMIC_HISTORY_PRESENT', patch: {} };
    }
    if (!casMatchesExact) {
      return { action: 'CAS_REVISION_CONFLICT', reason: 'REVISION_MISMATCH', expectedRevision: rec.expectedProfileRevision, actualRevision: currentPriv.revision, patch: {} };
    }
    patchToApply.academicHistory = targetHist;
  }

  return { action: 'APPLY', reason: rec.classification, patch: patchToApply };
}

function validateApplyOptions(projectId, options = {}) {
  const env = resolveEnvironmentTarget(projectId);
  if (!options.approvedManifest) {
    throw new Error('CADASTRAL_APPLY_REQUIRES_MANIFEST');
  }
  validateManifestContract(options.approvedManifest);
  const actualDigest = computeCadastralManifestDigest(options.approvedManifest);
  if (env.environment === 'PROD') {
    if (options.authorizeProd !== true || options.confirmEnvironment !== 'PROD') {
      throw new Error('PROD_CADASTRAL_APPLY_BLOCKED_MISSING_AUTHORIZATION');
    }
    if (!APPROVAL_REF_REGEX.test(String(options.approvalRef || ''))) {
      throw new Error('PROD_CADASTRAL_APPLY_REQUIRES_APPROVAL_REF');
    }
    if (
      !SHA256_HEX_REGEX.test(String(options.approvedManifestSha256 || '')) ||
      options.approvedManifestSha256 !== actualDigest
    ) {
      throw new Error('PROD_CADASTRAL_APPLY_MANIFEST_DIGEST_MISMATCH');
    }
  } else if (options.approvedManifestSha256 && options.approvedManifestSha256 !== actualDigest) {
    throw new Error('DEV_CADASTRAL_APPLY_MANIFEST_DIGEST_MISMATCH');
  }
  return { env, manifestDigest: actualDigest };
}

async function preloadDocsBatched(db, paths) {
  const cache = new Map();
  const unique = [...new Set(paths.filter(Boolean))];
  for (let i = 0, round = 0; i < unique.length; i += BATCH_CHUNK_SIZE, round++) {
    if (round >= MAX_BATCH_ROUNDS) throw new Error('PRELOAD_SAFETY_CEILING_EXCEEDED');
    const slice = unique.slice(i, i + BATCH_CHUNK_SIZE);
    const snaps = await db.getAll(...slice.map(p => db.doc(p)));
    slice.forEach((p, idx) => {
      const snap = snaps[idx];
      cache.set(p, snap?.exists ? snap.data() : null);
    });
  }
  return cache;
}

function decodeDoc(encoded, TsCtor) {
  const rec = value => {
    if (!value || typeof value !== 'object') return value;
    if (Object.hasOwn(value, 'nullValue')) return null;
    if (Object.hasOwn(value, 'booleanValue')) return value.booleanValue;
    if (Object.hasOwn(value, 'integerValue')) return Number(value.integerValue);
    if (Object.hasOwn(value, 'doubleValue')) return Number(value.doubleValue);
    if (Object.hasOwn(value, 'stringValue')) return value.stringValue;
    if (Object.hasOwn(value, 'timestampValue')) {
      const ms = Date.parse(value.timestampValue);
      const sec = Math.floor(ms / 1000);
      return new TsCtor(sec, (ms - sec * 1000) * 1e6);
    }
    if (Object.hasOwn(value, 'arrayValue')) return (value.arrayValue.values || []).map(rec);
    if (Object.hasOwn(value, 'mapValue')) {
      const out = {};
      for (const [k, v] of Object.entries(value.mapValue.fields || {})) out[k] = rec(v);
      return out;
    }
    return value;
  };
  return rec(encoded);
}

function buildRecordWritesInDomain(docsMap, personId, patch, now, environment) {
  const reads = new Map(docsMap);
  const domain = createDomain(raw => {
    const req = JSON.parse(raw);
    if (req.kind === 'get') {
      const val = reads.get(req.path);
      return JSON.stringify(val ? encodeFirestoreValue(val) : null);
    }
    if (req.kind === 'getAll') {
      return JSON.stringify(req.paths.map(p => (reads.get(p) ? encodeFirestoreValue(reads.get(p)) : null)));
    }
    if (req.kind === 'inspect') {
      return JSON.stringify({
        environment: environment.environment,
        projectId: environment.projectId,
        database: '(default)',
        readSet: []
      });
    }
    return 'null';
  });

  const payload = { personId, patch, now };
  return JSON.parse(
    domain.run(
      `(arg) => {
        const P = f4MemberProfileContract_();
        const C = f4Core_();
        const F = f4Firestore_();
        const get = p => nodeTx.get(p).data();
        const privPath = 'memberPrivateProfiles/' + arg.personId;
        const headPath = 'memberAggregateHeads/' + arg.personId;
        const rawPriv = get(privPath);
        const head = get(headPath);
        C.need(head && head.id === arg.personId && head.kind === 'PERSON', 'RECONCILIATION_REQUIRED');
        const control = f4MemberAuthority_().validate(get('memberAuthorityControl/MEMBERS'));
        const model = f4MemberModel_(true, control);
        const oldPriv = model.validate('memberPrivateProfiles', rawPriv);
        const today = Utilities.formatDate(new Date(arg.now), 'America/Cuiaba', 'yyyy-MM-dd');
        const sanitized = P.patch(arg.patch, false, today);
        if (Object.hasOwn(sanitized, 'birthplace') && typeof f4MemberGeo_ === 'function') {
          Object.assign(sanitized, f4MemberGeo_().syncFlatFields(sanitized.birthplace));
        }
        const nextPriv = P.validate({ ...oldPriv, ...sanitized, schemaVersion: 'm1-memberPrivateProfiles-v2', revision: oldPriv.revision + 1 });
        const ident = get('memberIdentities/' + arg.personId);
        C.need(ident && ident.idPessoa === arg.personId, 'UNRESOLVED_DEPENDENCY');
        const aggDocs = {};
        for (const p of head.paths) {
          aggDocs[p] = p === privPath ? nextPriv : get(p);
        }
        const repo = f4MemberRepository_(control);
        const dep = repo.planningHelpers().dependencies(aggDocs, get);
        const m13 = model.derive(aggDocs, arg.personId, head.revision, arg.now);
        const writes = {};
        writes[privPath] = F.encode(nextPriv);
        if (m13?.state) {
          m13.state.technicalAccount = ident.technicalAccount === true;
          writes['memberCurrentStates/' + arg.personId] = F.encode(m13.state);
          const accessStatusPath = 'portalAccessStatus/' + arg.personId + '/state/current';
          if (get(accessStatusPath)) {
            writes[accessStatusPath] = F.encode({
              schemaVersion: 'portal-access-status-v1',
              status: m13.state.blocked ? 'REVOKED' : m13.state.state === 'EGRESSO' ? 'EGRESS' : 'ACTIVE',
              updatedAt: m13.state.asOf,
              validUntil: m13.state.validUntil
            });
          }
        }
        return { writes, newProfileRevision: nextPriv.revision, patchedKeys: Object.keys(sanitized), hasDep: Boolean(dep) };
      }`,
      payload
    )
  );
}

function computeCadastralAuditId(projectId, manifestKind, approvalRef, manifestDigest) {
  return crypto
    .createHash('sha256')
    .update(JSON.stringify({
      kind: 'CADASTRAL_REGULARIZATION_APPLY',
      manifestKind,
      projectId,
      approvalRef: approvalRef || 'DEV_RUN',
      manifestDigest
    }))
    .digest('hex')
    .slice(0, 32);
}

async function planCadastralDryRun(db, manifest, options = {}) {
  validateManifestContract(manifest);
  const manifestDigest = computeCadastralManifestDigest(manifest);
  let priorAppliedSet = new Set(Array.isArray(options.previouslyAppliedPersonIds) ? options.previouslyAppliedPersonIds : []);
  let auditIdChecked = null;
  if (!priorAppliedSet.size && options.projectId) {
    auditIdChecked = computeCadastralAuditId(options.projectId, manifest.kind, options.approvalRef, manifestDigest);
    const auditSnap = await db.doc('memberAudit/' + auditIdChecked).get();
    if (auditSnap?.exists) {
      const auditData = auditSnap.data();
      if (Array.isArray(auditData?.appliedPersonIds)) {
        priorAppliedSet = new Set(auditData.appliedPersonIds);
      }
    }
  }
  const paths = [];
  for (const r of manifest.records) {
    paths.push('memberPrivateProfiles/' + r.personId);
    paths.push('memberAggregateHeads/' + r.personId);
  }
  const cache = options.preloadedCache || (await preloadDocsBatched(db, paths));
  const counts = {
    total: manifest.records.length,
    apply: 0,
    alreadyConsistent: 0,
    skipTitularPreserved: 0,
    skipIneligible: 0,
    skipMissingProfile: 0,
    casConflict: 0
  };
  const appliedFieldCounts = {};
  const items = [];
  for (const rec of manifest.records) {
    const currentPriv = cache.get('memberPrivateProfiles/' + rec.personId) || null;
    const decision = evaluateRecordAction(manifest.kind, rec, currentPriv, { previouslyApplied: priorAppliedSet.has(rec.personId) });
    if (decision.action === 'APPLY') {
      counts.apply++;
      for (const fk of (decision.appliedKinds || [manifest.kind])) {
        appliedFieldCounts[fk] = (appliedFieldCounts[fk] || 0) + 1;
      }
    } else if (decision.action === 'ALREADY_CONSISTENT') counts.alreadyConsistent++;
    else if (decision.action === 'SKIP_TITULAR_PRESERVED') counts.skipTitularPreserved++;
    else if (decision.action === 'SKIP_MISSING_PROFILE') counts.skipMissingProfile++;
    else if (decision.action === 'CAS_REVISION_CONFLICT') counts.casConflict++;
    else counts.skipIneligible++;
    items.push({
      personId: rec.personId,
      institutionalCode: rec.institutionalCode || null,
      state: rec.state || null,
      action: decision.action,
      reason: decision.reason,
      patchedKeys: Object.keys(decision.patch),
      ...(decision.appliedKinds ? { appliedKinds: decision.appliedKinds } : {})
    });
  }
  return {
    schemaVersion: 'geapa-cadastral-dry-run-v1',
    kind: manifest.kind,
    manifestDigestSha256: manifestDigest,
    ...(auditIdChecked ? { auditIdChecked, previouslyAppliedCount: priorAppliedSet.size } : {}),
    counts,
    ...(manifest.kind === 'CONSOLIDATED_MULTI_FIELD' ? { appliedFieldCounts } : {}),
    items
  };
}

async function applyCadastralRegularization(db, projectId, options = {}) {
  const { env, manifestDigest } = validateApplyOptions(projectId, options);
  const manifest = options.approvedManifest;
  const now = Number.isSafeInteger(options.now) ? options.now : Date.now();
  const TsCtor = options.Timestamp || Timestamp;
  const sNow = Math.floor(now / 1000);
  const stampNow = new TsCtor(sNow, (now - sNow * 1000) * 1e6);

  const auditId = computeCadastralAuditId(projectId, manifest.kind, options.approvalRef, manifestDigest);

  const initialPriorApplied = await db.runTransaction(async tx => {
    const [authSnap, auditSnap] = await Promise.all([
      tx.get(db.doc('memberAuthorityControl/MEMBERS')),
      tx.get(db.doc('memberAudit/' + auditId))
    ]);
    const ctl = authSnap.exists ? authSnap.data() : null;
    if (!ctl || ctl.mode !== 'CANONICAL' || ctl.activeWriterVersion !== 'M13') {
      throw new Error('M13_AUTHORITY_DENIED');
    }
    const oldAudit = auditSnap?.exists ? auditSnap.data() : null;
    const prevIds = Array.isArray(oldAudit?.appliedPersonIds) ? oldAudit.appliedPersonIds : [];
    const prevFieldCounts = (oldAudit?.appliedFieldCounts && typeof oldAudit.appliedFieldCounts === 'object') ? oldAudit.appliedFieldCounts : {};
    tx.set(db.doc('memberAudit/' + auditId), {
      schemaVersion: 'member-cadastral-regularization-audit-v1',
      kind: 'CADASTRAL_REGULARIZATION_APPLY',
      manifestKind: manifest.kind,
      status: 'IN_PROGRESS',
      projectId,
      environment: env.environment,
      approvalRef: options.approvalRef || null,
      manifestDigestSha256: manifestDigest,
      applied: oldAudit?.applied || 0,
      noop: oldAudit?.noop || 0,
      conflicts: oldAudit?.conflicts || 0,
      skippedPreserved: oldAudit?.skippedPreserved || 0,
      appliedFieldCounts: { ...prevFieldCounts },
      appliedPersonIds: prevIds,
      startedAt: oldAudit?.startedAt || stampNow,
      updatedAt: stampNow
    });
    return prevIds;
  });

  const priorAppliedSet = new Set(initialPriorApplied);
  let applied = 0, noop = 0, conflicts = 0, skippedPreserved = 0;
  const appliedPersonIds = [];
  const appliedFieldCounts = {};
  for (const rec of manifest.records) {
    const candidate = await db.runTransaction(async tx => {
      const privRef = db.doc('memberPrivateProfiles/' + rec.personId);
      const headRef = db.doc('memberAggregateHeads/' + rec.personId);
      const [privSnap, headSnap] = await Promise.all([tx.get(privRef), tx.get(headRef)]);
      const priv = privSnap?.exists ? privSnap.data() : null;
      const head = headSnap?.exists ? headSnap.data() : null;
      const decision = evaluateRecordAction(manifest.kind, rec, priv, { previouslyApplied: priorAppliedSet.has(rec.personId) });
      if (decision.action !== 'APPLY') return decision;
      if (!head || !Array.isArray(head.paths)) return { action: 'SKIP_MISSING_PROFILE', reason: 'MISSING_HEAD', patch: {} };

      const fnPaths = head.paths.filter(p => p.startsWith('memberFunctions/'));
      const fnSnaps = fnPaths.length ? await tx.getAll(...fnPaths.map(p => db.doc(p))) : [];
      const depPaths = [];
      const boardHeadPaths = [];
      for (const s of fnSnaps) {
        if (!s?.exists) continue;
        const fn = s.data();
        if (fn.idCargo) depPaths.push('memberRoleCatalog/' + fn.idCargo);
        if (fn.idDiretoria) {
          depPaths.push('memberGovernanceBoards/' + fn.idDiretoria);
          boardHeadPaths.push('memberBoardHeads/' + fn.idDiretoria);
        }
        if (fn.idTermo) depPaths.push('memberGovernanceTerms/' + fn.idTermo);
      }
      const uniqueBhPaths = [...new Set(boardHeadPaths)];
      const bhSnaps = uniqueBhPaths.length ? await tx.getAll(...uniqueBhPaths.map(p => db.doc(p))) : [];
      const btPaths = [];
      for (let i = 0; i < uniqueBhPaths.length; i++) {
        depPaths.push(uniqueBhPaths[i]);
        const bh = bhSnaps[i]?.exists ? bhSnaps[i].data() : null;
        if (bh && Array.isArray(bh.paths)) {
          for (const bp of bh.paths) {
            depPaths.push(bp);
            if (bp.startsWith('memberGovernanceBoardTerms/')) btPaths.push(bp);
          }
        }
      }
      const uniqueBtPaths = [...new Set(btPaths)];
      const btSnaps = uniqueBtPaths.length ? await tx.getAll(...uniqueBtPaths.map(p => db.doc(p))) : [];
      for (const bt of btSnaps) {
        if (bt?.exists && bt.data().idTermo) depPaths.push('memberGovernanceTerms/' + bt.data().idTermo);
      }
      const extraPaths = [
        'memberAuthorityControl/MEMBERS',
        'memberIdentities/' + rec.personId,
        'memberPortalProfiles/' + rec.personId,
        'portalAccessStatus/' + rec.personId + '/state/current',
        'portalReaderResourceFences/members_operations',
        'memberAudit/' + auditId,
        ...head.paths.filter(p => p !== 'memberPrivateProfiles/' + rec.personId && p !== 'memberIdentities/' + rec.personId),
        ...depPaths
      ];
      if (decision.patch.courseId) extraPaths.push('memberCourseCatalog/' + decision.patch.courseId);
      const uniqueExtra = [...new Set(extraPaths)];
      const extraSnaps = uniqueExtra.length ? await tx.getAll(...uniqueExtra.map(p => db.doc(p))) : [];
      const docsMap = new Map([
        ['memberPrivateProfiles/' + rec.personId, priv],
        ['memberAggregateHeads/' + rec.personId, head]
      ]);
      uniqueExtra.forEach((p, idx) => docsMap.set(p, extraSnaps[idx]?.exists ? extraSnaps[idx].data() : null));
      const ctlInTx = docsMap.get('memberAuthorityControl/MEMBERS');
      if (!ctlInTx || ctlInTx.mode !== 'CANONICAL' || ctlInTx.activeWriterVersion !== 'M13') {
        throw new Error('M13_AUTHORITY_DENIED');
      }

      const planOut = buildRecordWritesInDomain(docsMap, rec.personId, decision.patch, now, env);
      for (const [docPath, encoded] of Object.entries(planOut.writes || {})) {
        tx.set(db.doc(docPath), decodeDoc(encoded, TsCtor));
      }
      const fence = docsMap.get('portalReaderResourceFences/members_operations');
      if (fence) {
        tx.set(db.doc('portalReaderResourceFences/members_operations'), {
          schemaVersion: 'portal-reader-resource-fence-v1',
          id: 'members_operations',
          revision: (Number.isSafeInteger(fence.revision) ? fence.revision : 0) + 1,
          updatedAt: stampNow
        });
      }
      const curAudit = docsMap.get('memberAudit/' + auditId);
      const recordKinds = decision.appliedKinds || [manifest.kind];
      if (curAudit) {
        const prevIds = Array.isArray(curAudit.appliedPersonIds) ? curAudit.appliedPersonIds : [];
        const nextIds = prevIds.includes(rec.personId) ? prevIds : [...prevIds, rec.personId];
        const nextFieldCounts = { ...(curAudit.appliedFieldCounts || {}) };
        if (!prevIds.includes(rec.personId)) {
          for (const fk of recordKinds) nextFieldCounts[fk] = (nextFieldCounts[fk] || 0) + 1;
        }
        tx.set(db.doc('memberAudit/' + auditId), {
          ...curAudit,
          applied: (curAudit.applied || 0) + 1,
          appliedFieldCounts: nextFieldCounts,
          appliedPersonIds: nextIds,
          updatedAt: stampNow
        });
      }
      return { action: 'APPLIED', reason: 'COMMITTED', patch: decision.patch, appliedKinds: recordKinds };
    });

    if (candidate.action === 'APPLIED') {
      applied++;
      appliedPersonIds.push(rec.personId);
      for (const fk of (candidate.appliedKinds || [])) {
        appliedFieldCounts[fk] = (appliedFieldCounts[fk] || 0) + 1;
      }
    } else if (candidate.action === 'CAS_REVISION_CONFLICT') {
      conflicts++;
    } else if (candidate.action === 'SKIP_TITULAR_PRESERVED') {
      skippedPreserved++;
      noop++;
    } else {
      noop++;
    }
  }

  await db.runTransaction(async tx => {
    const auditSnap = await tx.get(db.doc('memberAudit/' + auditId));
    const oldAudit = auditSnap?.exists ? auditSnap.data() : null;
    const prevIds = Array.isArray(oldAudit?.appliedPersonIds) ? oldAudit.appliedPersonIds : [];
    const cumulativeIds = [...new Set([...prevIds, ...appliedPersonIds])];
    const preservedFieldCounts = (oldAudit?.appliedFieldCounts && Object.keys(oldAudit.appliedFieldCounts).length > 0)
      ? { ...oldAudit.appliedFieldCounts }
      : { ...appliedFieldCounts };
    tx.set(db.doc('memberAudit/' + auditId), {
      ...(oldAudit || {}),
      schemaVersion: 'member-cadastral-regularization-audit-v1',
      kind: 'CADASTRAL_REGULARIZATION_APPLY',
      manifestKind: manifest.kind,
      status: 'COMPLETED',
      projectId,
      environment: env.environment,
      approvalRef: options.approvalRef || null,
      manifestDigestSha256: manifestDigest,
      applied: Math.max(oldAudit?.applied || 0, cumulativeIds.length),
      lastRunApplied: applied,
      lastRunAppliedFieldCounts: appliedFieldCounts,
      noop,
      conflicts,
      skippedPreserved,
      appliedFieldCounts: preservedFieldCounts,
      appliedPersonIds: cumulativeIds,
      updatedAt: stampNow
    });
  });

  return { applied, noop, conflicts, skippedPreserved, appliedFieldCounts, auditId, manifestDigestSha256: manifestDigest };
}

function tsMillis(v) {
  if (v && typeof v.toMillis === 'function') return v.toMillis();
  if (v && Number.isSafeInteger(v._seconds) && Number.isSafeInteger(v._nanoseconds)) {
    return v._seconds * 1000 + Math.floor(v._nanoseconds / 1e6);
  }
  return typeof v === 'number' && Number.isFinite(v) ? v : null;
}

function expectedAccessStatusValue(st) {
  return st.blocked ? 'REVOKED' : st.state === 'EGRESSO' ? 'EGRESS' : 'ACTIVE';
}

function needsAccessStatusSync(st, pas) {
  if (!st || !pas) return false;
  return (
    pas.schemaVersion !== 'portal-access-status-v1' ||
    pas.status !== expectedAccessStatusValue(st) ||
    tsMillis(pas.updatedAt) !== tsMillis(st.asOf) ||
    tsMillis(pas.validUntil) !== tsMillis(st.validUntil)
  );
}

async function repairCurrentStateTechnicalAccount(db, projectId, options = {}) {
  const manifest = options.approvedManifest;
  validateManifestContract(manifest);
  const manifestDigest = computeCadastralManifestDigest(manifest);
  const isApply = options.apply === true;
  const now = Number.isSafeInteger(options.now) ? options.now : Date.now();
  const TsCtor = options.Timestamp || Timestamp;
  const sNow = Math.floor(now / 1000);
  const stampNow = new TsCtor(sNow, (now - sNow * 1000) * 1e6);

  const paths = [];
  for (const r of manifest.records) {
    paths.push('memberCurrentStates/' + r.personId);
    paths.push('memberIdentities/' + r.personId);
    paths.push('portalAccessStatus/' + r.personId + '/state/current');
  }
  const cache = await preloadDocsBatched(db, paths);
  let toRepair = 0;
  let toRepairTechnicalAccount = 0;
  let toRepairAccessStatus = 0;
  let alreadyConsistent = 0;
  let missingState = 0;
  let missingIdentity = 0;
  let missingAccessStatus = 0;
  for (const r of manifest.records) {
    const st = cache.get('memberCurrentStates/' + r.personId) || null;
    const idDoc = cache.get('memberIdentities/' + r.personId) || null;
    const pas = cache.get('portalAccessStatus/' + r.personId + '/state/current') || null;
    if (!st) {
      missingState++;
      continue;
    }
    if (!idDoc) {
      missingIdentity++;
      continue;
    }
    if (!pas) missingAccessStatus++;
    const needTa = !(Object.hasOwn(st, 'technicalAccount') && typeof st.technicalAccount === 'boolean');
    const needPas = needsAccessStatusSync(st, pas);
    if (needTa) toRepairTechnicalAccount++;
    if (needPas) toRepairAccessStatus++;
    if (needTa || needPas) {
      toRepair++;
    } else {
      alreadyConsistent++;
    }
  }

  if (!isApply) {
    return {
      mode: 'dry-run',
      projectId,
      manifestDigestSha256: manifestDigest,
      total: manifest.records.length,
      toRepair,
      toRepairTechnicalAccount,
      toRepairAccessStatus,
      alreadyConsistent,
      missingState,
      missingIdentity,
      missingAccessStatus,
      repaired: 0
    };
  }

  const { env } = validateApplyOptions(projectId, options);
  const auditId = crypto
    .createHash('sha256')
    .update(projectId + '|CADASTRAL_STATE_ACCESS_REPAIR|' + manifestDigest)
    .digest('hex')
    .slice(0, 32);

  let repaired = 0;
  let repairedTechnicalAccount = 0;
  let repairedAccessStatus = 0;
  let replayAlreadyConsistent = 0;
  const repairedPersonIds = [];
  for (const r of manifest.records) {
    const outcome = await db.runTransaction(async tx => {
      const stateRef = db.doc('memberCurrentStates/' + r.personId);
      const identRef = db.doc('memberIdentities/' + r.personId);
      const pasRef = db.doc('portalAccessStatus/' + r.personId + '/state/current');
      const authRef = db.doc('memberAuthorityControl/MEMBERS');
      const fenceRef = db.doc('portalReaderResourceFences/members_operations');
      const [authSnap, stateSnap, identSnap, pasSnap, fenceSnap] = await Promise.all([
        tx.get(authRef),
        tx.get(stateRef),
        tx.get(identRef),
        tx.get(pasRef),
        tx.get(fenceRef)
      ]);
      const ctl = authSnap?.exists ? authSnap.data() : null;
      if (!ctl || ctl.mode !== 'CANONICAL' || ctl.activeWriterVersion !== 'M13') {
        throw new Error('M13_AUTHORITY_DENIED');
      }
      const st = stateSnap?.exists ? stateSnap.data() : null;
      const idDoc = identSnap?.exists ? identSnap.data() : null;
      const pas = pasSnap?.exists ? pasSnap.data() : null;
      if (!st || !idDoc) return { didRepair: false, didTa: false, didPas: false };
      const needTa = !(Object.hasOwn(st, 'technicalAccount') && typeof st.technicalAccount === 'boolean');
      const needPas = needsAccessStatusSync(st, pas);
      if (!needTa && !needPas) {
        return { didRepair: false, didTa: false, didPas: false };
      }
      if (needTa) {
        tx.set(stateRef, { ...st, technicalAccount: idDoc.technicalAccount === true });
      }
      if (needPas) {
        tx.set(pasRef, {
          schemaVersion: 'portal-access-status-v1',
          status: expectedAccessStatusValue(st),
          updatedAt: st.asOf,
          validUntil: st.validUntil
        });
      }
      const fence = fenceSnap?.exists ? fenceSnap.data() : null;
      if (fence) {
        tx.set(fenceRef, {
          schemaVersion: 'portal-reader-resource-fence-v1',
          id: 'members_operations',
          revision: (Number.isSafeInteger(fence.revision) ? fence.revision : 0) + 1,
          updatedAt: stampNow
        });
      }
      return { didRepair: true, didTa: needTa, didPas: needPas };
    });
    if (outcome.didRepair) {
      repaired++;
      if (outcome.didTa) repairedTechnicalAccount++;
      if (outcome.didPas) repairedAccessStatus++;
      repairedPersonIds.push(r.personId);
    } else if (cache.get('memberCurrentStates/' + r.personId)) {
      replayAlreadyConsistent++;
    }
  }

  await db.runTransaction(async tx => {
    const auditRef = db.doc('memberAudit/' + auditId);
    const auditSnap = await tx.get(auditRef);
    const oldAudit = auditSnap?.exists ? auditSnap.data() : null;
    const prevIds = Array.isArray(oldAudit?.repairedPersonIds) ? oldAudit.repairedPersonIds : [];
    const cumulativeIds = [...new Set([...prevIds, ...repairedPersonIds])];
    tx.set(auditRef, {
      schemaVersion: 'member-cadastral-state-repair-audit-v1',
      kind: 'CADASTRAL_STATE_AND_ACCESS_STATUS_REPAIR',
      status: 'COMPLETED',
      projectId,
      environment: env.environment,
      approvalRef: options.approvalRef || null,
      manifestDigestSha256: manifestDigest,
      total: manifest.records.length,
      repaired: Math.max(oldAudit?.repaired || 0, cumulativeIds.length),
      lastRunRepaired: repaired,
      lastRunRepairedTechnicalAccount: repairedTechnicalAccount,
      lastRunRepairedAccessStatus: repairedAccessStatus,
      alreadyConsistent: replayAlreadyConsistent,
      missingState,
      missingIdentity,
      missingAccessStatus,
      repairedPersonIds: cumulativeIds,
      startedAt: oldAudit?.startedAt || stampNow,
      updatedAt: stampNow
    });
  });

  return {
    mode: 'apply',
    projectId,
    manifestDigestSha256: manifestDigest,
    total: manifest.records.length,
    repaired,
    repairedTechnicalAccount,
    repairedAccessStatus,
    alreadyConsistent: replayAlreadyConsistent,
    missingState,
    missingIdentity,
    missingAccessStatus,
    auditId
  };
}

function getAccessToken(projectId) {
  const account = projectId === 'portal-geapa' ? 'geapaufmt@gmail.com' : 'geapadev@gmail.com';
  return cp.execFileSync('gcloud.cmd', ['auth', 'print-access-token', '--account=' + account], {
    encoding: 'utf8',
    shell: true
  }).trim();
}

function parseArgs(argv) {
  const out = { manifests: [], project: '', apply: false, repairTechnicalAccount: false, authorizeProd: false, environment: '', approvalRef: '', approvedManifestSha256: '' };
  const args = argv.slice(2);
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--apply') out.apply = true;
    else if (a === '--dry-run') out.apply = false;
    else if (a === '--repair-technical-account') out.repairTechnicalAccount = true;
    else if (a === '--authorize-prod') out.authorizeProd = true;
    else if (a === '--project' && args[i + 1]) out.project = args[++i];
    else if (a.startsWith('--project=')) out.project = a.slice('--project='.length);
    else if (a === '--environment' && args[i + 1]) out.environment = args[++i];
    else if (a === '--approval-ref' && args[i + 1]) out.approvalRef = args[++i];
    else if (a === '--approved-manifest-sha256' && args[i + 1]) out.approvedManifestSha256 = args[++i];
    else if (a === '--manifest' && args[i + 1]) out.manifests.push(args[++i]);
    else if (a.startsWith('--manifest=')) out.manifests.push(a.slice('--manifest='.length));
  }
  return out;
}

async function main() {
  const args = parseArgs(process.argv);
  if (!['geapa-convergencia-dev', 'portal-geapa'].includes(args.project) || !args.manifests.length) {
    throw new Error('Uso: --project <geapa-convergencia-dev|portal-geapa> --manifest <path> [--dry-run|--apply]');
  }
  const authClient = new OAuth2Client();
  authClient.setCredentials({ access_token: getAccessToken(args.project) });
  const db = new Firestore({ projectId: args.project, authClient });

  const results = [];
  for (const mPath of args.manifests) {
    const manifest = JSON.parse(fs.readFileSync(path.resolve(mPath), 'utf8'));
    if (args.repairTechnicalAccount) {
      const res = await repairCurrentStateTechnicalAccount(db, args.project, {
        approvedManifest: manifest,
        apply: args.apply,
        authorizeProd: args.authorizeProd,
        confirmEnvironment: args.environment,
        approvalRef: args.approvalRef,
        approvedManifestSha256: args.approvedManifestSha256
      });
      results.push({ manifestFile: path.basename(mPath), ...res });
      continue;
    }
    const dryRun = await planCadastralDryRun(db, manifest, {
      projectId: args.project,
      approvalRef: args.approvalRef
    });
    let applyResult = null;
    if (args.apply) {
      applyResult = await applyCadastralRegularization(db, args.project, {
        approvedManifest: manifest,
        authorizeProd: args.authorizeProd,
        confirmEnvironment: args.environment,
        approvalRef: args.approvalRef,
        approvedManifestSha256: args.approvedManifestSha256
      });
    }
    // Strictly PII-free output: counts + digests + GEAPA codes/personIds only
    results.push({
      manifestFile: path.basename(mPath),
      kind: dryRun.kind,
      manifestDigestSha256: dryRun.manifestDigestSha256,
      dryRunCounts: dryRun.counts,
      applyResult
    });
  }
  console.log(JSON.stringify({ projectId: args.project, mode: args.apply ? 'apply' : 'dry-run', results }, null, 2));
}

if (require.main === module) {
  main().catch(err => {
    console.error(err?.message || err);
    process.exit(1);
  });
}

module.exports = {
  MANIFEST_SCHEMA,
  SUPPORTED_KINDS,
  ALLOWED_PATCH_KEYS,
  computeCadastralManifestDigest,
  computeCadastralAuditId,
  validateManifestContract,
  evaluateRecordAction,
  validateApplyOptions,
  preloadDocsBatched,
  buildRecordWritesInDomain,
  planCadastralDryRun,
  applyCadastralRegularization,
  repairCurrentStateTechnicalAccount,
  parseArgs
};
