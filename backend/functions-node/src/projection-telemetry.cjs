'use strict';
const { viewTypeOf } = require('./canonical-catalogs.cjs');

const CANONICAL_ERROR_CODES = new Set([
  'PUBLIC_URL_CORRESPONDENCE_CONFLICT', 'PRESIDENTIAL_SUBSTITUTION_REQUIRED', 'MINUTES_REQUIRED',
  'TRANSITION_NORM_NOT_VERIFIED', 'INTERESTED_DIRECTOR_CANNOT_VOTE', 'ADMINISTRATIVE_DISMISSAL_NOT_ALLOWED',
  'AGRONOMY_COURSE_REQUIRED', 'BOARD_NOT_ELIGIBLE_FOR_TRANSITION', 'DISCIPLINARY_MEASURE_INVALID',
  'PRESIDENTIAL_SUBSTITUTION_SELF_GRANT_DENIED', 'ACCUMULATION_POLICY_VIOLATION',
  'ADVISORY_CONFIRMATION_EXPIRED', 'ADVISORY_PRESIDENTIAL_POWER_FORBIDDEN',
  'ACADEMIC_SEMESTER_REVIEW_REQUIRED', 'VACANCY_DATE_REQUIRED',
  'CONFERENCE_EXPIRED', 'CONFERENCE_NOT_ELAPSED', 'SELF_CONTESTATION_DENIED', 'UPDATE_CONFLICT_ACTIVE',
  'CONTESTATION_OPEN', 'INSTRUMENT_REVOKED', 'ADMISSION_APPROVAL_REQUIRED', 'ADMISSION_APPROVAL_INACTIVE',
  'ADMISSION_APPROVAL_AMBIGUOUS', 'ADMISSION_CATEGORY_INVALID', 'REGISTRATION_IDENTITY_CONFLICT',
  'NORM_ACKNOWLEDGEMENT_REQUIRED',
  'DECISION_AFTER_FUNCTION_END', 'TARGET_FUNCTION_EXPIRED', 'BINDING_CONFLICT', 'BINDING_VERIFICATION_EXPIRED',
  'BINDING_EVIDENCE_REQUIRED', 'BINDING_ACCOUNT_NOT_FOUND', 'BINDING_ACCOUNT_DISABLED',
  'BINDING_EMAIL_UNVERIFIED', 'BINDING_GOOGLE_REQUIRED', 'BINDING_ACCOUNT_CHANGED',
  'M1_OCCUPATION_INVALID', 'CANONICAL_OCCUPATION_PROCEDURE_REQUIRED', 'M1_GOVERNANCE_AMBIGUOUS',
  'M1_GOVERNANCE_INTERVAL', 'RESOURCE_NOT_FOUND', 'NOTICE_EVIDENCE_INVALID',
  'DEFENSE_PROCESS_BASIS_REQUIRED', 'NOTICE_EVIDENCE_UNVERIFIED', 'ELECTRONIC_FORMALIZATION_REQUIRED',
  'MEETING_REQUIRED', 'PROCEDURE_NOT_APPROVED', 'M13_ACT_INVALID', 'TENURE_EVIDENCE_REQUIRED',
  'TENURE_LIMIT_EXCEEDED', 'FUNCTION_EXCLUSIVITY_CONFLICT',
  'ELECTRONIC_PROCEDURE_NORMATIVE_ENABLEMENT_REQUIRED', 'ART33_SPECIFIC_EXCEPTION_REQUIRED',
  'COMMUNICATION_TO_EFFECTIVE_MEMBERS_REQUIRED', 'BOARD_NOT_CURRENT', 'TARGET_FUNCTION_INVALID',
  'ELECTIVE_ROLE_PROTECTED', 'MEMBER_NOT_ELIGIBLE', 'TERM_OUTSIDE_BOARD', 'EXTENSION_INVALID',
  'NOTICE_PERIOD_REQUIRED', 'RESPONSIBLE_DIRECTOR_INVALID', 'DEFENSE_PERIOD_REQUIRED',
  'PRESIDENT_REQUIRED', 'SELF_REQUIRED', 'PROCEDURE_IMMUTABLE', 'CONTENT_VERSION_CONFLICT',
  'DEFENSE_INVALID', 'DEFENSE_OR_CONSENT_PENDING', 'VOTING_CLOSED', 'NOT_ELECTOR',
  'PROCEDURE_STATE_INVALID', 'VOTING_STILL_OPEN', 'MEETING_OUTSIDE_BOARD',
  'BOARD_COMPOSITION_UNAVAILABLE', 'MEETING_TIME_INVALID', 'MINUTE_IMMUTABLE',
  'COMPOSITION_MISMATCH', 'RECTIFICATION_SOURCE_INVALID', 'MINUTE_STATE_INVALID',
  'COMPOSITION_CHANGED', 'MANIFESTATIONS_PENDING', 'NOT_MEETING_DIRECTOR',
  'ABSENT_SIGNATURE_DENIED', 'PRESENT_REQUIRES_SIGNATURE', 'DUPLICATE_MANIFESTATION',
  'CORRECTION_EXCERPT_REQUIRED', 'MINUTE_NUMBER_DUPLICATE', 'ACK_DEADLINE_EXPIRED', 'NO_EFFECTIVE_CHANGE', 'FUNCTION_EXPIRED', 'LEASE_LOST',
  'SERVICE_UNAVAILABLE', 'DOCUMENTARY_EVIDENCE_REQUIRED', 'DOCUMENTARY_MODALITY_INVALID',
  'DOCUMENTARY_DATE_INVALID', 'DOCUMENTARY_RELATION_DUPLICATE', 'NORMATIVE_VERSION_CONFLICT',
  'DOCUMENT_FILE_LIMIT', 'DOCUMENT_FILE_SCOPE_INVALID', 'DOCUMENT_FILE_INVALID',
  'DOCUMENT_FILE_DUPLICATE', 'DOCUMENT_IMAGE_CAPTION_REQUIRED', 'DOMAIN_STATE_INVALID',
  'WORKSPACE_IDENTITY_NOT_CONFIGURED', 'NOT_FOUND', 'UNRESOLVED_DEPENDENCY',
  'CONFIG_CAPABILITY_DISABLED', 'SCOPE_TOO_LARGE', 'AUTH_BINDING_INVALID', 'ACCESS_REVOKED',
  'AUTHORIZATION_DENIED', 'M13_AUTHZ_DENIED', 'CAPABILITY_REQUIRED', 'SCOPE_INVALID',
  'REVISION_CONFLICT', 'STALE_REVISION', 'OPERATION_CONFLICT', 'VALIDATION_ERROR',
  'SCHEMA_INVALID', 'COMMAND_TYPE_INVALID', 'COMMAND_PAYLOAD_INVALID',
  'RECONCILIATION_REQUIRED', 'DESTINATION_INVALID', 'PILOT_DISABLED', 'PILOT_DRAINING',
  'PILOT_RESOURCE_DENIED', 'PILOT_FIELD_DENIED', 'PILOT_WRITE_DENIED',
  'EXECUTOR_FENCE_CONFLICT', 'PILOT_LIMIT_REACHED', 'APP_CHECK_REQUIRED', 'APP_CHECK_INVALID',
  'ORIGIN_DENIED', 'INVALID_STATE_TRANSITION', 'DEADLINE_VIOLATION', 'HUMAN_DECISION_REQUIRED',
  'INCOMPLETE_REQUEST', 'CONFLICT', 'ACTIVITY_REVIEW_LOCKED', 'LEVEL3_AUTHORIZATION_REQUIRED',
  'FIELD_PROTECTED_LEVEL4', 'PROPOSAL_INVALIDATED', 'INSTITUTIONAL_CODE_EXHAUSTED', 'RATE_LIMIT_EXCEEDED',
  'BASIS_REQUIRED', 'GEO_LOCALITY_INVALID', 'COURSE_DUPLICATE_MASK', 'COURSE_MASK_OVERLAP',
  'COURSE_PRIMARY_REQUIRED', 'COURSE_NOT_ELIGIBLE', 'COURSE_IDENTIFICATION_MISMATCH',
  'COURSE_AMBIGUOUS', 'MASK_LENGTH_INVALID', 'MASK_INVALID', 'MASK_INVALID_CHARACTERS',
  'MASK_TOO_GENERIC', 'MASK_INCOMPATIBLE_FORMAT', 'RGA_FORMAT_INVALID',
  'DOCUMENTARY_IDENTIFICATION_NOT_ALLOWED',
  'DOCUMENT_MANIFESTATION_REQUIRED','MANIFESTATION_VERSION_CONFLICT','MANIFESTATION_NOT_REVOCABLE',
  'PHONE_CONFIRMATION_REQUIRED','MATERIAL_PUBLIC_AVAILABILITY_REVOKED','IDEMPOTENCY_CONFLICT',
  'CHANNEL_VISIBILITY_RESTRICTED', 'CUSTOM_FIELD_PROTECTED', 'ENROLLMENT_NOT_COMPLETED',
  'PRIVACY_IDENTITY_DOC_PROHIBITED', 'PRIVACY_PII_PROHIBITED', 'RETENTION_BLOCKED',
  'RETENTION_TOMBSTONE_ACTIVE', 'BINDING_CHALLENGE_INVALID',
  'SELF_DECISION_FORBIDDEN', 'MEDICAL_EVIDENCE_PROHIBITED', 'PUBLIC_ATTACHMENT_PROHIBITED',
  'GRANT_REVOKED', 'GRANT_SUSPENDED', 'GRANT_EXPIRED', 'GRANT_SINGLE_USE_CONSUMED',
  'GRANT_DUPLICATE_ACTIVE', 'GRANT_NOT_RESTORABLE', 'ADVISOR_SUBDELEGATION_FORBIDDEN',
  'CAPABILITY_NOT_DELEGABLE_YET', 'PARENT_GRANT_LOST', 'GRANTOR_AUTHORITY_LOST',
  'GRANTEE_FUNCTION_INACTIVE', 'GRANTEE_STATE_INELIGIBLE', 'RESPONSIBLE_DIRECTOR_MISMATCH',
  'SCOPE_EXCEEDS_GRANTOR', 'SUBDELEGATION_DEPTH_EXCEEDED', 'DELEGATION_CYCLE_FORBIDDEN',
  'SELF_GRANT_FORBIDDEN', 'PRESIDENTIAL_INTERVENTION_JUSTIFICATION_REQUIRED',
  'TEMPORARY_BOARD_AUTHORIZATION_REQUIRED', 'MINUTE_RESTRICTED_FOR_ADVISOR',
  'MINUTE_NOT_ASSIGNED', 'ADVISORY_DELEGATION_NOT_RESTORED', 'CAPABILITY_DENIED',
  'RESOURCE_NOT_ASSIGNED', 'ACTION_NOT_ALLOWED', 'FIELD_NOT_ALLOWED',
  'REQUEST_DUPLICATE_ACTIVE', 'REQUEST_ALREADY_HANDLED', 'REQUEST_NOT_CANCELLABLE', 'REQUEST_INELIGIBLE'
]);

const ALLOWED_BREAKDOWN_VIEW_TYPES = new Set([
  'activities', 'activities_cycle', 'activities_unclassified', 'cycles_catalog', 'activity', 'frequency', 'UNKNOWN'
]);
const ALLOWED_BREAKDOWN_STATES = new Set(['CURRENT', 'STALE', 'REBUILDING', 'MISSING', 'FAILED']);
const BREAKDOWN_NUM_KEYS = ['ms', 'reads', 'writes', 'rounds', 'retries', 'firestoreMs', 'domainEvalMs', 'domainCpuMs', 'authMs', 'authCalls'];

function mergeIntervalsMs(spans) {
  if (!Array.isArray(spans) || !spans.length) return 0;
  const valid = spans
    .filter(s => Array.isArray(s) && s.length === 2 && Number.isFinite(s[0]) && Number.isFinite(s[1]) && s[1] >= s[0])
    .sort((a, b) => a[0] - b[0]);
  if (!valid.length) return 0;
  let total = 0;
  let [curStart, curEnd] = valid[0];
  for (let i = 1; i < valid.length; i++) {
    const [s, e] = valid[i];
    if (s <= curEnd) {
      if (e > curEnd) curEnd = e;
    } else {
      total += curEnd - curStart;
      curStart = s;
      curEnd = e;
    }
  }
  total += curEnd - curStart;
  return total;
}

function canonicalProjectionErrorCode(err) {
  const code = err && typeof err.code === 'string' ? err.code : '';
  return CANONICAL_ERROR_CODES.has(code) ? code : 'INTERNAL_ERROR';
}

function roundMetric(v) {
  return Number.isFinite(v) && v >= 0 ? Math.round(v * 100) / 100 : 0;
}

function buildBreakdownEntry(viewId, state, ms, viewTelemetry = {}, err = null) {
  const vt = viewTypeOf(viewId) || 'UNKNOWN';
  const safeState = ALLOWED_BREAKDOWN_STATES.has(state) ? state : 'STALE';
  const reads = (Number.isFinite(viewTelemetry.reads) ? viewTelemetry.reads : 0) +
    (Number.isFinite(viewTelemetry.controlReads) ? viewTelemetry.controlReads : 0);
  const entry = {
    viewType: ALLOWED_BREAKDOWN_VIEW_TYPES.has(vt) ? vt : 'UNKNOWN',
    state: safeState,
    ms: roundMetric(ms),
    reads,
    writes: Number.isFinite(viewTelemetry.writes) ? viewTelemetry.writes : 0,
    rounds: Number.isFinite(viewTelemetry.discoveryRounds) ? viewTelemetry.discoveryRounds : 0,
    retries: Number.isFinite(viewTelemetry.retries) ? viewTelemetry.retries : 0,
    firestoreMs: roundMetric(viewTelemetry.firestoreMs),
    domainEvalMs: roundMetric(viewTelemetry.domainEvaluationMs),
    domainCpuMs: roundMetric(viewTelemetry.domainCpuMs),
    authMs: roundMetric(viewTelemetry.authMs),
    authCalls: Number.isFinite(viewTelemetry.authCalls) ? viewTelemetry.authCalls : 0
  };
  if (err) entry.errorCode = canonicalProjectionErrorCode(err);
  else if (typeof viewTelemetry.errorCode === 'string' && (CANONICAL_ERROR_CODES.has(viewTelemetry.errorCode) || viewTelemetry.errorCode === 'INTERNAL_ERROR')) {
    entry.errorCode = viewTelemetry.errorCode;
  }
  return entry;
}

function summarizeProjection({ breakdown = [], lookupReads = 0, spanCollector = null, deferredCount = 0 }) {
  const staleInBreakdown = breakdown.filter(b => b.state !== 'CURRENT').length;
  const safeDeferred = Number.isSafeInteger(deferredCount) && deferredCount > 0 ? deferredCount : 0;
  const sum = key => breakdown.reduce((acc, item) => acc + (Number.isFinite(item[key]) ? item[key] : 0), 0);
  const firestoreWall = spanCollector?.firestore?.length
    ? mergeIntervalsMs(spanCollector.firestore)
    : sum('firestoreMs');
  const authWall = spanCollector?.auth?.length
    ? mergeIntervalsMs(spanCollector.auth)
    : sum('authMs');

  return {
    projectionViewsCount: breakdown.length,
    projectionStaleCount: staleInBreakdown + safeDeferred,
    projectionReads: sum('reads') + (Number.isFinite(lookupReads) ? lookupReads : 0),
    projectionWrites: sum('writes'),
    projectionDiscoveryRounds: sum('rounds'),
    projectionRetries: sum('retries'),
    projectionFirestoreMs: roundMetric(firestoreWall),
    projectionAuthMs: roundMetric(authWall),
    projectionAuthCalls: sum('authCalls'),
    projectionDomainEvalMs: roundMetric(sum('domainEvalMs')),
    projectionDomainCpuMs: roundMetric(sum('domainCpuMs')),
    projectionBreakdown: breakdown
  };
}

function safeProjectionBreakdown(v) {
  if (!Array.isArray(v) || !v.length) return null;
  const out = [];
  for (const item of v.slice(0, 16)) {
    if (!item || typeof item !== 'object' || Array.isArray(item)) continue;
    if (!ALLOWED_BREAKDOWN_VIEW_TYPES.has(item.viewType)) continue;
    if (!ALLOWED_BREAKDOWN_STATES.has(item.state)) continue;
    if (!BREAKDOWN_NUM_KEYS.every(k => Number.isFinite(item[k]) && item[k] >= 0 && item[k] <= 3600000)) continue;
    const clean = { viewType: item.viewType, state: item.state };
    for (const k of BREAKDOWN_NUM_KEYS) clean[k] = item[k];
    if (typeof item.errorCode === 'string' && (CANONICAL_ERROR_CODES.has(item.errorCode) || item.errorCode === 'INTERNAL_ERROR')) {
      clean.errorCode = item.errorCode;
    }
    out.push(clean);
  }
  return out.length ? out : null;
}

function safeProjectionErrorCode(v) {
  if (typeof v !== 'string') return null;
  return (CANONICAL_ERROR_CODES.has(v) || v === 'INTERNAL_ERROR') ? v : null;
}

module.exports = {
  CANONICAL_ERROR_CODES,
  mergeIntervalsMs,
  canonicalProjectionErrorCode,
  buildBreakdownEntry,
  summarizeProjection,
  safeProjectionBreakdown,
  safeProjectionErrorCode
};
