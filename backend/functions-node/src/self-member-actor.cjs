'use strict';

const ACTIVE_STATES = new Set(['MEMBRO_INGRESSANTE', 'MEMBRO_EFETIVO']);
const READER_STATES = new Set(['MEMBRO_INGRESSANTE', 'MEMBRO_EFETIVO', 'EGRESSO']);

function parseValidUntilMs(value) {
  if (value === undefined || value === null) return null;
  if (typeof value.toMillis === 'function') {
    const ms = value.toMillis();
    return Number.isSafeInteger(ms) ? ms : NaN;
  }
  if (Number.isSafeInteger(value)) return value;
  if (typeof value === 'string') {
    const ms = Date.parse(value);
    return Number.isFinite(ms) ? ms : NaN;
  }
  return NaN;
}

/**
 * Verifies live canonical binding, authz subject, identity, and derived state
 * for dynamic SELF member authorization without consulting static UID lists.
 */
function isActiveSelfMember(get, uid, now = Date.now(), options = {}) {
  if (typeof uid !== 'string' || !/^[A-Za-z0-9_-]{1,128}$/.test(uid)) return false;
  const binding = get('memberAuthBindings/' + uid);
  if (!binding || binding.uid !== uid || binding.active !== true) return false;
  const personId = binding.idPessoa;
  if (typeof personId !== 'string' || !/^[A-Za-z0-9_-]{1,128}$/.test(personId)) return false;

  const subject = get('memberAuthzSubjects/' + personId);
  const person = get('memberIdentities/' + personId);
  const current = get('memberCurrentStates/' + personId);
  if (!subject || subject.idPessoa !== personId || subject.active !== true) return false;
  if (!person || person.idPessoa !== personId || person.active !== true || person.technicalAccount !== false) return false;
  if (!current || current.idPessoa !== personId || current.blocked !== false) return false;

  const allowedStates = options.allowEgresso ? READER_STATES : ACTIVE_STATES;
  if (!allowedStates.has(current.state)) return false;

  if (current.validUntil !== undefined && current.validUntil !== null) {
    const untilMs = parseValidUntilMs(current.validUntil);
    if (!Number.isFinite(untilMs) || untilMs <= now) return false;
  }
  return true;
}

module.exports = { isActiveSelfMember, ACTIVE_STATES, READER_STATES };
