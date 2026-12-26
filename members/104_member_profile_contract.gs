// Private profile extension. Identifiers remain in memberIdentifiers; editing
// contact information never changes the Firebase binding or login identity.
function f4MemberProfileContract_() {
  const C = f4Core_(), N = C.need, E = f4MemberEnrollmentContract_();
  const editable = [
    'contactEmail', 'phone', 'phoneConfirmationStatus', 'preferredName', 'nickname', 'socialName',
    'instagram', 'lattes', 'orcid', 'linkedin', 'website', 'photoUrl', 'academicBio', 'academicHistory',
    'interestAxisIds', 'optionalCommunications', 'sex', 'birthplace', 'declinedComplementary',
    'stateCode', 'city', 'municipalityCode', 'birthCity'
  ];
  const sensitive = ['birthDate', 'countryCode', 'courseId', 'entrySemester', 'entrySemesterSource', 'phoneConfirmedAt', 'academicSemesterOverride'];
  const extra = [...new Set([...editable.filter(k => k !== 'contactEmail'), ...sensitive])];
  const passiveReserved = [];
  const readFields = ['idPessoa', 'displayLabel', 'profileDetails'];

  function computeCompleteness(ident, privFields, cpfValue, rgaValue, courseDoc, opts = {}) {
    const f = privFields || {};
    const declined = Array.isArray(f.declinedComplementary) ? f.declinedComplementary : [];
    const rgaApplicable = courseDoc ? courseDoc.rgaRequired !== false : true;
    const cpfPurged = opts?.cpfPurged === true;
    const rgaPurged = opts?.rgaPurged === true;
    const essentialMissing = [];
    if (!ident?.givenNames && !ident?.displayName) essentialMissing.push('givenNames');
    if (!cpfValue && !cpfPurged) essentialMissing.push('cpf');
    if (rgaApplicable && !rgaValue && !rgaPurged) essentialMissing.push('rga');
    if (!f.courseId) essentialMissing.push('courseId');
    if (!f.entrySemester) essentialMissing.push('entrySemester');
    if (!f.phone) essentialMissing.push('phone');
    if (!f.contactEmail) essentialMissing.push('contactEmail');

    const complementaryMissing = [];
    if (!f.sex && !declined.includes('sex')) complementaryMissing.push('sex');
    if (!f.birthDate && !declined.includes('birthDate')) complementaryMissing.push('birthDate');
    const hasBirthplace = Boolean(f.birthplace?.municipalityName || f.city || f.birthCity);
    if (!hasBirthplace && !declined.includes('birthplace')) complementaryMissing.push('birthplace');

    const status = essentialMissing.length
      ? 'ESSENTIAL_PENDING'
      : (complementaryMissing.length ? 'VALID_COMPLEMENTARY_PENDING' : 'COMPLETE');
    return {
      status,
      essentialMissing,
      complementaryMissing,
      declinedComplementary: declined,
      missing: essentialMissing.concat(complementaryMissing)
    };
  }

  function patch(raw, self, today) {
    N(raw && Object.getPrototypeOf(raw) === Object.prototype && Object.keys(raw).length > 0, 'COMMAND_PAYLOAD_INVALID');
    const allowed = self ? editable : [...editable, ...sensitive, 'academicReference', 'displayName', 'givenNames', 'familyNames'];
    N(Object.keys(raw).every(k => allowed.includes(k)), 'COMMAND_PAYLOAD_INVALID');
    const out = {}, enrollment = {};
    for (const [k, v] of Object.entries(raw)) {
      if (k === 'familyNames') {
        N(v === null || (typeof v === 'string' && v.length <= 120 && !/[\x00-\x1f<>]/.test(v)), 'COMMAND_PAYLOAD_INVALID');
        out[k] = v === null ? null : (v.trim().replace(/\s+/g, ' ') || null);
      } else if (k === 'socialName') {
        N(v === null || (typeof v === 'string' && v.length <= 180 && !/[\x00-\x1f<>]/.test(v)), 'COMMAND_PAYLOAD_INVALID');
        out[k] = v === null ? null : v.trim().replace(/\s+/g, ' ');
      } else if (['contactEmail', 'phone', 'preferredName', 'nickname', 'academicReference', 'displayName', 'givenNames'].includes(k)) {
        const max = k === 'nickname' ? 80 : ['contactEmail', 'displayName'].includes(k) ? 180 : 120;
        N(typeof v === 'string' && v.length <= max && !/[\x00-\x1f<>]/.test(v), 'COMMAND_PAYLOAD_INVALID');
        out[k] = ['displayName', 'givenNames', 'nickname'].includes(k) ? v.trim().replace(/\s+/g, ' ') : v.trim();
        if (k === 'contactEmail') N(/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v), 'COMMAND_PAYLOAD_INVALID');
        if (k === 'phone' && v) N(/^\+[1-9][0-9]{6,14}$/.test(v), 'COMMAND_PAYLOAD_INVALID');
        if (['displayName', 'givenNames'].includes(k)) N(out[k].length > 0, 'COMMAND_PAYLOAD_INVALID');
      } else if (k === 'academicSemesterOverride') {
        out[k] = typeof f4AcademicPeriod_ === 'function' ? f4AcademicPeriod_().validateOverride(v) : v;
      } else {
        enrollment[k] = v;
      }
    }
    if (Object.hasOwn(out, 'givenNames') || Object.hasOwn(out, 'familyNames')) {
      N(!Object.hasOwn(out, 'givenNames') || typeof out.givenNames === 'string' && out.givenNames.length > 0, 'COMMAND_PAYLOAD_INVALID');
    }
    const rawBp = Object.hasOwn(enrollment, 'birthplace') ? enrollment.birthplace : undefined;
    Object.assign(out, E.profile(enrollment, today));
    if (rawBp !== undefined) {
      if (!Object.hasOwn(raw, 'countryCode')) delete out.countryCode;
      if (!Object.hasOwn(raw, 'stateCode')) delete out.stateCode;
      if (!Object.hasOwn(raw, 'municipalityCode')) delete out.municipalityCode;
      if (!Object.hasOwn(raw, 'city')) delete out.city;
      if (!Object.hasOwn(raw, 'birthCity')) delete out.birthCity;
    }
    if (self && Object.hasOwn(out, 'phoneConfirmationStatus') && out.phoneConfirmationStatus !== 'CONFIRMED') {
      N(false, 'COMMAND_PAYLOAD_INVALID');
    }
    return out;
  }

  function validate(v) {
    const opt = [...extra, ...passiveReserved].filter(k => Object.hasOwn(v, k));
    const keys = ['schemaVersion', 'id', 'revision', 'origin', 'idPessoa', 'contactEmail', 'academicReference', ...opt];
    C.exact(v, keys);
    N(v.schemaVersion === 'm1-memberPrivateProfiles-v2' && C.id(v.id) && v.id === v.idPessoa && C.rev(v.revision) && v.revision > 0 && C.id(v.origin), 'M1_SCHEMA_INVALID');
    N(typeof v.contactEmail === 'string' && v.contactEmail.length <= 180 && typeof v.academicReference === 'string' && v.academicReference.length <= 120, 'M1_SCHEMA_INVALID');
    const p = Object.fromEntries(extra.filter(k => Object.hasOwn(v, k)).map(k => [k, v[k]]));
    if (Object.keys(p).length) patch(p, false, '9999-12-31');
    return v;
  }

  function detail(d, id, get = () => null, now = Date.now()) {
    const identity = d['memberIdentities/' + id], p = d['memberPrivateProfiles/' + id];
    N(identity, 'AUTH_BINDING_INVALID');
    const ids = Object.entries(d).filter(([path, v]) => path.startsWith('memberIdentifiers/') && v.idPessoa === id && v.active).map(([, v]) => v);
    const one = kind => {
      const values = [...new Set(ids.filter(v => v.kind === kind).map(v => v.value))];
      N(values.length <= 1, 'RECONCILIATION_REQUIRED');
      return values[0] || null;
    };
    const fields = {};
    for (const k of ['contactEmail', 'academicReference', ...extra]) {
      fields[k] = p && Object.hasOwn(p, k) ? p[k] : null;
    }
    const comm = get('memberCommunicationPreferences/' + id);
    if (comm || (p && typeof p.optionalCommunications === 'boolean')) {
      fields.optionalCommunications = typeof f4MemberPrivacySelf_ === 'function'
        ? f4MemberPrivacySelf_().resolveEffectiveCommunicationState(p, comm).optionalEnabled
        : (comm ? comm.optionalEnabled === true && p?.optionalCommunications !== false : p?.optionalCommunications === true);
    }
    const rgaVal = one('RGA');
    const cpfVal = one('CPF');
    const cpfPurged = get('memberPrivacyPurgeTombstones/' + id + '_CPF')?.suppressReimport === true;
    const rgaPurged = get('memberPrivacyPurgeTombstones/' + id + '_RGA')?.suppressReimport === true;
    const purgedIdentifiers = [cpfPurged ? 'CPF' : null, rgaPurged ? 'RGA' : null].filter(Boolean);
    const course = fields.courseId ? get('memberCourseCatalog/' + fields.courseId) : null;
    const comp = computeCompleteness(identity, fields, cpfVal, rgaVal, course, { cpfPurged, rgaPurged });
    const derivedEntrySemester = typeof f4MemberRga_ === 'function' && rgaVal ? f4MemberRga_().extractEntrySemester(rgaVal, null, { institution: course?.institution || '' }) : null;
    const acadMeta = typeof f4MemberRga_ === 'function'
      ? f4MemberRga_().resolveAcademicIdNomenclature(get, { course })
      : { schemaVersion: 'academic-id-nomenclature-v1', institutionId: null, denomination: 'Código de identificação acadêmica', acronym: null, label: 'Código de identificação acadêmica', shortLabel: 'Código de identificação acadêmica', source: 'DEFAULT', ruleIndependent: true };
    const academicSemester = typeof f4AcademicPeriod_ === 'function'
      ? f4AcademicPeriod_().evaluate(get, id, { now, priv: p })
      : null;
    return {
      schemaVersion: 'member-own-profile-details-v1',
      profileRevision: p?.revision || 0,
      personRevision: null,
      cpf: cpfVal,
      rga: rgaVal,
      academicIdLabel: acadMeta.label,
      academicIdMeta: acadMeta,
      ...(academicSemester ? { academicSemester } : {}),
      ...(purgedIdentifiers.length ? { purgedIdentifiers } : {}),
      fields,
      missing: comp.missing,
      completeness: comp,
      declinedComplementary: comp.declinedComplementary,
      naturalness: typeof f4MemberGeo_ === 'function' ? f4MemberGeo_().projectForCadastral(p) : null,
      derivedEntrySemester,
      courseLabel: course?.id === fields.courseId && typeof course.name === 'string' ? course.name : null,
      courseInstitution: course?.id === fields.courseId && typeof course.institution === 'string' ? course.institution : null,
      courseCampus: course?.id === fields.courseId && typeof course.campus === 'string' ? course.campus : null
    };
  }

  return { editable, sensitive, extra, readFields, computeCompleteness, patch, validate, detail };
}
