// Standalone Academic Course & RGA Mask Catalog commands (Group A recovery).
// Decoupled from Group B institutionalIdentity/publicInstitutional surfaces.
function f4MemberCourseCatalogCommands_() {
  const C = f4Core_(), F = f4Firestore_(), N = f4MemberAuthzContracts_().need, Rga = f4MemberRga_();
  const COURSE_INDEX_PATH = 'institutionalCourseIndex/current';
  const TYPE = 'members.courseCatalog.manage';
  const ACTIONS = ['COURSE_UPSERT', 'COURSE_SET_ELIGIBILITY', 'COURSE_SET_PRIMARY', 'COURSE_DEACTIVATE', 'INSTITUTION_UPSERT'];
  const ALLOWED_ROLES = new Set(['DIRETOR_ADMINISTRATIVO', 'PRESIDENTE', 'VICE_PRESIDENTE']);
  const Cal = typeof f4ActivitiesDate_ === 'function'
    ? f4ActivitiesDate_()
    : { civilDate: n => Utilities.formatDate(new Date(n), 'America/Cuiaba', 'yyyy-MM-dd') };
  const hash = v => C.hash(F.encode(v));
  const hex = x => typeof x === 'string' && /^[a-f0-9]{64}$/.test(x);

  function hasActiveSubstitution(get, boardId, personId, functionId, now) {
    const sub = get('institutionalPresidentialSubstitutions/current') || get('institutionalRegistryControl/current')?.presidentialSubstitution || null;
    return !!(
      sub &&
      sub.active === true &&
      sub.boardId === boardId &&
      sub.personId === personId &&
      sub.functionId === functionId &&
      Number.isSafeInteger(sub.startsAt) &&
      Number.isSafeInteger(sub.endsAt) &&
      sub.startsAt <= now &&
      now < sub.endsAt &&
      typeof sub.reason === 'string' &&
      sub.reason.trim().length >= 5
    );
  }

  function cleanText(v, max = 500, min = 0) {
    N(typeof v === 'string', 'COMMAND_PAYLOAD_INVALID');
    const cleaned = v.replace(/<script[\s\S]*?<\/script>/gi, '').replace(/<[^>]*>/g, '').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, '').trim();
    N(cleaned.length >= min && cleaned.length <= max, 'COMMAND_PAYLOAD_INVALID');
    return cleaned;
  }

  function resolveAccess(get, config, identity, now) {
    C.destination(config);
    C.exact(identity, ['uid', 'expiresAt']);
    N(C.id(identity.uid) && Number.isSafeInteger(identity.expiresAt) && now < identity.expiresAt, 'ACCESS_REVOKED');
    const settings = f4MemberPortalPrepare_({ config, identity, clock: () => now }).configuration(get);
    const technical = f4DevAdmin_().profile(get, identity.uid, now);
    if (technical) {
      return {
        technical: true,
        personId: f4DevAdmin_().identify(get, identity.uid, now).actor.h.id,
        roleKey: 'DEV_ADMIN',
        policyRefs: [],
        validUntil: Math.min(identity.expiresAt, C.ms(technical.expiresAt), now + 60000)
      };
    }
    const regControl = get('institutionalRegistryControl/current');
    const candidatePolicyIds = [...new Set([
      ...(Array.isArray(settings?.policyIds) ? settings.policyIds : []),
      ...(Array.isArray(regControl?.policyIds) ? regControl.policyIds : [])
    ])];
    N(settings?.enabled === true && candidatePolicyIds.length > 0, 'ACCESS_REVOKED');
    const actor = f4MemberAuthz_().identify(get, identity.uid, now);
    const K = f4MemberAuthzContracts_();
    const matched = [];
    for (const id of candidatePolicyIds) {
      const p = get('memberAuthzPolicies/' + id);
      if (!p || !p.active || p.proofKind !== 'ROLE' || p.targets?.ownPerson) continue;
      K.policy(p);
      if (!(C.ms(p.issuedAt) <= now && now < C.ms(p.expiresAt))) continue;
      const roleKey = p.actorSelector.roleKey;
      if (!ALLOWED_ROLES.has(roleKey)) continue;
      if (roleKey === 'DIRETOR_ADMINISTRATIVO' && p.actorSelector.actorScope !== 'ADMINISTRACAO') continue;
      if (['PRESIDENTE', 'VICE_PRESIDENTE'].includes(roleKey) && p.actorSelector.actorScope !== 'PRESIDENCIA') continue;
      const hasCap = p.capabilities.includes('MEMBERS_INGRESS_EXECUTE') ||
        (p.capabilities.includes('INSTITUTIONAL_CONTACT_EDIT') && p.fieldMasks?.INSTITUTIONAL_CONTACT_EDIT?.includes('courses'));
      if (!hasCap) continue;
      const fn = actor.derived.currentFunctions.find(f =>
        f.roleKey === roleKey &&
        f.group === p.actorSelector.group &&
        f.scopeKey === p.actorSelector.actorScope &&
        actor.actor.M.functionEligible(actor.derived.state.state, actor.actor.d['memberRoleCatalog/' + f.idCargo])
      );
      if (fn) matched.push({ policy: p, fn });
    }
    N(matched.length > 0, 'AUTHORIZATION_DENIED');

    let selected = matched.find(m => m.fn.roleKey === 'PRESIDENTE') ||
      matched.find(m => m.fn.roleKey === 'DIRETOR_ADMINISTRATIVO') ||
      null;
    let substitutionKind = null;
    if (!selected) {
      const viceMatch = matched.find(m => m.fn.roleKey === 'VICE_PRESIDENTE');
      N(viceMatch, 'AUTHORIZATION_DENIED');
      const boardIds = Array.isArray(regControl?.boardIds) && regControl.boardIds.length ? regControl.boardIds : [viceMatch.fn.idDiretoria];
      N(boardIds.includes(viceMatch.fn.idDiretoria), 'AUTHORIZATION_DENIED');
      const comp = f4InstitutionalMinutes_().composition(get, config, viceMatch.fn.idDiretoria, Cal.civilDate(now));
      N(comp.people.some(person => person.personId === actor.binding.idPessoa), 'AUTHORIZATION_DENIED');
      const boardHasPresident = comp.people.some(person => person.functions.some(f => f.roleKey === 'PRESIDENTE'));
      const explicitSub = hasActiveSubstitution(get, viceMatch.fn.idDiretoria, actor.binding.idPessoa, viceMatch.fn.idVigencia, now);
      N(!boardHasPresident || explicitSub, 'PRESIDENTIAL_SUBSTITUTION_REQUIRED');
      selected = viceMatch;
      substitutionKind = !boardHasPresident ? 'PRESIDENTIAL_VACANCY' : 'EXPLICIT_SUBSTITUTION';
    }
    const validUntil = Math.min(
      identity.expiresAt,
      C.ms(actor.state.validUntil),
      C.ms(actor.derived.state.validUntil),
      ...matched.map(m => C.ms(m.policy.expiresAt)),
      now + 60000
    );
    return {
      technical: false,
      personId: actor.binding.idPessoa,
      roleKey: selected.fn.roleKey,
      substitutionKind,
      policyRefs: matched.map(m => ({ id: m.policy.id, revision: m.policy.revision })),
      validUntil
    };
  }

  function permissionsSummary(get, config, identity, now) {
    try {
      const a = resolveAccess(get, config, identity, now);
      return { canManageCourses: true, roleKey: a.roleKey, substitutionKind: a.substitutionKind || null, substitutionRequiredHint: false };
    } catch (e) {
      if (e?.code === 'PRESIDENTIAL_SUBSTITUTION_REQUIRED') {
        return { canManageCourses: false, roleKey: null, substitutionKind: null, substitutionRequiredHint: true };
      }
      if (['ACCESS_REVOKED', 'AUTHORIZATION_DENIED', 'AUTH_BINDING_INVALID', 'M13_AUTHZ_DENIED', 'MEETING_OUTSIDE_BOARD', 'BOARD_COMPOSITION_UNAVAILABLE'].includes(e?.code)) {
        return { canManageCourses: false, roleKey: null, substitutionKind: null, substitutionRequiredHint: false };
      }
      throw e;
    }
  }

  function prepareState(get, queryFn, now, input, operationId, access) {
    N(input && typeof input === 'object' && !Array.isArray(input) && ACTIONS.includes(input.action), 'COMMAND_PAYLOAD_INVALID');
    const regPath = 'memberOperationalConfig/registration', reg = get(regPath);
    N(reg?.schemaVersion === 'member-registration-policy-v1' && C.rev(reg.revision) && reg.revision > 0 && Array.isArray(reg.courseIds), 'PROJECTION_NOT_READY');
    const cIdx = get(COURSE_INDEX_PATH) || { schemaVersion: 'institutional-course-index-v1', revision: 0, courseIds: reg.courseIds.slice() };
    const courseList = Rga.collectCourses(get, queryFn, reg);

    const writes = [];
    let targetId = '', basis = '', beforeSnapshot = null, afterSnapshot = null;

    if (input.action === 'INSTITUTION_UPSERT') {
      C.exact(input, ['action', 'expectedIndexRevision', 'institution', 'basis']);
      N(C.rev(input.expectedIndexRevision) && input.expectedIndexRevision === (cIdx.revision || 0), 'REVISION_CONFLICT');
      const rawInst = input.institution;
      N(rawInst && typeof rawInst === 'object' && !Array.isArray(rawInst), 'COMMAND_PAYLOAD_INVALID');
      C.exact(rawInst, [
        'id', 'name',
        ...(Object.hasOwn(rawInst, 'academicIdDenomination') ? ['academicIdDenomination'] : []),
        ...(Object.hasOwn(rawInst, 'academicIdAcronym') ? ['academicIdAcronym'] : []),
        ...(Object.hasOwn(rawInst, 'active') ? ['active'] : [])
      ]);
      N(C.id(rawInst.id), 'COMMAND_PAYLOAD_INVALID');
      const idCfg = Rga.normalizeAcademicIdConfig(rawInst);
      const prevInsts = (cIdx.institutions && typeof cIdx.institutions === 'object' && !Array.isArray(cIdx.institutions)) ? { ...cIdx.institutions } : {};
      const oldInst = Object.hasOwn(prevInsts, rawInst.id) ? prevInsts[rawInst.id] : null;
      basis = cleanText(input.basis || '', 1000, 10);
      const nextInst = {
        id: rawInst.id,
        name: cleanText(rawInst.name, 160, 2),
        academicIdDenomination: idCfg.academicIdDenomination,
        academicIdAcronym: idCfg.academicIdAcronym,
        active: rawInst.active !== false,
        updatedAt: now
      };
      prevInsts[rawInst.id] = nextInst;
      const nextIdx = {
        schemaVersion: 'institutional-course-index-v1',
        revision: (cIdx.revision || 0) + 1,
        courseIds: Array.isArray(cIdx.courseIds) ? cIdx.courseIds.slice() : reg.courseIds.slice(),
        ...(cIdx.primaryCourseId !== undefined ? { primaryCourseId: cIdx.primaryCourseId } : {}),
        institutions: prevInsts,
        updatedAt: now
      };
      writes.push({ path: COURSE_INDEX_PATH, data: nextIdx });
      return {
        targetId: rawInst.id,
        basis,
        beforeSnapshot: oldInst,
        afterSnapshot: nextInst,
        beforeRevision: cIdx.revision || 0,
        afterRevision: nextIdx.revision,
        baseHash: hash({ cIdx, target: oldInst }),
        writes
      };
    }

    if (input.action === 'COURSE_UPSERT') {
      C.exact(input, ['action', 'expectedCourseRevision', 'expectedPolicyRevision', 'course', ...(Object.hasOwn(input, 'basis') ? ['basis'] : [])]);
      N(C.rev(input.expectedCourseRevision) && C.rev(input.expectedPolicyRevision) && input.expectedPolicyRevision === reg.revision, 'REVISION_CONFLICT');
      const raw = input.course;
      N(raw && typeof raw === 'object' && !Array.isArray(raw), 'COMMAND_PAYLOAD_INVALID');
      C.exact(raw, [
        'id', 'name', 'shortName', 'institution', 'campus', 'academicUnit', 'level',
        ...(Object.hasOwn(raw, 'institutionId') ? ['institutionId'] : []),
        ...(Object.hasOwn(raw, 'academicIdDenomination') ? ['academicIdDenomination'] : []),
        ...(Object.hasOwn(raw, 'academicIdAcronym') ? ['academicIdAcronym'] : []),
        ...(Object.hasOwn(raw, 'patterns') ? ['patterns'] : []),
        ...(Object.hasOwn(raw, 'rgaCodes') ? ['rgaCodes'] : []),
        ...(Object.hasOwn(raw, 'supportsDocumentaryIdentification') ? ['supportsDocumentaryIdentification'] : []),
        'active', 'eligibleForIngress', 'isPrimaryAffiliation', 'applicableFrom', 'applicableTo', 'notes'
      ]);
      N(C.id(raw.id), 'COMMAND_PAYLOAD_INVALID');
      const old = get('memberCourseCatalog/' + raw.id);
      N((old?.revision || 0) === input.expectedCourseRevision, 'REVISION_CONFLICT');
      const inst = cleanText(raw.institution, 120, 1), camp = cleanText(raw.campus, 120, 0);
      const institutionId = Object.hasOwn(raw, 'institutionId')
        ? (raw.institutionId === null || raw.institutionId === '' ? null : (N(C.id(raw.institutionId), 'COMMAND_PAYLOAD_INVALID'), raw.institutionId))
        : (old?.institutionId || null);
      const idCfg = (Object.hasOwn(raw, 'academicIdDenomination') || Object.hasOwn(raw, 'academicIdAcronym'))
        ? Rga.normalizeAcademicIdConfig({
            academicIdDenomination: Object.hasOwn(raw, 'academicIdDenomination') ? raw.academicIdDenomination : old?.academicIdDenomination,
            academicIdAcronym: Object.hasOwn(raw, 'academicIdAcronym') ? raw.academicIdAcronym : old?.academicIdAcronym
          })
        : {
            academicIdDenomination: old?.academicIdDenomination ?? null,
            academicIdAcronym: old?.academicIdAcronym ?? null
          };
      const oldPatterns = old ? Rga.derivePatternsFromCourse(old) : [];
      let patterns = [];
      if (Array.isArray(raw.patterns)) {
        patterns = raw.patterns.map((entry, idx) => Rga.normalizePatternEntry(entry, raw.id, inst, camp, now, access.personId, operationId + '_' + idx, oldPatterns));
      } else if (Array.isArray(raw.rgaCodes)) {
        const legacyCodes = raw.rgaCodes.map(Rga.normalizeRgaCodeEntry);
        patterns = legacyCodes.map((entry, idx) => Rga.normalizePatternEntry({
          id: 'RGA_' + entry.code,
          institution: entry.university || inst,
          campus: entry.campus !== null ? entry.campus : camp,
          mask: '######' + entry.code + '###',
          active: entry.active,
          applicableFrom: entry.applicableFrom,
          applicableTo: entry.applicableTo,
          provenance: 'LEGACY_RGA_CODE',
          notes: entry.notes || ''
        }, raw.id, inst, camp, now, access.personId, operationId + '_' + idx, oldPatterns));
      }
      const rgaCodes = Array.isArray(raw.rgaCodes)
        ? raw.rgaCodes.map(Rga.normalizeRgaCodeEntry)
        : patterns.filter(p => Rga.isUfmtInstitution(p.institution) && /^[0-9#]{6}\d{3}[0-9#]{3}$/.test(p.mask))
            .map(p => ({ code: p.mask.slice(6, 9), active: p.active, campus: p.campus || null, university: p.institution || null, academicUnit: null, applicableFrom: p.applicableFrom, applicableTo: p.applicableTo, notes: p.notes || '' }));
      const active = raw.active !== false;
      const eligibleForIngress = active && raw.eligibleForIngress === true;
      const isPrimary = raw.isPrimaryAffiliation === true;
      const supportsDoc = raw.supportsDocumentaryIdentification === true;
      if (isPrimary) N(active, 'COURSE_PRIMARY_REQUIRED');
      const requiresBasis = !old ||
        (old.eligibleForIngress !== false) !== eligibleForIngress ||
        Boolean(old.isPrimaryAffiliation) !== isPrimary ||
        JSON.stringify(oldPatterns.map(p => ({ mask: p.mask, active: p.active, applicableFrom: p.applicableFrom, applicableTo: p.applicableTo, institution: p.institution, campus: p.campus }))) !==
          JSON.stringify(patterns.map(p => ({ mask: p.mask, active: p.active, applicableFrom: p.applicableFrom, applicableTo: p.applicableTo, institution: p.institution, campus: p.campus })));
      basis = requiresBasis ? cleanText(input.basis || '', 1000, 10) : cleanText(input.basis || '', 1000, 0);
      Rga.validateCatalogPatterns(courseList, raw.id, patterns);
      const appFrom = raw.applicableFrom ? String(raw.applicableFrom).trim() : null;
      const appTo = raw.applicableTo ? String(raw.applicableTo).trim() : null;
      if (appFrom) C.civilStart(appFrom);
      if (appTo) C.civilStart(appTo);
      if (appFrom && appTo) N(appFrom <= appTo, 'COMMAND_PAYLOAD_INVALID');
      const prevHist = Array.isArray(old?.history) ? old.history : [];
      const nextCourse = {
        schemaVersion: 'member-course-v1',
        id: raw.id,
        revision: (old?.revision || 0) + 1,
        name: cleanText(raw.name, 160, 2),
        shortName: cleanText(raw.shortName || '', 60, 0),
        institution: inst,
        ...(institutionId ? { institutionId } : {}),
        ...(idCfg.academicIdDenomination !== null ? { academicIdDenomination: idCfg.academicIdDenomination } : {}),
        ...(idCfg.academicIdAcronym !== null ? { academicIdAcronym: idCfg.academicIdAcronym } : {}),
        campus: camp,
        academicUnit: cleanText(raw.academicUnit || '', 160, 0),
        level: cleanText(raw.level || 'GRADUACAO', 40, 1),
        patterns,
        rgaCodes,
        active,
        eligibleForIngress,
        isPrimaryAffiliation: isPrimary,
        supportsDocumentaryIdentification: supportsDoc,
        applicableFrom: appFrom,
        applicableTo: appTo,
        normativeBasis: basis || (old?.normativeBasis || ''),
        notes: cleanText(raw.notes || '', 500, 0),
        updatedAt: now,
        updatedByPersonId: access.personId,
        history: [...prevHist.slice(-49), {
          operationId,
          action: 'COURSE_UPSERT',
          at: now,
          actorPersonId: access.personId,
          basis,
          active,
          eligibleForIngress,
          isPrimaryAffiliation: isPrimary,
          patterns: patterns.map(p => ({ id: p.id, mask: p.mask, active: p.active, institution: p.institution, campus: p.campus })),
          rgaCodes: rgaCodes.map(c => c.code)
        }]
      };
      beforeSnapshot = old || null;
      afterSnapshot = nextCourse;
      targetId = raw.id;
      writes.push({ path: 'memberCourseCatalog/' + raw.id, data: nextCourse });
      if (isPrimary) {
        for (const other of courseList) {
          if (other.id !== raw.id && other.isPrimaryAffiliation === true) {
            writes.push({ path: 'memberCourseCatalog/' + other.id, data: { ...other, revision: (other.revision || 1) + 1, isPrimaryAffiliation: false, updatedAt: now, updatedByPersonId: access.personId } });
          }
        }
      }
      const nextCourseIds = eligibleForIngress ? [...new Set([...reg.courseIds, raw.id])] : reg.courseIds.filter(id => id !== raw.id);
      if (JSON.stringify(nextCourseIds) !== JSON.stringify(reg.courseIds)) {
        writes.push({ path: regPath, data: { ...reg, revision: reg.revision + 1, courseIds: nextCourseIds } });
      }
      const nextIndexIds = [...new Set([...cIdx.courseIds, raw.id])].sort();
      const nextPrimaryCourseId = isPrimary ? raw.id : (courseList.find(c => c.id !== raw.id && c.isPrimaryAffiliation === true)?.id || cIdx.primaryCourseId || null);
      writes.push({ path: COURSE_INDEX_PATH, data: { schemaVersion: 'institutional-course-index-v1', revision: (cIdx.revision || 0) + 1, courseIds: nextIndexIds, primaryCourseId: nextPrimaryCourseId, ...(cIdx.institutions ? { institutions: cIdx.institutions } : {}), updatedAt: now } });
    } else {
      C.exact(input, ['action', 'courseId', 'expectedCourseRevision', 'expectedPolicyRevision', ...(input.action === 'COURSE_SET_ELIGIBILITY' ? ['eligibleForIngress'] : []), 'basis']);
      N(C.id(input.courseId) && C.rev(input.expectedCourseRevision) && C.rev(input.expectedPolicyRevision) && input.expectedPolicyRevision === reg.revision, 'REVISION_CONFLICT');
      const old = get('memberCourseCatalog/' + input.courseId);
      N(old && old.schemaVersion === 'member-course-v1', 'RESOURCE_NOT_FOUND');
      N(old.revision === input.expectedCourseRevision, 'REVISION_CONFLICT');
      basis = cleanText(input.basis, 1000, 10);
      targetId = old.id;
      beforeSnapshot = old;
      const nextCourse = { ...old, revision: old.revision + 1, normativeBasis: basis, updatedAt: now, updatedByPersonId: access.personId };
      if (input.action === 'COURSE_SET_ELIGIBILITY') {
        N(typeof input.eligibleForIngress === 'boolean', 'COMMAND_PAYLOAD_INVALID');
        if (input.eligibleForIngress) N(old.active === true, 'DOMAIN_STATE_INVALID');
        N(Rga.isEligibleForIngress(old, reg) !== input.eligibleForIngress, 'COMMAND_PAYLOAD_INVALID');
        nextCourse.eligibleForIngress = input.eligibleForIngress;
        const nextCourseIds = input.eligibleForIngress ? [...new Set([...reg.courseIds, old.id])] : reg.courseIds.filter(id => id !== old.id);
        writes.push({ path: regPath, data: { ...reg, revision: reg.revision + 1, courseIds: nextCourseIds } });
      } else if (input.action === 'COURSE_SET_PRIMARY') {
        N(old.active === true, 'DOMAIN_STATE_INVALID');
        N(old.isPrimaryAffiliation !== true, 'COMMAND_PAYLOAD_INVALID');
        nextCourse.isPrimaryAffiliation = true;
        for (const other of courseList) {
          if (other.id !== old.id && other.isPrimaryAffiliation === true) {
            writes.push({ path: 'memberCourseCatalog/' + other.id, data: { ...other, revision: (other.revision || 1) + 1, isPrimaryAffiliation: false, updatedAt: now, updatedByPersonId: access.personId } });
          }
        }
        writes.push({ path: COURSE_INDEX_PATH, data: { schemaVersion: 'institutional-course-index-v1', revision: (cIdx.revision || 0) + 1, courseIds: [...new Set([...cIdx.courseIds, old.id])].sort(), primaryCourseId: old.id, ...(cIdx.institutions ? { institutions: cIdx.institutions } : {}), updatedAt: now } });
      } else {
        N(old.active === true, 'DOMAIN_STATE_INVALID');
        N(old.isPrimaryAffiliation !== true, 'COURSE_PRIMARY_REQUIRED');
        nextCourse.active = false;
        nextCourse.eligibleForIngress = false;
        const nextCourseIds = reg.courseIds.filter(id => id !== old.id);
        if (JSON.stringify(nextCourseIds) !== JSON.stringify(reg.courseIds)) {
          writes.push({ path: regPath, data: { ...reg, revision: reg.revision + 1, courseIds: nextCourseIds } });
        }
      }
      const prevHist = Array.isArray(old.history) ? old.history : [];
      const derivedPatterns = Rga.derivePatternsFromCourse(nextCourse);
      nextCourse.history = [...prevHist.slice(-49), {
        operationId,
        action: input.action,
        at: now,
        actorPersonId: access.personId,
        basis,
        active: nextCourse.active,
        eligibleForIngress: nextCourse.eligibleForIngress !== false,
        isPrimaryAffiliation: nextCourse.isPrimaryAffiliation === true,
        patterns: derivedPatterns.map(p => ({ id: p.id, mask: p.mask, active: p.active, institution: p.institution, campus: p.campus })),
        rgaCodes: (nextCourse.rgaCodes || []).map(c => typeof c === 'string' ? c : c.code)
      }];
      afterSnapshot = nextCourse;
      writes.push({ path: 'memberCourseCatalog/' + old.id, data: nextCourse });
      if (!cIdx.courseIds.includes(old.id)) {
        writes.push({ path: COURSE_INDEX_PATH, data: { schemaVersion: 'institutional-course-index-v1', revision: (cIdx.revision || 0) + 1, courseIds: [...cIdx.courseIds, old.id].sort(), ...(cIdx.institutions ? { institutions: cIdx.institutions } : {}), updatedAt: now } });
      }
    }

    const baseHash = hash({ reg, target: beforeSnapshot });
    return {
      targetId,
      basis,
      beforeSnapshot,
      afterSnapshot,
      beforeRevision: beforeSnapshot?.revision || 0,
      afterRevision: afterSnapshot?.revision || 1,
      baseHash,
      writes
    };
  }

  function preview(tx, queryFn, options, input, operationId = '0'.repeat(32)) {
    const get = p => tx.get(p).data(), now = options.clock();
    const access = resolveAccess(get, options.config, options.identity, now);
    const p = prepareState(get, queryFn, now, input, operationId, access);
    let warnings = [];
    if (input.action === 'COURSE_UPSERT' && p.afterSnapshot) {
      const reg = get('memberOperationalConfig/registration') || { courseIds: [] };
      const allCourses = Rga.collectCourses(get, queryFn, reg);
      try { warnings = Rga.validateCatalogPatterns(allCourses, p.afterSnapshot.id, p.afterSnapshot.patterns || []); } catch {}
    }
    return {
      action: input.action,
      targetId: p.targetId,
      beforeRevision: p.beforeRevision,
      afterRevision: p.afterRevision,
      beforeSnapshot: p.beforeSnapshot,
      afterSnapshot: p.afterSnapshot,
      basis: p.basis,
      roleKey: access.roleKey,
      warnings,
      documentHash: p.baseHash,
      validUntil: access.validUntil
    };
  }

  function digest(config, uid, r) {
    return hash({ projectId: config.projectId, ownerUid: uid, commandType: TYPE, ...r });
  }

  function status(tx, options, key) {
    C.exact(key, ['operationId', 'digest']);
    N(C.op(key.operationId) && hex(key.digest), 'COMMAND_PAYLOAD_INVALID');
    const get = p => tx.get(p).data(), now = options.clock();
    resolveAccess(get, options.config, options.identity, now);
    const r = get('memberCourseCatalogReceipts/' + key.operationId);
    const o = get('commandExecutorOwners/' + key.operationId);
    if (!r) {
      N(!o, 'RECONCILIATION_REQUIRED');
      return { state: 'NOT_ADMITTED', operationId: key.operationId };
    }
    N(r.ownerUid === options.identity.uid && r.digest === key.digest && r.projectId === options.config.projectId && o?.digest === r.digest && o.ownerUid === r.ownerUid && o.commandType === TYPE && r.state === 'COMPLETED', 'ACCESS_REVOKED');
    return r.result;
  }

  function execute(tx, queryFn, options, r) {
    C.exact(r, ['operationId', 'input', 'documentHash', 'validUntil', 'digest']);
    N(C.op(r.operationId) && hex(r.documentHash) && hex(r.digest), 'COMMAND_PAYLOAD_INVALID');
    const { digest: given, ...semantic } = r;
    N(given === digest(options.config, options.identity.uid, semantic), 'OPERATION_CONFLICT');
    const get = p => tx.get(p).data(), now = options.clock();
    if (get('memberCourseCatalogReceipts/' + r.operationId)) {
      return status(tx, options, { operationId: r.operationId, digest: r.digest });
    }
    const access = resolveAccess(get, options.config, options.identity, now);
    const p = prepareState(get, queryFn, now, r.input, r.operationId, access);
    N(p.baseHash === r.documentHash, 'REVISION_CONFLICT');
    N(Number.isSafeInteger(r.validUntil) && now < r.validUntil && r.validUntil <= now + 60000, 'ACCESS_REVOKED');
    for (const prefix of ['commandExecutorOwners', 'commandRequests', 'commandReceipts', 'memberAudit']) {
      N(!get(prefix + '/' + r.operationId), 'OPERATION_CONFLICT');
    }
    const bucket = 'memberCourseCatalogRate/' + C.hash(options.identity.uid).slice(0, 32);
    const oldRate = get(bucket), start = Math.floor(now / 3600000) * 3600000, count = oldRate?.windowStart === start ? oldRate.count : 0;
    N(Number.isInteger(count) && count >= 0 && count < 60, 'RATE_LIMIT_EXCEEDED');

    const fence = get('portalReaderResourceFences/members_operations');
    for (const w of p.writes) tx.set(w.path, w.data);
    if (fence) {
      tx.set('portalReaderResourceFences/members_operations', { ...fence, revision: (fence.revision || 0) + 1, updatedAt: now });
    }
    const stamp = F.Timestamp.fromMillis(now);
    const result = { state: 'COMPLETED', operationId: r.operationId, action: r.input.action, targetId: p.targetId, revision: p.afterRevision };
    const receipt = { schemaVersion: 'member-course-catalog-receipt-v1', projectId: options.config.projectId, operationId: r.operationId, ownerUid: options.identity.uid, actorPersonId: access.personId, commandType: TYPE, digest: r.digest, result, state: 'COMPLETED', at: stamp };
    tx.set(bucket, { windowStart: start, count: count + 1 });
    tx.set('commandExecutorOwners/' + r.operationId, { schemaVersion: 'institutional-command-owner-v1', routeId: 'MEMBERS_COURSE_CATALOG_MANAGE', operationId: r.operationId, commandType: TYPE, activityId: 'memberCourseCatalog/' + p.targetId, ownerUid: options.identity.uid, digest: r.digest, executor: f4CommandExecutorId_(), epoch: 1, createdAt: stamp });
    tx.set('memberCourseCatalogReceipts/' + r.operationId, receipt);
    tx.set('memberAudit/' + r.operationId, { schemaVersion: 'member-course-catalog-audit-v1', operationId: r.operationId, action: r.input.action, targetId: p.targetId, actorPersonId: access.personId, actorUid: options.identity.uid, roleKey: access.roleKey, basis: p.basis, policyRefs: access.policyRefs, result: 'ALLOWED', createdAt: stamp });
    return result;
  }

  function readView(get, queryFn, options, now) {
    const perms = permissionsSummary(get, options.config, options.identity, now);
    N(perms.canManageCourses, 'AUTHORIZATION_DENIED');
    const reg = get('memberOperationalConfig/registration') || { courseIds: [], revision: 0 };
    const allCourses = Rga.collectCourses(get, queryFn, reg);
    const cIdx = get(COURSE_INDEX_PATH) || { revision: 0, institutions: {} };
    const institutions = (cIdx.institutions && typeof cIdx.institutions === 'object' && !Array.isArray(cIdx.institutions))
      ? Object.values(cIdx.institutions).filter(x => x && C.id(x.id)).sort((a, b) => (a.name || '').localeCompare(b.name || '', 'pt-BR'))
      : [];
    const courses = allCourses.map(c => {
      const academicIdMeta = Rga.resolveAcademicIdNomenclature(get, { course: c });
      return {
      id: c.id,
      revision: c.revision || 1,
      name: c.name,
      shortName: c.shortName || '',
      institution: c.institution || '',
      institutionId: c.institutionId || null,
      academicIdDenomination: c.academicIdDenomination || null,
      academicIdAcronym: c.academicIdAcronym || null,
      academicIdLabel: academicIdMeta.label,
      academicIdMeta,
      campus: c.campus || '',
      academicUnit: c.academicUnit || '',
      level: c.level || 'GRADUACAO',
      patterns: Rga.derivePatternsFromCourse(c).map(p => ({
        ...p,
        analysis: (() => {
          try { return Rga.analyzeMask(p.mask, p.institution, p.campus); }
          catch (e) { return { valid: false, errorCode: e.code || 'MASK_INVALID', mask: p.mask, length: p.mask?.length || 0, tokens: [] }; }
        })()
      })),
      rgaCodes: Array.isArray(c.rgaCodes) ? c.rgaCodes.map(Rga.normalizeRgaCodeEntry) : [],
      active: c.active === true,
      eligibleForIngress: Rga.isEligibleForIngress(c, reg),
      definedEligible: c.eligibleForIngress !== false,
      isPrimaryAffiliation: c.isPrimaryAffiliation === true,
      supportsDocumentaryIdentification: c.supportsDocumentaryIdentification === true,
      applicableFrom: c.applicableFrom || null,
      applicableTo: c.applicableTo || null,
      normativeBasis: c.normativeBasis || '',
      notes: c.notes || '',
      updatedAt: c.updatedAt || null,
      history: Array.isArray(c.history) ? c.history.slice(-15).reverse() : []
      };
    });
    const overlapWarnings = [];
    for (const c of allCourses.filter(x => x.active !== false)) {
      try { overlapWarnings.push(...Rga.validateCatalogPatterns(allCourses, c.id, Rga.derivePatternsFromCourse(c))); } catch {}
    }
    return {
      schemaVersion: 'member-course-catalog-view-v1',
      policyRevision: reg.revision || 0,
      indexRevision: cIdx.revision || 0,
      institutions,
      courses,
      defaultAcademicIdLabel: Rga.DEFAULT_ACADEMIC_ID_DENOMINATION,
      primaryCourseId: courses.find(c => c.isPrimaryAffiliation)?.id || null,
      documentaryInstitutions: Array.isArray(reg.documentaryInstitutions) ? reg.documentaryInstitutions : [],
      maskSyntaxHelp: {
        '#': 'Qualquer algarismo (0 a 9)',
        '@': 'Qualquer letra (A a Z)',
        '*': 'Qualquer caractere alfanumérico (A a Z ou 0 a 9)',
        '0-9 / A-Z': 'Valores literais obrigatórios (0 não é curinga)'
      },
      warnings: overlapWarnings,
      canManageCourses: perms.canManageCourses
    };
  }

  return { COURSE_INDEX_PATH, TYPE, ACTIONS, resolveAccess, permissionsSummary, preview, digest, status, execute, readView };
}
