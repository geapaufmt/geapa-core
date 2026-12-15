'use strict';
const crypto = require('node:crypto');

// Pure deterministic incorporation plan from verified repository/canonical sources
// into institutionalIdentity/current, memberCourseCatalog, institutionalCourseIndex/current,
// and (optionally) publicInstitutional/current. Zero fabricated courses or links.
function normalizeText(value, fallback = '') {
  const trimmed = typeof value === 'string' ? value.trim() : '';
  return trimmed || fallback;
}

function stableProjectionEqual(a, b) {
  if (!a || !b) return false;
  const clean = obj => {
    if (obj === null || typeof obj !== 'object') return obj;
    if (Array.isArray(obj)) return obj.map(clean);
    const out = {};
    for (const k of Object.keys(obj).sort()) {
      if (['updatedAt', 'publishedAt', 'revision', 'sourceRevision', 'sourceHash', 'lastOperationId'].includes(k)) continue;
      out[k] = clean(obj[k]);
    }
    return out;
  };
  return JSON.stringify(clean(a)) === JSON.stringify(clean(b));
}

function hashIdentity(doc) {
  const canonical = v => {
    if (Array.isArray(v)) return v.map(canonical);
    if (v && typeof v === 'object') {
      return Object.fromEntries(Object.keys(v).sort().map(k => [k, canonical(v[k])]));
    }
    return v;
  };
  return crypto.createHash('sha256').update(JSON.stringify(canonical(doc))).digest('hex');
}

function planInstitutionalIncorporation({ docs = {}, now = Date.now(), actorPersonId = 'SYSTEM_INCORPORATION', publishPublic = false }) {
  const reg = docs['memberOperationalConfig/registration'] || { schemaVersion: 'member-registration-policy-v1', revision: 1, courseIds: [] };
  const mailBrand = docs['memberOperationalConfig/mailBrand'] || null;
  const dirIdentity = docs['institutionalDirectory/identity'] || null;
  const existingIdentity = docs['institutionalIdentity/current'] || null;
  const existingCourseIndex = docs['institutionalCourseIndex/current'] || null;
  const existingPublic = docs['publicInstitutional/current'] || null;
  const existingHistory = docs['institutionalIdentityHistory/current'] || null;

  const dirVal = id => dirIdentity?.records?.find(r => r.id === id)?.fields?.find(f => f.label === 'Valor')?.value || '';
  const mb = mailBrand?.values || {};

  const officialEmail = normalizeText(mb.officialEmail || dirVal('ID_CONTATO_EMAIL'), 'secretaria.geapaufmt@gmail.com').toLowerCase();
  const slogan = normalizeText(mb.quote || dirVal('ID_LEMA'), '"Cultivar o Conhecimento Para Colher Sabedoria"');
  const instagramRaw = normalizeText(dirVal('ID_CONTATO_INSTAGRAM'), '@geapa.ufmt').replace(/^https?:\/\/(?:www\.)?instagram\.com\//i, '@').replace(/\/$/, '');
  const instagramHandle = instagramRaw ? (instagramRaw.startsWith('@') ? instagramRaw : '@' + instagramRaw) : '@geapa.ufmt';

  // Only proven UFMT Sinop Agronomy course is enriched with its proven RGA mask (######801###).
  const agro = docs['memberCourseCatalog/AGRONOMIA_UFMT_SINOP'] || null;
  const extraCourseWrites = [];
  const courseIds = new Set([...(existingCourseIndex?.courseIds || []), ...(reg.courseIds || [])]);
  if (agro) courseIds.add('AGRONOMIA_UFMT_SINOP');
  for (const [path] of Object.entries(docs)) {
    if (path.startsWith('memberCourseCatalog/')) {
      const c = docs[path];
      if (c?.id) courseIds.add(c.id);
    }
  }

  const existingPrimary = Object.entries(docs)
    .filter(([p]) => p.startsWith('memberCourseCatalog/'))
    .map(([, v]) => v)
    .find(c => c && c.isPrimaryAffiliation === true) || null;

  let needsPrimarySeed = false;
  if (agro) {
    const hasPatterns = Array.isArray(agro.patterns) && agro.patterns.length > 0;
    const has801 = hasPatterns && agro.patterns.some(p => p.mask === '######801###');
    needsPrimarySeed = !existingPrimary && agro.isPrimaryAffiliation !== true;
    if (!has801 || needsPrimarySeed) {
      const nextPatterns = hasPatterns
        ? agro.patterns.slice()
        : [{
            id: 'PAT_UFMT_SINOP_801',
            courseId: 'AGRONOMIA_UFMT_SINOP',
            institution: 'UFMT',
            campus: 'Câmpus Universitário de Sinop',
            mask: '######801###',
            length: 12,
            active: true,
            applicableFrom: null,
            applicableTo: null,
            provenance: 'REGISTRO_ACADEMICO_UFMT_SINOP_EVIDENCIADO',
            notes: 'Código 801 nas posições 7-9 comprovado no repositório Core.',
            updatedAt: now,
            updatedByPersonId: actorPersonId,
            history: [{ operationId: null, action: 'INCORPORATE', at: now, actorPersonId, mask: '######801###', institution: 'UFMT', campus: 'Câmpus Universitário de Sinop', active: true, applicableFrom: null, applicableTo: null, provenance: 'REGISTRO_ACADEMICO_UFMT_SINOP_EVIDENCIADO', basis: 'Incorporação inicial comprovada V1' }]
          }];
      const nextCodes = Array.isArray(agro.rgaCodes) && agro.rgaCodes.length
        ? agro.rgaCodes
        : [{ code: '801', active: true, campus: 'Sinop', university: 'UFMT', academicUnit: 'ICAA', applicableFrom: null, applicableTo: null, notes: 'Incorporação V1 comprovada.' }];
      const nextAgro = {
        ...agro,
        schemaVersion: 'member-course-v1',
        revision: (agro.revision || 0) + 1,
        institution: agro.institution || 'UFMT',
        campus: agro.campus || 'Câmpus Universitário de Sinop',
        academicUnit: agro.academicUnit || 'Instituto de Ciências Agrárias e Ambientais (ICAA)',
        level: agro.level || 'GRADUACAO',
        patterns: nextPatterns,
        rgaCodes: nextCodes,
        active: agro.active !== false,
        eligibleForIngress: agro.eligibleForIngress !== false,
        isPrimaryAffiliation: needsPrimarySeed ? true : agro.isPrimaryAffiliation === true,
        normativeBasis: agro.normativeBasis || 'Ata AGE 26/11/2026 e Regimento Interno GEAPA 2026',
        updatedAt: now,
        updatedByPersonId: actorPersonId
      };
      extraCourseWrites.push({ path: 'memberCourseCatalog/AGRONOMIA_UFMT_SINOP', data: nextAgro });
    }
  }

  const sortedCourseIds = [...courseIds].filter(Boolean).sort();
  const resolvedPrimaryCourseId = existingPrimary?.id
    || (agro && needsPrimarySeed ? 'AGRONOMIA_UFMT_SINOP' : (existingCourseIndex?.primaryCourseId || existingIdentity?.affiliation?.primaryCourseId || null));
  const nextCourseIndex = {
    schemaVersion: 'institutional-course-index-v1',
    revision: (existingCourseIndex?.revision || 0) + 1,
    courseIds: sortedCourseIds,
    ...(resolvedPrimaryCourseId ? { primaryCourseId: resolvedPrimaryCourseId } : {}),
    updatedAt: now
  };

  const alreadyCanonical = existingIdentity?.schemaVersion === 'institutional-identity-v1';
  const nextIdentity = alreadyCanonical ? existingIdentity : {
    schemaVersion: 'institutional-identity-v1',
    id: 'current',
    revision: (existingIdentity?.revision || 0) + 1,
    identity: {
      officialName: normalizeText(mb.orgName, 'Grupo de Estudos e Apoio à Produção Agrícola'),
      officialAcronym: normalizeText(mb.shortName, 'GEAPA'),
      foundedAt: '2022-05-18',
      institutionalNature: 'Grupo de estudos acadêmico sem fins lucrativos vinculado à Universidade Federal de Mato Grosso (UFMT), Câmpus Universitário de Sinop.',
      purposes: 'Promover o ensino, a pesquisa e a extensão universitária na área de produção agrícola, ciência agronômica e integração técnico-científica.',
      mission: existingIdentity?.identity?.mission || 'Articular conhecimento técnico-científico e vivência prática na produção agrícola.',
      vision: existingIdentity?.identity?.vision || 'Ser referência acadêmica regional em formação complementar, pesquisa aplicada e extensão agrícola na Amazônia Mato-grossense.',
      values: existingIdentity?.identity?.values || 'Ética acadêmica, transparência institucional, rigor científico, colaboração e compromisso socioambiental.',
      slogan,
      shortDescription: existingIdentity?.identity?.shortDescription || 'Grupo de Estudos e Apoio à Produção Agrícola da UFMT — Câmpus Universitário de Sinop (ICAA).',
      institutionalDescription: existingIdentity?.identity?.institutionalDescription || 'Fundado em 18 de maio de 2022, o GEAPA congrega estudantes e pesquisadores vinculados à UFMT Sinop para estudos semanais, extensão e formação complementar.',
      logoUrl: existingIdentity?.identity?.logoUrl || '',
      logoAlt: existingIdentity?.identity?.logoAlt || 'Logotipo oficial do GEAPA — UFMT Sinop',
      brandIdentity: {
        primaryColor: normalizeText(mb.greenColor, '#167d0a').toLowerCase(),
        secondaryColor: normalizeText(mb.brownColor, '#5c371a').toLowerCase(),
        accentColor: '#183f32',
        darkColor: normalizeText(mb.blackColor, '#163226').toLowerCase(),
        signatureText: existingIdentity?.identity?.brandIdentity?.signatureText || 'GEAPA · UFMT — Câmpus Universitário de Sinop'
      }
    },
    affiliation: {
      university: normalizeText(mb.universityName, 'Universidade Federal de Mato Grosso'),
      universityAcronym: normalizeText(mb.universityShortName, 'UFMT'),
      campus: 'Câmpus Universitário de Sinop',
      institute: normalizeText(mb.instituteName, 'Instituto de Ciências Agrárias e Ambientais'),
      instituteAcronym: normalizeText(mb.instituteShortName, 'ICAA'),
      primaryCourseId: resolvedPrimaryCourseId || (agro ? 'AGRONOMIA_UFMT_SINOP' : null),
      otherAffiliations: existingIdentity?.affiliation?.otherAffiliations || [],
      municipality: 'Sinop',
      stateCode: 'MT',
      address: 'Av. Alexandre Ferronato, nº 1.200, Setor Industrial, Sinop–MT | CEP 78557-267',
      meetingPlace: existingIdentity?.affiliation?.meetingPlace || 'UFMT — Câmpus Universitário de Sinop (ICAA)',
      institutionalLinks: existingIdentity?.affiliation?.institutionalLinks || [],
      publicVisibility: { showAddress: true, showUniversity: true, showInstitute: true, showPrimaryCourse: !!agro }
    },
    channels: existingIdentity?.channels?.length ? existingIdentity.channels : [
      ...(/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(officialEmail) ? [{
        id: 'CH_PRINCIPAL_EMAIL',
        purpose: 'PRINCIPAL_CONTACT',
        type: 'EMAIL',
        label: 'E-mail oficial da Secretaria',
        value: officialEmail,
        description: 'Canal institucional principal de contato externo e comunicações oficiais.',
        visibility: 'PUBLIC',
        active: true,
        essential: true,
        order: 0,
        showInPublic: true,
        showInMemberArea: true,
        showInCommunications: true,
        audienceTypes: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE'],
        updatedAt: now,
        updatedByPersonId: actorPersonId
      }] : []),
      {
        id: 'CH_INSTAGRAM_OFICIAL',
        purpose: 'PUBLIC_SOCIAL',
        type: 'INSTAGRAM',
        label: 'Instagram institucional',
        value: instagramHandle,
        description: 'Perfil público institucional do GEAPA.',
        visibility: 'PUBLIC',
        active: true,
        essential: false,
        order: 1,
        showInPublic: true,
        showInMemberArea: true,
        showInCommunications: true,
        audienceTypes: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE'],
        updatedAt: now,
        updatedByPersonId: actorPersonId
      },
      {
        id: 'CH_ENDERECO_OFICIAL',
        purpose: 'PHYSICAL_ADDRESS',
        type: 'ADDRESS',
        label: 'Sede acadêmica — UFMT Sinop',
        value: 'Av. Alexandre Ferronato, nº 1.200, Setor Industrial, Sinop–MT | CEP 78557-267',
        description: 'Endereço institucional constante em Ata e Regimento Interno vigente.',
        visibility: 'PUBLIC',
        active: true,
        essential: false,
        order: 2,
        showInPublic: true,
        showInMemberArea: false,
        showInCommunications: false,
        audienceTypes: ['MEMBRO_EFETIVO', 'MEMBRO_INGRESSANTE'],
        updatedAt: now,
        updatedByPersonId: actorPersonId
      }
    ],
    customFields: existingIdentity?.customFields || [],
    updatedAt: now,
    updatedByPersonId: actorPersonId,
    lastOperationId: null
  };

  const validOfficialEmail = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(officialEmail);
  let repairedChannels = false;
  let finalIdentity = nextIdentity;
  if (alreadyCanonical && validOfficialEmail && Array.isArray(existingIdentity.channels)) {
    const updatedChannels = existingIdentity.channels.map(c => {
      if (c && c.type === 'EMAIL' && !String(c.value || '').trim() && c.updatedByPersonId === 'SYSTEM_INCORPORATION') {
        repairedChannels = true;
        return { ...c, value: officialEmail, updatedAt: now };
      }
      return c;
    });
    if (repairedChannels) {
      finalIdentity = {
        ...existingIdentity,
        revision: (existingIdentity.revision || 0) + 1,
        channels: updatedChannels,
        updatedAt: now,
        updatedByPersonId: actorPersonId
      };
    }
  }

  const identityChanged = !alreadyCanonical || repairedChannels;
  const needsPublicSync = publishPublic;
  const primaryCourseId = resolvedPrimaryCourseId || finalIdentity.affiliation?.primaryCourseId;
  const primaryCourseObj = primaryCourseId
    ? (extraCourseWrites.find(w => w.path === 'memberCourseCatalog/' + primaryCourseId)?.data || docs['memberCourseCatalog/' + primaryCourseId] || null)
    : null;
  const pv = finalIdentity.affiliation?.publicVisibility || { showAddress: true, showUniversity: true, showInstitute: true, showPrimaryCourse: true };
  const nextPublic = needsPublicSync ? {
    schemaVersion: 'geapa-public-institutional-v1',
    id: 'current',
    published: true,
    sanitized: true,
    sourceRevision: finalIdentity.revision,
    sourceHash: hashIdentity(finalIdentity),
    publishedAt: now,
    identity: {
      officialName: finalIdentity.identity.officialName,
      officialAcronym: finalIdentity.identity.officialAcronym,
      foundedAt: finalIdentity.identity.foundedAt,
      institutionalNature: finalIdentity.identity.institutionalNature,
      purposes: finalIdentity.identity.purposes,
      mission: finalIdentity.identity.mission,
      vision: finalIdentity.identity.vision,
      values: finalIdentity.identity.values,
      slogan: finalIdentity.identity.slogan,
      shortDescription: finalIdentity.identity.shortDescription,
      institutionalDescription: finalIdentity.identity.institutionalDescription,
      logoUrl: finalIdentity.identity.logoUrl,
      logoAlt: finalIdentity.identity.logoAlt,
      signatureText: finalIdentity.identity.brandIdentity.signatureText || ''
    },
    affiliation: {
      university: pv.showUniversity !== false ? finalIdentity.affiliation.university : '',
      universityAcronym: pv.showUniversity !== false ? finalIdentity.affiliation.universityAcronym : '',
      campus: pv.showUniversity !== false ? finalIdentity.affiliation.campus : '',
      institute: pv.showInstitute !== false ? finalIdentity.affiliation.institute : '',
      instituteAcronym: pv.showInstitute !== false ? finalIdentity.affiliation.instituteAcronym : '',
      municipality: finalIdentity.affiliation.municipality,
      stateCode: finalIdentity.affiliation.stateCode,
      address: pv.showAddress !== false ? finalIdentity.affiliation.address : '',
      meetingPlace: pv.showAddress !== false ? finalIdentity.affiliation.meetingPlace : '',
      primaryCourse: (pv.showPrimaryCourse !== false && primaryCourseObj)
        ? { id: primaryCourseObj.id, name: primaryCourseObj.name, shortName: primaryCourseObj.shortName || '' }
        : null,
      otherAffiliations: finalIdentity.affiliation.otherAffiliations,
      institutionalLinks: finalIdentity.affiliation.institutionalLinks
    },
    channels: finalIdentity.channels
      .filter(c => c.active && c.visibility === 'PUBLIC' && c.showInPublic && c.type !== 'WHATSAPP_GROUP' && !c.purpose.startsWith('WHATSAPP_'))
      .map(c => ({ id: c.id, purpose: c.purpose, type: c.type, label: c.label, value: c.value, description: c.description, order: c.order })),
    customFields: finalIdentity.customFields
      .filter(f => f.active && f.visibility === 'PUBLIC')
      .map(f => ({ id: f.id, key: f.key, label: f.label, type: f.type, value: f.value, scope: f.scope, description: f.description, order: f.order }))
  } : null;

  const writes = [];
  if (identityChanged) writes.push({ path: 'institutionalIdentity/current', data: finalIdentity });
  for (const w of extraCourseWrites) writes.push(w);
  const indexChanged = !existingCourseIndex
    || JSON.stringify(existingCourseIndex.courseIds || []) !== JSON.stringify(sortedCourseIds)
    || (resolvedPrimaryCourseId != null && existingCourseIndex.primaryCourseId !== resolvedPrimaryCourseId);
  if (indexChanged) writes.push({ path: 'institutionalCourseIndex/current', data: nextCourseIndex });
  if (needsPublicSync && (!existingPublic || !stableProjectionEqual(existingPublic, nextPublic))) {
    writes.push({ path: 'publicInstitutional/current', data: nextPublic });
  }

  if (!writes.length) {
    return { noop: true, writes: [], summary: { identityChanged: false, coursesUpdated: 0, publicPublished: false, courseCount: sortedCourseIds.length } };
  }

  const histEvents = Array.isArray(existingHistory?.events) ? existingHistory.events.slice(-199) : [];
  histEvents.push({
    operationId: null,
    action: 'INCORPORATION_SYNC',
    section: 'identity',
    targetId: 'institutionalIdentity/current',
    actorPersonId,
    actorUid: 'SYSTEM_INCORPORATION',
    roleKey: 'SYSTEM_INCORPORATION',
    substitutionKind: null,
    at: now,
    basis: 'Incorporação controlada e idempotente V1 com base em evidências verificadas.',
    before: null,
    after: { courseCount: sortedCourseIds.length, publicPublished: publishPublic },
    revisionBefore: existingIdentity?.revision || 0,
    revisionAfter: identityChanged ? finalIdentity.revision : (existingIdentity?.revision || 1)
  });
  writes.push({
    path: 'institutionalIdentityHistory/current',
    data: { schemaVersion: 'institutional-identity-history-v1', revision: (existingHistory?.revision || 0) + 1, events: histEvents }
  });

  return {
    noop: false,
    writes,
    summary: {
      identityChanged,
      coursesUpdated: extraCourseWrites.length,
      indexChanged,
      publicPublished: publishPublic && writes.some(w => w.path === 'publicInstitutional/current'),
      courseCount: sortedCourseIds.length
    }
  };
}

module.exports = { planInstitutionalIncorporation };
