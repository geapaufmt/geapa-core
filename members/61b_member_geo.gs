// Canonical geographic catalog & naturalidade validator (zero runtime external calls).
// Reads bundled IBGE + ISO 3166-1/3166-2 catalog data from CORE_LOCALIDADES_*.
function f4MemberGeo_() {
  const C = f4Core_(), N = C.need;
  const DECLINABLE_COMPLEMENTARY = ['sex', 'birthDate', 'birthplace'];

  function cleanText(raw, max, required = false) {
    N(typeof raw === 'string' && raw.length <= max && !/[\x00-\x08\x0b\x0c\x0e-\x1f<>]/.test(raw), 'COMMAND_PAYLOAD_INVALID');
    const s = raw.trim().replace(/\s+/g, ' ');
    N(!required || s.length >= 2, 'COMMAND_PAYLOAD_INVALID');
    return s;
  }

  function fold(raw) {
    return String(raw || '').trim().normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ');
  }

  function findCountry(code) {
    const target = String(code || '').trim().toUpperCase();
    if (!/^[A-Z]{2}$/.test(target)) return null;
    for (const c of (typeof CORE_LOCALIDADES_PAISES !== 'undefined' ? CORE_LOCALIDADES_PAISES : [])) {
      if (c.codigo === target) return { code: c.codigo, name: c.nome };
    }
    return null;
  }

  function findState(uf) {
    const target = String(uf || '').trim().toUpperCase();
    if (!/^[A-Z]{2}$/.test(target)) return null;
    for (const s of (typeof CORE_LOCALIDADES_UFS !== 'undefined' ? CORE_LOCALIDADES_UFS : [])) {
      if (s.sigla === target) {
        return {
          code: s.sigla,
          ibgeId: s.codigo,
          name: s.nome,
          regionCode: s.regiaoSigla || '',
          regionName: s.regiaoNome || ''
        };
      }
    }
    return null;
  }

  function findMunicipality(uf, code) {
    const state = String(uf || '').trim().toUpperCase();
    const target = String(code || '').replace(/\D/g, '');
    if (!/^[A-Z]{2}$/.test(state) || !/^\d{7}$/.test(target)) return null;
    const list = (typeof CORE_LOCALIDADES_MUNICIPIOS_POR_UF !== 'undefined' && CORE_LOCALIDADES_MUNICIPIOS_POR_UF[state]) || [];
    for (const entry of list) {
      if (String(entry[0]) === target) return { code: target, name: String(entry[1]), uf: state };
    }
    return null;
  }

  function foreignSubdivisionsFor(countryCode) {
    const cc = String(countryCode || '').trim().toUpperCase();
    const map = typeof CORE_LOCALIDADES_SUBDIVISOES_ESTRANGEIRAS !== 'undefined' ? CORE_LOCALIDADES_SUBDIVISOES_ESTRANGEIRAS : {};
    return Array.isArray(map[cc]) ? map[cc] : [];
  }

  function findForeignSubdivision(countryCode, stateCodeOrName) {
    const list = foreignSubdivisionsFor(countryCode);
    if (!list.length) return null;
    const raw = String(stateCodeOrName || '').trim();
    if (!raw) return null;
    const upper = raw.toUpperCase();
    const byCode = list.find(x => x.code.toUpperCase() === upper || x.code.toUpperCase() === countryCode + '-' + upper);
    if (byCode) return byCode;
    const f = fold(raw);
    return list.find(x => fold(x.name) === f) || null;
  }

  function normalizeBirthplace(raw) {
    N(raw && Object.getPrototypeOf(raw) === Object.prototype, 'COMMAND_PAYLOAD_INVALID');
    const allowedKeys = ['countryCode', 'stateCode', 'subdivisionName', 'municipalityCode', 'municipalityName', 'regionCode', 'isCustom'];
    N(Object.keys(raw).every(k => allowedKeys.includes(k)), 'COMMAND_PAYLOAD_INVALID');
    if (Object.hasOwn(raw, 'isCustom')) N(typeof raw.isCustom === 'boolean', 'COMMAND_PAYLOAD_INVALID');
    const isCustom = raw.isCustom === true;
    const country = findCountry(raw.countryCode);
    N(country, 'GEO_LOCALITY_INVALID');

    if (country.code === 'BR') {
      const state = findState(raw.stateCode);
      N(state, 'GEO_LOCALITY_INVALID');
      if (isCustom) {
        const name = cleanText(raw.municipalityName, 120, true);
        if (Object.hasOwn(raw, 'municipalityCode') && raw.municipalityCode !== '' && raw.municipalityCode !== null) {
          N(false, 'GEO_LOCALITY_INVALID');
        }
        return Object.freeze({
          countryCode: 'BR',
          stateCode: state.code,
          subdivisionName: state.name,
          municipalityCode: '',
          municipalityName: name,
          regionCode: state.regionCode,
          isCustom: true
        });
      }
      const mun = findMunicipality(state.code, raw.municipalityCode);
      N(mun, 'GEO_LOCALITY_INVALID');
      if (Object.hasOwn(raw, 'municipalityName') && raw.municipalityName !== null && String(raw.municipalityName).trim() !== '') {
        N(fold(raw.municipalityName) === fold(mun.name), 'GEO_LOCALITY_INVALID');
      }
      return Object.freeze({
        countryCode: 'BR',
        stateCode: state.code,
        subdivisionName: state.name,
        municipalityCode: mun.code,
        municipalityName: mun.name,
        regionCode: state.regionCode,
        isCustom: false
      });
    }

    // Foreign naturalidade: intermediate division is optional and never forced when inapplicable.
    if (Object.hasOwn(raw, 'municipalityCode') && raw.municipalityCode !== '' && raw.municipalityCode !== null) {
      N(false, 'GEO_LOCALITY_INVALID');
    }
    const municipalityName = cleanText(raw.municipalityName, 120, true);
    const catalogSubs = foreignSubdivisionsFor(country.code);
    let stateCode = '';
    let subdivisionName = '';
    const rawStateCode = raw.stateCode ? cleanText(String(raw.stateCode), 24, false).toUpperCase() : '';
    const rawSubName = raw.subdivisionName ? cleanText(String(raw.subdivisionName), 120, false) : '';

    if (catalogSubs.length && !isCustom) {
      if (rawStateCode || rawSubName) {
        const matched = findForeignSubdivision(country.code, rawStateCode || rawSubName);
        N(matched, 'GEO_LOCALITY_INVALID');
        stateCode = matched.code;
        subdivisionName = matched.name;
      }
    } else if (rawStateCode || rawSubName) {
      N(!rawStateCode || /^[A-Z0-9-]{1,24}$/.test(rawStateCode), 'GEO_LOCALITY_INVALID');
      stateCode = rawStateCode;
      subdivisionName = rawSubName || rawStateCode;
    }

    return Object.freeze({
      countryCode: country.code,
      stateCode,
      subdivisionName,
      municipalityCode: '',
      municipalityName,
      regionCode: '',
      isCustom
    });
  }

  function syncFlatFields(bp) {
    if (!bp) {
      return { countryCode: '', stateCode: '', municipalityCode: '', city: '' };
    }
    return {
      countryCode: bp.countryCode,
      stateCode: bp.stateCode || '',
      municipalityCode: bp.municipalityCode || '',
      city: bp.municipalityName || ''
    };
  }

  function projectForCadastral(priv) {
    if (!priv) return null;
    if (priv.birthplace && typeof priv.birthplace === 'object') {
      const bp = priv.birthplace;
      return {
        countryCode: bp.countryCode || null,
        stateCode: bp.stateCode || null,
        subdivisionName: bp.subdivisionName || null,
        municipalityCode: bp.municipalityCode || null,
        municipalityName: bp.municipalityName || null,
        city: bp.municipalityName || null,
        regionCode: bp.regionCode || null,
        isCustom: bp.isCustom === true
      };
    }
    const hasBirthCity = typeof priv.birthCity === 'string' && priv.birthCity.trim() !== '';
    if (hasBirthCity && !priv.city && !priv.countryCode && !priv.stateCode) {
      return { city: priv.birthCity.trim() };
    }
    if (hasBirthCity) {
      return {
        city: priv.birthCity.trim(),
        legacySource: 'birthCity'
      };
    }
    const city = typeof priv.city === 'string' && priv.city.trim() ? priv.city.trim() : null;
    const stateCode = typeof priv.stateCode === 'string' && priv.stateCode.trim() ? priv.stateCode.trim() : null;
    const countryCode = typeof priv.countryCode === 'string' && priv.countryCode.trim() ? priv.countryCode.trim() : null;
    const municipalityCode = typeof priv.municipalityCode === 'string' && priv.municipalityCode.trim() ? priv.municipalityCode.trim() : null;
    if (!city && !stateCode && !countryCode && !municipalityCode) return null;
    return {
      countryCode,
      stateCode,
      municipalityCode,
      city,
      legacySource: 'legacyFields'
    };
  }

  function normalizeDeclinedComplementary(list) {
    N(Array.isArray(list) && list.length <= DECLINABLE_COMPLEMENTARY.length, 'COMMAND_PAYLOAD_INVALID');
    const seen = new Set();
    const out = [];
    for (const k of list) {
      N(typeof k === 'string' && DECLINABLE_COMPLEMENTARY.includes(k) && !seen.has(k), 'COMMAND_PAYLOAD_INVALID');
      seen.add(k);
      out.push(k);
    }
    return out.sort();
  }

  return Object.freeze({
    DECLINABLE_COMPLEMENTARY,
    fold,
    findCountry,
    findState,
    findMunicipality,
    foreignSubdivisionsFor,
    findForeignSubdivision,
    normalizeBirthplace,
    syncFlatFields,
    projectForCadastral,
    normalizeDeclinedComplementary
  });
}
