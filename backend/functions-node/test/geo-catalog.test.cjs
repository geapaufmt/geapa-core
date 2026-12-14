'use strict';
Object.assign(process.env, {
  GEAPA_RUNTIME: 'EMULATOR',
  GEAPA_PILOT_MODE: 'SHARED_DEV',
  GCLOUD_PROJECT: 'demo-geapa-functions-local',
  FUNCTIONS_EMULATOR: 'true',
  FIRESTORE_EMULATOR_HOST: '127.0.0.1:8187',
  FIREBASE_AUTH_EMULATOR_HOST: '127.0.0.1:9197'
});

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { createDomain } = require('../src/domain.cjs');

test('Geographic catalog bundle: offline IBGE + ISO 3166-1/2 data counts and zero network calls', () => {
  const calls = [];
  const domain = createDomain(req => {
    calls.push(req);
    return 'null';
  });
  const stats = JSON.parse(domain.run(`() => {
    const munTotal = Object.values(CORE_LOCALIDADES_MUNICIPIOS_POR_UF).reduce((acc, arr) => acc + arr.length, 0);
    return {
      countries: CORE_LOCALIDADES_PAISES.length,
      ufs: CORE_LOCALIDADES_UFS.length,
      municipalities: munTotal,
      foreignCountries: Object.keys(CORE_LOCALIDADES_SUBDIVISOES_ESTRANGEIRAS).length,
      sinop: f4MemberGeo_().findMunicipality('MT', '5107909'),
      brazil: f4MemberGeo_().findCountry('br'),
      usSubdivisions: f4MemberGeo_().foreignSubdivisionsFor('US').length
    };
  }`, {}));

  assert.equal(calls.length, 0);
  assert.equal(stats.countries, 249);
  assert.equal(stats.ufs, 27);
  assert.equal(stats.municipalities, 5571);
  assert.equal(stats.foreignCountries, 19);
  assert.equal(stats.sinop.name, 'Sinop');
  assert.equal(stats.sinop.code, '5107909');
  assert.equal(stats.brazil.code, 'BR');
  assert.ok(stats.usSubdivisions >= 50);
});

test('f4MemberGeo_: validates BR IBGE, BR custom fallback, foreign optional subdivision, and cross-field sync', () => {
  const domain = createDomain(() => 'null');

  // Valid BR IBGE municipality (Sinop - MT - Centro-Oeste)
  const sinop = JSON.parse(domain.run(`(r) => {
    const geo = f4MemberGeo_();
    const bp = geo.normalizeBirthplace(r);
    return { bp, flat: geo.syncFlatFields(bp), proj: geo.projectForCadastral({ birthplace: bp }) };
  }`, { countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909' }));
  assert.equal(sinop.bp.municipalityName, 'Sinop');
  assert.equal(sinop.bp.subdivisionName, 'Mato Grosso');
  assert.equal(sinop.bp.regionCode, 'CO');
  assert.equal(sinop.bp.isCustom, false);
  assert.deepEqual(sinop.flat, {
    countryCode: 'BR',
    stateCode: 'MT',
    municipalityCode: '5107909',
    city: 'Sinop',
    birthCity: 'Sinop'
  });
  assert.equal(sinop.proj.city, 'Sinop');
  assert.equal(sinop.proj.regionCode, 'CO');

  // Controlled custom fallback inside BR keeps municipalityCode empty
  const customBr = JSON.parse(domain.run(`(r) => f4MemberGeo_().normalizeBirthplace(r)`, {
    countryCode: 'BR', stateCode: 'MT', municipalityName: 'Gleba Celeste (Histórico)', isCustom: true
  }));
  assert.equal(customBr.isCustom, true);
  assert.equal(customBr.municipalityCode, '');
  assert.equal(customBr.municipalityName, 'Gleba Celeste (Histórico)');

  // Foreign country with optional subdivision (Portugal without subdivision vs US California)
  const foreign = JSON.parse(domain.run(`(r) => {
    const geo = f4MemberGeo_();
    const pt = geo.normalizeBirthplace(r.pt);
    const us = geo.normalizeBirthplace(r.us);
    return { pt, us, ptFlat: geo.syncFlatFields(pt) };
  }`, {
    pt: { countryCode: 'PT', municipalityName: 'Coimbra' },
    us: { countryCode: 'US', stateCode: 'CA', municipalityName: 'Davis' }
  }));
  assert.equal(foreign.pt.countryCode, 'PT');
  assert.equal(foreign.pt.stateCode, '');
  assert.equal(foreign.pt.municipalityName, 'Coimbra');
  assert.equal(foreign.ptFlat.stateCode, '');
  assert.equal(foreign.us.stateCode, 'US-CA');
  assert.equal(foreign.us.subdivisionName, 'California');

  // Rejects invalid country, mismatched BR UF/IBGE code, custom flag with IBGE code, or invalid foreign subdivision
  assert.throws(() => domain.run(`(r) => f4MemberGeo_().normalizeBirthplace(r)`, {
    countryCode: 'XX', municipalityName: 'Atlantis'
  }), /GEO_LOCALITY_INVALID/);
  assert.throws(() => domain.run(`(r) => f4MemberGeo_().normalizeBirthplace(r)`, {
    countryCode: 'BR', stateCode: 'SP', municipalityCode: '5107909'
  }), /GEO_LOCALITY_INVALID/);
  assert.throws(() => domain.run(`(r) => f4MemberGeo_().normalizeBirthplace(r)`, {
    countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909', municipalityName: 'Outro', isCustom: true
  }), /GEO_LOCALITY_INVALID/);
  assert.throws(() => domain.run(`(r) => f4MemberGeo_().normalizeBirthplace(r)`, {
    countryCode: 'US', stateCode: 'ZZ', municipalityName: 'Springfield'
  }), /GEO_LOCALITY_INVALID/);
});
