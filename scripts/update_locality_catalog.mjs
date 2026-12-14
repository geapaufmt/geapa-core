import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import process from 'node:process';

const root = path.resolve(import.meta.dirname, '..');
const source = 'https://servicodados.ibge.gov.br/api/docs/localidades';
const isoSubdivisionSource = 'https://salsa.debian.org/iso-codes-team/iso-codes/-/raw/main/data/iso_3166-2.json';
const apiVersion = '1.1.0';
const catalogDate = new Date().toISOString().slice(0, 10);

const FOREIGN_SUBDIVISION_COUNTRIES = new Set([
  'AR', 'BO', 'CA', 'CL', 'CO', 'DE', 'EC', 'ES', 'FR', 'GB', 'IT', 'JP', 'MX', 'PE', 'PT', 'PY', 'US', 'UY', 'VE'
]);

const RESERVED_REGION_CODES = new Set([
  'AA', 'AC', 'AN', 'BU', 'CP', 'CQ', 'CS', 'DD', 'DG', 'DY', 'EA', 'EU', 'EZ', 'FX',
  'HV', 'IC', 'NH', 'NT', 'QM', 'QN', 'QO', 'QP', 'QQ', 'QR', 'QS', 'QT', 'QU', 'QV',
  'QW', 'QX', 'QY', 'QZ', 'RH', 'SU', 'TA', 'TP', 'UK', 'UN', 'VD', 'XA', 'XB', 'XC',
  'XD', 'XE', 'XF', 'XG', 'XH', 'XI', 'XJ', 'XK', 'XL', 'XM', 'XN', 'XO', 'XP', 'XQ',
  'XR', 'XS', 'XT', 'XU', 'XV', 'XW', 'XX', 'XY', 'XZ', 'YD', 'YU', 'ZR', 'ZZ'
]);

async function readJson(url) {
  const response = await fetch(url, { headers: { accept: 'application/json' } });
  if (!response.ok) throw new Error(`CATALOG_HTTP_${response.status}:${url}`);
  return response.json();
}

function normalizeOfficialText(value) {
  const text = String(value || '').trim();
  // O endpoint de paises ocasionalmente declara UTF-8 para bytes interpretados
  // como latin1. Corrige somente a assinatura inequivoca de mojibake.
  return /(?:Ã.|Â.)/.test(text) ? Buffer.from(text, 'latin1').toString('utf8') : text;
}

function sha256(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex');
}

const [countriesRaw, statesRaw, municipalitiesRaw, iso3166_2Raw] = await Promise.all([
  readJson('https://servicodados.ibge.gov.br/api/v1/localidades/paises'),
  readJson('https://servicodados.ibge.gov.br/api/v1/localidades/estados?orderBy=nome'),
  readJson('https://servicodados.ibge.gov.br/api/v1/localidades/municipios?orderBy=nome'),
  readJson(isoSubdivisionSource)
]);

const countryByCode = new Map();
for (const item of countriesRaw) {
  const codigo = String(item?.id?.['ISO-ALPHA-2'] || '').toUpperCase();
  const nome = normalizeOfficialText(item?.nome);
  if (/^[A-Z]{2}$/.test(codigo) && nome) {
    countryByCode.set(codigo, { codigo, nome });
  }
}

const dn = new Intl.DisplayNames(['pt-BR'], { type: 'region' });
for (let i = 65; i <= 90; i++) {
  for (let j = 65; j <= 90; j++) {
    const code = String.fromCharCode(i, j);
    if (RESERVED_REGION_CODES.has(code) || countryByCode.has(code)) continue;
    try {
      const label = dn.of(code);
      if (label && label !== code && !/^\d+$/.test(label)) {
        countryByCode.set(code, { codigo: code, nome: String(label).trim() });
      }
    } catch {
      // ignore unsupported region codes
    }
  }
}

const countries = [...countryByCode.values()]
  .sort((a, b) => a.nome.localeCompare(b.nome, 'pt-BR'));

const states = statesRaw
  .map((item) => ({
    codigo: Number(item.id),
    sigla: String(item.sigla || '').toUpperCase(),
    nome: normalizeOfficialText(item.nome),
    regiaoSigla: String(item?.regiao?.sigla || '').toUpperCase(),
    regiaoNome: normalizeOfficialText(item?.regiao?.nome || '')
  }))
  .filter((item) => item.codigo && /^[A-Z]{2}$/.test(item.sigla) && item.nome)
  .sort((a, b) => a.nome.localeCompare(b.nome, 'pt-BR'));

const municipalities = municipalitiesRaw.map((item) => {
  const uf = item?.['regiao-imediata']?.['regiao-intermediaria']?.UF || item?.microrregiao?.mesorregiao?.UF || {};
  return { codigo: String(item.id || ''), nome: normalizeOfficialText(item.nome), uf: String(uf.sigla || '').toUpperCase() };
}).filter((item) => /^\d{7}$/.test(item.codigo) && item.nome && /^[A-Z]{2}$/.test(item.uf));

const byState = Object.fromEntries(states.map((state) => [
  state.sigla,
  municipalities
    .filter((item) => item.uf === state.sigla)
    .sort((a, b) => a.nome.localeCompare(b.nome, 'pt-BR') || a.codigo.localeCompare(b.codigo))
    .map((item) => [item.codigo, item.nome])
]));

const foreignSubdivisions = {};
for (const cc of [...FOREIGN_SUBDIVISION_COUNTRIES].sort()) {
  foreignSubdivisions[cc] = [];
}
for (const entry of (iso3166_2Raw?.['3166-2'] || [])) {
  const code = String(entry?.code || '').trim().toUpperCase();
  const [cc] = code.split('-');
  if (!FOREIGN_SUBDIVISION_COUNTRIES.has(cc)) continue;
  if (entry?.parent) continue;
  if (cc === 'GB' && !['Country', 'Province'].includes(String(entry?.type || ''))) continue;
  const name = normalizeOfficialText(entry?.name);
  if (!code || !name) continue;
  foreignSubdivisions[cc].push({ code, name });
}
for (const cc of Object.keys(foreignSubdivisions)) {
  foreignSubdivisions[cc].sort((a, b) => a.name.localeCompare(b.name, 'pt-BR') || a.code.localeCompare(b.code));
}

const metadata = {
  fonte: 'IBGE API de Localidades',
  fonteUrl: source,
  fontesComplementares: [
    { nome: 'ISO 3166-1 (CLDR/Unicode)', escopo: 'Paises e territorios ISO alpha-2 em pt-BR' },
    { nome: 'Debian iso-codes (ISO 3166-2)', escopo: 'Subdivisoes estrangeiras selecionadas (LGPL-2.1+)', url: isoSubdivisionSource }
  ],
  apiVersao: apiVersion,
  catalogoGeradoEm: catalogDate,
  quantidadePaises: countries.length,
  quantidadeUfs: states.length,
  quantidadeMunicipios: municipalities.length,
  quantidadePaisesComSubdivisaoEstrangeira: Object.keys(foreignSubdivisions).length
};

const js = [
  '/** Arquivo gerado por scripts/update_locality_catalog.mjs. Nao editar manualmente. */',
  `var CORE_LOCALIDADES_CATALOGO_META = Object.freeze(${JSON.stringify(metadata)});`,
  `var CORE_LOCALIDADES_PAISES = Object.freeze(${JSON.stringify(countries)});`,
  `var CORE_LOCALIDADES_UFS = Object.freeze(${JSON.stringify(states)});`,
  `var CORE_LOCALIDADES_MUNICIPIOS_POR_UF = Object.freeze(${JSON.stringify(byState)});`,
  `var CORE_LOCALIDADES_SUBDIVISOES_ESTRANGEIRAS = Object.freeze(${JSON.stringify(foreignSubdivisions)});`,
  ''
].join('\n');

fs.writeFileSync(path.join(root, 'legacy', '39a_core_locality_catalog_data.gs'), js, 'utf8');

const portalArg = process.argv.find((arg) => arg.startsWith('--portal-output='));
if (portalArg) {
  const target = path.resolve(root, portalArg.slice('--portal-output='.length));
  fs.mkdirSync(path.dirname(target), { recursive: true });
  fs.writeFileSync(target, `${JSON.stringify({ metadata, countries, states, municipalities, foreignSubdivisions }, null, 2)}\n`, 'utf8');
}

const portalGeoArg = process.argv.find((arg) => arg.startsWith('--portal-geo-dir='));
if (portalGeoArg) {
  const geoDir = path.resolve(root, portalGeoArg.slice('--portal-geo-dir='.length));
  const brDir = path.join(geoDir, 'br');
  fs.mkdirSync(brDir, { recursive: true });

  const portalCountries = countries
    .map((c) => ({
      code: c.codigo,
      name: c.nome,
      hasSubdivisions: c.codigo === 'BR' || (Array.isArray(foreignSubdivisions[c.codigo]) && foreignSubdivisions[c.codigo].length > 0)
    }))
    .sort((a, b) => {
      if (a.code === 'BR') return -1;
      if (b.code === 'BR') return 1;
      return a.name.localeCompare(b.name, 'pt-BR');
    });

  const portalBrStates = states.map((s) => ({
    code: s.sigla,
    ibgeId: s.codigo,
    name: s.nome,
    regionCode: s.regiaoSigla,
    regionName: s.regiaoNome
  }));

  const fileHashes = {};
  const writeAsset = (rel, payload) => {
    const content = Buffer.from(JSON.stringify(payload) + '\n', 'utf8');
    const outPath = path.join(geoDir, rel);
    fs.mkdirSync(path.dirname(outPath), { recursive: true });
    fs.writeFileSync(outPath, content);
    fileHashes[rel.replaceAll('\\', '/')] = sha256(content).slice(0, 12);
  };

  writeAsset('countries.json', portalCountries);
  writeAsset('br-states.json', portalBrStates);
  writeAsset('foreign-subdivisions.json', foreignSubdivisions);
  for (const s of states) {
    writeAsset(`br/${s.sigla}.json`, byState[s.sigla] || []);
  }

  const manifest = {
    schemaVersion: 1,
    version: sha256(JSON.stringify(fileHashes)).slice(0, 16),
    generatedAt: catalogDate,
    sources: metadata.fontesComplementares.concat([{ nome: metadata.fonte, url: metadata.fonteUrl }]),
    counts: {
      countries: portalCountries.length,
      brStates: portalBrStates.length,
      brMunicipalities: municipalities.length,
      foreignSubdivisionCountries: Object.keys(foreignSubdivisions).length
    },
    files: fileHashes
  };
  fs.writeFileSync(path.join(geoDir, 'manifest.json'), JSON.stringify(manifest, null, 2) + '\n', 'utf8');
}

console.log(JSON.stringify(metadata));
