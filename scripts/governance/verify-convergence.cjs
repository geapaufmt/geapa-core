#!/usr/bin/env node
'use strict';

const fs = require('node:fs');
const path = require('node:path');
const zlib = require('node:zlib');
const { execFileSync } = require('node:child_process');

const {
  CORE_ROOT,
  GOVERNANCE_DIR,
  REGISTRY_PATH,
  DERIVED_MD_PATH,
  buildDerivedMarkdown,
  buildWorkbookSpec,
  buildWorkbookBuffer
} = require('./generate-convergence-artifacts.cjs');

const SCHEMA_PATH = path.join(GOVERNANCE_DIR, 'convergence-registry.schema.json');

const BASELINE_HISTORICAL_IDS = {
  campanhas: [
    'CAMP-01', 'CAMP-02', 'CAMP-03', 'CAMP-04', 'CAMP-05', 'CAMP-06', 'CAMP-07',
    'CAMP-08', 'CAMP-09', 'CAMP-10', 'CAMP-11', 'CAMP-12', 'CAMP-13', 'CAMP-14'
  ],
  funcionalidades: [
    'FUNC-A01', 'FUNC-A02', 'FUNC-A03', 'FUNC-A04', 'FUNC-A05', 'FUNC-A06', 'FUNC-A07', 'FUNC-A08', 'FUNC-A09',
    'FUNC-B01', 'FUNC-B02', 'FUNC-B03', 'FUNC-B04', 'FUNC-B05',
    'FUNC-C01', 'FUNC-C02', 'FUNC-C03', 'FUNC-C04', 'FUNC-C05', 'FUNC-C06', 'FUNC-C07',
    'FUNC-D01', 'FUNC-D02', 'FUNC-D03', 'FUNC-D04', 'FUNC-D05',
    'FUNC-E01', 'FUNC-E02', 'FUNC-E03', 'FUNC-E04', 'FUNC-E05', 'FUNC-E06', 'FUNC-E07',
    'FUNC-F01', 'FUNC-F02', 'FUNC-F03', 'FUNC-F04',
    'FUNC-G01', 'FUNC-G02', 'FUNC-G03', 'FUNC-G04',
    'FUNC-H01', 'FUNC-H02', 'FUNC-H03',
    'FUNC-I01', 'FUNC-I02', 'FUNC-I03', 'FUNC-I04', 'FUNC-I05',
    'FUNC-J01', 'FUNC-J02', 'FUNC-J03', 'FUNC-J04', 'FUNC-J05'
  ],
  dependencias: [
    'DEP-01', 'DEP-02', 'DEP-03', 'DEP-04', 'DEP-05', 'DEP-06', 'DEP-07',
    'DEP-08', 'DEP-09', 'DEP-10', 'DEP-11', 'DEP-12', 'DEP-13'
  ],
  conflitos: ['CONFL-01', 'CONFL-02', 'CONFL-03', 'CONFL-04', 'CONFL-05', 'CONFL-06', 'CONFL-07'],
  decisoes: [
    'DEC-SIS-01', 'DEC-SIS-02', 'DEC-SIS-03', 'DEC-SIS-04', 'DEC-SIS-05',
    'DEC-SIS-06', 'DEC-SIS-07', 'DEC-SIS-08', 'DEC-SIS-09', 'DEC-SIS-10',
    'DEC-SIS-11', 'DEC-SIS-12', 'DEC-SIS-13', 'DEC-SIS-14', 'DEC-SIS-15',
    'DEC-SIS-16', 'DEC-SIS-17', 'DEC-SIS-18', 'DEC-SIS-19', 'DEC-SIS-20'
  ]
};

function resolveRef(rootSchema, ref) {
  if (!ref.startsWith('#/')) throw new Error(`Unsupported $ref: ${ref}`);
  const parts = ref.slice(2).split('/');
  let cur = rootSchema;
  for (const part of parts) {
    cur = cur?.[part];
  }
  if (!cur) throw new Error(`Unresolved $ref: ${ref}`);
  return cur;
}

function getJsonType(val) {
  if (val === null) return 'null';
  if (Array.isArray(val)) return 'array';
  return typeof val;
}

function validateAgainstSchema(value, schemaNode, rootSchema, ptr, errors) {
  if (!schemaNode || typeof schemaNode !== 'object') return;
  if (schemaNode.$ref) {
    validateAgainstSchema(value, resolveRef(rootSchema, schemaNode.$ref), rootSchema, ptr, errors);
    return;
  }

  if (schemaNode.type !== undefined) {
    const allowedTypes = Array.isArray(schemaNode.type) ? schemaNode.type : [schemaNode.type];
    const actualType = getJsonType(value);
    if (!allowedTypes.includes(actualType)) {
      errors.push(`${ptr}: expected type ${allowedTypes.join('|')}, got ${actualType}`);
      return;
    }
  }

  if (schemaNode.const !== undefined && value !== schemaNode.const) {
    errors.push(`${ptr}: expected const ${JSON.stringify(schemaNode.const)}, got ${JSON.stringify(value)}`);
  }

  if (schemaNode.enum !== undefined && !schemaNode.enum.includes(value)) {
    errors.push(`${ptr}: value ${JSON.stringify(value)} not in enum [${schemaNode.enum.join(', ')}]`);
  }

  if (typeof value === 'string') {
    if (schemaNode.minLength !== undefined && value.length < schemaNode.minLength) {
      errors.push(`${ptr}: string length ${value.length} < minLength ${schemaNode.minLength}`);
    }
    if (schemaNode.pattern !== undefined) {
      const re = new RegExp(schemaNode.pattern);
      if (!re.test(value)) {
        errors.push(`${ptr}: string "${value}" does not match pattern ${schemaNode.pattern}`);
      }
    }
  }

  if (Array.isArray(value)) {
    if (schemaNode.minItems !== undefined && value.length < schemaNode.minItems) {
      errors.push(`${ptr}: array length ${value.length} < minItems ${schemaNode.minItems}`);
    }
    if (schemaNode.items) {
      value.forEach((item, idx) => {
        validateAgainstSchema(item, schemaNode.items, rootSchema, `${ptr}[${idx}]`, errors);
      });
    }
  }

  if (value && typeof value === 'object' && !Array.isArray(value)) {
    if (Array.isArray(schemaNode.required)) {
      for (const req of schemaNode.required) {
        if (!Object.prototype.hasOwnProperty.call(value, req)) {
          errors.push(`${ptr}: missing required property "${req}"`);
        }
      }
    }
    const props = schemaNode.properties || {};
    if (schemaNode.additionalProperties === false) {
      for (const key of Object.keys(value)) {
        if (!Object.prototype.hasOwnProperty.call(props, key)) {
          errors.push(`${ptr}: additional property "${key}" is not allowed`);
        }
      }
    }
    for (const [key, propSchema] of Object.entries(props)) {
      if (Object.prototype.hasOwnProperty.call(value, key)) {
        validateAgainstSchema(value[key], propSchema, rootSchema, `${ptr}.${key}`, errors);
      }
    }
  }
}

function unzipEntries(buf) {
  const entries = new Map();
  let eocdPos = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      eocdPos = i;
      break;
    }
  }
  if (eocdPos === -1) throw new Error('EOCD not found in XLSX ZIP');
  const cdSize = buf.readUInt32LE(eocdPos + 12);
  const cdOffset = buf.readUInt32LE(eocdPos + 16);
  const totalEntries = buf.readUInt16LE(eocdPos + 10);

  let pos = cdOffset;
  for (let i = 0; i < totalEntries; i++) {
    if (buf.readUInt32LE(pos) !== 0x02014b50) throw new Error('Invalid ZIP central header');
    const compMethod = buf.readUInt16LE(pos + 10);
    const compSize = buf.readUInt32LE(pos + 20);
    const uncompSize = buf.readUInt32LE(pos + 24);
    const nameLen = buf.readUInt16LE(pos + 28);
    const extraLen = buf.readUInt16LE(pos + 30);
    const commentLen = buf.readUInt16LE(pos + 32);
    const localOffset = buf.readUInt32LE(pos + 42);
    const name = buf.toString('utf8', pos + 46, pos + 46 + nameLen);

    const lNameLen = buf.readUInt16LE(localOffset + 26);
    const lExtraLen = buf.readUInt16LE(localOffset + 28);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    const compSlice = buf.subarray(dataStart, dataStart + compSize);
    const raw = compMethod === 0 ? compSlice : zlib.inflateRawSync(compSlice);
    if (raw.length !== uncompSize) throw new Error(`Size mismatch for ${name}`);
    entries.set(name, raw.toString('utf8'));
    pos += 46 + nameLen + extraLen + commentLen;
  }
  if (pos !== cdOffset + cdSize) throw new Error('ZIP central directory size mismatch');
  return entries;
}

function collectFilesRecursive(dir) {
  const out = [];
  if (!fs.existsSync(dir)) return out;
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) out.push(...collectFilesRecursive(full));
    else if (entry.isFile()) out.push(full);
  }
  return out;
}

function tryReadOriginMainRegistry() {
  try {
    const raw = execFileSync('git', ['show', 'origin/main:docs/governance/convergence-registry.json'], {
      cwd: CORE_ROOT,
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore']
    });
    return JSON.parse(raw);
  } catch {
    return null;
  }
}

function validateRegistry(reg, schema, prevOriginReg = null) {
  const errors = [];
  const check = (cond, msg) => {
    if (!cond) errors.push(msg);
  };

  // 1. Full recursive JSON Schema Draft 2020-12 structural validation
  validateAgainstSchema(reg, schema, schema, '$', errors);

  check(
    JSON.stringify(reg.vocabularies?.maturityStates) === JSON.stringify(schema.$defs.maturityState.enum),
    'vocabularies.maturityStates diverges from schema'
  );
  check(
    JSON.stringify(reg.vocabularies?.axisStates) === JSON.stringify(schema.$defs.axisState.enum),
    'vocabularies.axisStates diverges from schema'
  );

  // 2. ID Uniqueness & Referential Integrity
  const seenIds = new Set();
  const registerId = (id, kind) => {
    check(typeof id === 'string' && id.length > 0, `${kind}: missing id`);
    check(!seenIds.has(id), `Duplicate ID detected: ${id}`);
    seenIds.add(id);
  };

  const campaignIds = new Set();
  for (const c of reg.campanhas || []) {
    registerId(c.id, 'campanha');
    campaignIds.add(c.id);
  }

  const funcIds = new Set();
  for (const f of reg.funcionalidades || []) {
    registerId(f.id, 'funcionalidade');
    funcIds.add(f.id);
    if (f.campaignId !== null) {
      check(campaignIds.has(f.campaignId), `${f.id}: unknown campaignId "${f.campaignId}"`);
    }
  }

  for (const f of reg.funcionalidades || []) {
    for (const depId of f.dependencies || []) {
      check(funcIds.has(depId), `${f.id}: referenced functionality "${depId}" not found`);
    }
  }
  for (const c of reg.campanhas || []) {
    for (const depCamp of c.dependencies || []) {
      check(campaignIds.has(depCamp), `${c.id}: referenced campaign "${depCamp}" not found`);
    }
  }

  for (const bw of reg.branches_worktrees || []) registerId(bw.id, 'branches_worktrees');
  for (const d of reg.dependencias || []) {
    registerId(d.id, 'dependencia');
    for (const cid of d.relatedCampaignIds || []) {
      check(campaignIds.has(cid), `${d.id}: unknown campaign ref "${cid}"`);
    }
  }
  for (const cf of reg.conflitos || []) {
    registerId(cf.id, 'conflito');
    for (const cid of cf.campaignIds || []) {
      check(campaignIds.has(cid), `${cf.id}: unknown campaign ref "${cid}"`);
    }
  }
  const decIds = new Set();
  for (const dec of reg.decisoes || []) {
    registerId(dec.id, 'decisao');
    decIds.add(dec.id);
  }
  for (const b of reg.baselines || []) registerId(b.id, 'baseline');
  for (const p of reg.pendencias || []) registerId(p.id, 'pendencia');
  for (const e of reg.estrategias_aproveitamento || []) registerId(e.id, 'estrategia');

  // 3. Historical ID Preservation (Static Baseline + Monotonic Check vs origin/main)
  for (const [colName, expectedIds] of Object.entries(BASELINE_HISTORICAL_IDS)) {
    const actualSet = new Set((reg[colName] || []).map((x) => x.id));
    for (const reqId of expectedIds) {
      check(actualSet.has(reqId), `Historical ID missing/removed in ${colName}: ${reqId}`);
    }
  }
  if (prevOriginReg) {
    for (const colName of ['campanhas', 'funcionalidades', 'dependencias', 'conflitos', 'decisoes']) {
      const actualSet = new Set((reg[colName] || []).map((x) => x.id));
      for (const prevItem of prevOriginReg[colName] || []) {
        check(actualSet.has(prevItem.id), `Previously published ID removed from ${colName}: ${prevItem.id}`);
      }
    }
  }

  // 4. Sustainable Cross-Field Consistency & Traceable Decision Transitions
  for (const f of reg.funcionalidades || []) {
    if (f.state === 'OPERATIONAL') {
      check(f.deploymentAndEnablement?.enabledInProd === true, `${f.id}: OPERATIONAL requires enabledInProd=true`);
      check(f.deploymentAndEnablement?.prod !== 'DISABLED_IN_PROD', `${f.id}: OPERATIONAL cannot have prod=DISABLED_IN_PROD`);
      check(f.axes?.repoIntegration?.state === 'INTEGRATED', `${f.id}: OPERATIONAL requires axes.repoIntegration=INTEGRATED`);
      check(f.axes?.artifactDeployment?.state === 'PROD_DEPLOYED', `${f.id}: OPERATIONAL requires axes.artifactDeployment=PROD_DEPLOYED`);
    }
    if (f.deploymentAndEnablement?.prod === 'DISABLED_IN_PROD') {
      check(f.deploymentAndEnablement?.enabledInProd === false, `${f.id}: DISABLED_IN_PROD requires enabledInProd=false`);
      check(f.state !== 'OPERATIONAL', `${f.id}: cannot be OPERATIONAL when prod=DISABLED_IN_PROD`);
    }
    if (f.state === 'DEV_VALIDATED') {
      const homState = f.axes?.homologation?.state;
      check(homState !== 'PLANNED' && homState !== 'NOT_APPLICABLE', `${f.id}: DEV_VALIDATED requires homologation evidence beyond ${homState}`);
    }
  }

  for (const dec of reg.decisoes || []) {
    const hasConcreteEvidence = Array.isArray(dec.evidence) && dec.evidence.length > 0 && dec.evidence.every((e) => typeof e === 'string' && e.trim().length > 2);
    if (dec.status === 'APPROVED') {
      check(hasConcreteEvidence, `${dec.id}: APPROVED decision must have concrete evidence`);
    }
    if (dec.supersededBy !== undefined) {
      check(dec.status === 'SUPERSEDED', `${dec.id}: supersededBy requires status=SUPERSEDED`);
      check(decIds.has(dec.supersededBy), `${dec.id}: supersededBy target "${dec.supersededBy}" not found`);
      check(dec.supersededBy !== dec.id, `${dec.id}: supersededBy cannot reference itself`);
    }
    if (dec.status === 'SUPERSEDED') {
      const hasReplacementRef = typeof dec.supersededBy === 'string' && decIds.has(dec.supersededBy) && dec.supersededBy !== dec.id;
      const hasTraceableReplacement = hasConcreteEvidence && typeof dec.resumo === 'string' && dec.resumo.trim().length > 10;
      check(hasReplacementRef || hasTraceableReplacement, `${dec.id}: SUPERSEDED decision must cite supersededBy or concrete replacement evidence`);
    }
  }

  return errors;
}

function main() {
  const errors = [];
  const check = (cond, msg) => {
    if (!cond) errors.push(msg);
  };

  check(fs.existsSync(SCHEMA_PATH), 'Missing convergence-registry.schema.json');
  check(fs.existsSync(REGISTRY_PATH), 'Missing convergence-registry.json');
  if (errors.length) {
    console.error('VERIFY_CONVERGENCE_FAIL:\n' + errors.map((e) => ` - ${e}`).join('\n'));
    process.exit(1);
  }

  const schema = JSON.parse(fs.readFileSync(SCHEMA_PATH, 'utf8'));
  const reg = JSON.parse(fs.readFileSync(REGISTRY_PATH, 'utf8'));
  const prevOriginReg = tryReadOriginMainRegistry();
  errors.push(...validateRegistry(reg, schema, prevOriginReg));

  // 5. Derived Markdown Exact Parity Check
  check(fs.existsSync(DERIVED_MD_PATH), 'Missing docs/governance/derived/RESUMO-CONVERGENCIA-DERIVADO.md');
  if (fs.existsSync(DERIVED_MD_PATH)) {
    const actualMd = fs.readFileSync(DERIVED_MD_PATH, 'utf8');
    const expectedMd = buildDerivedMarkdown(reg);
    check(actualMd === expectedMd, 'RESUMO-CONVERGENCIA-DERIVADO.md is out of sync with convergence-registry.json');
  }

  // 6. In-Memory OOXML Workbook Generation & Structural Verification (zero temp disk I/O)
  const { buffer, sheets } = buildWorkbookBuffer(reg);
  const zip = unzipEntries(buffer);
  check(zip.has('[Content_Types].xml'), 'XLSX missing [Content_Types].xml');
  check(zip.has('xl/workbook.xml'), 'XLSX missing xl/workbook.xml');
  check(zip.has('xl/styles.xml'), 'XLSX missing xl/styles.xml');
  const wbXml = zip.get('xl/workbook.xml') || '';
  const sheetNames = [...wbXml.matchAll(/<sheet name="([^"]+)"/g)].map((m) => m[1]);
  const spec = buildWorkbookSpec(reg);
  check(sheetNames.length === spec.length, `XLSX sheet count ${sheetNames.length} != ${spec.length}`);
  sheets.forEach((s, idx) => {
    const sXml = zip.get(`xl/worksheets/sheet${idx + 1}.xml`) || '';
    const rowMatches = [...sXml.matchAll(/<row r="(\d+)"/g)];
    check(rowMatches.length - 1 === s.rows.length, `XLSX sheet ${s.name} row count mismatch`);
  });

  // 7. Security, Zero-PII & No Local Absolute Paths Check across docs/governance and scripts/governance
  const govFiles = [
    ...collectFilesRecursive(GOVERNANCE_DIR),
    ...collectFilesRecursive(path.join(CORE_ROOT, 'scripts', 'governance'))
  ];
  const driveAbsRegex = /(file:\/\/\/|(?:^|[\s"'`(])[A-Za-z]:[/\\]{1,2}[A-Za-z0-9_.\-]|(?:^|[\s"'`(])\\\\[A-Za-z0-9_.\-]+\\|(?:^|[\s"'`(])(?:\/Users\/|\/home\/|\/tmp\/|\/var\/|\/opt\/|\/etc\/|\/mnt\/))/;
  const cpfPunctRegex = /\b\d{3}\.\d{3}\.\d{3}-\d{2}\b/;
  const cpfKeyedRawRegex = /\bcpf\b[^0-9]{0,12}\d{11}\b/i;
  const pesIndividualIdRegex = /\bPES-\d{4,}\b/;
  const secretRegex = /(AIza[0-9A-Za-z_-]{20,}|BEGIN [A-Z ]*PRIVATE KEY|Bearer\s+[A-Za-z0-9\-._~+/]+=*)/;
  const emailRegex = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g;
  const allowedEmails = new Set(['ouvidoria@ufmt.br']);

  for (const filePath of govFiles) {
    const rel = path.relative(CORE_ROOT, filePath).replaceAll('\\', '/');
    const txt = fs.readFileSync(filePath, 'utf8');
    // For verify-convergence.cjs itself, strip regex literals on known check lines before testing path patterns
    const scanTxt = rel === 'scripts/governance/verify-convergence.cjs'
      ? txt.replace(/const driveAbsRegex = .*?;/, '').replace(/const pesIndividualIdRegex = .*?;/, '')
      : txt;
    check(!driveAbsRegex.test(scanTxt), `Forbidden local/absolute path pattern in versioned file: ${rel}`);
    check(!cpfPunctRegex.test(scanTxt), `Punctuated CPF pattern detected in ${rel}`);
    check(!cpfKeyedRawRegex.test(scanTxt), `Unpunctuated CPF pattern near "cpf" detected in ${rel}`);
    check(!pesIndividualIdRegex.test(scanTxt), `Individual person PES-* identifier detected in ${rel}`);
    check(!secretRegex.test(scanTxt), `Secret/token pattern detected in ${rel}`);
    const emails = scanTxt.match(emailRegex) || [];
    for (const em of emails) {
      check(allowedEmails.has(em.toLowerCase()), `Unexpected email "${em}" in ${rel}`);
    }
  }

  if (errors.length > 0) {
    console.error('VERIFY_CONVERGENCE_FAIL:');
    for (const e of errors) console.error(' -', e);
    process.exit(1);
  }

  console.log('VERIFY_PASS:', {
    schemaVersion: reg.schemaVersion,
    lastVerifiedAt: reg.lastVerifiedAt,
    campanhas: reg.campanhas.length,
    funcionalidades: reg.funcionalidades.length,
    branchesWorktrees: reg.branches_worktrees.length,
    dependencias: reg.dependencias.length,
    conflitos: reg.conflitos.length,
    decisoes: reg.decisoes.length,
    baselines: reg.baselines.length,
    pendencias: reg.pendencias.length,
    priorizacao: reg.priorizacao.length,
    estrategias: reg.estrategias_aproveitamento.length,
    checkedFiles: govFiles.length
  });
}

if (require.main === module) {
  main();
}

module.exports = {
  validateRegistry,
  main
};
