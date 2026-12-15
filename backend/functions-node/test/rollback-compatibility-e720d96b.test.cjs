'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const cp = require('node:child_process');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const fs = require('node:fs');
const { encode: encodeFirestoreValue } = require('../src/firestore.cjs');

const REPO_ROOT = path.resolve(__dirname, '../../..');
const OLD_REV = 'e720d96b833040412297773581d4450a8c158663';

function hasRevision(rev) {
  try {
    cp.execFileSync('git', ['-C', REPO_ROOT, 'cat-file', '-e', `${rev}^{commit}`], { stdio: 'ignore' });
    return true;
  } catch {
    return false;
  }
}

function buildDomainFromRevision(rev) {
  const sourcesCfg = JSON.parse(
    cp.execFileSync('git', ['-C', REPO_ROOT, 'show', `${rev}:backend/functions-node/core-sources.json`], { encoding: 'utf8' })
  );
  const concatenated = sourcesCfg.paths
    .map(relPath => `// === ${relPath} ===\n` + cp.execFileSync('git', ['-C', REPO_ROOT, 'show', `${rev}:${relPath}`], { encoding: 'utf8' }))
    .join('\n');
  const portJs = cp.execFileSync('git', ['-C', REPO_ROOT, 'show', `${rev}:backend/functions-node/src/domain-port.js`], { encoding: 'utf8' });
  const script = new vm.Script(concatenated, { filename: `rev-${rev.slice(0, 8)}.gs` });

  return function createOldDomain(io) {
    const deny = () => {
      throw Object.assign(new Error('EXTERNAL_SERVICE_DISABLED'), { code: 'EXTERNAL_SERVICE_DISABLED' });
    };
    const utilities = {
      DigestAlgorithm: { SHA_256: 'sha256', SHA_512: 'sha512', MD5: 'md5' },
      Charset: { UTF_8: 'utf8' },
      computeDigest: (alg, v) => [...crypto.createHash(alg).update(typeof v === 'string' ? v : Buffer.from(v.map(x => x & 255))).digest()].map(x => (x > 127 ? x - 256 : x)),
      newBlob: v => ({ getBytes: () => [...Buffer.from(v)], getDataAsString: () => Buffer.from(v).toString('utf8') }),
      base64Encode: v => Buffer.from(v.map(x => x & 255)).toString('base64'),
      base64Decode: v => [...Buffer.from(v, 'base64')],
      formatDate: (d, tz, pat) => {
        const dt = d instanceof Date ? d : new Date(d);
        const parts = Object.fromEntries(new Intl.DateTimeFormat('en-CA', {
          timeZone: tz || 'America/Cuiaba', year: 'numeric', month: '2-digit', day: '2-digit',
          hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23'
        }).formatToParts(dt).map(p => [p.type, p.value]));
        if (pat === 'HH:mm') return `${parts.hour}:${parts.minute}`;
        if (pat === "yyyy-MM-dd'T'HH:mm:ss") return `${parts.year}-${parts.month}-${parts.day}T${parts.hour}:${parts.minute}:${parts.second}`;
        if (pat === 'dd/MM/yyyy HH:mm') return `${parts.day}/${parts.month}/${parts.year} ${parts.hour}:${parts.minute}`;
        return `${parts.year}-${parts.month}-${parts.day}`;
      }
    };
    const ctx = vm.createContext({
      Utilities: utilities,
      __io: io,
      __profileJson: JSON.stringify({ environment: 'DEV', projectId: 'geapa-convergencia-dev', executor: 'CANONICAL_TEST', namespace: '' }),
      console: { log: () => {}, warn: () => {}, error: () => {} }
    }, { codeGeneration: { strings: false, wasm: false } });
    for (const k of ['UrlFetchApp', 'ScriptApp', 'PropertiesService', 'Session', 'SpreadsheetApp', 'DriveApp', 'GmailApp', 'MailApp', 'LockService', 'CacheService']) {
      ctx[k] = new Proxy({}, { get: () => deny });
    }
    script.runInContext(ctx, { timeout: 10000 });
    vm.runInContext(portJs, ctx, { timeout: 10000 });
    return {
      run(code, input) {
        ctx.__input = JSON.stringify(input ?? null);
        return vm.runInContext(`JSON.stringify((()=>{const input=JSON.parse(__input);return (${code})(input);})())`, ctx, { timeout: 10000 });
      }
    };
  };
}

test(`Rollback compatibility empirical check against Core & Worker baseline ${OLD_REV.slice(0, 8)}`, { skip: !hasRevision(OLD_REV) }, () => {
  const createOldDomain = buildDomainFromRevision(OLD_REV);
  const { seed } = require('./fixtures.cjs');
  const { decode } = require('../src/firestore.cjs');
  const seeded = seed();
  const seededDocs = Object.fromEntries(Object.entries(seeded.docs).map(([k, v]) => [k, decode({ mapValue: v })]));
  const basePriv = {
    schemaVersion: 'm1-memberPrivateProfiles-v2',
    id: 'PES-000001',
    revision: 2,
    origin: 'M13_COMMAND',
    idPessoa: 'PES-000001',
    contactEmail: 'syn1@example.invalid',
    academicReference: ''
  };

  const newFieldPayloads = {
    birthplace: { countryCode: 'BR', stateCode: 'MT', municipalityCode: '5107909', municipalityName: 'Sinop' },
    declinedComplementary: ['sex', 'birthDate'],
    entrySemester: '2026/1',
    entrySemesterSource: 'RGA_DERIVED',
    phoneConfirmationStatus: 'HISTORICAL_UNCONFIRMED',
    phoneConfirmedAt: 1797292800000,
    academicHistory: 'Monitoria em Fitotecnia'
  };

  const docs = {
    ...seededDocs,
    'memberPrivateProfiles/PES-000001': { ...basePriv },
    'memberCourseCatalog/AGRONOMIA_UFMT_SINOP': {
      schemaVersion: 'member-course-v1',
      id: 'AGRONOMIA_UFMT_SINOP',
      revision: 2,
      name: 'Engenharia Agronômica',
      shortName: 'Agronomia',
      institution: 'UFMT',
      campus: 'Sinop',
      academicUnit: 'ICAA',
      level: 'GRADUACAO',
      patterns: [{ id: 'PAT_801', courseId: 'AGRONOMIA_UFMT_SINOP', institution: 'UFMT', campus: 'Sinop', mask: '######801###', length: 12, active: true }],
      rgaCodes: [{ code: '801', active: true, campus: 'Sinop', university: 'UFMT', academicUnit: 'ICAA' }],
      active: true,
      eligibleForIngress: true,
      isPrimaryAffiliation: true,
      supportsDocumentaryIdentification: false,
      requiresOtherName: false,
      history: []
    },
    'institutionalIdentity/current': { schemaVersion: 'institutional-identity-v1', revision: 1 },
    'publicInstitutional/current': { schemaVersion: 'geapa-public-institutional-v1', id: 'current', published: true, sanitized: true },
    'institutionalCourseIndex/current': { schemaVersion: 'institutional-course-index-v1', revision: 1, courseIds: ['AGRONOMIA_UFMT_SINOP'] }
  };

  const makeIo = () => raw => {
    const req = JSON.parse(raw);
    if (req.kind === 'get') return JSON.stringify(docs[req.path] ? encodeFirestoreValue(docs[req.path]) : null);
    if (req.kind === 'getAll') return JSON.stringify(req.paths.map(p => (docs[p] ? encodeFirestoreValue(docs[p]) : null)));
    if (req.kind === 'inspect') return JSON.stringify({ environment: 'DEV', projectId: 'geapa-convergencia-dev', database: '(default)', readSet: [] });
    return 'null';
  };
  const oldDomain = createOldDomain(makeIo());

  // 1. Every single new profile field breaks e720d96b f4MemberProfileContract_.validate due to C.exact(v, keys)
  for (const [field, value] of Object.entries(newFieldPayloads)) {
    const withOneNewField = { ...basePriv, [field]: value };
    assert.throws(
      () => oldDomain.run('(v) => f4MemberProfileContract_().validate(v)', withOneNewField),
      /SCHEMA_INVALID|COMMAND_PAYLOAD_INVALID|M1_SCHEMA_INVALID/,
      `Expected ${OLD_REV.slice(0, 8)} validate() to reject ${field}`
    );
  }

  // 2. Old f4MemberModel_.derive succeeds on legacy basePriv, then fails with M1_SCHEMA_INVALID as soon as new profile fields exist
  const aggPaths = docs['memberAggregateHeads/PES-000001'].paths;
  const govKeys = Object.keys(docs).filter(p =>
    p.startsWith('memberRoleCatalog/') ||
    p.startsWith('memberGovernanceBoards/') ||
    p.startsWith('memberGovernanceTerms/') ||
    p.startsWith('memberGovernanceBoardTerms/')
  );
  const modelKeys = [...new Set([...aggPaths, ...govKeys])];
  const baselineDerive = JSON.parse(oldDomain.run('(a) => {' +
    'const get = p => nodeTx.get(p).data();' +
    'const ctl = get("memberAuthorityControl/MEMBERS");' +
    'const agg = Object.fromEntries(a.modelKeys.map(p => [p, get(p)]));' +
    'const derived = f4MemberModel_(true, ctl).derive(agg, a.pid, a.rev, a.now);' +
    'return { state: derived.state.state };' +
  '}', { modelKeys, pid: 'PES-000001', rev: docs['memberAggregateHeads/PES-000001'].revision, now: seeded.now }));
  assert.equal(typeof baselineDerive.state, 'string');

  docs['memberPrivateProfiles/PES-000001'] = { ...basePriv, ...newFieldPayloads };
  assert.throws(
    () => oldDomain.run('(a) => {' +
      'const get = p => nodeTx.get(p).data();' +
      'const ctl = get("memberAuthorityControl/MEMBERS");' +
      'const agg = Object.fromEntries(a.modelKeys.map(p => [p, get(p)]));' +
      'return f4MemberModel_(true, ctl).derive(agg, a.pid, a.rev, a.now);' +
    '}', {
      modelKeys,
      pid: 'PES-000001',
      rev: docs['memberAggregateHeads/PES-000001'].revision,
      now: seeded.now
    }),
    /M1_SCHEMA_INVALID|SCHEMA_INVALID/,
    'Expected e720d96b f4MemberModel_.derive() to reject new profile fields'
  );

  // 3. Old f4MemberProfileContract_.detail & enriched course catalog & absence of V1 modules
  docs['memberPrivateProfiles/PES-000001'] = { ...basePriv, courseId: 'AGRONOMIA_UFMT_SINOP', ...newFieldPayloads };
  const compatReport = JSON.parse(oldDomain.run('(a) => {' +
    'const courseCatalogCmdAbsent = (typeof f4MemberCourseCatalogCommands_ === "undefined");' +
    'const regMissing = (typeof f4InstitutionalRegistry_ === "undefined");' +
    'const det = f4MemberProfileContract_().detail(a.docs, "PES-000001", p => a.docs[p] || null);' +
    'let selfPatchFails = false;' +
    'try { f4MemberProfileContract_().patch({ declinedComplementary: ["sex"] }, true, "2026-12-15"); } catch { selfPatchFails = true; }' +
    'let corrFails = false;' +
    'try { f4MemberProfileCorrectionContract_ ? f4MemberProfileCorrectionContract_().submit({ field: "entrySemester", value: "2026/1", reason: "Correcao sintetica", personRevision: 1 }) : (corrFails = true); } catch { corrFails = true; }' +
    'return { courseCatalogCmdAbsent, regMissing, detCourseLabel: det.courseLabel, hasDeclinedInOldDetail: Object.hasOwn(det, "declinedComplementary"), selfPatchFails, entrySemesterCorrectionFails: corrFails };' +
    '}', { docs }));

  assert.equal(compatReport.courseCatalogCmdAbsent, true);
  assert.equal(compatReport.regMissing, true);
  assert.equal(compatReport.detCourseLabel, 'Engenharia Agronômica');
  assert.equal(compatReport.hasDeclinedInOldDetail, false);
  assert.equal(compatReport.selfPatchFails, true);
  assert.equal(compatReport.entrySemesterCorrectionFails, true);

  // 4. Old Worker board-automation state discovery ignores non-member collections & validates institutionalGovernance safely when unaffected by profile writes
  const workerRunOut = JSON.parse(oldDomain.run('() => {' +
    'const A = f4BoardAutomation_();' +
    'const get = p => nodeTx.get(p).data();' +
    'const v = f4InstitutionalGovernance_().state(get);' +
    'return { govRecords: v.records.length, hasControlCheck: typeof A.control === "function" };' +
    '}', {}));
  assert.equal(workerRunOut.hasControlCheck, true);
  assert.ok(Number.isInteger(workerRunOut.govRecords));

  // 5. Persist sanitized artifact if running locally under geapa-core repo context (optional check, harmless)
  if (fs.existsSync('C:/GEAPA-NOVO/verificacoes-locais/data-privacy-2026-etapa2bcd')) {
    fs.writeFileSync(
      'C:/GEAPA-NOVO/verificacoes-locais/data-privacy-2026-etapa2bcd/rollback-compatibility-e720d96b-report.json',
      JSON.stringify({
        checkedRevision: OLD_REV,
        evaluatedAtUtc: new Date().toISOString(),
        rejectedProfileFields: Object.keys(newFieldPayloads),
        memberModelDeriveFailsOnNewFields: true,
        oldSelfPatchFailsOnNewFields: compatReport.selfPatchFails,
        entrySemesterCorrectionFails: compatReport.entrySemesterCorrectionFails,
        enrichedCourseCatalogReadCompat: compatReport.detCourseLabel === 'Engenharia Agronômica',
        newModulesAbsentInOldRev: {
          courseCatalogCommandsAbsent: compatReport.courseCatalogCmdAbsent,
          institutionalRegistryAbsent: compatReport.regMissing
        },
        workerGovernanceReadUneffected: workerRunOut.hasControlCheck,
        conclusion: 'DIRECT_DOWNGRADE_TO_E720D96B_FORBIDDEN_AFTER_FIRST_NEW_FIELD_WRITE'
      }, null, 2)
    );
  }
});
