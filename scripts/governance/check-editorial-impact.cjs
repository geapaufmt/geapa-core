'use strict';
const cp = require('node:child_process');
const path = require('node:path');

const ROOT = path.resolve(__dirname, '../..');

const CORE_FUNCTIONAL_PATTERNS = [
  /^institutional\//,
  /^members\//,
  /^activities\//,
  /^editorial\//,
  /^shared\//,
  /^backend\/functions-node\/src\//
];

function isCoreFunctionalFile(filePath) {
  const norm = String(filePath || '').replaceAll('\\', '/');
  return CORE_FUNCTIONAL_PATTERNS.some((rx) => rx.test(norm));
}

function evaluateCorePrEditorialImpact({ changedFiles, prBody = '' }) {
  const normFiles = changedFiles.map((f) => String(f || '').replaceAll('\\', '/'));
  const functional = normFiles.filter(isCoreFunctionalFile);
  if (!functional.length) {
    return { ok: true, mode: 'NO_FUNCTIONAL_CHANGES', reason: 'No Core functional domain files changed.' };
  }

  const body = String(prBody || '');
  const syncMatch = body.match(/^(?:Editorial-Portal-Sync|Sincronizacao-Editorial):[ \t]*([^\r\n]+)$/im);
  if (syncMatch && syncMatch[1].trim().length >= 5) {
    return { ok: true, mode: 'PORTAL_SYNC_DECLARED', reason: syncMatch[1].trim() };
  }

  const pendingMatch = body.match(/^(?:Editorial-Pending|Pendencia-Editorial):[ \t]*([a-z0-9][a-z0-9-]{2,80})[ \t]*$/im);
  if (pendingMatch) {
    return { ok: true, mode: 'PENDING_NOTE_DECLARED', reason: pendingMatch[1].trim() };
  }

  const noImpactMatch = body.match(/^(?:Editorial-Impact:[ \t]*none|Impacto-Editorial:[ \t]*nenhum)[ \t]*(?:—|--|-|:)[ \t]*([^\r\n]+)$/im);
  if (noImpactMatch && noImpactMatch[1].trim().length >= 15) {
    return { ok: true, mode: 'NO_IMPACT_JUSTIFIED', reason: noImpactMatch[1].trim() };
  }

  return {
    ok: false,
    mode: 'MISSING_CORE_EDITORIAL_DECLARATION',
    functional,
    reason: 'Core functional files changed without declaring Editorial-Portal-Sync, Editorial-Pending, or Editorial-Impact: none — <reason> in the PR description.'
  };
}

function gitChangedFiles(baseSha, headSha) {
  const range = baseSha && headSha ? `${baseSha}...${headSha}` : 'origin/main...HEAD';
  const out = cp.execFileSync('git', ['diff', '--name-only', range], { cwd: ROOT, encoding: 'utf8' });
  return out.split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
}

function runCli() {
  const changedFiles = gitChangedFiles(process.env.BASE_SHA, process.env.HEAD_SHA);
  const res = evaluateCorePrEditorialImpact({
    changedFiles,
    prBody: process.env.PR_BODY || ''
  });
  console.log(JSON.stringify(res));
  if (!res.ok) process.exit(1);
}

module.exports = {
  CORE_FUNCTIONAL_PATTERNS,
  isCoreFunctionalFile,
  evaluateCorePrEditorialImpact
};

if (require.main === module) {
  runCli();
}
