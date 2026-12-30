'use strict';
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { evaluateCorePrEditorialImpact } = require('../scripts/governance/check-editorial-impact.cjs');

test('Core editorial impact gate bypasses docs, governance and test-only PRs', () => {
  const res = evaluateCorePrEditorialImpact({
    changedFiles: ['docs/governance/README.md', 'tests/core_domain_resolver.test.cjs', 'backend/functions-node/test/foo.test.cjs'],
    prBody: ''
  });
  assert.equal(res.ok, true);
  assert.equal(res.mode, 'NO_FUNCTIONAL_CHANGES');
});

test('Core editorial impact gate accepts Portal sync, pending note, or justified no-impact declaration', () => {
  const files = ['institutional/211_board_procedures.gs'];
  assert.equal(evaluateCorePrEditorialImpact({ changedFiles: files, prBody: 'Editorial-Portal-Sync: geapa-portal#135 (2026.12.29.1)' }).mode, 'PORTAL_SYNC_DECLARED');
  assert.equal(evaluateCorePrEditorialImpact({ changedFiles: files, prBody: 'Sincronizacao-Editorial: 2026.12.29.1' }).mode, 'PORTAL_SYNC_DECLARED');
  assert.equal(evaluateCorePrEditorialImpact({ changedFiles: files, prBody: 'Editorial-Pending: pending-board-procedures-reform' }).mode, 'PENDING_NOTE_DECLARED');
  assert.equal(evaluateCorePrEditorialImpact({ changedFiles: files, prBody: 'Editorial-Impact: none — Ajuste interno de validação sem mudança perceptível.' }).mode, 'NO_IMPACT_JUSTIFIED');
  assert.equal(evaluateCorePrEditorialImpact({ changedFiles: files, prBody: 'Impacto-Editorial: nenhum — Endurecimento de contrato interno sem efeito ao usuário.' }).mode, 'NO_IMPACT_JUSTIFIED');
});

test('Core editorial impact gate rejects functional PRs without editorial declaration or with short reason', () => {
  const files = ['members/109_member_notifications.gs'];
  const missing = evaluateCorePrEditorialImpact({ changedFiles: files, prBody: 'Atualização de domínio.' });
  assert.equal(missing.ok, false);
  assert.equal(missing.mode, 'MISSING_CORE_EDITORIAL_DECLARATION');

  const short = evaluateCorePrEditorialImpact({ changedFiles: files, prBody: 'Editorial-Impact: none — ok' });
  assert.equal(short.ok, false);

  const multilineEmpty = evaluateCorePrEditorialImpact({ changedFiles: files, prBody: 'Editorial-Impact: none —\n\n## Verificações\n- ok' });
  assert.equal(multilineEmpty.ok, false);
});
