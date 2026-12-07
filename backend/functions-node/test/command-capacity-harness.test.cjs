'use strict';

// Auto-discovered node:test wrapper for the Onda 2R command capacity harness.
// Runs in-memory against synthetic dense fixtures with strict network isolation.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const {
  ACT_COMMAND_TYPES,
  MEMBER_COMMAND_TYPES,
  COMMAND_TYPES
} = require('../src/canonical-catalogs.cjs');
const {
  runHarness,
  ACT_DEPENDENCY_LIMIT,
  ACT_TARGET_REFS_LIMIT,
  STORE_DOC_CACHE_LIMIT,
  STORE_WRITE_LIMIT
} = require('./command-capacity-harness.cjs');

test('Onda 2R command capacity harness: exercises all 99 canonical commands across ACT and Member architectures with isolated synthetic fixtures', () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'onda2r-capacity-'));
  try {
    const report = runHarness({ outDir: tmpDir });

    assert.equal(report.diagnosticOnly, true);
    assert.equal(report.catalogSummary.totalCommands, COMMAND_TYPES.size);
    assert.equal(report.catalogSummary.actCommands, ACT_COMMAND_TYPES.size);
    assert.equal(report.catalogSummary.memberCommands, MEMBER_COMMAND_TYPES.size);
    assert.equal(report.catalogSummary.totalCommands, 99);
    assert.equal(report.catalogSummary.actCommands, 89);
    assert.equal(report.catalogSummary.memberCommands, 10);

    // Zero unexpected harness errors or unexercised commands without valid classification
    assert.equal(report.catalogSummary.harnessErrorsOrUnexercised, 0);
    assert.equal(report.actCommands.length, ACT_COMMAND_TYPES.size);
    assert.equal(report.memberCommands.length, MEMBER_COMMAND_TYPES.size);

    for (const entry of report.actCommands) {
      assert.equal(entry.architecture, 'ACT');
      assert.equal(entry.actDependencyLimit, ACT_DEPENDENCY_LIMIT);
      assert.equal(entry.actTargetRefsLimit, ACT_TARGET_REFS_LIMIT);
      assert.equal(entry.storeDocCacheLimit, STORE_DOC_CACHE_LIMIT);
      assert.ok(['EXERCISED_OK', 'EXERCISED_CAPACITY_LIMIT'].includes(entry.status), `Unexpected ACT status for ${entry.commandType}: ${entry.status} (${entry.errorCode}:${entry.reasonCode})`);
      assert.ok(Number.isInteger(entry.reads) && entry.reads > 0, `ACT ${entry.commandType} recorded non-positive reads`);
      if (entry.status === 'EXERCISED_OK') {
        assert.ok(Number.isInteger(entry.expectedRefsSize) && entry.expectedRefsSize >= 1 && entry.expectedRefsSize <= ACT_DEPENDENCY_LIMIT);
        assert.ok(Number.isInteger(entry.primaryRootsCount) && entry.primaryRootsCount >= 1);
      } else {
        assert.equal(entry.errorCode, 'SCOPE_TOO_LARGE');
        assert.equal(entry.scopeTooLargeOccurred, true);
      }
    }

    // Member commands use distinct expectedRevisions / store-cache architecture, never ACT 48-ref ceiling
    for (const entry of report.memberCommands) {
      assert.equal(entry.architecture, 'MEMBER');
      assert.equal(entry.actDependencyLimit, null);
      assert.equal(entry.proximityToActLimit, null);
      assert.equal(entry.storeDocCacheLimit, STORE_DOC_CACHE_LIMIT);
      assert.equal(entry.storeWriteLimit, STORE_WRITE_LIMIT);
      assert.equal(entry.status, 'EXERCISED_OK', `Member command failed: ${entry.commandType} (${entry.errorCode}:${entry.reasonCode})`);
      assert.ok(Number.isInteger(entry.expectedRevisionsCount) && entry.expectedRevisionsCount >= 1);
      assert.ok(Number.isInteger(entry.reads) && entry.reads > 0);
      assert.ok(Number.isInteger(entry.writes) && entry.writes >= 1);
    }

    // Diagnostic stress scenarios confirm SCOPE_TOO_LARGE detection without breaking CI
    assert.ok(report.stressScenarios.some((s) => s.status === 'EXERCISED_CAPACITY_LIMIT' && s.errorCode === 'SCOPE_TOO_LARGE'));
    assert.ok(report.priorityCandidatesOnda4A.length >= 10);

    // Verify structured artifacts written
    assert.equal(fs.existsSync(path.join(tmpDir, 'command-capacity-report.json')), true);
    assert.equal(fs.existsSync(path.join(tmpDir, 'command-capacity-report.md')), true);
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test('Onda 2R command capacity harness: outbound network isolation guard blocks external HTTP/fetch calls', async () => {
  assert.throws(() => require('node:http').get('http://example.invalid'), { code: 'HARNESS_NETWORK_ISOLATION_VIOLATION' });
  await assert.rejects(async () => globalThis.fetch('https://example.invalid'), { code: 'HARNESS_NETWORK_ISOLATION_VIOLATION' });
});
