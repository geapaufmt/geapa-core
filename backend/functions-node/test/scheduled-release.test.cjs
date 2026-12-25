'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { execFileSync } = require('node:child_process');

// Load each environment in a fresh process so the SDK's module cache cannot
// reuse a previous profile. Inspect declarations without invoking a job.
for (const [environment, name] of [['DEV', 'geapaCommandDevPilot'], ['PROD', 'geapaCommand']]) {
  test(environment + ' exports the isolated scheduler only when explicitly enabled', () => {
    for (const enabled of ['true', 'false']) {
      const output = execFileSync(process.execPath, ['-e', [
        "const functions = require('./src/index.cjs');",
        "const endpoints = Object.entries(functions).map(([name, fn]) => [name, fn.__endpoint]);",
        "process.stdout.write(JSON.stringify(Object.fromEntries(endpoints)));"
      ].join('\n')], {
        cwd: path.resolve(__dirname, '..'),
        env: { ...process.env, GEAPA_TARGET_ENVIRONMENT: environment, GEAPA_BOARD_AUTOMATION_ENABLED: enabled },
        encoding: 'utf8'
      });
      const endpoints = JSON.parse(output);
      const worker = name + 'BoardConsequences';
      assert.deepEqual(Object.keys(endpoints).sort(), enabled === 'true' ? [name, worker] : [name]);
      assert(endpoints[name].httpsTrigger);
      assert.equal(endpoints[name].concurrency, 2);
      if (enabled === 'true') {
        assert.equal(endpoints[worker].scheduleTrigger.schedule, 'every 1 minutes');
        assert.equal(endpoints[worker].httpsTrigger, undefined);
        assert.equal(endpoints[worker].concurrency, 1);
        assert.equal(endpoints[worker].maxInstances, 1);
      }
    }
  });

  test(environment + ' shares BoardConsequences scheduler when both automations are enabled and isolates NormPublication only when standalone', () => {
    const inspect = (board, norm) => JSON.parse(execFileSync(process.execPath, ['-e', [
      "const functions = require('./src/index.cjs');",
      "const endpoints = Object.entries(functions).map(([name, fn]) => [name, fn.__endpoint]);",
      "process.stdout.write(JSON.stringify(Object.fromEntries(endpoints)));"
    ].join('\n')], {
      cwd: path.resolve(__dirname, '..'),
      env: { ...process.env, GEAPA_TARGET_ENVIRONMENT: environment, GEAPA_BOARD_AUTOMATION_ENABLED: board, GEAPA_NORM_AUTOMATION_ENABLED: norm },
      encoding: 'utf8'
    }));
    // Both enabled -> single shared scheduled function (no duplicate Cloud Function!)
    assert.deepEqual(Object.keys(inspect('true', 'true')).sort(), [name, name + 'BoardConsequences']);
    // Norm-only enabled -> standalone NormPublication fallback
    const standalone = inspect('false', 'true');
    assert.deepEqual(Object.keys(standalone).sort(), [name, name + 'NormPublication']);
    assert.equal(standalone[name + 'NormPublication'].scheduleTrigger.schedule, 'every 5 minutes');
    assert.equal(standalone[name + 'NormPublication'].httpsTrigger, undefined);
    // Both disabled -> zero schedulers exported
    assert.deepEqual(Object.keys(inspect('false', 'false')).sort(), [name]);
  });

  test(environment + ' exports MinuteAutoArchive standalone at 15m and shares BoardConsequences when both enabled', () => {
    const inspect = (board, norm, minute) => JSON.parse(execFileSync(process.execPath, ['-e', [
      "const functions = require('./src/index.cjs');",
      "const endpoints = Object.entries(functions).map(([name, fn]) => [name, fn.__endpoint]);",
      "process.stdout.write(JSON.stringify(Object.fromEntries(endpoints)));"
    ].join('\n')], {
      cwd: path.resolve(__dirname, '..'),
      env: { ...process.env, GEAPA_TARGET_ENVIRONMENT: environment, GEAPA_BOARD_AUTOMATION_ENABLED: board, GEAPA_NORM_AUTOMATION_ENABLED: norm, GEAPA_MINUTE_AUTOMATION_ENABLED: minute },
      encoding: 'utf8'
    }));
    const solo = inspect('false', 'false', 'true');
    assert.deepEqual(Object.keys(solo).sort(), [name, name + 'MinuteAutoArchive']);
    assert.equal(solo[name + 'MinuteAutoArchive'].scheduleTrigger.schedule, 'every 15 minutes');
    assert.equal(solo[name + 'MinuteAutoArchive'].httpsTrigger, undefined);
    assert.equal(solo[name + 'MinuteAutoArchive'].concurrency, 1);
    assert.equal(solo[name + 'MinuteAutoArchive'].maxInstances, 1);
    const shared = inspect('true', 'true', 'true');
    assert.deepEqual(Object.keys(shared).sort(), [name, name + 'BoardConsequences']);
  });
}
